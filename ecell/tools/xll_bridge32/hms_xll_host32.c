#define WIN32_LEAN_AND_MEAN
#include <windows.h>
#include <stdio.h>
#include <stdlib.h>
#include <stdint.h>
#include <string.h>
#include <io.h>
#include <fcntl.h>

/* ---- OPCodes ---- */
#define OP_PING        0x01
#define OP_LOAD        0x02
#define OP_UNLOAD      0x03
#define OP_INVOKE      0x04
#define OP_CB_REQ      0x10
#define OP_CB_RESP     0x11
#define OP_QUIT        0xFF

/* ---- Wire value tags ---- */
#define WV_NIL         0
#define WV_NUM         1
#define WV_STR         2
#define WV_BOOL        3
#define WV_ERR         4
#define WV_INT         5
#define WV_MISSING     6
#define WV_SREF        7
#define WV_MULTI       8
#define WV_FP          9

/* ---- Limits ---- */
#define MAX_IPC_BYTES        (64u * 1024u * 1024u)
#define MAX_XLL_MULTI_ELEMS  262144u
#define MAX_XLL_MULTI_DEPTH  32

/* ---- XLL Type / Excel callback constants ---- */
#define XLTYPE_NUM     0x0001u
#define XLTYPE_STR     0x0002u
#define XLTYPE_BOOL    0x0004u
#define XLTYPE_REF     0x0008u
#define XLTYPE_ERR     0x0010u
#define XLTYPE_MULTI   0x0040u
#define XLTYPE_MISSING 0x0080u
#define XLTYPE_NIL     0x0100u
#define XLTYPE_SREF    0x0400u
#define XLTYPE_INT     0x0800u
#define XLBIT_XL_FREE  0x1000u
#define XLBIT_DLL_FREE 0x4000u
#define XLTYPE_MASK    0x0FFFu

#define XLERR_VALUE    15
#define XLERR_REF      23
#define XLERR_NAME     29

#define XLRET_SUCCESS  0
#define XLRET_INV_XLFN 2
#define XLRET_INV_XLOPER 8

#define XL_FREE        0x4000
#define XL_STACK       0x4001
#define XL_COERCE      0x4002
#define XL_SHEET_NM    0x4005
#define XL_GET_INST    0x4007
#define XL_GET_HWND    0x4008
#define XL_GET_NAME    0x4009
#define XLF_CALLER     89
#define XLF_REGISTER   149
#define XLF_UNREGISTER 201

/* ---- XllParamType codes matching Rust enum ---- */
#define PT_DOUBLE_VAL       0
#define PT_DOUBLE_PTR       1
#define PT_I16_VAL          2
#define PT_U16_VAL          3
#define PT_I32_VAL          4
#define PT_I32_PTR          5
#define PT_BOOL_VAL         6
#define PT_BOOL_PTR         7
#define PT_I16_PTR          8
#define PT_CSTR_ANSI        9
#define PT_CSTR_UTF16      10
#define PT_PASCAL_ANSI     11
#define PT_PASCAL_UTF16    12
#define PT_CSTR_ANSI_MUT   13
#define PT_CSTR_UTF16_MUT  14
#define PT_PASCAL_ANSI_MUT 15
#define PT_PASCAL_UTF16_MUT 16
#define PT_FP4             17
#define PT_FP12            18
#define PT_XLOPER4_VAL     19
#define PT_XLOPER12_VAL    20
#define PT_XLOPER4_REF     21
#define PT_XLOPER12_REF    22
#define PT_ASYNC           23
#define PT_VOID            24

/* ---- Official Win32 x86 Excel ABI structs (no artificial packing) ---- */
typedef struct _XLREF4 {
    WORD rwFirst;
    WORD rwLast;
    BYTE colFirst;
    BYTE colLast;
} XLREF4;

typedef struct _XLOPER4 {
    union {
        double num;
        char *str;
        WORD xbool;
        WORD err;
        short w;
        struct {
            WORD count;
            XLREF4 reftbl[1];
        } sref;
        struct {
            void *lpmref;
            DWORD idSheet;
        } mref;
        struct {
            struct _XLOPER4 *lparray;
            WORD rows;
            WORD columns;
        } array;
        uint8_t raw[12];
    } val;
    WORD xltype;
} XLOPER4;

typedef struct _XLREF12 {
    int rwFirst;
    int rwLast;
    int colFirst;
    int colLast;
} XLREF12;

typedef struct _XLOPER12 {
    union {
        double num;
        wchar_t *str;
        int xbool;
        int err;
        int w;
        struct {
            WORD count;
            XLREF12 reftbl[1];
        } sref;
        struct {
            void *lpmref;
            DWORD idSheet;
        } mref;
        struct {
            struct _XLOPER12 *lparray;
            int rows;
            int columns;
        } array;
        uint8_t raw[20];
    } val;
    DWORD xltype;
} XLOPER12;

typedef struct _XL_FP4 {
    WORD rows;
    WORD columns;
    double array[1];
} XL_FP4;

typedef struct _XL_FP12 {
    int rows;
    int columns;
    double array[1];
} XL_FP12;

/* ---- Buffer utilities ---- */
typedef struct {
    uint8_t *data;
    size_t len;
    size_t cap;
    int oom;
} Buf;

static int buf_reserve(Buf *b, size_t extra) {
    if (b->oom) return 0;
    if (extra > SIZE_MAX - b->len) { b->oom = 1; return 0; }
    size_t need = b->len + extra;
    if (need > (size_t)MAX_IPC_BYTES) { b->oom = 1; return 0; }
    if (need <= b->cap) return 1;
    size_t ncap = b->cap ? b->cap : 512;
    while (ncap < need) {
        if (ncap >= (size_t)MAX_IPC_BYTES / 2u) {
            ncap = (size_t)MAX_IPC_BYTES;
            break;
        }
        ncap *= 2u;
    }
    if (ncap < need) ncap = need;
    uint8_t *nb = (uint8_t*)realloc(b->data, ncap);
    if (!nb) { b->oom = 1; return 0; }
    b->data = nb;
    b->cap = ncap;
    return 1;
}

static void buf_push_bytes(Buf *b, const void *p, size_t n) {
    if (n == 0 || !buf_reserve(b, n)) return;
    memcpy(b->data + b->len, p, n);
    b->len += n;
}

static void buf_u8(Buf *b, uint8_t v) { buf_push_bytes(b, &v, 1); }
static void buf_u32(Buf *b, uint32_t v) { buf_push_bytes(b, &v, 4); }
static void buf_i32(Buf *b, int32_t v) { buf_push_bytes(b, &v, 4); }
static void buf_f64(Buf *b, double v) { buf_push_bytes(b, &v, 8); }
static void buf_str(Buf *b, const char *s) {
    size_t raw_len = s ? strlen(s) : 0;
    if (raw_len > (size_t)MAX_IPC_BYTES - 4u) raw_len = (size_t)MAX_IPC_BYTES - 4u;
    uint32_t n = (uint32_t)raw_len;
    buf_u32(b, n);
    if (n) buf_push_bytes(b, s, n);
}

typedef struct {
    const uint8_t *p;
    size_t len;
    size_t pos;
} Reader;

static int rd_bytes(Reader *r, void *dst, size_t n) {
    if (!r || r->pos > r->len || n > r->len - r->pos) return 0;
    if (n > 0) memcpy(dst, r->p + r->pos, n);
    r->pos += n;
    return 1;
}
static int rd_u8(Reader *r, uint8_t *v) { return rd_bytes(r, v, 1); }
static int rd_u32(Reader *r, uint32_t *v) { return rd_bytes(r, v, 4); }
static int rd_i32(Reader *r, int32_t *v) { return rd_bytes(r, v, 4); }
static int rd_f64(Reader *r, double *v) { return rd_bytes(r, v, 8); }
static char* rd_str_alloc(Reader *r) {
    uint32_t n = 0;
    if (!rd_u32(r, &n) || n > MAX_IPC_BYTES || (size_t)n > r->len - r->pos) return NULL;
    char *s = (char*)malloc((size_t)n + 1);
    if (!s) return NULL;
    if (n > 0) memcpy(s, r->p + r->pos, (size_t)n);
    s[n] = '\0';
    r->pos += (size_t)n;
    return s;
}

static int read_exact(HANDLE h, void *buf, DWORD n) {
    uint8_t *p = (uint8_t*)buf;
    DWORD done = 0;
    while (done < n) {
        DWORD got = 0;
        if (!ReadFile(h, p + done, n - done, &got, NULL) || got == 0) return 0;
        done += got;
    }
    return 1;
}

static int write_exact(HANDLE h, const void *buf, DWORD n) {
    const uint8_t *p = (const uint8_t*)buf;
    DWORD done = 0;
    while (done < n) {
        DWORD put = 0;
        if (!WriteFile(h, p + done, n - done, &put, NULL)) return 0;
        done += put;
    }
    return 1;
}

static int recv_frame(HANDLE h_in, uint8_t **out_buf, uint32_t *out_len) {
    uint32_t len = 0;
    if (!read_exact(h_in, &len, 4)) return 0;
    if (len > MAX_IPC_BYTES) return 0;
    uint8_t *b = (uint8_t*)malloc(len ? (size_t)len : 1u);
    if (!b) return 0;
    if (len && !read_exact(h_in, b, len)) { free(b); return 0; }
    *out_buf = b;
    *out_len = len;
    return 1;
}

static int send_frame(HANDLE h_out, const void *buf, uint32_t len) {
    if (!write_exact(h_out, &len, 4)) return 0;
    if (len && !write_exact(h_out, buf, len)) return 0;
    return 1;
}

/* ---- UTF-8 / UTF-16 / CP_ACP helpers & Excel Pascal strings ---- */
static char* utf16_to_utf8_len(const wchar_t *ws, int wlen) {
    if (!ws || wlen <= 0) return _strdup("");
    int need = WideCharToMultiByte(CP_UTF8, 0, ws, wlen, NULL, 0, NULL, NULL);
    if (need <= 0) return _strdup("");
    char *out = (char*)malloc((size_t)need + 1);
    if (!out) return NULL;
    WideCharToMultiByte(CP_UTF8, 0, ws, wlen, out, need, NULL, NULL);
    out[need] = '\0';
    return out;
}

static wchar_t* utf8_to_utf16_alloc(const char *s, int *out_chars) {
    if (!s || !*s) {
        wchar_t *w = (wchar_t*)calloc(1, sizeof(wchar_t));
        if (out_chars) *out_chars = 0;
        return w;
    }
    int slen = (int)strlen(s);
    int need = MultiByteToWideChar(CP_UTF8, 0, s, slen, NULL, 0);
    if (need <= 0) {
        wchar_t *w = (wchar_t*)calloc(1, sizeof(wchar_t));
        if (out_chars) *out_chars = 0;
        return w;
    }
    wchar_t *w = (wchar_t*)calloc((size_t)need + 1, sizeof(wchar_t));
    if (!w) {
        if (out_chars) *out_chars = 0;
        return NULL;
    }
    MultiByteToWideChar(CP_UTF8, 0, s, slen, w, need);
    if (out_chars) *out_chars = need;
    return w;
}

static char* utf8_to_ansi_alloc(const char *utf8, size_t *out_len) {
    if (!utf8 || !*utf8) {
        char *a = (char*)calloc(1, 1);
        if (out_len) *out_len = 0;
        return a;
    }
    int wlen = 0;
    wchar_t *w = utf8_to_utf16_alloc(utf8, &wlen);
    if (!w) {
        if (out_len) *out_len = 0;
        return NULL;
    }
    if (wlen == 0) {
        free(w);
        char *a = (char*)calloc(1, 1);
        if (out_len) *out_len = 0;
        return a;
    }
    int alen = WideCharToMultiByte(CP_ACP, 0, w, wlen, NULL, 0, NULL, NULL);
    if (alen <= 0) {
        free(w);
        char *a = (char*)calloc(1, 1);
        if (out_len) *out_len = 0;
        return a;
    }
    char *a = (char*)malloc((size_t)alen + 1);
    if (!a) {
        free(w);
        if (out_len) *out_len = 0;
        return NULL;
    }
    WideCharToMultiByte(CP_ACP, 0, w, wlen, a, alen, NULL, NULL);
    a[alen] = '\0';
    free(w);
    if (out_len) *out_len = (size_t)alen;
    return a;
}

static char* ansi_to_utf8_len(const char *ansi, int alen) {
    if (!ansi || alen <= 0) return _strdup("");
    int wneed = MultiByteToWideChar(CP_ACP, 0, ansi, alen, NULL, 0);
    if (wneed <= 0) return _strdup("");
    wchar_t *w = (wchar_t*)calloc((size_t)wneed + 1, sizeof(wchar_t));
    if (!w) return NULL;
    MultiByteToWideChar(CP_ACP, 0, ansi, alen, w, wneed);
    char *u = utf16_to_utf8_len(w, wneed);
    free(w);
    return u;
}

static wchar_t* alloc_xlstr12(const char *utf8) {
    int cch = 0;
    wchar_t *w = utf8_to_utf16_alloc(utf8, &cch);
    if (!w) return NULL;
    if (cch > 32767) cch = 32767;
    wchar_t *p = (wchar_t*)calloc((size_t)cch + 2, sizeof(wchar_t));
    if (!p) { free(w); return NULL; }
    p[0] = (wchar_t)(uint16_t)cch;
    if (cch) memcpy(p + 1, w, (size_t)cch * sizeof(wchar_t));
    free(w);
    return p;
}

static char* alloc_xlstr4(const char *utf8) {
    size_t len = 0;
    char *ansi = utf8_to_ansi_alloc(utf8, &len);
    if (!ansi) return NULL;
    if (len > 255) len = 255;
    char *p = (char*)calloc(len + 2, 1);
    if (!p) { free(ansi); return NULL; }
    p[0] = (char)(uint8_t)len;
    if (len) memcpy(p + 1, ansi, len);
    free(ansi);
    return p;
}

static char* read_xlstr12_utf8(const wchar_t *p) {
    if (!p) return _strdup("");
    uint16_t len = (uint16_t)p[0];
    return utf16_to_utf8_len(p + 1, (int)len);
}

static char* read_xlstr4_utf8(const char *p) {
    if (!p) return _strdup("");
    uint8_t len = (uint8_t)p[0];
    return ansi_to_utf8_len(p + 1, (int)len);
}

/* ---- Add-in & Registration state ---- */
typedef struct {
    uint32_t reg_id;
    char *export_sym;
    char *type_text;
    char *udf_name;
    char *arg_names;
    char *category;
    char *help_text;
} RegFn;

typedef struct {
    uint32_t id;
    HMODULE hmod;
    char *path_utf8;
    RegFn *fns;
    size_t fn_count;
    size_t fn_cap;
} LoadedAddin;

#define MAX_ADDINS 64
static LoadedAddin g_addins[MAX_ADDINS];
static uint32_t g_next_addin_id = 1;
static uint32_t g_next_reg_id = 1;
static LoadedAddin *g_active_loading = NULL;
static int g_in_invoke = 0;
static HANDLE g_pipe_in = INVALID_HANDLE_VALUE;
static HANDLE g_pipe_out = INVALID_HANDLE_VALUE;

/* Track host-allocated pointers inside XLOPER12/XLOPER4 for safe cleanup on XL_FREE */
typedef struct FreeNode {
    void *ptr;
    struct FreeNode *next;
} FreeNode;
static FreeNode *g_allocs = NULL;

static void* track_wrap(void *p) {
    if (!p) return NULL;
    FreeNode *n = (FreeNode*)malloc(sizeof(FreeNode));
    if (!n) return NULL;
    n->ptr = p;
    n->next = g_allocs;
    g_allocs = n;
    return p;
}

static void release_tracked(void *p) {
    FreeNode **cur = &g_allocs;
    while (*cur) {
        if ((*cur)->ptr == p) {
            FreeNode *rm = *cur;
            *cur = rm->next;
            free(rm->ptr);
            free(rm);
            return;
        }
        cur = &(*cur)->next;
    }
}

/* Recursive cleanup helpers for non-host-owned XLOPER12/XLOPER4 trees */
static void free_xloper12_contents(XLOPER12 *op, int depth) {
    if (!op || depth > MAX_XLL_MULTI_DEPTH + 1) return;
    DWORD bt = op->xltype & XLTYPE_MASK;
    if (bt == XLTYPE_STR) {
        free(op->val.str);
        op->val.str = NULL;
    } else if (bt == XLTYPE_MULTI && op->val.array.lparray) {
        uint64_t total = (uint64_t)(op->val.array.rows > 0 ? op->val.array.rows : 0)
            * (uint64_t)(op->val.array.columns > 0 ? op->val.array.columns : 0);
        if (total <= MAX_XLL_MULTI_ELEMS) {
            for (uint32_t i = 0; i < (uint32_t)total; i++) {
                free_xloper12_contents(&op->val.array.lparray[i], depth + 1);
            }
        }
        free(op->val.array.lparray);
        op->val.array.lparray = NULL;
    }
    op->xltype = XLTYPE_NIL;
}

static void free_xloper4_contents(XLOPER4 *op, int depth) {
    if (!op || depth > MAX_XLL_MULTI_DEPTH + 1) return;
    WORD bt = op->xltype & (WORD)XLTYPE_MASK;
    if (bt == XLTYPE_STR) {
        free(op->val.str);
        op->val.str = NULL;
    } else if (bt == XLTYPE_MULTI && op->val.array.lparray) {
        uint64_t total = (uint64_t)op->val.array.rows * (uint64_t)op->val.array.columns;
        if (total <= MAX_XLL_MULTI_ELEMS) {
            for (uint32_t i = 0; i < (uint32_t)total; i++) {
                free_xloper4_contents(&op->val.array.lparray[i], depth + 1);
            }
        }
        free(op->val.array.lparray);
        op->val.array.lparray = NULL;
    }
    op->xltype = (WORD)XLTYPE_NIL;
}

static void mark_xloper12_host_owned(XLOPER12 *op, int depth) {
    if (!op || depth > MAX_XLL_MULTI_DEPTH + 1) return;
    DWORD bt = op->xltype & XLTYPE_MASK;
    if (bt == XLTYPE_STR && op->val.str) {
        track_wrap(op->val.str);
        op->xltype |= XLBIT_XL_FREE;
    } else if (bt == XLTYPE_MULTI && op->val.array.lparray) {
        uint64_t total = (uint64_t)(op->val.array.rows > 0 ? op->val.array.rows : 0)
            * (uint64_t)(op->val.array.columns > 0 ? op->val.array.columns : 0);
        if (total <= MAX_XLL_MULTI_ELEMS) {
            for (uint32_t i = 0; i < (uint32_t)total; i++) {
                mark_xloper12_host_owned(&op->val.array.lparray[i], depth + 1);
            }
        }
        track_wrap(op->val.array.lparray);
        op->xltype |= XLBIT_XL_FREE;
    }
}

static void mark_xloper4_host_owned(XLOPER4 *op, int depth) {
    if (!op || depth > MAX_XLL_MULTI_DEPTH + 1) return;
    WORD bt = op->xltype & (WORD)XLTYPE_MASK;
    if (bt == XLTYPE_STR && op->val.str) {
        track_wrap(op->val.str);
        op->xltype |= (WORD)XLBIT_XL_FREE;
    } else if (bt == XLTYPE_MULTI && op->val.array.lparray) {
        uint64_t total = (uint64_t)op->val.array.rows * (uint64_t)op->val.array.columns;
        if (total <= MAX_XLL_MULTI_ELEMS) {
            for (uint32_t i = 0; i < (uint32_t)total; i++) {
                mark_xloper4_host_owned(&op->val.array.lparray[i], depth + 1);
            }
        }
        track_wrap(op->val.array.lparray);
        op->xltype |= (WORD)XLBIT_XL_FREE;
    }
}

/* Forward wire <-> XLOPER conversions */
static void write_xloper12_to_wire_depth(Buf *b, const XLOPER12 *op, int depth) {
    if (!op || depth > MAX_XLL_MULTI_DEPTH) { buf_u8(b, WV_NIL); return; }
    DWORD bt = op->xltype & XLTYPE_MASK;
    if (bt == XLTYPE_NUM) {
        buf_u8(b, WV_NUM); buf_f64(b, op->val.num);
    } else if (bt == XLTYPE_STR) {
        char *s = read_xlstr12_utf8(op->val.str);
        buf_u8(b, WV_STR); buf_str(b, s ? s : "");
        free(s);
    } else if (bt == XLTYPE_BOOL) {
        buf_u8(b, WV_BOOL); buf_u8(b, op->val.xbool ? 1 : 0);
    } else if (bt == XLTYPE_ERR) {
        buf_u8(b, WV_ERR); buf_i32(b, op->val.err);
    } else if (bt == XLTYPE_INT) {
        buf_u8(b, WV_INT); buf_i32(b, op->val.w);
    } else if (bt == XLTYPE_MISSING) {
        buf_u8(b, WV_MISSING);
    } else if (bt == XLTYPE_SREF) {
        buf_u8(b, WV_SREF);
        buf_i32(b, op->val.sref.reftbl[0].rwFirst);
        buf_i32(b, op->val.sref.reftbl[0].rwLast);
        buf_i32(b, op->val.sref.reftbl[0].colFirst);
        buf_i32(b, op->val.sref.reftbl[0].colLast);
    } else if (bt == XLTYPE_MULTI) {
        uint32_t rows = (uint32_t)(op->val.array.rows > 0 ? op->val.array.rows : 0);
        uint32_t cols = (uint32_t)(op->val.array.columns > 0 ? op->val.array.columns : 0);
        uint64_t total = (uint64_t)rows * (uint64_t)cols;
        if (!op->val.array.lparray || rows == 0 || cols == 0 || total > MAX_XLL_MULTI_ELEMS) {
            buf_u8(b, WV_ERR); buf_i32(b, XLERR_VALUE);
        } else {
            buf_u8(b, WV_MULTI); buf_u32(b, rows); buf_u32(b, cols);
            for (uint32_t i = 0; i < (uint32_t)total; i++) {
                write_xloper12_to_wire_depth(b, &op->val.array.lparray[i], depth + 1);
            }
        }
    } else {
        buf_u8(b, WV_NIL);
    }
}

static void write_xloper12_to_wire(Buf *b, const XLOPER12 *op) {
    write_xloper12_to_wire_depth(b, op, 0);
}

static void write_xloper4_to_wire_depth(Buf *b, const XLOPER4 *op, int depth) {
    if (!op || depth > MAX_XLL_MULTI_DEPTH) { buf_u8(b, WV_NIL); return; }
    WORD bt = op->xltype & (WORD)XLTYPE_MASK;
    if (bt == XLTYPE_NUM) {
        buf_u8(b, WV_NUM); buf_f64(b, op->val.num);
    } else if (bt == XLTYPE_STR) {
        char *s = read_xlstr4_utf8(op->val.str);
        buf_u8(b, WV_STR); buf_str(b, s ? s : "");
        free(s);
    } else if (bt == XLTYPE_BOOL) {
        buf_u8(b, WV_BOOL); buf_u8(b, op->val.xbool ? 1 : 0);
    } else if (bt == XLTYPE_ERR) {
        buf_u8(b, WV_ERR); buf_i32(b, (int32_t)(int16_t)op->val.err);
    } else if (bt == XLTYPE_INT) {
        buf_u8(b, WV_INT); buf_i32(b, (int32_t)op->val.w);
    } else if (bt == XLTYPE_MISSING) {
        buf_u8(b, WV_MISSING);
    } else if (bt == XLTYPE_SREF) {
        buf_u8(b, WV_SREF);
        buf_i32(b, (int32_t)op->val.sref.reftbl[0].rwFirst);
        buf_i32(b, (int32_t)op->val.sref.reftbl[0].rwLast);
        buf_i32(b, (int32_t)op->val.sref.reftbl[0].colFirst);
        buf_i32(b, (int32_t)op->val.sref.reftbl[0].colLast);
    } else if (bt == XLTYPE_MULTI) {
        uint32_t rows = (uint32_t)op->val.array.rows;
        uint32_t cols = (uint32_t)op->val.array.columns;
        uint64_t total = (uint64_t)rows * (uint64_t)cols;
        if (!op->val.array.lparray || rows == 0 || cols == 0 || total > MAX_XLL_MULTI_ELEMS) {
            buf_u8(b, WV_ERR); buf_i32(b, XLERR_VALUE);
        } else {
            buf_u8(b, WV_MULTI); buf_u32(b, rows); buf_u32(b, cols);
            for (uint32_t i = 0; i < (uint32_t)total; i++) {
                write_xloper4_to_wire_depth(b, &op->val.array.lparray[i], depth + 1);
            }
        }
    } else {
        buf_u8(b, WV_NIL);
    }
}

static void write_xloper4_to_wire(Buf *b, const XLOPER4 *op) {
    write_xloper4_to_wire_depth(b, op, 0);
}

static int read_wire_to_xloper12_raw(Reader *r, XLOPER12 *out, int depth) {
    memset(out, 0, sizeof(*out));
    if (depth > MAX_XLL_MULTI_DEPTH) return 0;
    uint8_t tag = 0;
    if (!rd_u8(r, &tag)) return 0;
    switch (tag) {
        case WV_NUM: {
            double v = 0.0;
            if (!rd_f64(r, &v)) return 0;
            out->val.num = v; out->xltype = XLTYPE_NUM; return 1;
        }
        case WV_STR: {
            char *s = rd_str_alloc(r);
            if (!s) return 0;
            wchar_t *p = alloc_xlstr12(s);
            free(s);
            if (!p) return 0;
            out->val.str = p; out->xltype = XLTYPE_STR; return 1;
        }
        case WV_BOOL: {
            uint8_t b = 0;
            if (!rd_u8(r, &b)) return 0;
            out->val.xbool = b ? 1 : 0; out->xltype = XLTYPE_BOOL; return 1;
        }
        case WV_ERR: {
            int32_t e = 0;
            if (!rd_i32(r, &e)) return 0;
            out->val.err = e; out->xltype = XLTYPE_ERR; return 1;
        }
        case WV_INT: {
            int32_t w = 0;
            if (!rd_i32(r, &w)) return 0;
            out->val.w = w; out->xltype = XLTYPE_INT; return 1;
        }
        case WV_MISSING:
            out->xltype = XLTYPE_MISSING; return 1;
        case WV_SREF: {
            int32_t r0=0, r1=0, c0=0, c1=0;
            if (!rd_i32(r, &r0) || !rd_i32(r, &r1) || !rd_i32(r, &c0) || !rd_i32(r, &c1)) return 0;
            out->val.sref.count = 1;
            out->val.sref.reftbl[0].rwFirst = r0;
            out->val.sref.reftbl[0].rwLast = r1;
            out->val.sref.reftbl[0].colFirst = c0;
            out->val.sref.reftbl[0].colLast = c1;
            out->xltype = XLTYPE_SREF;
            return 1;
        }
        case WV_MULTI: {
            uint32_t rows=0, cols=0;
            if (!rd_u32(r, &rows) || !rd_u32(r, &cols)) return 0;
            if (rows == 0 || cols == 0 || rows > 1048576u || cols > 16384u) return 0;
            uint64_t total = (uint64_t)rows * (uint64_t)cols;
            if (total > MAX_XLL_MULTI_ELEMS) return 0;
            XLOPER12 *arr = (XLOPER12*)calloc((size_t)total, sizeof(XLOPER12));
            if (!arr) return 0;
            for (uint32_t i = 0; i < (uint32_t)total; i++) {
                if (!read_wire_to_xloper12_raw(r, &arr[i], depth + 1)) {
                    for (uint32_t k = 0; k < i; k++) free_xloper12_contents(&arr[k], depth + 1);
                    free(arr);
                    return 0;
                }
            }
            out->val.array.lparray = arr;
            out->val.array.rows = (int)rows;
            out->val.array.columns = (int)cols;
            out->xltype = XLTYPE_MULTI;
            return 1;
        }
        default:
            out->xltype = XLTYPE_NIL; return 1;
    }
}

static int read_wire_to_xloper12(Reader *r, XLOPER12 *out, int host_owned) {
    if (!read_wire_to_xloper12_raw(r, out, 0)) return 0;
    if (host_owned) mark_xloper12_host_owned(out, 0);
    return 1;
}

static int read_wire_to_xloper4_raw(Reader *r, XLOPER4 *out, int depth) {
    memset(out, 0, sizeof(*out));
    if (depth > MAX_XLL_MULTI_DEPTH) return 0;
    uint8_t tag = 0;
    if (!rd_u8(r, &tag)) return 0;
    switch (tag) {
        case WV_NUM: {
            double v = 0.0;
            if (!rd_f64(r, &v)) return 0;
            out->val.num = v; out->xltype = (WORD)XLTYPE_NUM; return 1;
        }
        case WV_STR: {
            char *s = rd_str_alloc(r);
            if (!s) return 0;
            char *p = alloc_xlstr4(s);
            free(s);
            if (!p) return 0;
            out->val.str = p; out->xltype = (WORD)XLTYPE_STR; return 1;
        }
        case WV_BOOL: {
            uint8_t b = 0;
            if (!rd_u8(r, &b)) return 0;
            out->val.xbool = b ? 1 : 0; out->xltype = (WORD)XLTYPE_BOOL; return 1;
        }
        case WV_ERR: {
            int32_t e = 0;
            if (!rd_i32(r, &e)) return 0;
            out->val.err = (WORD)e; out->xltype = (WORD)XLTYPE_ERR; return 1;
        }
        case WV_INT: {
            int32_t w = 0;
            if (!rd_i32(r, &w)) return 0;
            out->val.w = (short)w; out->xltype = (WORD)XLTYPE_INT; return 1;
        }
        case WV_MISSING:
            out->xltype = (WORD)XLTYPE_MISSING; return 1;
        case WV_SREF: {
            int32_t r0=0, r1=0, c0=0, c1=0;
            if (!rd_i32(r, &r0) || !rd_i32(r, &r1) || !rd_i32(r, &c0) || !rd_i32(r, &c1)) return 0;
            out->val.sref.count = 1;
            out->val.sref.reftbl[0].rwFirst = (WORD)r0;
            out->val.sref.reftbl[0].rwLast = (WORD)r1;
            out->val.sref.reftbl[0].colFirst = (BYTE)c0;
            out->val.sref.reftbl[0].colLast = (BYTE)c1;
            out->xltype = (WORD)XLTYPE_SREF;
            return 1;
        }
        case WV_MULTI: {
            uint32_t rows=0, cols=0;
            if (!rd_u32(r, &rows) || !rd_u32(r, &cols)) return 0;
            if (rows == 0 || cols == 0 || rows > 65535u || cols > 256u) return 0;
            uint64_t total = (uint64_t)rows * (uint64_t)cols;
            if (total > MAX_XLL_MULTI_ELEMS) return 0;
            XLOPER4 *arr = (XLOPER4*)calloc((size_t)total, sizeof(XLOPER4));
            if (!arr) return 0;
            for (uint32_t i = 0; i < (uint32_t)total; i++) {
                if (!read_wire_to_xloper4_raw(r, &arr[i], depth + 1)) {
                    for (uint32_t k = 0; k < i; k++) free_xloper4_contents(&arr[k], depth + 1);
                    free(arr);
                    return 0;
                }
            }
            out->val.array.lparray = arr;
            out->val.array.rows = (WORD)rows;
            out->val.array.columns = (WORD)cols;
            out->xltype = (WORD)XLTYPE_MULTI;
            return 1;
        }
        default:
            out->xltype = (WORD)XLTYPE_NIL; return 1;
    }
}

static int read_wire_to_xloper4(Reader *r, XLOPER4 *out, int host_owned) {
    if (!read_wire_to_xloper4_raw(r, out, 0)) return 0;
    if (host_owned) mark_xloper4_host_owned(out, 0);
    return 1;
}

static int perform_reverse_callback12(int xlfn, int coper, XLOPER12 **rgpx, XLOPER12 *res) {
    if (!g_in_invoke || g_pipe_out == INVALID_HANDLE_VALUE || g_pipe_in == INVALID_HANDLE_VALUE || coper < 0 || coper > 64) {
        if (res && (xlfn == XLF_CALLER || xlfn == XL_COERCE)) {
            res->xltype = XLTYPE_ERR;
            res->val.err = XLERR_REF;
            return XLRET_SUCCESS;
        }
        return XLRET_INV_XLFN;
    }
    Buf b = {0};
    buf_u8(&b, OP_CB_REQ);
    buf_i32(&b, xlfn);
    buf_u32(&b, (uint32_t)coper);
    for (int i = 0; i < coper; i++) {
        write_xloper12_to_wire(&b, rgpx ? rgpx[i] : NULL);
    }
    if (b.oom || !send_frame(g_pipe_out, b.data, (uint32_t)b.len)) {
        free(b.data);
        return XLRET_INV_XLFN;
    }
    free(b.data);

    uint8_t *resp = NULL;
    uint32_t resp_len = 0;
    if (!recv_frame(g_pipe_in, &resp, &resp_len)) return XLRET_INV_XLFN;
    Reader rd = { resp, resp_len, 0 };
    uint8_t op = 0;
    int32_t rc = XLRET_INV_XLFN;
    if (rd_u8(&rd, &op) && op == OP_CB_RESP && rd_i32(&rd, &rc)) {
        if (res && !read_wire_to_xloper12(&rd, res, 1)) {
            res->xltype = XLTYPE_ERR;
            res->val.err = XLERR_VALUE;
        }
    }
    free(resp);
    return rc;
}

static int perform_reverse_callback4(int xlfn, int coper, XLOPER4 **rgpx, XLOPER4 *res) {
    if (!g_in_invoke || g_pipe_out == INVALID_HANDLE_VALUE || g_pipe_in == INVALID_HANDLE_VALUE || coper < 0 || coper > 64) {
        if (res && (xlfn == XLF_CALLER || xlfn == XL_COERCE)) {
            res->xltype = (WORD)XLTYPE_ERR;
            res->val.err = (WORD)XLERR_REF;
            return XLRET_SUCCESS;
        }
        return XLRET_INV_XLFN;
    }
    Buf b = {0};
    buf_u8(&b, OP_CB_REQ);
    buf_i32(&b, xlfn);
    buf_u32(&b, (uint32_t)coper);
    for (int i = 0; i < coper; i++) {
        write_xloper4_to_wire(&b, rgpx ? rgpx[i] : NULL);
    }
    if (b.oom || !send_frame(g_pipe_out, b.data, (uint32_t)b.len)) {
        free(b.data);
        return XLRET_INV_XLFN;
    }
    free(b.data);

    uint8_t *resp = NULL;
    uint32_t resp_len = 0;
    if (!recv_frame(g_pipe_in, &resp, &resp_len)) return XLRET_INV_XLFN;
    Reader rd = { resp, resp_len, 0 };
    uint8_t op = 0;
    int32_t rc = XLRET_INV_XLFN;
    if (rd_u8(&rd, &op) && op == OP_CB_RESP && rd_i32(&rd, &rc)) {
        if (res && !read_wire_to_xloper4(&rd, res, 1)) {
            res->xltype = (WORD)XLTYPE_ERR;
            res->val.err = (WORD)XLERR_VALUE;
        }
    }
    free(resp);
    return rc;
}

static int record_registered_fn(LoadedAddin *ad, const char *sym, const char *tt, const char *udf, const char *args, const char *cat, const char *help, uint32_t *out_reg_id) {
    if (!ad) return 0;
    if (ad->fn_count >= ad->fn_cap) {
        size_t nc = ad->fn_cap ? ad->fn_cap * 2u : 16u;
        RegFn *nf = (RegFn*)realloc(ad->fns, nc * sizeof(RegFn));
        if (!nf) return 0;
        ad->fns = nf;
        ad->fn_cap = nc;
    }
    RegFn *f = &ad->fns[ad->fn_count++];
    f->reg_id = g_next_reg_id++;
    f->export_sym = _strdup(sym ? sym : "");
    f->type_text = _strdup(tt ? tt : "");
    f->udf_name = _strdup((udf && *udf) ? udf : (sym ? sym : ""));
    f->arg_names = _strdup(args ? args : "");
    f->category = _strdup(cat ? cat : "");
    f->help_text = _strdup(help ? help : "");
    if (out_reg_id) *out_reg_id = f->reg_id;
    return 1;
}

static int unregister_fn_by_id_or_name(uint32_t reg_id, const char *name_opt) {
    int removed = 0;
    for (int idx = 0; idx < MAX_ADDINS; idx++) {
        LoadedAddin *ad = &g_addins[idx];
        if (!ad->hmod) continue;
        for (size_t i = 0; i < ad->fn_count; ) {
            int match = (reg_id != 0 && ad->fns[i].reg_id == reg_id)
                || (name_opt && *name_opt && (
                    _stricmp(ad->fns[i].udf_name, name_opt) == 0
                    || _stricmp(ad->fns[i].export_sym, name_opt) == 0
                ));
            if (match) {
                free(ad->fns[i].export_sym);
                free(ad->fns[i].type_text);
                free(ad->fns[i].udf_name);
                free(ad->fns[i].arg_names);
                free(ad->fns[i].category);
                free(ad->fns[i].help_text);
                if (i + 1 < ad->fn_count) {
                    memmove(&ad->fns[i], &ad->fns[i + 1], (ad->fn_count - i - 1) * sizeof(RegFn));
                }
                ad->fn_count--;
                removed = 1;
            } else {
                i++;
            }
        }
    }
    return removed;
}

static void free_xloper12_host(XLOPER12 *op) {
    if (!op) return;
    if (op->xltype & XLBIT_XL_FREE) {
        DWORD bt = op->xltype & XLTYPE_MASK;
        if (bt == XLTYPE_STR && op->val.str) release_tracked(op->val.str);
        else if (bt == XLTYPE_MULTI && op->val.array.lparray) {
            uint64_t n = (uint64_t)(op->val.array.rows > 0 ? op->val.array.rows : 0)
                * (uint64_t)(op->val.array.columns > 0 ? op->val.array.columns : 0);
            if (n <= MAX_XLL_MULTI_ELEMS) {
                for (uint32_t i = 0; i < (uint32_t)n; i++) free_xloper12_host(&op->val.array.lparray[i]);
            }
            release_tracked(op->val.array.lparray);
        }
        op->xltype = XLTYPE_NIL;
    }
}

static void free_xloper4_host(XLOPER4 *op) {
    if (!op) return;
    if (op->xltype & XLBIT_XL_FREE) {
        WORD bt = op->xltype & (WORD)XLTYPE_MASK;
        if (bt == XLTYPE_STR && op->val.str) release_tracked(op->val.str);
        else if (bt == XLTYPE_MULTI && op->val.array.lparray) {
            uint64_t n = (uint64_t)op->val.array.rows * (uint64_t)op->val.array.columns;
            if (n <= MAX_XLL_MULTI_ELEMS) {
                for (uint32_t i = 0; i < (uint32_t)n; i++) free_xloper4_host(&op->val.array.lparray[i]);
            }
            release_tracked(op->val.array.lparray);
        }
        op->xltype = (WORD)XLTYPE_NIL;
    }
}

static int __stdcall host_mdcallback12(int xlfn, int coper, void **rgpx, void *res_void) {
    XLOPER12 **args = (XLOPER12**)rgpx;
    XLOPER12 *res = (XLOPER12*)res_void;
    if (xlfn == XL_FREE) {
        for (int i = 0; i < coper; i++) {
            if (args && args[i]) free_xloper12_host(args[i]);
        }
        return XLRET_SUCCESS;
    }
    if (xlfn == XL_STACK) {
        if (res) { res->xltype = XLTYPE_NUM; res->val.num = 65536.0; }
        return XLRET_SUCCESS;
    }
    if (xlfn == XL_GET_INST) {
        if (res) { res->xltype = XLTYPE_INT; res->val.w = (int)(uintptr_t)GetModuleHandleW(NULL); }
        return XLRET_SUCCESS;
    }
    if (xlfn == XL_GET_HWND) {
        if (res) { res->xltype = XLTYPE_INT; res->val.w = 0; }
        return XLRET_SUCCESS;
    }
    if (xlfn == XL_GET_NAME) {
        if (res) {
            const char *p = g_active_loading ? g_active_loading->path_utf8 : "";
            res->val.str = alloc_xlstr12(p);
            if (!res->val.str || !track_wrap(res->val.str)) {
                free(res->val.str);
                res->xltype = XLTYPE_ERR;
                res->val.err = XLERR_VALUE;
                return XLRET_INV_XLOPER;
            }
            res->xltype = XLTYPE_STR | XLBIT_XL_FREE;
        }
        return XLRET_SUCCESS;
    }
    if (xlfn == XLF_REGISTER) {
        if (!g_active_loading || coper < 3 || !args) return XLRET_INV_XLOPER;
        char *sym  = (args[1] && (args[1]->xltype & XLTYPE_MASK) == XLTYPE_STR) ? read_xlstr12_utf8(args[1]->val.str) : _strdup("");
        char *tt   = (args[2] && (args[2]->xltype & XLTYPE_MASK) == XLTYPE_STR) ? read_xlstr12_utf8(args[2]->val.str) : _strdup("");
        char *udf  = (coper > 3 && args[3] && (args[3]->xltype & XLTYPE_MASK) == XLTYPE_STR) ? read_xlstr12_utf8(args[3]->val.str) : _strdup(sym ? sym : "");
        char *argn = (coper > 4 && args[4] && (args[4]->xltype & XLTYPE_MASK) == XLTYPE_STR) ? read_xlstr12_utf8(args[4]->val.str) : _strdup("");
        char *cat  = (coper > 6 && args[6] && (args[6]->xltype & XLTYPE_MASK) == XLTYPE_STR) ? read_xlstr12_utf8(args[6]->val.str) : _strdup("User Defined");
        char *hlp  = (coper > 9 && args[9] && (args[9]->xltype & XLTYPE_MASK) == XLTYPE_STR) ? read_xlstr12_utf8(args[9]->val.str) : _strdup("");
        uint32_t rid = 0;
        int ok = record_registered_fn(g_active_loading, sym, tt, udf, argn, cat, hlp, &rid);
        free(sym); free(tt); free(udf); free(argn); free(cat); free(hlp);
        if (!ok) return XLRET_INV_XLOPER;
        if (res) { res->xltype = XLTYPE_NUM; res->val.num = (double)rid; }
        return XLRET_SUCCESS;
    }
    if (xlfn == XLF_UNREGISTER) {
        uint32_t rid = 0;
        char *nm = NULL;
        if (coper >= 1 && args && args[0]) {
            DWORD bt = args[0]->xltype & XLTYPE_MASK;
            if (bt == XLTYPE_NUM) rid = (uint32_t)args[0]->val.num;
            else if (bt == XLTYPE_INT) rid = (uint32_t)args[0]->val.w;
            else if (bt == XLTYPE_STR) nm = read_xlstr12_utf8(args[0]->val.str);
        }
        int rm = unregister_fn_by_id_or_name(rid, nm);
        free(nm);
        if (res) { res->xltype = XLTYPE_BOOL; res->val.xbool = rm ? 1 : 0; }
        return XLRET_SUCCESS;
    }
    if (xlfn == XLF_CALLER || xlfn == XL_COERCE || xlfn == XL_SHEET_NM) {
        return perform_reverse_callback12(xlfn, coper, args, res);
    }
    return XLRET_INV_XLFN;
}

static int __stdcall host_mdcallback4(int xlfn, int coper, void **rgpx, void *res_void) {
    XLOPER4 **args = (XLOPER4**)rgpx;
    XLOPER4 *res = (XLOPER4*)res_void;
    if (xlfn == XL_FREE) {
        for (int i = 0; i < coper; i++) {
            if (args && args[i]) free_xloper4_host(args[i]);
        }
        return XLRET_SUCCESS;
    }
    if (xlfn == XL_STACK) {
        if (res) { res->xltype = (WORD)XLTYPE_NUM; res->val.num = 65536.0; }
        return XLRET_SUCCESS;
    }
    if (xlfn == XL_GET_INST) {
        if (res) { res->xltype = (WORD)XLTYPE_INT; res->val.w = (short)(uintptr_t)GetModuleHandleW(NULL); }
        return XLRET_SUCCESS;
    }
    if (xlfn == XL_GET_HWND) {
        if (res) { res->xltype = (WORD)XLTYPE_INT; res->val.w = 0; }
        return XLRET_SUCCESS;
    }
    if (xlfn == XL_GET_NAME) {
        if (res) {
            const char *p = g_active_loading ? g_active_loading->path_utf8 : "";
            res->val.str = alloc_xlstr4(p);
            if (!res->val.str || !track_wrap(res->val.str)) {
                free(res->val.str);
                res->xltype = (WORD)XLTYPE_ERR;
                res->val.err = (WORD)XLERR_VALUE;
                return XLRET_INV_XLOPER;
            }
            res->xltype = (WORD)XLTYPE_STR | (WORD)XLBIT_XL_FREE;
        }
        return XLRET_SUCCESS;
    }
    if (xlfn == XLF_REGISTER) {
        if (!g_active_loading || coper < 3 || !args) return XLRET_INV_XLOPER;
        char *sym  = (args[1] && (args[1]->xltype & XLTYPE_MASK) == XLTYPE_STR) ? read_xlstr4_utf8(args[1]->val.str) : _strdup("");
        char *tt   = (args[2] && (args[2]->xltype & XLTYPE_MASK) == XLTYPE_STR) ? read_xlstr4_utf8(args[2]->val.str) : _strdup("");
        char *udf  = (coper > 3 && args[3] && (args[3]->xltype & XLTYPE_MASK) == XLTYPE_STR) ? read_xlstr4_utf8(args[3]->val.str) : _strdup(sym ? sym : "");
        char *argn = (coper > 4 && args[4] && (args[4]->xltype & XLTYPE_MASK) == XLTYPE_STR) ? read_xlstr4_utf8(args[4]->val.str) : _strdup("");
        char *cat  = (coper > 6 && args[6] && (args[6]->xltype & XLTYPE_MASK) == XLTYPE_STR) ? read_xlstr4_utf8(args[6]->val.str) : _strdup("User Defined");
        char *hlp  = (coper > 9 && args[9] && (args[9]->xltype & XLTYPE_MASK) == XLTYPE_STR) ? read_xlstr4_utf8(args[9]->val.str) : _strdup("");
        uint32_t rid = 0;
        int ok = record_registered_fn(g_active_loading, sym, tt, udf, argn, cat, hlp, &rid);
        free(sym); free(tt); free(udf); free(argn); free(cat); free(hlp);
        if (!ok) return XLRET_INV_XLOPER;
        if (res) { res->xltype = (WORD)XLTYPE_NUM; res->val.num = (double)rid; }
        return XLRET_SUCCESS;
    }
    if (xlfn == XLF_UNREGISTER) {
        uint32_t rid = 0;
        char *nm = NULL;
        if (coper >= 1 && args && args[0]) {
            WORD bt = args[0]->xltype & (WORD)XLTYPE_MASK;
            if (bt == XLTYPE_NUM) rid = (uint32_t)args[0]->val.num;
            else if (bt == XLTYPE_INT) rid = (uint32_t)args[0]->val.w;
            else if (bt == XLTYPE_STR) nm = read_xlstr4_utf8(args[0]->val.str);
        }
        int rm = unregister_fn_by_id_or_name(rid, nm);
        free(nm);
        if (res) { res->xltype = (WORD)XLTYPE_BOOL; res->val.xbool = rm ? 1 : 0; }
        return XLRET_SUCCESS;
    }
    if (xlfn == XLF_CALLER || xlfn == XL_COERCE || xlfn == XL_SHEET_NM) {
        return perform_reverse_callback4(xlfn, coper, args, res);
    }
    return XLRET_INV_XLFN;
}

static long __stdcall host_lpenhelper(int wCode, void *lpv) {
    (void)wCode; (void)lpv;
    return -1;
}

/* ---- Generic Win32 x86 stack call handling both __stdcall and __cdecl safely ---- */
__declspec(noinline) static uint32_t call_x86_u32(FARPROC fn, const uint32_t *slots, int n_slots) {
    uint32_t saved_esp;
    uint32_t ret_eax;
    __asm {
        mov saved_esp, esp
        mov ecx, n_slots
        test ecx, ecx
        jz do_call
        mov esi, slots
    push_loop:
        dec ecx
        mov eax, [esi + ecx*4]
        push eax
        jnz push_loop
    do_call:
        call fn
        mov ret_eax, eax
        mov esp, saved_esp
    }
    return ret_eax;
}

__declspec(noinline) static double call_x86_f64(FARPROC fn, const uint32_t *slots, int n_slots) {
    uint32_t saved_esp;
    double ret_f64 = 0.0;
    __asm {
        mov saved_esp, esp
        mov ecx, n_slots
        test ecx, ecx
        jz do_call
        mov esi, slots
    push_loop:
        dec ecx
        mov eax, [esi + ecx*4]
        push eax
        jnz push_loop
    do_call:
        call fn
        fstp qword ptr [ret_f64]
        mov esp, saved_esp
    }
    return ret_f64;
}

static LoadedAddin* find_addin(uint32_t id) {
    for (int i = 0; i < MAX_ADDINS; i++) {
        if (g_addins[i].hmod && g_addins[i].id == id) return &g_addins[i];
    }
    return NULL;
}

static FARPROC lookup_xll_export(HMODULE hmod, const char *sym, int arg_dwords) {
    FARPROC p = GetProcAddress(hmod, sym);
    if (p) return p;
    /* Fallback for Win32 decorated __stdcall exports `_Name@N` */
    char decorated[300];
    _snprintf_s(decorated, sizeof(decorated), _TRUNCATE, "_%s@%d", sym, arg_dwords * 4);
    return GetProcAddress(hmod, decorated);
}

static void handle_load(Reader *rd) {
    Buf resp = {0};
    char *path_utf8 = rd_str_alloc(rd);
    if (!path_utf8 || !*path_utf8) {
        free(path_utf8);
        buf_u8(&resp, 1);
        buf_str(&resp, "empty 32-bit XLL path");
        send_frame(g_pipe_out, resp.data, (uint32_t)resp.len);
        free(resp.data);
        return;
    }

    int slot_idx = -1;
    for (int i = 0; i < MAX_ADDINS; i++) {
        if (!g_addins[i].hmod) { slot_idx = i; break; }
    }
    if (slot_idx < 0) {
        free(path_utf8);
        buf_u8(&resp, 1);
        buf_str(&resp, "maximum loaded 32-bit XLL count reached");
        send_frame(g_pipe_out, resp.data, (uint32_t)resp.len);
        free(resp.data);
        return;
    }

    wchar_t *wpath = utf8_to_utf16_alloc(path_utf8, NULL);
    HMODULE hmod = wpath ? LoadLibraryExW(wpath, NULL, LOAD_WITH_ALTERED_SEARCH_PATH) : NULL;
    if (!hmod && wpath) {
        hmod = LoadLibraryW(wpath);
    }
    if (!hmod) {
        DWORD err = GetLastError();
        char msg[256];
        _snprintf_s(msg, sizeof(msg), _TRUNCATE, "Win32 LoadLibraryW error %lu", (unsigned long)err);
        free(wpath);
        free(path_utf8);
        buf_u8(&resp, 1);
        buf_str(&resp, msg);
        send_frame(g_pipe_out, resp.data, (uint32_t)resp.len);
        free(resp.data);
        return;
    }
    free(wpath);

    LoadedAddin *ad = &g_addins[slot_idx];
    memset(ad, 0, sizeof(*ad));
    ad->id = g_next_addin_id++;
    ad->hmod = hmod;
    ad->path_utf8 = path_utf8;

    FARPROC bs = lookup_xll_export(hmod, "HmsExcelSetXllCallback", 2);
    if (bs) {
        uint32_t bs_args[2] = { (uint32_t)(uintptr_t)host_mdcallback12, (uint32_t)(uintptr_t)host_mdcallback4 };
        call_x86_u32(bs, bs_args, 2);
    }

    g_active_loading = ad;
    FARPROC auto_open = lookup_xll_export(hmod, "xlAutoOpen", 0);
    if (auto_open) {
        int rc = (int)call_x86_u32(auto_open, NULL, 0);
        if (rc == 0) {
            g_active_loading = NULL;
            FreeLibrary(hmod);
            for (size_t i = 0; i < ad->fn_count; i++) {
                free(ad->fns[i].export_sym); free(ad->fns[i].type_text);
                free(ad->fns[i].udf_name); free(ad->fns[i].arg_names);
                free(ad->fns[i].category); free(ad->fns[i].help_text);
            }
            free(ad->fns);
            free(ad->path_utf8);
            memset(ad, 0, sizeof(*ad));
            buf_u8(&resp, 1);
            buf_str(&resp, "xlAutoOpen returned failure (0)");
            send_frame(g_pipe_out, resp.data, (uint32_t)resp.len);
            free(resp.data);
            return;
        }
    }
    g_active_loading = NULL;

    buf_u8(&resp, 0);
    buf_u32(&resp, ad->id);
    buf_u32(&resp, (uint32_t)ad->fn_count);
    for (size_t i = 0; i < ad->fn_count; i++) {
        RegFn *f = &ad->fns[i];
        buf_u32(&resp, f->reg_id);
        buf_str(&resp, f->export_sym);
        buf_str(&resp, f->type_text);
        buf_str(&resp, f->udf_name);
        buf_str(&resp, f->arg_names);
        buf_str(&resp, f->category);
        buf_str(&resp, f->help_text);
    }
    send_frame(g_pipe_out, resp.data, (uint32_t)resp.len);
    free(resp.data);
}

static void handle_unload(Reader *rd) {
    uint32_t aid = 0;
    Buf resp = {0};
    if (!rd_u32(rd, &aid)) {
        buf_u8(&resp, 1);
        send_frame(g_pipe_out, resp.data, (uint32_t)resp.len);
        free(resp.data);
        return;
    }
    LoadedAddin *ad = find_addin(aid);
    if (ad) {
        FARPROC cl = lookup_xll_export(ad->hmod, "xlAutoClose", 0);
        if (cl) call_x86_u32(cl, NULL, 0);
        FreeLibrary(ad->hmod);
        for (size_t i = 0; i < ad->fn_count; i++) {
            free(ad->fns[i].export_sym); free(ad->fns[i].type_text);
            free(ad->fns[i].udf_name); free(ad->fns[i].arg_names);
            free(ad->fns[i].category); free(ad->fns[i].help_text);
        }
        free(ad->fns);
        free(ad->path_utf8);
        memset(ad, 0, sizeof(*ad));
    }
    buf_u8(&resp, 0);
    send_frame(g_pipe_out, resp.data, (uint32_t)resp.len);
    free(resp.data);
}

static void free_invoke_allocs(void **to_free, int free_cnt, XLOPER12 **ops12, XLOPER4 **ops4, uint32_t param_cnt) {
    for (int k = 0; k < free_cnt; k++) free(to_free[k]);
    for (uint32_t i = 0; i < param_cnt; i++) {
        if (ops12[i]) {
            free_xloper12_contents(ops12[i], 0);
            free(ops12[i]);
            ops12[i] = NULL;
        }
        if (ops4[i]) {
            free_xloper4_contents(ops4[i], 0);
            free(ops4[i]);
            ops4[i] = NULL;
        }
    }
}

static void handle_invoke(Reader *rd) {
    uint32_t aid = 0, param_cnt = 0;
    uint8_t ret_tag = PT_VOID;
    char *sym = NULL;
    if (!rd_u32(rd, &aid) || !(sym = rd_str_alloc(rd)) || !rd_u8(rd, &ret_tag) || !rd_u32(rd, &param_cnt)) {
        free(sym);
        Buf resp = {0};
        buf_u8(&resp, 0); buf_u8(&resp, WV_ERR); buf_i32(&resp, XLERR_VALUE);
        send_frame(g_pipe_out, resp.data, (uint32_t)resp.len);
        free(resp.data);
        return;
    }
    LoadedAddin *ad = find_addin(aid);
    if (!ad || param_cnt > 64) {
        free(sym);
        Buf resp = {0};
        buf_u8(&resp, 0); buf_u8(&resp, WV_ERR); buf_i32(&resp, XLERR_NAME);
        send_frame(g_pipe_out, resp.data, (uint32_t)resp.len);
        free(resp.data);
        return;
    }

    uint8_t ptypes[64] = {0};
    for (uint32_t i = 0; i < param_cnt; i++) {
        if (!rd_u8(rd, &ptypes[i])) {
            free(sym);
            Buf resp = {0};
            buf_u8(&resp, 0); buf_u8(&resp, WV_ERR); buf_i32(&resp, XLERR_VALUE);
            send_frame(g_pipe_out, resp.data, (uint32_t)resp.len);
            free(resp.data);
            return;
        }
    }

    /* Heap cleanup lists for argument marshaling */
    void *to_free[256] = {0};
    int free_cnt = 0;
    XLOPER12 *ops12[64] = {0};
    XLOPER4 *ops4[64] = {0};
    uint32_t slots[128] = {0};
    int n_slots = 0;

    int in_place_idx = -1;
    uint8_t in_place_type = 0;
    int decode_ok = 1;

    for (uint32_t i = 0; i < param_cnt && decode_ok; i++) {
        if (n_slots > 124 || free_cnt >= 256) {
            decode_ok = 0;
            break;
        }
        uint8_t pt = ptypes[i];
        switch (pt) {
            case PT_DOUBLE_VAL: {
                uint8_t wtag = 0; double dv = 0.0;
                if (!rd_u8(rd, &wtag)) { decode_ok = 0; break; }
                if (wtag == WV_NUM) { if (!rd_f64(rd, &dv)) decode_ok = 0; }
                else if (wtag == WV_INT) { int32_t iv = 0; if (!rd_i32(rd, &iv)) decode_ok = 0; dv = (double)iv; }
                uint64_t bits = 0; memcpy(&bits, &dv, 8);
                slots[n_slots++] = (uint32_t)(bits & 0xFFFFFFFFu);
                slots[n_slots++] = (uint32_t)(bits >> 32);
                break;
            }
            case PT_DOUBLE_PTR: {
                uint8_t wtag = 0; double *dp = (double*)calloc(1, sizeof(double));
                if (!dp) { decode_ok = 0; break; }
                if (!rd_u8(rd, &wtag)) { free(dp); decode_ok = 0; break; }
                if (wtag == WV_NUM && !rd_f64(rd, dp)) { free(dp); decode_ok = 0; break; }
                to_free[free_cnt++] = dp;
                slots[n_slots++] = (uint32_t)(uintptr_t)dp;
                break;
            }
            case PT_I32_VAL: case PT_I16_VAL: case PT_U16_VAL: case PT_BOOL_VAL: {
                uint8_t wtag = 0; int32_t iv = 0;
                if (!rd_u8(rd, &wtag)) { decode_ok = 0; break; }
                if (wtag == WV_INT) { if (!rd_i32(rd, &iv)) decode_ok = 0; }
                else if (wtag == WV_NUM) { double d = 0; if (!rd_f64(rd, &d)) decode_ok = 0; iv = (int32_t)d; }
                else if (wtag == WV_BOOL) { uint8_t b = 0; if (!rd_u8(rd, &b)) decode_ok = 0; iv = b ? 1 : 0; }
                slots[n_slots++] = (uint32_t)iv;
                break;
            }
            case PT_I32_PTR: case PT_BOOL_PTR: case PT_I16_PTR: {
                uint8_t wtag = 0; int32_t *ip = (int32_t*)calloc(1, sizeof(int32_t));
                if (!ip) { decode_ok = 0; break; }
                if (!rd_u8(rd, &wtag)) { free(ip); decode_ok = 0; break; }
                if (wtag == WV_INT) { if (!rd_i32(rd, ip)) decode_ok = 0; }
                else if (wtag == WV_NUM) { double d = 0; if (!rd_f64(rd, &d)) decode_ok = 0; *ip = (int32_t)d; }
                else if (wtag == WV_BOOL) { uint8_t b = 0; if (!rd_u8(rd, &b)) decode_ok = 0; *ip = b ? 1 : 0; }
                if (!decode_ok) { free(ip); break; }
                to_free[free_cnt++] = ip;
                slots[n_slots++] = (uint32_t)(uintptr_t)ip;
                break;
            }
            case PT_CSTR_ANSI: case PT_PASCAL_ANSI: case PT_CSTR_ANSI_MUT: case PT_PASCAL_ANSI_MUT: {
                uint8_t wtag = 0; char *raw = NULL;
                if (!rd_u8(rd, &wtag)) { decode_ok = 0; break; }
                if (wtag == WV_STR) { raw = rd_str_alloc(rd); if (!raw) { decode_ok = 0; break; } }
                else { raw = _strdup(""); if (!raw) { decode_ok = 0; break; } }

                if (pt == PT_CSTR_ANSI_MUT || pt == PT_PASCAL_ANSI_MUT) {
                    char *buf = (char*)calloc(260, 1);
                    if (!buf) { free(raw); decode_ok = 0; break; }
                    size_t ansi_len = 0;
                    char *ansi = utf8_to_ansi_alloc(raw, &ansi_len);
                    free(raw);
                    if (!ansi) { free(buf); decode_ok = 0; break; }
                    if (pt == PT_PASCAL_ANSI_MUT) {
                        size_t l = ansi_len > 255 ? 255 : ansi_len;
                        buf[0] = (char)(uint8_t)l;
                        if (l) memcpy(buf + 1, ansi, l);
                    } else {
                        strncpy_s(buf, 260, ansi, _TRUNCATE);
                    }
                    free(ansi);
                    in_place_idx = n_slots; in_place_type = pt;
                    raw = buf;
                } else if (pt == PT_PASCAL_ANSI) {
                    char *p = alloc_xlstr4(raw);
                    free(raw);
                    if (!p) { decode_ok = 0; break; }
                    raw = p;
                } else {
                    char *ansi = utf8_to_ansi_alloc(raw, NULL);
                    free(raw);
                    if (!ansi) { decode_ok = 0; break; }
                    raw = ansi;
                }
                to_free[free_cnt++] = raw;
                slots[n_slots++] = (uint32_t)(uintptr_t)raw;
                break;
            }
            case PT_CSTR_UTF16: case PT_PASCAL_UTF16: case PT_CSTR_UTF16_MUT: case PT_PASCAL_UTF16_MUT: {
                uint8_t wtag = 0; char *raw = NULL;
                if (!rd_u8(rd, &wtag)) { decode_ok = 0; break; }
                if (wtag == WV_STR) { raw = rd_str_alloc(rd); if (!raw) { decode_ok = 0; break; } }
                else { raw = _strdup(""); if (!raw) { decode_ok = 0; break; } }
                wchar_t *wbuf = NULL;
                if (pt == PT_CSTR_UTF16_MUT || pt == PT_PASCAL_UTF16_MUT) {
                    wbuf = (wchar_t*)calloc(32768, sizeof(wchar_t));
                    if (!wbuf) { free(raw); decode_ok = 0; break; }
                    int cch = 0;
                    wchar_t *tmp = utf8_to_utf16_alloc(raw, &cch);
                    if (!tmp) { free(raw); free(wbuf); decode_ok = 0; break; }
                    if (cch > 32766) cch = 32766;
                    if (pt == PT_PASCAL_UTF16_MUT) {
                        wbuf[0] = (wchar_t)(uint16_t)cch;
                        if (cch) memcpy(wbuf + 1, tmp, (size_t)cch * sizeof(wchar_t));
                    } else if (cch) {
                        memcpy(wbuf, tmp, (size_t)cch * sizeof(wchar_t));
                    }
                    free(tmp);
                    in_place_idx = n_slots; in_place_type = pt;
                } else if (pt == PT_PASCAL_UTF16) {
                    wbuf = alloc_xlstr12(raw);
                } else {
                    wbuf = utf8_to_utf16_alloc(raw, NULL);
                }
                free(raw);
                if (!wbuf) { decode_ok = 0; break; }
                to_free[free_cnt++] = wbuf;
                slots[n_slots++] = (uint32_t)(uintptr_t)wbuf;
                break;
            }
            case PT_FP12: case PT_FP4: {
                uint8_t wtag = 0; uint32_t rows = 0, cols = 0;
                if (!rd_u8(rd, &wtag)) { decode_ok = 0; break; }
                if (wtag == WV_FP) {
                    if (!rd_u32(rd, &rows) || !rd_u32(rd, &cols)) { decode_ok = 0; break; }
                }
                if (rows > 1048576u || cols > 16384u) { decode_ok = 0; break; }
                uint64_t total = (uint64_t)rows * (uint64_t)cols;
                if (total > MAX_XLL_MULTI_ELEMS) { decode_ok = 0; break; }
                size_t data_elems = total > 0 ? (size_t)total : 1u;
                if (pt == PT_FP12) {
                    XL_FP12 *fp = (XL_FP12*)calloc(1, sizeof(int) * 2 + data_elems * sizeof(double));
                    if (!fp) { decode_ok = 0; break; }
                    fp->rows = (int)rows; fp->columns = (int)cols;
                    for (uint32_t j = 0; j < (uint32_t)total; j++) {
                        if (!rd_f64(rd, &fp->array[j])) { free(fp); decode_ok = 0; fp = NULL; break; }
                    }
                    if (!fp) break;
                    to_free[free_cnt++] = fp;
                    slots[n_slots++] = (uint32_t)(uintptr_t)fp;
                } else {
                    XL_FP4 *fp = (XL_FP4*)calloc(1, sizeof(WORD) * 2 + data_elems * sizeof(double));
                    if (!fp) { decode_ok = 0; break; }
                    fp->rows = (WORD)rows; fp->columns = (WORD)cols;
                    for (uint32_t j = 0; j < (uint32_t)total; j++) {
                        if (!rd_f64(rd, &fp->array[j])) { free(fp); decode_ok = 0; fp = NULL; break; }
                    }
                    if (!fp) break;
                    to_free[free_cnt++] = fp;
                    slots[n_slots++] = (uint32_t)(uintptr_t)fp;
                }
                break;
            }
            case PT_XLOPER12_VAL: case PT_XLOPER12_REF: {
                XLOPER12 *op = (XLOPER12*)calloc(1, sizeof(XLOPER12));
                if (!op || !read_wire_to_xloper12(rd, op, 0)) {
                    free(op);
                    decode_ok = 0;
                    break;
                }
                ops12[i] = op;
                slots[n_slots++] = (uint32_t)(uintptr_t)op;
                break;
            }
            case PT_XLOPER4_VAL: case PT_XLOPER4_REF: {
                XLOPER4 *op = (XLOPER4*)calloc(1, sizeof(XLOPER4));
                if (!op || !read_wire_to_xloper4(rd, op, 0)) {
                    free(op);
                    decode_ok = 0;
                    break;
                }
                ops4[i] = op;
                slots[n_slots++] = (uint32_t)(uintptr_t)op;
                break;
            }
            default:
                slots[n_slots++] = 0;
                break;
        }
    }

    if (!decode_ok) {
        free(sym);
        Buf resp = {0};
        buf_u8(&resp, 0); buf_u8(&resp, WV_ERR); buf_i32(&resp, XLERR_VALUE);
        send_frame(g_pipe_out, resp.data, (uint32_t)resp.len);
        free(resp.data);
        free_invoke_allocs(to_free, free_cnt, ops12, ops4, param_cnt);
        return;
    }

    FARPROC fn = lookup_xll_export(ad->hmod, sym, n_slots);
    free(sym);
    if (!fn) {
        Buf resp = {0};
        buf_u8(&resp, 0); buf_u8(&resp, WV_ERR); buf_i32(&resp, XLERR_NAME);
        send_frame(g_pipe_out, resp.data, (uint32_t)resp.len);
        free(resp.data);
        free_invoke_allocs(to_free, free_cnt, ops12, ops4, param_cnt);
        return;
    }

    Buf resp = {0};
    buf_u8(&resp, 0);
    g_in_invoke = 1;
    if (ret_tag == PT_DOUBLE_VAL) {
        double dv = call_x86_f64(fn, slots, n_slots);
        buf_u8(&resp, WV_NUM); buf_f64(&resp, dv);
    } else if (ret_tag == PT_VOID && in_place_idx >= 0) {
        call_x86_u32(fn, slots, n_slots);
        void *mp = (void*)(uintptr_t)slots[in_place_idx];
        char *out_s = NULL;
        if (in_place_type == PT_PASCAL_UTF16_MUT) out_s = read_xlstr12_utf8((const wchar_t*)mp);
        else if (in_place_type == PT_CSTR_UTF16_MUT) out_s = utf16_to_utf8_len((const wchar_t*)mp, (int)wcslen((const wchar_t*)mp));
        else if (in_place_type == PT_PASCAL_ANSI_MUT) out_s = read_xlstr4_utf8((const char*)mp);
        else { const char *cs = (const char*)mp; out_s = cs ? ansi_to_utf8_len(cs, (int)strlen(cs)) : _strdup(""); }
        buf_u8(&resp, WV_STR); buf_str(&resp, out_s ? out_s : "");
        free(out_s);
    } else {
        uint32_t rv = call_x86_u32(fn, slots, n_slots);
        switch (ret_tag) {
            case PT_XLOPER12_VAL: case PT_XLOPER12_REF: {
                XLOPER12 *rp = (XLOPER12*)(uintptr_t)rv;
                write_xloper12_to_wire(&resp, rp);
                if (rp && (rp->xltype & XLBIT_DLL_FREE)) {
                    FARPROC af = lookup_xll_export(ad->hmod, "xlAutoFree12", 1);
                    if (af) {
                        uint32_t af_arg[1] = { (uint32_t)(uintptr_t)rp };
                        call_x86_u32(af, af_arg, 1);
                    }
                }
                break;
            }
            case PT_XLOPER4_VAL: case PT_XLOPER4_REF: {
                XLOPER4 *rp = (XLOPER4*)(uintptr_t)rv;
                write_xloper4_to_wire(&resp, rp);
                if (rp && (rp->xltype & (WORD)XLBIT_DLL_FREE)) {
                    FARPROC af = lookup_xll_export(ad->hmod, "xlAutoFree", 1);
                    if (af) {
                        uint32_t af_arg[1] = { (uint32_t)(uintptr_t)rp };
                        call_x86_u32(af, af_arg, 1);
                    }
                }
                break;
            }
            case PT_I32_VAL:
                buf_u8(&resp, WV_INT); buf_i32(&resp, (int32_t)rv); break;
            case PT_I16_VAL:
                buf_u8(&resp, WV_INT); buf_i32(&resp, (int32_t)(int16_t)(rv & 0xFFFFu)); break;
            case PT_U16_VAL:
                buf_u8(&resp, WV_INT); buf_i32(&resp, (int32_t)(uint16_t)(rv & 0xFFFFu)); break;
            case PT_BOOL_VAL:
                buf_u8(&resp, WV_BOOL); buf_u8(&resp, rv ? 1 : 0); break;
            case PT_CSTR_ANSI: {
                const char *cp = (const char*)(uintptr_t)rv;
                char *s = cp ? ansi_to_utf8_len(cp, (int)strlen(cp)) : _strdup("");
                buf_u8(&resp, WV_STR); buf_str(&resp, s ? s : "");
                free(s);
                break;
            }
            case PT_PASCAL_ANSI: {
                char *s = read_xlstr4_utf8((const char*)(uintptr_t)rv);
                buf_u8(&resp, WV_STR); buf_str(&resp, s ? s : ""); free(s); break;
            }
            case PT_CSTR_UTF16: {
                const wchar_t *wp = (const wchar_t*)(uintptr_t)rv;
                char *s = wp ? utf16_to_utf8_len(wp, (int)wcslen(wp)) : _strdup("");
                buf_u8(&resp, WV_STR); buf_str(&resp, s ? s : ""); free(s); break;
            }
            case PT_PASCAL_UTF16: {
                char *s = read_xlstr12_utf8((const wchar_t*)(uintptr_t)rv);
                buf_u8(&resp, WV_STR); buf_str(&resp, s ? s : ""); free(s); break;
            }
            case PT_DOUBLE_PTR: {
                double *dp = (double*)(uintptr_t)rv;
                if (dp) { buf_u8(&resp, WV_NUM); buf_f64(&resp, *dp); }
                else buf_u8(&resp, WV_NIL);
                break;
            }
            default:
                buf_u8(&resp, WV_NIL); break;
        }
    }
    g_in_invoke = 0;

    if (!resp.oom) {
        send_frame(g_pipe_out, resp.data, (uint32_t)resp.len);
    } else {
        uint8_t err_frame[6] = { 0, WV_ERR, XLERR_VALUE, 0, 0, 0 };
        send_frame(g_pipe_out, err_frame, sizeof(err_frame));
    }
    free(resp.data);
    free_invoke_allocs(to_free, free_cnt, ops12, ops4, param_cnt);
}

int main(void) {
    _setmode(_fileno(stdin), _O_BINARY);
    _setmode(_fileno(stdout), _O_BINARY);
    g_pipe_in = GetStdHandle(STD_INPUT_HANDLE);
    g_pipe_out = GetStdHandle(STD_OUTPUT_HANDLE);

    /* Load sibling xlcall32.dll from executable directory and bind host callbacks */
    wchar_t exe_dir[MAX_PATH] = {0};
    GetModuleFileNameW(NULL, exe_dir, MAX_PATH);
    wchar_t *slash = wcsrchr(exe_dir, L'\\');
    if (slash) {
        slash[1] = L'\0';
        wchar_t xlcall_path[MAX_PATH] = {0};
        _snwprintf_s(xlcall_path, MAX_PATH, _TRUNCATE, L"%sxlcall32.dll", exe_dir);
        HMODULE hxl = LoadLibraryW(xlcall_path);
        if (hxl) {
            FARPROC bind = lookup_xll_export(hxl, "HmsBindHostCallbacks", 3);
            if (bind) {
                uint32_t args[3] = {
                    (uint32_t)(uintptr_t)host_mdcallback4,
                    (uint32_t)(uintptr_t)host_mdcallback12,
                    (uint32_t)(uintptr_t)host_lpenhelper
                };
                call_x86_u32(bind, args, 3);
            }
        }
    }

    for (;;) {
        uint8_t *req = NULL;
        uint32_t req_len = 0;
        if (!recv_frame(g_pipe_in, &req, &req_len)) break;
        Reader rd = { req, req_len, 0 };
        uint8_t op = 0;
        if (!rd_u8(&rd, &op)) { free(req); break; }
        if (op == OP_PING) {
            uint8_t ok = 0;
            send_frame(g_pipe_out, &ok, 1);
        } else if (op == OP_LOAD) {
            handle_load(&rd);
        } else if (op == OP_UNLOAD) {
            handle_unload(&rd);
        } else if (op == OP_INVOKE) {
            handle_invoke(&rd);
        } else if (op == OP_QUIT) {
            uint8_t ok = 0;
            send_frame(g_pipe_out, &ok, 1);
            free(req);
            break;
        }
        free(req);
    }

    for (int i = 0; i < MAX_ADDINS; i++) {
        if (g_addins[i].hmod) {
            FARPROC cl = lookup_xll_export(g_addins[i].hmod, "xlAutoClose", 0);
            if (cl) call_x86_u32(cl, NULL, 0);
            FreeLibrary(g_addins[i].hmod);
            for (size_t j = 0; j < g_addins[i].fn_count; j++) {
                free(g_addins[i].fns[j].export_sym); free(g_addins[i].fns[j].type_text);
                free(g_addins[i].fns[j].udf_name); free(g_addins[i].fns[j].arg_names);
                free(g_addins[i].fns[j].category); free(g_addins[i].fns[j].help_text);
            }
            free(g_addins[i].fns);
            free(g_addins[i].path_utf8);
        }
    }
    return 0;
}
