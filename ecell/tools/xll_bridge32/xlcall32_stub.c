#define WIN32_LEAN_AND_MEAN
#include <windows.h>
#include <stdarg.h>

typedef int (__stdcall *FnMdCallBack)(int xlfn, int coper, void **rgpxloper, void *xloperRes);
typedef int (__stdcall *FnMdCallBack12)(int xlfn, int coper, void **rgpxloper, void *xloperRes);
typedef long (__stdcall *FnLPenHelper)(int wCode, void *lpv);

static FnMdCallBack g_cb4 = NULL;
static FnMdCallBack12 g_cb12 = NULL;
static FnLPenHelper g_pen = NULL;

__declspec(dllexport) void __stdcall HmsBindHostCallbacks(FnMdCallBack cb4, FnMdCallBack12 cb12, FnLPenHelper pen) {
    g_cb4 = cb4;
    g_cb12 = cb12;
    g_pen = pen;
}

__declspec(dllexport) int __stdcall XLCallVer(void) {
    return 0x0C00;
}

__declspec(dllexport) int __stdcall MdCallBack(int xlfn, int coper, void **rgpxloper, void *xloperRes) {
    return g_cb4 ? g_cb4(xlfn, coper, rgpxloper, xloperRes) : 2;
}

__declspec(dllexport) int __stdcall MdCallBack12(int xlfn, int coper, void **rgpxloper, void *xloperRes) {
    return g_cb12 ? g_cb12(xlfn, coper, rgpxloper, xloperRes) : 2;
}

__declspec(dllexport) int __stdcall Excel4v(int xlfn, void *operRes, int count, void **opers) {
    return MdCallBack(xlfn, count, opers, operRes);
}

__declspec(dllexport) int __stdcall Excel12v(int xlfn, void *operRes, int count, void **opers) {
    return MdCallBack12(xlfn, count, opers, operRes);
}

__declspec(dllexport) int __cdecl Excel4(int xlfn, void *operRes, int count, ...) {
    void *stack_args[64];
    int i;
    va_list ap;
    if (count < 0 || count > 64) return 4;
    va_start(ap, count);
    for (i = 0; i < count; i++) stack_args[i] = va_arg(ap, void*);
    va_end(ap);
    return MdCallBack(xlfn, count, stack_args, operRes);
}

__declspec(dllexport) int __cdecl Excel12(int xlfn, void *operRes, int count, ...) {
    void *stack_args[255];
    int i;
    va_list ap;
    if (count < 0 || count > 255) return 4;
    va_start(ap, count);
    for (i = 0; i < count; i++) stack_args[i] = va_arg(ap, void*);
    va_end(ap);
    return MdCallBack12(xlfn, count, stack_args, operRes);
}

__declspec(dllexport) long __stdcall LPenHelper(int wCode, void *lpv) {
    return g_pen ? g_pen(wCode, lpv) : -1;
}
