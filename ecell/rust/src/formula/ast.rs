use crate::grid::ExcelError;

/// Relative/absolute A1 cell coordinate inside a formula AST.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub struct RefCoord {
    pub row: u32,
    pub col: u16,
    pub abs_row: bool,
    pub abs_col: bool,
}

/// Single R1C1 row or column axis (`EXCEL.EXE 20468` `0x008232b1` -> `0x00821b4d..0x00821de5`,
/// `0x00827809`, `ev_e5ade99c0a2806c459b9bdbaaeabf9cf302517665f2318f5022d9414b5d5b1b5`,
/// `ev_2e2292e90f1e84b69c34fa9f3984c5373598248eb8975e2d55d780ccf27e88f8`,
/// `ev_cbcbf5170b842bd8beff6e83b8ac5b24f0e3946b54eddaf77a8e4feba12e618a`,
/// `ev_3de7739564127d748c410c80c45f9d54cad4473eff121183b0e8ff6adb70e91d`).
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum R1C1Axis {
    /// 0-based absolute coordinate (`R1` -> `0`, `C1` -> `0`).
    Abs(u32),
    /// Signed relative offset (`RC` -> `0`, `R[-1]` -> `-1`, `C[+2]` -> `2`).
    Rel(i32),
}

impl R1C1Axis {
    /// Resolves against `origin` with bitwise modulo wrap `(origin + delta) & (axis_max - 1)`
    /// (`0x00821dbe: lea ecx, [edi - 1]; and edx, ecx`).
    #[inline]
    pub fn resolve(self, origin: u32, axis_max: u32) -> u32 {
        match self {
            Self::Abs(idx) => idx.min(axis_max.saturating_sub(1)),
            Self::Rel(delta) => ((origin as i64 + delta as i64).rem_euclid(axis_max as i64)) as u32,
        }
    }
}

/// R1C1 cell coordinate (`R...C...`) resolved relative to the evaluating cell's origin.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub struct R1C1Coord {
    pub row: R1C1Axis,
    pub col: R1C1Axis,
}

impl R1C1Coord {
    #[inline]
    pub fn resolve(self, origin_row: u32, origin_col: u16) -> (u32, u16) {
        let r = self.row.resolve(origin_row, crate::MAX_ROWS);
        let c = self.col.resolve(origin_col as u32, crate::MAX_COLS as u32) as u16;
        (r, c)
    }
}

/// Worksheet target for a cell or range reference.
#[derive(Debug, Clone, PartialEq, Eq, Hash)]
pub enum SheetRefTarget {
    /// Unqualified reference resolved against the formula's own worksheet.
    Current,
    /// Single worksheet target, e.g. `Sheet2` or `'My Sheet'`.
    Sheet(String),
    /// 3D worksheet range target, e.g. `Sheet1:Sheet3`.
    SheetRange(String, String),
    /// External workbook reference target, e.g. `[Book.xlsx]Sheet1` or `[1]Sheet1`.
    External { workbook: String, sheet: String },
}

/// Structured reference section specifier inside `[...]`.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum StructuredRefSection {
    All,
    Data,
    Headers,
    Totals,
    ThisRow,
}

/// Parsed structured table reference specifier (`[Col]`, `[[#Headers],[Col1]:[Col2]]`, `[@Col]`, etc.).
#[derive(Debug, Clone, PartialEq, Eq, Hash)]
pub struct StructuredRefSpec {
    pub sections: Vec<StructuredRefSection>,
    pub col_start: Option<String>,
    pub col_end: Option<String>,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum UnaryOp {
    Plus,
    Minus,
    ImplicitIntersect,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum PostfixOp {
    Percent,
    SpillRange,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum BinaryOp {
    Power,
    Mul,
    Div,
    Add,
    Sub,
    Concat,
    Eq,
    Ne,
    Lt,
    Le,
    Gt,
    Ge,
}

/// Abstract syntax tree for an Excel v1 formula expression.
#[derive(Debug, Clone, PartialEq)]
pub enum Expr {
    Number(f64),
    Text(String),
    Bool(bool),
    Error(ExcelError),
    Name(String),
    ScopedName {
        sheet: SheetRefTarget,
        name: String,
    },
    ArrayLit(Vec<Vec<Expr>>),
    CellRef {
        sheet: SheetRefTarget,
        coord: RefCoord,
    },
    RangeRef {
        sheet: SheetRefTarget,
        start: RefCoord,
        end: RefCoord,
    },
    ColRange {
        sheet: SheetRefTarget,
        start_col: u16,
        end_col: u16,
        abs_start: bool,
        abs_end: bool,
    },
    RowRange {
        sheet: SheetRefTarget,
        start_row: u32,
        end_row: u32,
        abs_start: bool,
        abs_end: bool,
    },
    R1C1Ref {
        sheet: SheetRefTarget,
        coord: R1C1Coord,
    },
    R1C1Range {
        sheet: SheetRefTarget,
        start: R1C1Coord,
        end: R1C1Coord,
    },
    R1C1ColRange {
        sheet: SheetRefTarget,
        start: R1C1Axis,
        end: R1C1Axis,
    },
    R1C1RowRange {
        sheet: SheetRefTarget,
        start: R1C1Axis,
        end: R1C1Axis,
    },
    StructuredRef {
        sheet: SheetRefTarget,
        table: Option<String>,
        spec: StructuredRefSpec,
    },
    Unary {
        op: UnaryOp,
        expr: Box<Expr>,
    },
    Paren(Box<Expr>),
    Postfix {
        op: PostfixOp,
        expr: Box<Expr>,
    },
    Binary {
        op: BinaryOp,
        left: Box<Expr>,
        right: Box<Expr>,
    },
    Intersect(Box<Expr>, Box<Expr>),
    Range(Box<Expr>, Box<Expr>),
    Union(Vec<Expr>),
    Call {
        name: String,
        args: Vec<Option<Expr>>,
    },
    DynamicCall {
        callee: Box<Expr>,
        args: Vec<Option<Expr>>,
    },
}
