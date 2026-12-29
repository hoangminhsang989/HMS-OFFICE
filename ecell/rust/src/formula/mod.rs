use thiserror::Error;

pub(crate) mod array_class;
pub mod ast;
pub mod dag;
pub mod eval;
pub use hms_shared::excel_formula_xll_calc;
pub mod functions;
pub mod functions_arrays;
pub mod functions_db_info;
pub mod functions_fin_eng;
pub mod functions_lookup_text;
pub mod functions_math;
pub mod functions_stats;
pub mod lexer;
pub mod parser;
pub(crate) mod regex_engine;

pub use ast::{
    BinaryOp, Expr, PostfixOp, R1C1Axis, R1C1Coord, RefCoord, SheetRefTarget, StructuredRefSection,
    StructuredRefSpec, UnaryOp,
};
pub use dag::{
    extract_deps, extract_deps_with_names, extract_deps_with_names_at, extract_deps_with_sheet_arc,
    make_cell_key, trace_dependents, trace_precedents, AuditRect, CellDeps, CellKey,
    DependencyGraph, EvalLevel, RangeBox,
};
pub(crate) use eval::eval_single_formula_on_manual_entry;
pub use eval::{
    eval_defined_name_preview, eval_workbook_dirty, eval_worksheet_function_call,
    evaluate_formula_expression, evaluate_formula_steps, EvalValue, FormulaEngineState,
    LambdaValue,
};
pub use parser::{
    a1_formula_to_r1c1, decompile_r1c1_fallback_to_a1, escape_structured_ref_name,
    expr_references_external_book, format_structured_ref, move_formula_refs,
    normalize_ooxml_xlpm_formula, parse_defined_name_formula, parse_formula, parse_ooxml_formula,
    qualify_ooxml_future_functions, qualify_structured_refs_for_ooxml, r1c1_formula_to_a1,
    rewrite_external_workbook_refs, rewrite_structured_ref_column_name,
    rewrite_structured_ref_table_name, shift_formula, shift_formula_cols_ge, shift_formula_rows_ge,
    shift_formula_structural, MovedBlock, ShiftScope,
};

#[derive(Debug, Error, Clone, PartialEq, Eq)]
pub enum FormulaError {
    #[error("empty formula")]
    EmptyFormula,

    #[error("unterminated string literal")]
    UnterminatedString,

    #[error("unterminated quoted sheet name")]
    UnterminatedSheetQuote,

    #[error("unterminated bracketed structured reference")]
    UnterminatedBracket,

    #[error("invalid error literal: '{0}'")]
    InvalidErrorLiteral(String),

    #[error("invalid number literal: '{0}'")]
    InvalidNumber(String),

    #[error("unexpected character: '{0}'")]
    UnexpectedChar(char),

    #[error("unexpected end of formula")]
    UnexpectedEof,

    #[error("unexpected token: {0}")]
    UnexpectedToken(String),

    #[error("invalid reference: {0}")]
    InvalidReference(String),

    #[error("LET/LAMBDA parameter collides with A1 cell reference: {0}")]
    LetA1ParamCollision(String),
}
