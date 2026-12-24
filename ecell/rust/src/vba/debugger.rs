use std::collections::{HashMap, HashSet};
use std::sync::Arc;

use serde::{Deserialize, Serialize};

use crate::grid::{CellCoord, CellValue, GridError, Workbook};

use super::sandbox::{
    alloc_dim_array_vals_in_project, assign_sync_member, assign_udt_lvalue_in_val,
    assign_udt_path_in_frame, collect_for_each_items, err_code_from_grid_error, eval_binary_op_val,
    eval_cmp_op, eval_host_or_create_or_builtin, eval_indexed_local_val, eval_sync_member_get,
    eval_unary_op_val, exec_sync_member_call, exec_unload_val, instantiate_class_skeleton,
    materialize_vba_val, parse_vba_snippet_expr, parse_vba_snippet_stmt, resolve_class_member_proc,
    resolve_form_control_if_needed, resolve_vba_proc, CaseCond, CompiledProc, CompiledProject,
    DimSpec, ExecBudget, MemberOutcome, OnErrorMode, ResumeKind, SpannedStmt, UdtLvalueTarget,
    UdtPathStep, VbaExpr, VbaInputBoxFn, VbaObject, VbaStmt, VbaVal, VbaWorkbookHost,
};
use super::{VbaProcedureKind, VbaProjectInfo, MAX_VBA_CALL_DEPTH};

const MAX_VBA_GOSUB_DEPTH: usize = 256;

#[derive(Debug, Clone)]
pub(super) struct ArgMeta {
    pub named: Option<String>,
    pub byref_var: Option<String>,
}

#[derive(Debug, Clone)]
pub(super) enum ExprOpKind {
    Lit(VbaVal),
    Var(String),
    LoadWithTop,
    Unary(String),
    Binary(String),
    NewObj(String),
    CallOrIndex {
        name: String,
        metas: Vec<ArgMeta>,
        allow_array_index: bool,
    },
    MemberGet {
        member: String,
        has_args: bool,
        metas: Vec<ArgMeta>,
    },
    SecurityViolation(String),
}

#[derive(Debug, Clone)]
pub(super) struct ExprOp {
    pub kind: ExprOpKind,
}

#[derive(Debug, Clone)]
pub(super) struct LoweredDimBounds {
    pub name: String,
    pub dims: Option<Vec<(bool /*has_lower*/, usize /*arg_count*/)>>,
    pub type_name: Option<String>,
    pub is_new: bool,
}

#[derive(Debug, Clone)]
pub(super) enum LoweredCaseCheck {
    Value,
    Range,
    Is(String),
}

pub(super) type WithTargetSpec = (Option<String>, Vec<UdtPathStep>);

#[derive(Debug, Clone)]
pub(super) enum IrKind {
    NoOp,
    Stop,
    ExitProc,
    Jump {
        target: usize,
        loop_depth: usize,
        with_depth: usize,
    },
    GoSub {
        target: usize,
        loop_depth: usize,
        with_depth: usize,
    },
    GoSubReturn,
    JumpIfFalse {
        target: usize,
        invert_until: bool,
    },
    LoopTickJump {
        target: usize,
        loop_depth: usize,
        with_depth: usize,
    },
    LoopTickJumpIfCond {
        target: usize,
        loop_depth: usize,
        with_depth: usize,
        invert_until: bool,
    },
    OnError {
        mode: LoweredOnErrorMode,
    },
    Resume {
        kind: LoweredResumeKind,
    },
    Dim {
        specs: Vec<LoweredDimBounds>,
    },
    ReDim {
        preserve: bool,
        specs: Vec<LoweredDimBounds>,
    },
    Const {
        items: Vec<(String, Option<String>)>,
    },
    AssignVar {
        name: String,
        is_set: bool,
    },
    AssignIndex {
        name: String,
        index_count: usize,
    },
    AssignMember {
        member: String,
        has_args: bool,
        metas: Vec<ArgMeta>,
        is_set: bool,
        udt_target: Option<UdtLvalueTarget>,
        from_with: bool,
        prefix_idx_total: usize,
    },
    AssignWithMember {
        member: String,
        has_args: bool,
        metas: Vec<ArgMeta>,
        is_set: bool,
    },
    CallMember {
        member: String,
        metas: Vec<ArgMeta>,
    },
    CallWithMember {
        member: String,
        metas: Vec<ArgMeta>,
    },
    CallStmt {
        name: String,
        metas: Vec<ArgMeta>,
    },
    RaiseEvent {
        name: String,
        metas: Vec<ArgMeta>,
    },
    Unload,
    WithPush {
        udt_target: Option<WithTargetSpec>,
        prefix_idx_total: usize,
    },
    WithPop,
    SelectPush,
    SelectCaseMatchJumpIfTrue {
        check: LoweredCaseCheck,
        target: usize,
        loop_depth: usize,
        with_depth: usize,
    },
    ForInit {
        var: String,
        has_step: bool,
        after_pc: usize,
        after_loop_depth: usize,
        after_with_depth: usize,
    },
    ForNext {
        var: String,
        body_pc: usize,
        body_loop_depth: usize,
        body_with_depth: usize,
    },
    ForEachInit {
        var: String,
        after_pc: usize,
        after_loop_depth: usize,
        after_with_depth: usize,
    },
    ForEachNext {
        var: String,
        body_pc: usize,
        body_loop_depth: usize,
        body_with_depth: usize,
    },
    LoopPop,
    SecurityViolation(String),
}

#[derive(Debug, Clone)]
pub(super) enum LoweredOnErrorMode {
    None,
    ResumeNext,
    GoToLabel {
        pc: usize,
        loop_depth: usize,
        with_depth: usize,
    },
}

#[derive(Debug, Clone)]
pub(super) enum LoweredResumeKind {
    Retry,
    Next,
    Label {
        pc: usize,
        loop_depth: usize,
        with_depth: usize,
    },
}

#[derive(Debug, Clone)]
pub(super) struct IrOp {
    pub line: u32,
    pub step_eligible: bool,
    pub exprs: Vec<ExprOp>,
    pub kind: IrKind,
}

#[derive(Debug, Clone)]
enum PatchItem {
    Jump { op_idx: usize, label: String },
    GoSub { op_idx: usize, label: String },
    OnError { op_idx: usize, label: String },
    Resume { op_idx: usize, label: String },
}

struct LowerCtx {
    ops: Vec<IrOp>,
    labels: HashMap<String, (usize, usize, usize)>,
    patches: Vec<PatchItem>,
    loop_depth: usize,
    with_depth: usize,
    for_exits: Vec<(usize, usize, usize, Vec<usize>)>,
    do_exits: Vec<(usize, usize, Vec<usize>)>,
}

pub(super) fn lower_expr(expr: &VbaExpr, out: &mut Vec<ExprOp>) {
    match expr {
        VbaExpr::SecurityViolation(msg) => {
            out.push(ExprOp {
                kind: ExprOpKind::SecurityViolation(msg.clone()),
            });
        }
        VbaExpr::Lit(v) => {
            out.push(ExprOp {
                kind: ExprOpKind::Lit(v.clone()),
            });
        }
        VbaExpr::Var(n) => {
            out.push(ExprOp {
                kind: ExprOpKind::Var(n.clone()),
            });
        }
        VbaExpr::Grouped(inner) => lower_expr(inner, out),
        VbaExpr::NamedArg { val, .. } => lower_expr(val, out),
        VbaExpr::NewObj(t) => {
            out.push(ExprOp {
                kind: ExprOpKind::NewObj(t.clone()),
            });
        }
        VbaExpr::Unary { op, rhs } => {
            lower_expr(rhs, out);
            out.push(ExprOp {
                kind: ExprOpKind::Unary(op.clone()),
            });
        }
        VbaExpr::Binary { op, lhs, rhs } => {
            lower_expr(lhs, out);
            lower_expr(rhs, out);
            out.push(ExprOp {
                kind: ExprOpKind::Binary(op.clone()),
            });
        }
        VbaExpr::CallOrIndex { name, args } => {
            let metas = lower_arg_list(args, out);
            out.push(ExprOp {
                kind: ExprOpKind::CallOrIndex {
                    name: name.clone(),
                    metas,
                    allow_array_index: true,
                },
            });
        }
        VbaExpr::Member { obj, member, args } => {
            lower_expr(obj, out);
            let (has_args, metas) = match args {
                Some(a) => (true, lower_arg_list(a, out)),
                None => (false, Vec::new()),
            };
            out.push(ExprOp {
                kind: ExprOpKind::MemberGet {
                    member: member.clone(),
                    has_args,
                    metas,
                },
            });
        }
        VbaExpr::WithMember { member, args } => {
            out.push(ExprOp {
                kind: ExprOpKind::LoadWithTop,
            });
            let (has_args, metas) = match args {
                Some(a) => (true, lower_arg_list(a, out)),
                None => (false, Vec::new()),
            };
            out.push(ExprOp {
                kind: ExprOpKind::MemberGet {
                    member: member.clone(),
                    has_args,
                    metas,
                },
            });
        }
    }
}

fn lower_arg_list(args: &[Option<VbaExpr>], out: &mut Vec<ExprOp>) -> Vec<ArgMeta> {
    let mut metas = Vec::with_capacity(args.len());
    for arg in args {
        match arg {
            None => {
                out.push(ExprOp {
                    kind: ExprOpKind::Lit(VbaVal::Missing),
                });
                metas.push(ArgMeta {
                    named: None,
                    byref_var: None,
                });
            }
            Some(VbaExpr::NamedArg { name, val }) => {
                let byref = match val.as_ref() {
                    VbaExpr::Var(vn) => Some(vn.to_ascii_lowercase()),
                    _ => None,
                };
                lower_expr(val, out);
                metas.push(ArgMeta {
                    named: Some(name.to_ascii_lowercase()),
                    byref_var: byref,
                });
            }
            Some(e) => {
                let byref = match e {
                    VbaExpr::Var(vn) => Some(vn.to_ascii_lowercase()),
                    _ => None,
                };
                lower_expr(e, out);
                metas.push(ArgMeta {
                    named: None,
                    byref_var: byref,
                });
            }
        }
    }
    metas
}

fn lower_dim_specs(dims: &[DimSpec], out: &mut Vec<ExprOp>) -> Vec<LoweredDimBounds> {
    let mut lowered = Vec::with_capacity(dims.len());
    for d in dims {
        let dim_info = d.bounds.as_ref().map(|bvec| {
            let mut info = Vec::with_capacity(bvec.len());
            for (lo_opt, hi) in bvec {
                if let Some(lo) = lo_opt {
                    lower_expr(lo, out);
                    lower_expr(hi, out);
                    info.push((true, 2));
                } else {
                    lower_expr(hi, out);
                    info.push((false, 1));
                }
            }
            info
        });
        lowered.push(LoweredDimBounds {
            name: d.name.clone(),
            dims: dim_info,
            type_name: d.type_name.clone(),
            is_new: d.is_new,
        });
    }
    lowered
}

impl LowerCtx {
    fn emit(&mut self, line: u32, step_eligible: bool, exprs: Vec<ExprOp>, kind: IrKind) -> usize {
        let idx = self.ops.len();
        self.ops.push(IrOp {
            line,
            step_eligible,
            exprs,
            kind,
        });
        idx
    }

    fn lower_block(&mut self, stmts: &[SpannedStmt]) -> Result<(), GridError> {
        for sp in stmts {
            self.lower_stmt(sp.line, &sp.stmt)?;
        }
        Ok(())
    }

    fn lower_stmt(&mut self, line: u32, stmt: &VbaStmt) -> Result<(), GridError> {
        match stmt {
            VbaStmt::NoOp => {}
            VbaStmt::Stop => {
                self.emit(line, true, Vec::new(), IrKind::Stop);
            }
            VbaStmt::ExitProc => {
                self.emit(line, true, Vec::new(), IrKind::ExitProc);
            }
            VbaStmt::SecurityViolation(msg) => {
                self.emit(
                    line,
                    true,
                    Vec::new(),
                    IrKind::SecurityViolation(msg.clone()),
                );
            }
            VbaStmt::Label(lbl) => {
                let pc = self.ops.len();
                self.labels.insert(
                    lbl.to_ascii_lowercase(),
                    (pc, self.loop_depth, self.with_depth),
                );
                self.emit(line, false, Vec::new(), IrKind::NoOp);
            }
            VbaStmt::GoTo(lbl) => {
                let op_idx = self.emit(
                    line,
                    true,
                    Vec::new(),
                    IrKind::Jump {
                        target: 0,
                        loop_depth: self.loop_depth,
                        with_depth: self.with_depth,
                    },
                );
                self.patches.push(PatchItem::Jump {
                    op_idx,
                    label: lbl.to_ascii_lowercase(),
                });
            }
            VbaStmt::GoSub(lbl) => {
                let op_idx = self.emit(
                    line,
                    true,
                    Vec::new(),
                    IrKind::GoSub {
                        target: 0,
                        loop_depth: self.loop_depth,
                        with_depth: self.with_depth,
                    },
                );
                self.patches.push(PatchItem::GoSub {
                    op_idx,
                    label: lbl.to_ascii_lowercase(),
                });
            }
            VbaStmt::GoSubReturn => {
                self.emit(line, true, Vec::new(), IrKind::GoSubReturn);
            }
            VbaStmt::OnError(mode) => match mode {
                OnErrorMode::None => {
                    self.emit(
                        line,
                        true,
                        Vec::new(),
                        IrKind::OnError {
                            mode: LoweredOnErrorMode::None,
                        },
                    );
                }
                OnErrorMode::ResumeNext => {
                    self.emit(
                        line,
                        true,
                        Vec::new(),
                        IrKind::OnError {
                            mode: LoweredOnErrorMode::ResumeNext,
                        },
                    );
                }
                OnErrorMode::GoToLabel(lbl) => {
                    let op_idx = self.emit(
                        line,
                        true,
                        Vec::new(),
                        IrKind::OnError {
                            mode: LoweredOnErrorMode::None,
                        },
                    );
                    self.patches.push(PatchItem::OnError {
                        op_idx,
                        label: lbl.to_ascii_lowercase(),
                    });
                }
            },
            VbaStmt::Resume(kind) => match kind {
                ResumeKind::Retry => {
                    self.emit(
                        line,
                        true,
                        Vec::new(),
                        IrKind::Resume {
                            kind: LoweredResumeKind::Retry,
                        },
                    );
                }
                ResumeKind::Next => {
                    self.emit(
                        line,
                        true,
                        Vec::new(),
                        IrKind::Resume {
                            kind: LoweredResumeKind::Next,
                        },
                    );
                }
                ResumeKind::Label(lbl) => {
                    let op_idx = self.emit(
                        line,
                        true,
                        Vec::new(),
                        IrKind::Resume {
                            kind: LoweredResumeKind::Next,
                        },
                    );
                    self.patches.push(PatchItem::Resume {
                        op_idx,
                        label: lbl.to_ascii_lowercase(),
                    });
                }
            },
            VbaStmt::Dim(specs) => {
                let mut ex = Vec::new();
                let lspecs = lower_dim_specs(specs, &mut ex);
                self.emit(line, true, ex, IrKind::Dim { specs: lspecs });
            }
            VbaStmt::ReDim { preserve, dims } => {
                let mut ex = Vec::new();
                let lspecs = lower_dim_specs(dims, &mut ex);
                self.emit(
                    line,
                    true,
                    ex,
                    IrKind::ReDim {
                        preserve: *preserve,
                        specs: lspecs,
                    },
                );
            }
            VbaStmt::Const(items) => {
                let mut ex = Vec::new();
                let mut names = Vec::with_capacity(items.len());
                for (nm, tn, e) in items {
                    lower_expr(e, &mut ex);
                    names.push((nm.clone(), tn.clone()));
                }
                self.emit(line, true, ex, IrKind::Const { items: names });
            }
            VbaStmt::AssignVar { name, val } => {
                let mut ex = Vec::new();
                lower_expr(val, &mut ex);
                self.emit(
                    line,
                    true,
                    ex,
                    IrKind::AssignVar {
                        name: name.clone(),
                        is_set: false,
                    },
                );
            }
            VbaStmt::SetVar { name, val } => {
                let mut ex = Vec::new();
                lower_expr(val, &mut ex);
                self.emit(
                    line,
                    true,
                    ex,
                    IrKind::AssignVar {
                        name: name.clone(),
                        is_set: true,
                    },
                );
            }
            VbaStmt::AssignIndex { name, indices, val } => {
                let mut ex = Vec::new();
                for ie in indices {
                    lower_expr(ie, &mut ex);
                }
                lower_expr(val, &mut ex);
                self.emit(
                    line,
                    true,
                    ex,
                    IrKind::AssignIndex {
                        name: name.clone(),
                        index_count: indices.len(),
                    },
                );
            }
            VbaStmt::AssignMember {
                obj,
                member,
                args,
                val,
                is_set,
            } => {
                let mut ex = Vec::new();
                if let VbaExpr::WithMember {
                    member: w_mem,
                    args: w_args,
                } = obj
                {
                    if member.is_empty() {
                        let (ha, ms) = match w_args {
                            Some(a) => (true, lower_arg_list(a, &mut ex)),
                            None => (false, Vec::new()),
                        };
                        lower_expr(val, &mut ex);
                        self.emit(
                            line,
                            true,
                            ex,
                            IrKind::AssignWithMember {
                                member: w_mem.clone(),
                                has_args: ha,
                                metas: ms,
                                is_set: *is_set,
                            },
                        );
                        return Ok(());
                    }
                }
                let (udt_target, from_with, prefix_idx_total) = if !*is_set {
                    lower_udt_lvalue_prefix(obj, member, args.as_deref(), &mut ex)
                } else {
                    (None, false, 0)
                };
                lower_expr(obj, &mut ex);
                let (has_args, metas) = match args {
                    Some(a) => (true, lower_arg_list(a, &mut ex)),
                    None => (false, Vec::new()),
                };
                lower_expr(val, &mut ex);
                self.emit(
                    line,
                    true,
                    ex,
                    IrKind::AssignMember {
                        member: member.clone(),
                        has_args,
                        metas,
                        is_set: *is_set,
                        udt_target,
                        from_with,
                        prefix_idx_total,
                    },
                );
            }
            VbaStmt::CallMember { obj, member, args } => {
                let mut ex = Vec::new();
                if let VbaExpr::WithMember {
                    member: w_mem,
                    args: w_args,
                } = obj
                {
                    if member.is_empty() {
                        let use_args = w_args.as_deref().unwrap_or(args);
                        let metas = lower_arg_list(use_args, &mut ex);
                        self.emit(
                            line,
                            true,
                            ex,
                            IrKind::CallWithMember {
                                member: w_mem.clone(),
                                metas,
                            },
                        );
                        return Ok(());
                    }
                }
                lower_expr(obj, &mut ex);
                let metas = lower_arg_list(args, &mut ex);
                self.emit(
                    line,
                    true,
                    ex,
                    IrKind::CallMember {
                        member: member.clone(),
                        metas,
                    },
                );
            }
            VbaStmt::CallStmt { name, args } => {
                let mut ex = Vec::new();
                let metas = lower_arg_list(args, &mut ex);
                self.emit(
                    line,
                    true,
                    ex,
                    IrKind::CallStmt {
                        name: name.clone(),
                        metas,
                    },
                );
            }
            VbaStmt::RaiseEvent { name, args } => {
                let mut ex = Vec::new();
                let metas = lower_arg_list(args, &mut ex);
                self.emit(
                    line,
                    true,
                    ex,
                    IrKind::RaiseEvent {
                        name: name.clone(),
                        metas,
                    },
                );
            }
            VbaStmt::Unload(target) => {
                let mut ex = Vec::new();
                lower_expr(target, &mut ex);
                self.emit(line, true, ex, IrKind::Unload);
            }
            VbaStmt::With { target, body } => {
                let mut ex = Vec::new();
                let (udt_target, prefix_idx_total) = lower_with_lvalue_target(target, &mut ex);
                lower_expr(target, &mut ex);
                self.emit(
                    line,
                    true,
                    ex,
                    IrKind::WithPush {
                        udt_target,
                        prefix_idx_total,
                    },
                );
                self.with_depth += 1;
                self.lower_block(body)?;
                self.with_depth -= 1;
                self.emit(line, false, Vec::new(), IrKind::WithPop);
            }
            VbaStmt::If {
                branches,
                else_body,
            } => {
                let mut end_jumps = Vec::new();
                for (cond, body) in branches {
                    let mut ex = Vec::new();
                    lower_expr(cond, &mut ex);
                    let jif_idx = self.emit(
                        line,
                        true,
                        ex,
                        IrKind::JumpIfFalse {
                            target: 0,
                            invert_until: false,
                        },
                    );
                    self.lower_block(body)?;
                    let end_j = self.emit(
                        line,
                        false,
                        Vec::new(),
                        IrKind::Jump {
                            target: 0,
                            loop_depth: self.loop_depth,
                            with_depth: self.with_depth,
                        },
                    );
                    end_jumps.push(end_j);
                    let next_pc = self.ops.len();
                    if let IrKind::JumpIfFalse { ref mut target, .. } = self.ops[jif_idx].kind {
                        *target = next_pc;
                    }
                }
                self.lower_block(else_body)?;
                let after_pc = self.ops.len();
                for jidx in end_jumps {
                    if let IrKind::Jump { ref mut target, .. } = self.ops[jidx].kind {
                        *target = after_pc;
                    }
                }
            }
            VbaStmt::SelectCase {
                scrutinee,
                cases,
                else_body,
            } => {
                let mut ex = Vec::new();
                lower_expr(scrutinee, &mut ex);
                self.emit(line, true, ex, IrKind::SelectPush);
                self.loop_depth += 1;
                let outer_ld = self.loop_depth - 1;
                let mut end_jumps = Vec::new();

                for (conds, body) in cases {
                    let mut branch_body_jumps = Vec::new();
                    for c in conds {
                        let mut cex = Vec::new();
                        let check = match c {
                            CaseCond::Value(e) => {
                                lower_expr(e, &mut cex);
                                LoweredCaseCheck::Value
                            }
                            CaseCond::Range(lo, hi) => {
                                lower_expr(lo, &mut cex);
                                lower_expr(hi, &mut cex);
                                LoweredCaseCheck::Range
                            }
                            CaseCond::Is(op, e) => {
                                lower_expr(e, &mut cex);
                                LoweredCaseCheck::Is(op.clone())
                            }
                        };
                        let mj = self.emit(
                            line,
                            false,
                            cex,
                            IrKind::SelectCaseMatchJumpIfTrue {
                                check,
                                target: 0,
                                loop_depth: self.loop_depth,
                                with_depth: self.with_depth,
                            },
                        );
                        branch_body_jumps.push(mj);
                    }
                    let next_case_jump_idx = self.emit(
                        line,
                        false,
                        Vec::new(),
                        IrKind::Jump {
                            target: 0,
                            loop_depth: self.loop_depth,
                            with_depth: self.with_depth,
                        },
                    );
                    let body_pc = self.ops.len();
                    for mj in branch_body_jumps {
                        if let IrKind::SelectCaseMatchJumpIfTrue { ref mut target, .. } =
                            self.ops[mj].kind
                        {
                            *target = body_pc;
                        }
                    }
                    self.lower_block(body)?;
                    let ej = self.emit(
                        line,
                        false,
                        Vec::new(),
                        IrKind::Jump {
                            target: 0,
                            loop_depth: outer_ld,
                            with_depth: self.with_depth,
                        },
                    );
                    end_jumps.push(ej);
                    let next_case_pc = self.ops.len();
                    if let IrKind::Jump { ref mut target, .. } = self.ops[next_case_jump_idx].kind {
                        *target = next_case_pc;
                    }
                }

                self.lower_block(else_body)?;
                self.loop_depth = outer_ld;
                self.emit(line, false, Vec::new(), IrKind::LoopPop);
                let after_select_pc = self.ops.len();
                for ej in end_jumps {
                    if let IrKind::Jump { ref mut target, .. } = self.ops[ej].kind {
                        *target = after_select_pc;
                    }
                }
            }
            VbaStmt::For {
                var,
                start,
                end,
                step,
                body,
            } => {
                let mut ex = Vec::new();
                lower_expr(start, &mut ex);
                lower_expr(end, &mut ex);
                if let Some(st) = step {
                    lower_expr(st, &mut ex);
                }
                let outer_ld = self.loop_depth;
                let init_idx = self.emit(
                    line,
                    true,
                    ex,
                    IrKind::ForInit {
                        var: var.clone(),
                        has_step: step.is_some(),
                        after_pc: 0,
                        after_loop_depth: outer_ld,
                        after_with_depth: self.with_depth,
                    },
                );
                self.loop_depth += 1;
                let inner_ld = self.loop_depth;
                let body_pc = self.ops.len();
                self.for_exits
                    .push((0, outer_ld, self.with_depth, Vec::new()));
                self.lower_block(body)?;
                self.emit(
                    line,
                    false,
                    Vec::new(),
                    IrKind::ForNext {
                        var: var.clone(),
                        body_pc,
                        body_loop_depth: inner_ld,
                        body_with_depth: self.with_depth,
                    },
                );
                let after_pc = self.ops.len();
                self.loop_depth = outer_ld;
                if let IrKind::ForInit {
                    after_pc: ref mut ap,
                    ..
                } = self.ops[init_idx].kind
                {
                    *ap = after_pc;
                }
                if let Some((_, _, _, exit_jumps)) = self.for_exits.pop() {
                    for ej in exit_jumps {
                        if let IrKind::Jump { ref mut target, .. } = self.ops[ej].kind {
                            *target = after_pc;
                        }
                    }
                }
            }
            VbaStmt::ForEach {
                var,
                iterable,
                body,
            } => {
                let mut ex = Vec::new();
                lower_expr(iterable, &mut ex);
                let outer_ld = self.loop_depth;
                let init_idx = self.emit(
                    line,
                    true,
                    ex,
                    IrKind::ForEachInit {
                        var: var.clone(),
                        after_pc: 0,
                        after_loop_depth: outer_ld,
                        after_with_depth: self.with_depth,
                    },
                );
                self.loop_depth += 1;
                let inner_ld = self.loop_depth;
                let body_pc = self.ops.len();
                self.for_exits
                    .push((0, outer_ld, self.with_depth, Vec::new()));
                self.lower_block(body)?;
                self.emit(
                    line,
                    false,
                    Vec::new(),
                    IrKind::ForEachNext {
                        var: var.clone(),
                        body_pc,
                        body_loop_depth: inner_ld,
                        body_with_depth: self.with_depth,
                    },
                );
                let after_pc = self.ops.len();
                self.loop_depth = outer_ld;
                if let IrKind::ForEachInit {
                    after_pc: ref mut ap,
                    ..
                } = self.ops[init_idx].kind
                {
                    *ap = after_pc;
                }
                if let Some((_, _, _, exit_jumps)) = self.for_exits.pop() {
                    for ej in exit_jumps {
                        if let IrKind::Jump { ref mut target, .. } = self.ops[ej].kind {
                            *target = after_pc;
                        }
                    }
                }
            }
            VbaStmt::ExitFor => {
                if let Some((_, ald, awd, _)) = self.for_exits.last().cloned() {
                    let idx = self.emit(
                        line,
                        true,
                        Vec::new(),
                        IrKind::Jump {
                            target: 0,
                            loop_depth: ald,
                            with_depth: awd,
                        },
                    );
                    if let Some((_, _, _, ref mut v)) = self.for_exits.last_mut() {
                        v.push(idx);
                    }
                } else {
                    self.emit(line, true, Vec::new(), IrKind::ExitProc);
                }
            }
            VbaStmt::DoLoop {
                pre_cond,
                post_cond,
                body,
            } => {
                let outer_ld = self.loop_depth;
                self.do_exits.push((outer_ld, self.with_depth, Vec::new()));
                let head_pc = self.ops.len();
                let pre_jump = if let Some((is_until, cond)) = pre_cond {
                    let mut ex = Vec::new();
                    lower_expr(cond, &mut ex);
                    Some(self.emit(
                        line,
                        true,
                        ex,
                        IrKind::JumpIfFalse {
                            target: 0,
                            invert_until: *is_until,
                        },
                    ))
                } else {
                    None
                };
                self.lower_block(body)?;
                if let Some((is_until, cond)) = post_cond {
                    let mut ex = Vec::new();
                    lower_expr(cond, &mut ex);
                    self.emit(
                        line,
                        true,
                        ex,
                        IrKind::LoopTickJumpIfCond {
                            target: head_pc,
                            loop_depth: self.loop_depth,
                            with_depth: self.with_depth,
                            invert_until: *is_until,
                        },
                    );
                } else {
                    self.emit(
                        line,
                        false,
                        Vec::new(),
                        IrKind::LoopTickJump {
                            target: head_pc,
                            loop_depth: self.loop_depth,
                            with_depth: self.with_depth,
                        },
                    );
                }
                let after_pc = self.ops.len();
                if let Some(pj) = pre_jump {
                    if let IrKind::JumpIfFalse { ref mut target, .. } = self.ops[pj].kind {
                        *target = after_pc;
                    }
                }
                if let Some((_, _, exit_jumps)) = self.do_exits.pop() {
                    for ej in exit_jumps {
                        if let IrKind::Jump { ref mut target, .. } = self.ops[ej].kind {
                            *target = after_pc;
                        }
                    }
                }
            }
            VbaStmt::WhileLoop { cond, body } => {
                let head_pc = self.ops.len();
                let mut ex = Vec::new();
                lower_expr(cond, &mut ex);
                let pj = self.emit(
                    line,
                    true,
                    ex,
                    IrKind::JumpIfFalse {
                        target: 0,
                        invert_until: false,
                    },
                );
                self.lower_block(body)?;
                self.emit(
                    line,
                    false,
                    Vec::new(),
                    IrKind::LoopTickJump {
                        target: head_pc,
                        loop_depth: self.loop_depth,
                        with_depth: self.with_depth,
                    },
                );
                let after_pc = self.ops.len();
                if let IrKind::JumpIfFalse { ref mut target, .. } = self.ops[pj].kind {
                    *target = after_pc;
                }
            }
            VbaStmt::ExitDo => {
                if let Some((ald, awd, _)) = self.do_exits.last().cloned() {
                    let idx = self.emit(
                        line,
                        true,
                        Vec::new(),
                        IrKind::Jump {
                            target: 0,
                            loop_depth: ald,
                            with_depth: awd,
                        },
                    );
                    if let Some((_, _, ref mut v)) = self.do_exits.last_mut() {
                        v.push(idx);
                    }
                } else {
                    self.emit(line, true, Vec::new(), IrKind::ExitProc);
                }
            }
        }
        Ok(())
    }
}

pub(super) fn lower_proc_body(body: &[SpannedStmt]) -> Result<Vec<IrOp>, GridError> {
    let mut ctx = LowerCtx {
        ops: Vec::new(),
        labels: HashMap::new(),
        patches: Vec::new(),
        loop_depth: 0,
        with_depth: 0,
        for_exits: Vec::new(),
        do_exits: Vec::new(),
    };
    ctx.lower_block(body)?;
    for p in ctx.patches {
        match p {
            PatchItem::Jump { op_idx, label } => {
                let &(tpc, tld, twd) = ctx.labels.get(&label).ok_or_else(|| {
                    GridError::VbaError(format!("VBA GoTo label '{label}' not defined"))
                })?;
                if let IrKind::Jump {
                    ref mut target,
                    ref mut loop_depth,
                    ref mut with_depth,
                } = ctx.ops[op_idx].kind
                {
                    *target = tpc;
                    *loop_depth = tld;
                    *with_depth = twd;
                }
            }
            PatchItem::GoSub { op_idx, label } => {
                let &(tpc, tld, twd) = ctx.labels.get(&label).ok_or_else(|| {
                    GridError::VbaError(format!("VBA GoSub label '{label}' not defined"))
                })?;
                if let IrKind::GoSub {
                    ref mut target,
                    ref mut loop_depth,
                    ref mut with_depth,
                } = ctx.ops[op_idx].kind
                {
                    *target = tpc;
                    *loop_depth = tld;
                    *with_depth = twd;
                }
            }
            PatchItem::OnError { op_idx, label } => {
                let &(tpc, tld, twd) = ctx.labels.get(&label).ok_or_else(|| {
                    GridError::VbaError(format!("VBA On Error GoTo label '{label}' not defined"))
                })?;
                ctx.ops[op_idx].kind = IrKind::OnError {
                    mode: LoweredOnErrorMode::GoToLabel {
                        pc: tpc,
                        loop_depth: tld,
                        with_depth: twd,
                    },
                };
            }
            PatchItem::Resume { op_idx, label } => {
                let &(tpc, tld, twd) = ctx.labels.get(&label).ok_or_else(|| {
                    GridError::VbaError(format!("VBA Resume label '{label}' not defined"))
                })?;
                ctx.ops[op_idx].kind = IrKind::Resume {
                    kind: LoweredResumeKind::Label {
                        pc: tpc,
                        loop_depth: tld,
                        with_depth: twd,
                    },
                };
            }
        }
    }
    Ok(ctx.ops)
}

#[derive(Debug, Clone)]
enum LoopFrame {
    For {
        var_key: String,
        limit: f64,
        step: f64,
    },
    ForEach {
        items: Vec<VbaVal>,
        idx: usize,
    },
    Select(VbaVal),
}

#[derive(Debug, Clone)]
pub(super) struct VbaFrame {
    pub uid: usize,
    pub module_key: String,
    pub module_name: String,
    pub proc_name: String,
    pub is_function: bool,
    pub ir: Arc<Vec<IrOp>>,
    pub pc: usize,
    pub expr_pc: usize,
    pub stmt_vals: Vec<VbaVal>,
    pub locals: HashMap<String, VbaVal>,
    pub me_obj: Option<usize>,
    pub return_key: String,
    pub param_keys: Vec<String>,
    pub discard_ret: bool,
    pub byref_writebacks: Vec<(usize, String)>,
    pub caller_arg_slots: Vec<Option<String>>,
    pub post_init_show_form: Option<usize>,
    pub post_eval_override: Option<VbaVal>,
    loop_stack: Vec<LoopFrame>,
    pub(super) with_stack: Vec<VbaVal>,
    with_targets: Vec<Option<(UdtLvalueTarget, Vec<VbaVal>)>>,
    gosub_stack: Vec<usize>,
    err_mode: LoweredOnErrorMode,
    in_err_handler: bool,
    last_err_pc: Option<usize>,
    advance_parent_pc_on_uid: Option<usize>,
}

impl VbaFrame {
    fn truncate_with(&mut self, len: usize) {
        self.with_stack.truncate(len);
        self.with_targets.truncate(len);
    }

    fn push_with(&mut self, val: VbaVal, live: Option<(UdtLvalueTarget, Vec<VbaVal>)>) {
        self.with_stack.push(val);
        self.with_targets.push(live);
    }

    fn pop_with(&mut self) {
        self.with_stack.pop();
        self.with_targets.pop();
    }
}

fn collect_lvalue_prefix<'a>(
    expr: &'a VbaExpr,
    steps_rev: &mut Vec<(UdtPathStep, Option<&'a [Option<VbaExpr>]>)>,
) -> Option<Option<String>> {
    match expr {
        VbaExpr::Var(v) => Some(Some(v.to_ascii_lowercase())),
        VbaExpr::CallOrIndex { name, args } => {
            steps_rev.push((UdtPathStep::Index(args.len()), Some(args.as_slice())));
            Some(Some(name.to_ascii_lowercase()))
        }
        VbaExpr::WithMember { member, args } => {
            if member.is_empty() {
                let a = args.as_deref()?;
                steps_rev.push((UdtPathStep::Index(a.len()), Some(a)));
            } else {
                steps_rev.push((
                    UdtPathStep::Field {
                        name: member.to_ascii_lowercase(),
                        idx_count: args.as_ref().map(Vec::len),
                    },
                    args.as_deref(),
                ));
            }
            Some(None)
        }
        VbaExpr::Member { obj, member, args } => {
            if member.is_empty() {
                let a = args.as_deref()?;
                steps_rev.push((UdtPathStep::Index(a.len()), Some(a)));
            } else {
                steps_rev.push((
                    UdtPathStep::Field {
                        name: member.to_ascii_lowercase(),
                        idx_count: args.as_ref().map(Vec::len),
                    },
                    args.as_deref(),
                ));
            }
            collect_lvalue_prefix(obj, steps_rev)
        }
        _ => None,
    }
}

fn lower_with_lvalue_target(
    target: &VbaExpr,
    out: &mut Vec<ExprOp>,
) -> (Option<WithTargetSpec>, usize) {
    let mut steps_rev = Vec::new();
    let Some(root_opt) = collect_lvalue_prefix(target, &mut steps_rev) else {
        return (None, 0);
    };
    let mut steps = Vec::with_capacity(steps_rev.len());
    let mut prefix_total = 0usize;
    for (st, idx_opt) in steps_rev.into_iter().rev() {
        if let Some(idx_exprs) = idx_opt {
            let _ = lower_arg_list(idx_exprs, out);
            prefix_total += idx_exprs.len();
        }
        steps.push(st);
    }
    (Some((root_opt, steps)), prefix_total)
}

fn lower_udt_lvalue_prefix(
    obj: &VbaExpr,
    member: &str,
    args: Option<&[Option<VbaExpr>]>,
    out: &mut Vec<ExprOp>,
) -> (Option<UdtLvalueTarget>, bool, usize) {
    if member.is_empty() {
        return (None, false, 0);
    }
    let mut steps_rev = Vec::new();
    let Some(root_opt) = collect_lvalue_prefix(obj, &mut steps_rev) else {
        return (None, false, 0);
    };
    let mut steps = Vec::with_capacity(steps_rev.len() + 1);
    let mut prefix_total = 0usize;
    for (st, idx_opt) in steps_rev.into_iter().rev() {
        if let Some(idx_exprs) = idx_opt {
            let _ = lower_arg_list(idx_exprs, out);
            prefix_total += idx_exprs.len();
        }
        steps.push(st);
    }
    steps.push(UdtPathStep::Field {
        name: member.to_ascii_lowercase(),
        idx_count: args.map(<[Option<VbaExpr>]>::len),
    });
    match root_opt {
        Some(root_var) => (
            Some(UdtLvalueTarget { root_var, steps }),
            false,
            prefix_total,
        ),
        None => (
            Some(UdtLvalueTarget {
                root_var: String::new(),
                steps,
            }),
            true,
            prefix_total,
        ),
    }
}

fn udt_step_matches(a: &UdtPathStep, b: &UdtPathStep) -> bool {
    match (a, b) {
        (UdtPathStep::Index(x), UdtPathStep::Index(y)) => x == y,
        (
            UdtPathStep::Field {
                name: n1,
                idx_count: c1,
            },
            UdtPathStep::Field {
                name: n2,
                idx_count: c2,
            },
        ) => n1 == n2 && c1 == c2,
        _ => false,
    }
}

fn udt_prefix_vals_match(a: &[VbaVal], b: &[VbaVal]) -> bool {
    if a.len() != b.len() {
        return false;
    }
    a.iter().zip(b.iter()).all(|(x, y)| {
        if let (Ok(xi), Ok(yi)) = (x.as_i64(), y.as_i64()) {
            xi == yi
        } else {
            super::sandbox::vba_compare(x, y)
                .map(|o| o == std::cmp::Ordering::Equal)
                .unwrap_or(false)
        }
    })
}

fn sync_with_udt_slots(
    f: &mut VbaFrame,
    full_target: &UdtLvalueTarget,
    full_prefix: &[VbaVal],
    leaf_args: &[VbaVal],
    rhs: &VbaVal,
    proj: &CompiledProject,
) -> Result<(), GridError> {
    let mod_key = f.module_key.clone();
    for (slot_val, live_opt) in f.with_stack.iter_mut().zip(f.with_targets.iter()) {
        if !matches!(slot_val, VbaVal::Udt { .. }) {
            continue;
        }
        let Some((wt_target, wt_prefix)) = live_opt.as_ref() else {
            continue;
        };
        if wt_target.root_var != full_target.root_var
            || full_target.steps.len() <= wt_target.steps.len()
            || full_prefix.len() < wt_prefix.len()
        {
            continue;
        }
        let k = wt_target.steps.len();
        if !full_target.steps[..k]
            .iter()
            .zip(wt_target.steps.iter())
            .all(|(a, b)| udt_step_matches(a, b))
        {
            continue;
        }
        let p = wt_prefix.len();
        if !udt_prefix_vals_match(&full_prefix[..p], wt_prefix) {
            continue;
        }
        assign_udt_lvalue_in_val(
            slot_val,
            &full_target.steps[k..],
            &full_prefix[p..],
            leaf_args,
            rhs.clone(),
            proj,
            &mod_key,
        )?;
    }
    Ok(())
}

fn materialize_vba_vec(
    vals: &[VbaVal],
    heap: &super::sandbox::VbaHeap,
    host: &mut Option<&mut dyn VbaWorkbookHost>,
) -> Result<Vec<VbaVal>, GridError> {
    let mut out = Vec::with_capacity(vals.len());
    for v in vals {
        out.push(materialize_vba_val(
            resolve_form_control_if_needed(v.clone(), heap),
            host,
        )?);
    }
    Ok(out)
}

fn assign_udt_in_with_context(
    f: &mut VbaFrame,
    rel_steps: &[UdtPathStep],
    rel_prefix: &[VbaVal],
    leaf_args: &[VbaVal],
    rhs: VbaVal,
    proj: &CompiledProject,
    budget: &mut ExecBudget,
) -> Result<(), GridError> {
    let enclosing = f.with_targets.last().cloned().flatten();
    if let Some((enc_target, enc_prefix)) = enclosing {
        let mut full_steps = enc_target.steps;
        full_steps.extend(rel_steps.iter().cloned());
        let full_target = UdtLvalueTarget {
            root_var: enc_target.root_var,
            steps: full_steps,
        };
        let mut full_prefix = enc_prefix;
        full_prefix.extend(rel_prefix.iter().cloned());
        if assign_udt_path_in_frame(
            f,
            &full_target,
            &full_prefix,
            leaf_args,
            rhs.clone(),
            proj,
            budget,
        )? {
            return sync_with_udt_slots(f, &full_target, &full_prefix, leaf_args, &rhs, proj);
        }
    }
    let mod_key = f.module_key.clone();
    if let Some(w_top) = f.with_stack.last_mut() {
        assign_udt_lvalue_in_val(w_top, rel_steps, rel_prefix, leaf_args, rhs, proj, &mod_key)?;
    }
    Ok(())
}

/// Call frame summary snapshot returned by the VBA Step Debugger.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct VbaDebugFrameInfo {
    pub module_name: String,
    pub proc_name: String,
    pub line: u32,
}

/// Live local/module variable entry returned by the VBA Step Debugger.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct VbaDebugVarInfo {
    pub name: String,
    pub value: String,
    pub type_name: String,
}

/// Live watch expression evaluation result returned by `VbaDebugSession`.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct VbaDebugWatchResult {
    pub expr: String,
    pub value: String,
    pub type_name: String,
    pub error: Option<String>,
}

/// Debugger execution state returned after starting or stepping a debug session.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct VbaDebugSnapshot {
    pub paused: bool,
    pub finished: bool,
    pub line: Option<u32>,
    pub module_name: Option<String>,
    pub proc_name: Option<String>,
    pub call_stack: Vec<VbaDebugFrameInfo>,
    pub locals: Vec<VbaDebugVarInfo>,
    pub logs: Vec<String>,
    pub changed_cells: usize,
    pub err_number: i64,
    pub err_description: String,
    pub error: Option<String>,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum DebugStepMode {
    Continue,
    StepInto,
    StepOver { target_depth: usize },
    StepOut { target_depth: usize },
}

enum StepTick {
    Continue,
    Paused,
    Finished(VbaVal),
}

enum AutoVarResult {
    NotFound,
    Value(VbaVal),
    PushedInitFrame,
}

#[derive(Debug, Clone)]
pub(super) struct VbaVmState {
    pub budget: ExecBudget,
    pub frames: Vec<VbaFrame>,
    pub next_frame_uid: usize,
    pub breakpoints: HashSet<(String, u32)>,
    pub debug_enabled: bool,
    pub top_out_args: Vec<VbaVal>,
    pub capture_top_frame_uid: Option<usize>,
    pub eval_min_frame_depth: usize,
    last_pause_origin: Option<(usize, u32)>,
    skip_bp_once: Option<(usize, usize)>,
}

impl VbaVmState {
    pub fn new(debug_enabled: bool) -> Self {
        Self {
            budget: ExecBudget::default(),
            frames: Vec::new(),
            next_frame_uid: 1,
            breakpoints: HashSet::new(),
            debug_enabled,
            top_out_args: Vec::new(),
            capture_top_frame_uid: None,
            eval_min_frame_depth: 0,
            last_pause_origin: None,
            skip_bp_once: None,
        }
    }
}

pub(super) struct VbaVm<'a> {
    pub proj: &'a CompiledProject,
    pub state: &'a mut VbaVmState,
}

impl<'a> VbaVm<'a> {
    pub(super) fn new(proj: &'a CompiledProject, state: &'a mut VbaVmState) -> Self {
        Self { proj, state }
    }

    #[allow(clippy::too_many_arguments)]
    pub(super) fn push_proc_frame(
        &mut self,
        proc: &CompiledProc,
        module_key_override: Option<String>,
        me_obj: Option<usize>,
        args: &mut [VbaVal],
        caller_arg_slots: Vec<Option<String>>,
        discard_ret: bool,
        post_init_show_form: Option<usize>,
        host: &mut Option<&mut dyn VbaWorkbookHost>,
    ) -> Result<usize, GridError> {
        if self.state.frames.len() >= MAX_VBA_CALL_DEPTH {
            return Err(GridError::VbaError(format!(
                "VBA call recursion depth limit ({MAX_VBA_CALL_DEPTH}) exceeded"
            )));
        }
        if let Some(ref block_reason) = proc.security_block {
            return Err(GridError::VbaSecurityError(block_reason.clone()));
        }
        if let Some(ref parse_err) = proc.compile_error {
            return Err(GridError::VbaError(parse_err.clone()));
        }
        let mod_key =
            module_key_override.unwrap_or_else(|| proc.module_name.trim().to_ascii_lowercase());
        self.state.budget.ensure_module_vars(&mod_key, self.proj)?;

        let mut locals = HashMap::new();
        let ret_key = proc.name.to_ascii_lowercase();
        if proc.is_function {
            locals.insert(
                ret_key.clone(),
                VbaVal::default_for_type_in_project(
                    proc.return_type.as_deref(),
                    self.proj,
                    Some(&mod_key),
                )?,
            );
        }

        let mut arg_idx = 0usize;
        let mut byref_writebacks = Vec::new();
        let mut param_keys = Vec::with_capacity(proc.params.len());
        for (p_idx, param) in proc.params.iter().enumerate() {
            let p_key = param.name.to_ascii_lowercase();
            param_keys.push(p_key.clone());
            if param.param_array {
                let tail: Vec<VbaVal> = args.get(arg_idx..).unwrap_or(&[]).to_vec();
                locals.insert(
                    p_key,
                    VbaVal::Array(super::sandbox::VbaArray::from_1d(0, tail)?),
                );
                arg_idx = args.len();
                continue;
            }
            if let Some(provided) = args.get(arg_idx) {
                let is_missing = matches!(provided, VbaVal::Missing);
                let val = if is_missing {
                    self.eval_default_param(
                        param.type_name.as_deref(),
                        proc.param_defaults.get(p_idx).and_then(|d| d.as_ref()),
                        &mut locals,
                        Some(&mod_key),
                        host,
                    )?
                } else {
                    provided.clone().coerce_to_declared_type_in_project(
                        param.type_name.as_deref(),
                        self.proj,
                        Some(&mod_key),
                    )?
                };
                locals.insert(p_key.clone(), val);
                if !is_missing && !param.by_val {
                    byref_writebacks.push((arg_idx, p_key));
                }
                arg_idx += 1;
            } else if param.optional {
                let val = self.eval_default_param(
                    param.type_name.as_deref(),
                    proc.param_defaults.get(p_idx).and_then(|d| d.as_ref()),
                    &mut locals,
                    Some(&mod_key),
                    host,
                )?;
                locals.insert(p_key, val);
            } else {
                return Err(GridError::VbaError(format!(
                    "missing required argument '{}' in VBA call to '{}'",
                    param.name, proc.name
                )));
            }
        }

        let uid = self.state.next_frame_uid;
        self.state.next_frame_uid += 1;
        if self.proj.userforms.contains_key(&mod_key) && self.state.budget.active_form.is_none() {
            let fid = self
                .state
                .budget
                .heap
                .ensure_userform(&mod_key, self.proj.userforms.get(&mod_key));
            self.state.budget.active_form = Some(fid);
        }
        let disp_mod = if proc.module_name.is_empty() {
            mod_key.clone()
        } else {
            proc.module_name.clone()
        };
        self.state.frames.push(VbaFrame {
            uid,
            module_key: mod_key,
            module_name: disp_mod,
            proc_name: proc.name.clone(),
            is_function: proc.is_function,
            ir: proc.ir.clone(),
            pc: 0,
            expr_pc: 0,
            stmt_vals: Vec::new(),
            locals,
            me_obj,
            return_key: ret_key,
            param_keys,
            discard_ret,
            byref_writebacks,
            caller_arg_slots,
            post_init_show_form,
            post_eval_override: None,
            loop_stack: Vec::new(),
            with_stack: Vec::new(),
            with_targets: Vec::new(),
            gosub_stack: Vec::new(),
            err_mode: LoweredOnErrorMode::None,
            in_err_handler: false,
            last_err_pc: None,
            advance_parent_pc_on_uid: None,
        });
        Ok(uid)
    }

    fn eval_default_param(
        &mut self,
        type_name: Option<&str>,
        default_expr: Option<&VbaExpr>,
        locals: &mut HashMap<String, VbaVal>,
        mod_key: Option<&str>,
        host: &mut Option<&mut dyn VbaWorkbookHost>,
    ) -> Result<VbaVal, GridError> {
        if let Some(expr) = default_expr {
            let mut ex = Vec::new();
            lower_expr(expr, &mut ex);
            let mut vals = Vec::new();
            for op in &ex {
                self.eval_expr_op_sync(op, locals, None, &[], &mut vals, host)?;
            }
            let v = vals.pop().unwrap_or(VbaVal::Empty);
            v.coerce_to_declared_type_in_project(type_name, self.proj, mod_key)
        } else if type_name.is_none()
            || type_name.is_some_and(|t| t.eq_ignore_ascii_case("Variant"))
        {
            Ok(VbaVal::Missing)
        } else {
            VbaVal::default_for_type_in_project(type_name, self.proj, mod_key)
        }
    }

    pub(super) fn run_to_completion(
        &mut self,
        host: &mut Option<&mut dyn VbaWorkbookHost>,
    ) -> Result<VbaVal, GridError> {
        loop {
            match self.step_one(DebugStepMode::Continue, host)? {
                StepTick::Continue => {}
                StepTick::Paused => {}
                StepTick::Finished(v) => return Ok(v),
            }
        }
    }

    pub(super) fn run_debug_until_pause(
        &mut self,
        mode: DebugStepMode,
        host: &mut Option<&mut dyn VbaWorkbookHost>,
    ) -> Result<Option<VbaVal>, GridError> {
        if self.state.frames.is_empty() {
            return Ok(Some(VbaVal::Empty));
        }
        if let Some(top) = self.state.frames.last() {
            let line = top.ir.get(top.pc).map_or(0, |o| o.line);
            self.state.last_pause_origin = Some((top.uid, line));
            self.state.skip_bp_once = Some((top.uid, top.pc));
        }
        loop {
            match self.step_one(mode, host)? {
                StepTick::Continue => {}
                StepTick::Paused => return Ok(None),
                StepTick::Finished(v) => return Ok(Some(v)),
            }
        }
    }

    fn should_pause_here(&self, mode: DebugStepMode, frame: &VbaFrame) -> bool {
        if !self.state.debug_enabled
            || frame.pc >= frame.ir.len()
            || frame.expr_pc != 0
            || !frame.stmt_vals.is_empty()
        {
            return false;
        }
        let op = &frame.ir[frame.pc];
        if self.state.skip_bp_once == Some((frame.uid, frame.pc)) {
            return false;
        }
        if self
            .state
            .breakpoints
            .contains(&(frame.module_key.clone(), op.line))
            && op.line > 0
        {
            return true;
        }
        if !op.step_eligible {
            return false;
        }
        match mode {
            DebugStepMode::Continue => false,
            DebugStepMode::StepInto => self.state.last_pause_origin != Some((frame.uid, op.line)),
            DebugStepMode::StepOver { target_depth } | DebugStepMode::StepOut { target_depth } => {
                self.state.frames.len() <= target_depth
                    && self.state.last_pause_origin != Some((frame.uid, op.line))
            }
        }
    }

    fn step_one(
        &mut self,
        mode: DebugStepMode,
        host: &mut Option<&mut dyn VbaWorkbookHost>,
    ) -> Result<StepTick, GridError> {
        if self.state.frames.is_empty() {
            return Ok(StepTick::Finished(VbaVal::Empty));
        }
        let pc_is_end = {
            let top = self.state.frames.last().expect("frame");
            top.pc >= top.ir.len()
        };
        if pc_is_end {
            return self.pop_top_frame(host);
        }

        if self.state.debug_enabled {
            let pause_now = {
                let top = self.state.frames.last().expect("frame");
                self.should_pause_here(mode, top)
            };
            if pause_now {
                if let Some(top) = self.state.frames.last() {
                    let ln = top.ir.get(top.pc).map_or(0, |o| o.line);
                    self.state.last_pause_origin = Some((top.uid, ln));
                }
                self.state.skip_bp_once = None;
                return Ok(StepTick::Paused);
            }
        }

        self.state.skip_bp_once = None;

        let expr_op_opt = {
            let top = self.state.frames.last().expect("frame");
            let op = &top.ir[top.pc];
            op.exprs.get(top.expr_pc).cloned()
        };
        if let Some(eop) = expr_op_opt {
            let res = self.exec_top_expr_op(&eop, host);
            match res {
                Ok(pushed_frame) => {
                    if !pushed_frame {
                        if let Some(top) = self.state.frames.last_mut() {
                            top.expr_pc += 1;
                        }
                    }
                    return Ok(StepTick::Continue);
                }
                Err(err) => {
                    self.handle_vm_error(err)?;
                    return Ok(StepTick::Continue);
                }
            }
        }

        let op_clone = {
            let top = self.state.frames.last().expect("frame");
            top.ir[top.pc].clone()
        };
        let res = self.exec_ir_kind(&op_clone.kind, host);
        match res {
            Ok(Some(tick)) => Ok(tick),
            Ok(None) => Ok(StepTick::Continue),
            Err(err) => {
                self.handle_vm_error(err)?;
                Ok(StepTick::Continue)
            }
        }
    }

    fn pop_top_frame(
        &mut self,
        host: &mut Option<&mut dyn VbaWorkbookHost>,
    ) -> Result<StepTick, GridError> {
        let mut popped = self.state.frames.pop().expect("frame");
        if self.state.capture_top_frame_uid == Some(popped.uid) {
            self.state.top_out_args = popped
                .param_keys
                .iter()
                .map(|pk| popped.locals.get(pk).cloned().unwrap_or(VbaVal::Empty))
                .collect();
        }
        let ret_val = popped.post_eval_override.take().unwrap_or_else(|| {
            if popped.is_function {
                popped
                    .locals
                    .get(&popped.return_key)
                    .cloned()
                    .unwrap_or(VbaVal::Empty)
            } else {
                VbaVal::Empty
            }
        });

        if let Some(parent) = self.state.frames.last_mut() {
            for (child_arg_idx, child_param_key) in &popped.byref_writebacks {
                if let Some(Some(caller_var_key)) = popped.caller_arg_slots.get(*child_arg_idx) {
                    if let Some(updated_val) = popped.locals.get(child_param_key) {
                        super::sandbox::write_frame_var(
                            parent,
                            self.proj,
                            caller_var_key,
                            updated_val.clone(),
                            false,
                            &mut self.state.budget,
                        )?;
                    }
                }
            }
            if !popped.discard_ret {
                parent.stmt_vals.push(ret_val.clone());
            }
            if popped.advance_parent_pc_on_uid == Some(parent.uid) {
                parent.pc += 1;
                parent.expr_pc = 0;
            }
            if let Some(fid) = popped.post_init_show_form {
                self.state.budget.heap.finish_userform_show(fid, host)?;
            }
            return Ok(StepTick::Continue);
        }

        if let Some(fid) = popped.post_init_show_form {
            self.state.budget.heap.finish_userform_show(fid, host)?;
        }

        if let Some((term_proc, cls_key, obj_id)) = self.pop_next_unterminated_class() {
            let empty_res = self.push_proc_frame(
                &term_proc,
                Some(cls_key),
                Some(obj_id),
                &mut [],
                Vec::new(),
                true,
                None,
                host,
            );
            if empty_res.is_ok() {
                if let Some(f) = self.state.frames.last_mut() {
                    f.post_eval_override = Some(ret_val);
                }
                return Ok(StepTick::Continue);
            }
        }
        Ok(StepTick::Finished(ret_val))
    }

    fn pop_next_unterminated_class(&mut self) -> Option<(CompiledProc, String, usize)> {
        while let Some(id) = self.state.budget.heap.class_alloc_order.pop() {
            if let Some(VbaObject::ClassInstance {
                class_name,
                terminated,
                ..
            }) = self.state.budget.heap.objs.get_mut(id)
            {
                if !*terminated {
                    *terminated = true;
                    let cls_key = class_name.to_ascii_lowercase();
                    if let Some(cdef) = self.proj.classes.get(&cls_key) {
                        if let Some(proc) = cdef
                            .methods
                            .get(&("class_terminate".to_string(), VbaProcedureKind::Sub))
                        {
                            return Some((proc.clone(), cls_key, id));
                        }
                    }
                }
            }
        }
        None
    }

    pub(super) fn pop_unreferenced_class_if_dropped(
        &mut self,
        candidate_id: usize,
        host: &mut Option<&mut dyn VbaWorkbookHost>,
    ) -> Result<(), GridError> {
        let is_class_alive = matches!(
            self.state.budget.heap.objs.get(candidate_id),
            Some(VbaObject::ClassInstance {
                terminated: false,
                ..
            })
        );
        if !is_class_alive {
            return Ok(());
        }
        if self
            .state
            .budget
            .heap
            .is_object_referenced(candidate_id, &self.state.frames)
        {
            return Ok(());
        }
        let cls_key = if let Some(VbaObject::ClassInstance {
            class_name,
            terminated,
            ..
        }) = self.state.budget.heap.objs.get_mut(candidate_id)
        {
            *terminated = true;
            class_name.to_ascii_lowercase()
        } else {
            return Ok(());
        };
        if let Some(cdef) = self.proj.classes.get(&cls_key) {
            if let Some(proc) = cdef
                .methods
                .get(&("class_terminate".to_string(), VbaProcedureKind::Sub))
            {
                self.push_proc_frame(
                    proc,
                    Some(cls_key),
                    Some(candidate_id),
                    &mut [],
                    Vec::new(),
                    true,
                    None,
                    host,
                )?;
            }
        }
        Ok(())
    }

    fn handle_vm_error(&mut self, err: GridError) -> Result<(), GridError> {
        if matches!(err, GridError::VbaSecurityError(_)) {
            return Err(err);
        }
        if self.state.budget.err_state.number == 0 {
            self.state.budget.err_state.number = err_code_from_grid_error(&err);
            self.state.budget.err_state.description = err.to_string();
            if let Some(top) = self.state.frames.last() {
                self.state.budget.err_state.source =
                    format!("{}.{}", top.module_key, top.proc_name);
            }
        }
        let mut handler_idx = None;
        let min_depth = self.state.eval_min_frame_depth.min(self.state.frames.len());
        for idx in (min_depth..self.state.frames.len()).rev() {
            let f = &self.state.frames[idx];
            if !f.in_err_handler && !matches!(f.err_mode, LoweredOnErrorMode::None) {
                handler_idx = Some(idx);
                break;
            }
        }
        let Some(idx) = handler_idx else {
            return Err(err);
        };
        self.state.frames.truncate(idx + 1);
        let f = &mut self.state.frames[idx];
        let failed_pc = f.pc;
        f.stmt_vals.clear();
        f.expr_pc = 0;
        f.last_err_pc = Some(failed_pc);
        match f.err_mode.clone() {
            LoweredOnErrorMode::ResumeNext => {
                f.pc = failed_pc + 1;
            }
            LoweredOnErrorMode::GoToLabel {
                pc,
                loop_depth,
                with_depth,
            } => {
                f.in_err_handler = true;
                f.loop_stack.truncate(loop_depth);
                f.truncate_with(with_depth);
                f.pc = pc;
            }
            LoweredOnErrorMode::None => return Err(err),
        }
        Ok(())
    }

    fn exec_top_expr_op(
        &mut self,
        eop: &ExprOp,
        host: &mut Option<&mut dyn VbaWorkbookHost>,
    ) -> Result<bool, GridError> {
        match &eop.kind {
            ExprOpKind::SecurityViolation(msg) => Err(GridError::VbaSecurityError(msg.clone())),
            ExprOpKind::Lit(v) => {
                self.state
                    .frames
                    .last_mut()
                    .expect("frame")
                    .stmt_vals
                    .push(v.clone());
                Ok(false)
            }
            ExprOpKind::LoadWithTop => {
                let f = self.state.frames.last_mut().expect("frame");
                let top = f.with_stack.last().cloned().ok_or_else(|| {
                    GridError::VbaError("invalid unqualified '.' outside With block".into())
                })?;
                f.stmt_vals.push(top);
                Ok(false)
            }
            ExprOpKind::Var(name) => {
                let low = name.to_ascii_lowercase();
                match self.try_resolve_var_or_auto_new(&low, host)? {
                    AutoVarResult::Value(resolved) => {
                        self.state
                            .frames
                            .last_mut()
                            .expect("frame")
                            .stmt_vals
                            .push(resolved);
                        return Ok(false);
                    }
                    AutoVarResult::PushedInitFrame => return Ok(true),
                    AutoVarResult::NotFound => {}
                }
                let (me_obj, active_mod) = {
                    let f = self.state.frames.last().expect("frame");
                    (f.me_obj, f.module_key.clone())
                };
                if let Some((proc, mod_key, target_me)) = resolve_vba_proc(
                    self.proj,
                    &active_mod,
                    me_obj,
                    &self.state.budget.heap,
                    &low,
                ) {
                    if let Some(f) = self.state.frames.last_mut() {
                        f.expr_pc += 1;
                    }
                    self.push_proc_frame(
                        &proc,
                        Some(mod_key),
                        target_me,
                        &mut [],
                        Vec::new(),
                        false,
                        None,
                        host,
                    )?;
                    return Ok(true);
                }
                let val = if super::sandbox::is_parenless_builtin(&low) {
                    if let Some(hv) = eval_host_or_create_or_builtin(
                        name,
                        &low,
                        &[],
                        &mut self.state.budget,
                        host,
                    )? {
                        hv
                    } else {
                        super::sandbox::eval_vba_builtin_resolved(
                            &low,
                            &[],
                            &self.state.budget,
                            host,
                        )?
                        .unwrap_or(VbaVal::Empty)
                    }
                } else {
                    VbaVal::Empty
                };
                self.state
                    .frames
                    .last_mut()
                    .expect("frame")
                    .stmt_vals
                    .push(val);
                Ok(false)
            }
            ExprOpKind::NewObj(type_name) => {
                let (val, init_proc_opt) = instantiate_class_skeleton(
                    type_name,
                    self.proj,
                    &mut self.state.budget,
                    host.as_deref(),
                )?;
                let f = self.state.frames.last_mut().expect("frame");
                f.stmt_vals.push(val);
                if let Some((init_proc, cls_key, obj_id)) = init_proc_opt {
                    f.expr_pc += 1;
                    self.push_proc_frame(
                        &init_proc,
                        Some(cls_key),
                        Some(obj_id),
                        &mut [],
                        Vec::new(),
                        true,
                        None,
                        host,
                    )?;
                    return Ok(true);
                }
                Ok(false)
            }
            ExprOpKind::Unary(op) => {
                let v = self
                    .state
                    .frames
                    .last_mut()
                    .expect("frame")
                    .stmt_vals
                    .pop()
                    .unwrap_or(VbaVal::Empty);
                let v = super::sandbox::resolve_form_control_if_needed(v, &self.state.budget.heap);
                let res = eval_unary_op_val(op, v, host)?;
                self.state
                    .frames
                    .last_mut()
                    .expect("frame")
                    .stmt_vals
                    .push(res);
                Ok(false)
            }
            ExprOpKind::Binary(op) => {
                let f = self.state.frames.last_mut().expect("frame");
                let rhs = f.stmt_vals.pop().unwrap_or(VbaVal::Empty);
                let lhs = f.stmt_vals.pop().unwrap_or(VbaVal::Empty);
                let res = eval_binary_op_val(op, lhs, rhs, &self.state.budget, host)?;
                self.state
                    .frames
                    .last_mut()
                    .expect("frame")
                    .stmt_vals
                    .push(res);
                Ok(false)
            }
            ExprOpKind::CallOrIndex {
                name,
                metas,
                allow_array_index,
            } => {
                let low = name.to_ascii_lowercase();
                if super::sandbox::is_blocked_external_name(&low) {
                    return Err(GridError::VbaSecurityError(format!(
                        "External function '{name}' is blocked in VBA sandbox"
                    )));
                }
                let mut eval_args = {
                    let f = self.state.frames.last_mut().expect("frame");
                    let n = metas.len();
                    let start = f.stmt_vals.len().saturating_sub(n);
                    f.stmt_vals.split_off(start)
                };
                if *allow_array_index {
                    let slot_val = {
                        let f = self.state.frames.last().expect("frame");
                        super::sandbox::read_frame_var_slot(f, &low, &self.state.budget.heap)
                    };
                    if let Some(indexed) = eval_indexed_local_val(
                        slot_val.as_ref(),
                        name,
                        &eval_args,
                        &self.state.budget.heap,
                        host,
                    )? {
                        self.state
                            .frames
                            .last_mut()
                            .expect("frame")
                            .stmt_vals
                            .push(indexed);
                        return Ok(false);
                    }
                    if slot_val.is_none() && low == "controls" {
                        if let Some(fid) = self.state.budget.active_form {
                            if let Some(indexed) = eval_indexed_local_val(
                                Some(&VbaVal::FormControlsRef(fid)),
                                name,
                                &eval_args,
                                &self.state.budget.heap,
                                host,
                            )? {
                                self.state
                                    .frames
                                    .last_mut()
                                    .expect("frame")
                                    .stmt_vals
                                    .push(indexed);
                                return Ok(false);
                            }
                        }
                    }
                }
                if let Some(hval) = eval_host_or_create_or_builtin(
                    name,
                    &low,
                    &eval_args,
                    &mut self.state.budget,
                    host,
                )? {
                    self.state
                        .frames
                        .last_mut()
                        .expect("frame")
                        .stmt_vals
                        .push(hval);
                    return Ok(false);
                }
                let (me_obj, active_mod) = {
                    let f = self.state.frames.last().expect("frame");
                    (f.me_obj, f.module_key.clone())
                };
                if let Some((proc, mod_key, target_me)) = resolve_vba_proc(
                    self.proj,
                    &active_mod,
                    me_obj,
                    &self.state.budget.heap,
                    &low,
                ) {
                    let caller_slots: Vec<Option<String>> =
                        metas.iter().map(|m| m.byref_var.clone()).collect();
                    if let Some(f) = self.state.frames.last_mut() {
                        f.expr_pc += 1;
                    }
                    self.push_proc_frame(
                        &proc,
                        Some(mod_key),
                        target_me,
                        &mut eval_args,
                        caller_slots,
                        false,
                        None,
                        host,
                    )?;
                    return Ok(true);
                }
                if let Some(builtin) = super::sandbox::eval_vba_builtin_resolved(
                    &low,
                    &eval_args,
                    &self.state.budget,
                    host,
                )? {
                    self.state
                        .frames
                        .last_mut()
                        .expect("frame")
                        .stmt_vals
                        .push(builtin);
                    return Ok(false);
                }
                Err(GridError::VbaError(format!(
                    "unknown VBA procedure or builtin '{name}'"
                )))
            }
            ExprOpKind::MemberGet {
                member,
                has_args,
                metas,
            } => {
                let (base, mut arg_vals) = {
                    let f = self.state.frames.last_mut().expect("frame");
                    let n = metas.len();
                    let start = f.stmt_vals.len().saturating_sub(n);
                    let av = f.stmt_vals.split_off(start);
                    let b = f.stmt_vals.pop().unwrap_or(VbaVal::Empty);
                    (b, av)
                };
                match eval_sync_member_get(
                    base,
                    member,
                    *has_args,
                    &mut arg_vals,
                    self.proj,
                    &mut self.state.budget,
                    host,
                )? {
                    MemberOutcome::Done(v) => {
                        self.state
                            .frames
                            .last_mut()
                            .expect("frame")
                            .stmt_vals
                            .push(v);
                        Ok(false)
                    }
                    MemberOutcome::PushProc {
                        proc,
                        mod_key,
                        me_obj,
                        mut args,
                        discard_ret,
                        post_init_show_form,
                    } => {
                        let caller_slots: Vec<Option<String>> =
                            metas.iter().map(|m| m.byref_var.clone()).collect();
                        if let Some(f) = self.state.frames.last_mut() {
                            f.expr_pc += 1;
                        }
                        self.push_proc_frame(
                            &proc,
                            Some(mod_key),
                            me_obj,
                            &mut args,
                            caller_slots,
                            discard_ret,
                            post_init_show_form,
                            host,
                        )?;
                        Ok(true)
                    }
                }
            }
        }
    }

    fn eval_expr_op_sync(
        &mut self,
        eop: &ExprOp,
        locals: &mut HashMap<String, VbaVal>,
        me_obj: Option<usize>,
        with_stack: &[VbaVal],
        vals: &mut Vec<VbaVal>,
        host: &mut Option<&mut dyn VbaWorkbookHost>,
    ) -> Result<(), GridError> {
        match &eop.kind {
            ExprOpKind::Lit(v) => vals.push(v.clone()),
            ExprOpKind::LoadWithTop => {
                vals.push(
                    with_stack
                        .last()
                        .cloned()
                        .ok_or_else(|| GridError::VbaError("invalid '.' outside With".into()))?,
                );
            }
            ExprOpKind::Var(n) => {
                let low = n.to_ascii_lowercase();
                if low == "me" {
                    vals.push(
                        me_obj
                            .or(self.state.budget.active_form)
                            .map(VbaVal::ObjectRef)
                            .unwrap_or(VbaVal::Empty),
                    );
                } else if low == "err" {
                    vals.push(VbaVal::ErrObjRef);
                } else if low == "debug" {
                    vals.push(VbaVal::DebugObjRef);
                } else if low == "application" {
                    vals.push(VbaVal::ApplicationRef);
                } else if let Some(v) = locals.get(&low) {
                    vals.push(v.clone());
                } else if let Some(mc) = self.state.frames.last().and_then(|fr| {
                    self.proj
                        .module_consts
                        .get(&(fr.module_key.clone(), low.clone()))
                }) {
                    vals.push(mc.clone());
                } else if let Some(c) = self.proj.consts.get(&low) {
                    vals.push(c.clone());
                } else if let Some(bc) = super::sandbox::vba_builtin_const(&low) {
                    vals.push(bc);
                } else if self.proj.has_standard_module(&low) {
                    vals.push(VbaVal::ModuleRef(low));
                } else if super::sandbox::is_parenless_builtin(&low) {
                    let b = super::sandbox::eval_vba_builtin_resolved(
                        &low,
                        &[],
                        &self.state.budget,
                        host,
                    )?
                    .unwrap_or(VbaVal::Empty);
                    vals.push(b);
                } else {
                    vals.push(VbaVal::Empty);
                }
            }
            ExprOpKind::Unary(op) => {
                let v = vals.pop().unwrap_or(VbaVal::Empty);
                let v = super::sandbox::resolve_form_control_if_needed(v, &self.state.budget.heap);
                vals.push(eval_unary_op_val(op, v, host)?);
            }
            ExprOpKind::Binary(op) => {
                let r = vals.pop().unwrap_or(VbaVal::Empty);
                let l = vals.pop().unwrap_or(VbaVal::Empty);
                vals.push(eval_binary_op_val(op, l, r, &self.state.budget, host)?);
            }
            _ => {
                vals.push(VbaVal::Empty);
            }
        }
        Ok(())
    }

    fn try_resolve_var_or_auto_new(
        &mut self,
        low: &str,
        host: &mut Option<&mut dyn VbaWorkbookHost>,
    ) -> Result<AutoVarResult, GridError> {
        let f = self.state.frames.last().expect("frame");
        if low == "me" {
            return Ok(AutoVarResult::Value(
                f.me_obj
                    .or(self.state.budget.active_form)
                    .map(VbaVal::ObjectRef)
                    .unwrap_or(VbaVal::Empty),
            ));
        }
        if low == "err" {
            return Ok(AutoVarResult::Value(VbaVal::ErrObjRef));
        }
        if low == "debug" {
            return Ok(AutoVarResult::Value(VbaVal::DebugObjRef));
        }
        if low == "application" {
            return Ok(AutoVarResult::Value(VbaVal::ApplicationRef));
        }
        if let Some(v) = super::sandbox::read_frame_var_slot(f, low, &self.state.budget.heap) {
            if matches!(v, VbaVal::Empty) {
                if let Some(new_type) = super::sandbox::find_var_auto_new_type(f, self.proj, low) {
                    let (new_val, init_proc_opt) = instantiate_class_skeleton(
                        &new_type,
                        self.proj,
                        &mut self.state.budget,
                        host.as_deref(),
                    )?;
                    let f_mut = self.state.frames.last_mut().expect("frame");
                    super::sandbox::write_frame_var(
                        f_mut,
                        self.proj,
                        low,
                        new_val.clone(),
                        true,
                        &mut self.state.budget,
                    )?;
                    if let Some((init_proc, cls_key, obj_id)) = init_proc_opt {
                        f_mut.stmt_vals.push(new_val);
                        f_mut.expr_pc += 1;
                        self.push_proc_frame(
                            &init_proc,
                            Some(cls_key),
                            Some(obj_id),
                            &mut [],
                            Vec::new(),
                            true,
                            None,
                            host,
                        )?;
                        return Ok(AutoVarResult::PushedInitFrame);
                    }
                    return Ok(AutoVarResult::Value(new_val));
                }
            }
            return Ok(AutoVarResult::Value(v));
        }
        if let Some(mc) = self
            .proj
            .module_consts
            .get(&(f.module_key.clone(), low.to_string()))
        {
            return Ok(AutoVarResult::Value(mc.clone()));
        }
        if let Some(c) = self.proj.consts.get(low) {
            return Ok(AutoVarResult::Value(c.clone()));
        }
        if let Some(bc) = super::sandbox::vba_builtin_const(low) {
            return Ok(AutoVarResult::Value(bc));
        }
        if let Some(fid) = self.state.budget.active_form {
            if low == "controls" {
                return Ok(AutoVarResult::Value(VbaVal::FormControlsRef(fid)));
            }
            if let Some(VbaObject::UserForm { controls, .. }) = self.state.budget.heap.objs.get(fid)
            {
                if controls.contains_key(low) {
                    return Ok(AutoVarResult::Value(VbaVal::FormControlRef {
                        obj_id: fid,
                        ctrl_key: low.to_string(),
                    }));
                }
            }
        }
        if let Some(spec) = self.proj.userforms.get(low) {
            return Ok(AutoVarResult::Value(VbaVal::ObjectRef(
                self.state.budget.heap.ensure_userform(low, Some(spec)),
            )));
        }
        if low == "activesheet" {
            let Some(h) = host.as_deref() else {
                return Err(GridError::VbaError(
                    "ActiveSheet requires workbook macro host".into(),
                ));
            };
            return Ok(AutoVarResult::Value(VbaVal::SheetRef(h.active_sheet())));
        }
        if low == "worksheets" || low == "sheets" {
            return Ok(AutoVarResult::Value(VbaVal::WorksheetsRef));
        }
        if low == "doevents" {
            if let Some(h) = host.as_deref_mut() {
                h.on_do_events()?;
            }
            return Ok(AutoVarResult::Value(VbaVal::Int(0)));
        }
        if self.proj.has_standard_module(low) {
            return Ok(AutoVarResult::Value(VbaVal::ModuleRef(low.to_string())));
        }
        Ok(AutoVarResult::NotFound)
    }

    fn exec_ir_kind(
        &mut self,
        kind: &IrKind,
        host: &mut Option<&mut dyn VbaWorkbookHost>,
    ) -> Result<Option<StepTick>, GridError> {
        match kind {
            IrKind::NoOp => {
                let f = self.state.frames.last_mut().expect("frame");
                f.pc += 1;
                f.expr_pc = 0;
            }
            IrKind::Stop => {
                let f = self.state.frames.last_mut().expect("frame");
                let stop_line = f.ir.get(f.pc).map_or(0, |o| o.line);
                f.pc += 1;
                f.expr_pc = 0;
                if self.state.debug_enabled {
                    self.state.last_pause_origin = Some((f.uid, stop_line));
                    return Ok(Some(StepTick::Paused));
                }
            }
            IrKind::ExitProc => {
                return self.pop_top_frame(host).map(Some);
            }
            IrKind::SecurityViolation(msg) => {
                return Err(GridError::VbaSecurityError(msg.clone()));
            }
            IrKind::Jump {
                target,
                loop_depth,
                with_depth,
            } => {
                let f = self.state.frames.last_mut().expect("frame");
                f.loop_stack.truncate(*loop_depth);
                f.truncate_with(*with_depth);
                f.pc = *target;
                f.expr_pc = 0;
            }
            IrKind::GoSub {
                target,
                loop_depth: _,
                with_depth: _,
            } => {
                self.state.budget.tick()?;
                let f = self.state.frames.last_mut().expect("frame");
                if f.gosub_stack.len() >= MAX_VBA_GOSUB_DEPTH {
                    return Err(GridError::VbaError(format!(
                        "VBA GoSub recursion depth limit ({MAX_VBA_GOSUB_DEPTH}) exceeded"
                    )));
                }
                let ret_pc = f.pc + 1;
                f.gosub_stack.push(ret_pc);
                f.pc = *target;
                f.expr_pc = 0;
            }
            IrKind::GoSubReturn => {
                self.state.budget.tick()?;
                let f = self.state.frames.last_mut().expect("frame");
                let Some(ret_pc) = f.gosub_stack.pop() else {
                    return Err(GridError::VbaError("Return without GoSub".into()));
                };
                f.pc = ret_pc;
                f.expr_pc = 0;
            }
            IrKind::JumpIfFalse {
                target,
                invert_until,
            } => {
                let f = self.state.frames.last_mut().expect("frame");
                let raw = f.stmt_vals.pop().unwrap_or(VbaVal::Empty);
                let mat = materialize_vba_val(
                    resolve_form_control_if_needed(raw, &self.state.budget.heap),
                    host,
                )?;
                let b = mat.as_bool()?;
                let take_body = if *invert_until { !b } else { b };
                let f = self.state.frames.last_mut().expect("frame");
                if take_body {
                    f.pc += 1;
                } else {
                    f.pc = *target;
                }
                f.expr_pc = 0;
            }
            IrKind::LoopTickJump {
                target,
                loop_depth,
                with_depth,
            } => {
                self.state.budget.tick()?;
                let f = self.state.frames.last_mut().expect("frame");
                f.loop_stack.truncate(*loop_depth);
                f.truncate_with(*with_depth);
                f.pc = *target;
                f.expr_pc = 0;
            }
            IrKind::LoopTickJumpIfCond {
                target,
                loop_depth,
                with_depth,
                invert_until,
            } => {
                self.state.budget.tick()?;
                let f = self.state.frames.last_mut().expect("frame");
                let raw = f.stmt_vals.pop().unwrap_or(VbaVal::Empty);
                let mat = materialize_vba_val(
                    resolve_form_control_if_needed(raw, &self.state.budget.heap),
                    host,
                )?;
                let b = mat.as_bool()?;
                let keep_going = if *invert_until { !b } else { b };
                let f = self.state.frames.last_mut().expect("frame");
                if keep_going {
                    f.loop_stack.truncate(*loop_depth);
                    f.truncate_with(*with_depth);
                    f.pc = *target;
                } else {
                    f.pc += 1;
                }
                f.expr_pc = 0;
            }
            IrKind::OnError { mode } => {
                let f = self.state.frames.last_mut().expect("frame");
                f.err_mode = mode.clone();
                if matches!(mode, LoweredOnErrorMode::None) {
                    f.in_err_handler = false;
                    self.state.budget.err_state.clear();
                }
                f.pc += 1;
                f.expr_pc = 0;
            }
            IrKind::Resume { kind } => {
                let f = self.state.frames.last_mut().expect("frame");
                let Some(err_pc) = f.last_err_pc else {
                    return Err(GridError::VbaError("Resume without active error".into()));
                };
                f.in_err_handler = false;
                f.last_err_pc = None;
                self.state.budget.err_state.clear();
                match kind {
                    LoweredResumeKind::Retry => f.pc = err_pc,
                    LoweredResumeKind::Next => f.pc = err_pc + 1,
                    LoweredResumeKind::Label {
                        pc,
                        loop_depth,
                        with_depth,
                    } => {
                        f.loop_stack.truncate(*loop_depth);
                        f.truncate_with(*with_depth);
                        f.pc = *pc;
                    }
                }
                f.expr_pc = 0;
            }
            IrKind::Dim { specs } => {
                let mut vals =
                    std::mem::take(&mut self.state.frames.last_mut().expect("frame").stmt_vals);
                let mod_key = self.state.frames.last().expect("frame").module_key.clone();
                let mut offset = 0usize;
                let mut pending_inits = Vec::new();
                for sp in specs {
                    let key = sp.name.to_ascii_lowercase();
                    let val = if let Some(ref dims) = sp.dims {
                        let need: usize = dims.iter().map(|(_, c)| *c).sum();
                        let slice = &vals[offset..offset + need];
                        offset += need;
                        let mut mat_args = Vec::with_capacity(slice.len());
                        for sv in slice {
                            mat_args.push(materialize_vba_val(sv.clone(), host)?);
                        }
                        VbaVal::Array(alloc_dim_array_vals_in_project(
                            dims,
                            &mat_args,
                            sp.type_name.as_deref(),
                            self.proj,
                            &mod_key,
                        )?)
                    } else if sp.is_new {
                        if let Some(ref tname) = sp.type_name {
                            let (v, init_opt) = instantiate_class_skeleton(
                                tname,
                                self.proj,
                                &mut self.state.budget,
                                host.as_deref(),
                            )?;
                            if let Some(init_p) = init_opt {
                                pending_inits.push(init_p);
                            }
                            v
                        } else {
                            VbaVal::Empty
                        }
                    } else {
                        VbaVal::default_for_type_in_project(
                            sp.type_name.as_deref(),
                            self.proj,
                            Some(&mod_key),
                        )?
                    };
                    self.state
                        .frames
                        .last_mut()
                        .expect("frame")
                        .locals
                        .insert(key, val);
                }
                let f = self.state.frames.last_mut().expect("frame");
                vals.clear();
                f.stmt_vals = vals;
                if pending_inits.is_empty() {
                    f.pc += 1;
                    f.expr_pc = 0;
                } else {
                    let caller_uid = f.uid;
                    for (init_proc, cls_key, obj_id) in pending_inits.into_iter().rev() {
                        self.push_proc_frame(
                            &init_proc,
                            Some(cls_key),
                            Some(obj_id),
                            &mut [],
                            Vec::new(),
                            true,
                            None,
                            host,
                        )?;
                        if let Some(child) = self.state.frames.last_mut() {
                            child.advance_parent_pc_on_uid = Some(caller_uid);
                        }
                    }
                }
            }
            IrKind::ReDim { preserve, specs } => {
                let vals =
                    std::mem::take(&mut self.state.frames.last_mut().expect("frame").stmt_vals);
                let mod_key = self.state.frames.last().expect("frame").module_key.clone();
                let mut offset = 0usize;
                for sp in specs {
                    let Some(ref dims) = sp.dims else {
                        continue;
                    };
                    let need: usize = dims.iter().map(|(_, c)| *c).sum();
                    let slice = &vals[offset..offset + need];
                    offset += need;
                    let mut mat_args = Vec::with_capacity(slice.len());
                    for sv in slice {
                        mat_args.push(materialize_vba_val(sv.clone(), host)?);
                    }
                    let key = sp.name.to_ascii_lowercase();
                    let inferred_udt_type = if sp.type_name.is_none() {
                        self.state
                            .frames
                            .last()
                            .and_then(|fr| fr.locals.get(&key))
                            .and_then(|prev| match prev {
                                VbaVal::Array(old) => match old.data.first() {
                                    Some(VbaVal::Udt { type_name, .. }) => Some(type_name.clone()),
                                    _ => None,
                                },
                                _ => None,
                            })
                    } else {
                        None
                    };
                    let t_name = sp.type_name.as_deref().or(inferred_udt_type.as_deref());
                    let mut new_arr = alloc_dim_array_vals_in_project(
                        dims, &mat_args, t_name, self.proj, &mod_key,
                    )?;
                    let f = self.state.frames.last_mut().expect("frame");
                    if *preserve {
                        if let Some(VbaVal::Array(old)) = f.locals.get(&key) {
                            if old.dims.len() == 1 && new_arr.dims.len() == 1 {
                                let n = old.data.len().min(new_arr.data.len());
                                new_arr.data[..n].clone_from_slice(&old.data[..n]);
                            }
                        }
                    }
                    f.locals.insert(key, VbaVal::Array(new_arr));
                }
                let f = self.state.frames.last_mut().expect("frame");
                f.pc += 1;
                f.expr_pc = 0;
            }
            IrKind::Const { items } => {
                let vals =
                    std::mem::take(&mut self.state.frames.last_mut().expect("frame").stmt_vals);
                let f = self.state.frames.last_mut().expect("frame");
                for ((nm, tname), rv) in items.iter().zip(vals) {
                    let evaluated =
                        materialize_vba_val(rv, host)?.coerce_to_declared_type(tname.as_deref())?;
                    f.locals.insert(nm.to_ascii_lowercase(), evaluated);
                }
                f.pc += 1;
                f.expr_pc = 0;
            }
            IrKind::AssignVar { name, is_set } => {
                let key = name.to_ascii_lowercase();
                let mut f_vals =
                    std::mem::take(&mut self.state.frames.last_mut().expect("frame").stmt_vals);
                let raw = f_vals.pop().unwrap_or(VbaVal::Empty);
                let val = if *is_set {
                    raw
                } else {
                    materialize_vba_val(
                        resolve_form_control_if_needed(raw, &self.state.budget.heap),
                        host,
                    )?
                };
                let (me_obj, mod_key, proc_ret_match) = {
                    let f = self.state.frames.last().expect("frame");
                    (
                        f.me_obj,
                        f.module_key.clone(),
                        f.is_function && key == f.return_key,
                    )
                };
                if !proc_ret_match
                    && !is_local_or_field_present(
                        self.state.frames.last().expect("frame"),
                        self.proj,
                        &key,
                        &self.state.budget.heap,
                    )
                {
                    if let Some(id) = me_obj {
                        let cls_key = if let Some(VbaObject::ClassInstance { class_name, .. }) =
                            self.state.budget.heap.objs.get(id)
                        {
                            Some(class_name.to_ascii_lowercase())
                        } else {
                            None
                        };
                        if let Some(ck) = cls_key {
                            let acc = if *is_set {
                                VbaProcedureKind::PropertySet
                            } else {
                                VbaProcedureKind::PropertyLet
                            };
                            if let Some(prop_proc) =
                                resolve_class_member_proc(self.proj, &ck, &key, acc)
                            {
                                let caller_uid = self.state.frames.last().expect("frame").uid;
                                self.push_proc_frame(
                                    &prop_proc,
                                    Some(ck),
                                    Some(id),
                                    &mut [val],
                                    vec![None],
                                    true,
                                    None,
                                    host,
                                )?;
                                if let Some(child) = self.state.frames.last_mut() {
                                    child.advance_parent_pc_on_uid = Some(caller_uid);
                                }
                                return Ok(None);
                            }
                        }
                    }
                }

                let prev_opt = {
                    let f = self.state.frames.last_mut().expect("frame");
                    super::sandbox::write_frame_var_returning_prev(
                        f,
                        self.proj,
                        &mod_key,
                        &key,
                        val,
                        *is_set,
                        &mut self.state.budget,
                    )?
                };
                let f = self.state.frames.last_mut().expect("frame");
                f.pc += 1;
                f.expr_pc = 0;
                if let Some(VbaVal::ObjectRef(old_id)) = prev_opt {
                    self.pop_unreferenced_class_if_dropped(old_id, host)?;
                }
            }
            IrKind::AssignIndex { name, index_count } => {
                let key = name.to_ascii_lowercase();
                let f = self.state.frames.last_mut().expect("frame");
                let raw_rhs = f.stmt_vals.pop().unwrap_or(VbaVal::Empty);
                let start = f.stmt_vals.len().saturating_sub(*index_count);
                let idx_vals_raw = f.stmt_vals.split_off(start);
                let mut idx_vals = Vec::with_capacity(idx_vals_raw.len());
                for iv in idx_vals_raw {
                    idx_vals.push(materialize_vba_val(iv, host)?);
                }
                let rhs = materialize_vba_val(
                    resolve_form_control_if_needed(raw_rhs, &self.state.budget.heap),
                    host,
                )?;
                super::sandbox::assign_indexed_var(
                    self.state.frames.last_mut().expect("frame"),
                    &key,
                    name,
                    &idx_vals,
                    rhs,
                    &mut self.state.budget,
                )?;
                let f = self.state.frames.last_mut().expect("frame");
                f.pc += 1;
                f.expr_pc = 0;
            }
            IrKind::AssignMember {
                member,
                has_args,
                metas,
                is_set,
                udt_target,
                from_with,
                prefix_idx_total,
            } => {
                let (base, mut arg_vals, raw_rhs, prefix_vals) = {
                    let f = self.state.frames.last_mut().expect("frame");
                    let raw_rhs = f.stmt_vals.pop().unwrap_or(VbaVal::Empty);
                    let n = metas.len();
                    let start = f.stmt_vals.len().saturating_sub(n);
                    let av = f.stmt_vals.split_off(start);
                    let b = f.stmt_vals.pop().unwrap_or(VbaVal::Empty);
                    let pn = *prefix_idx_total;
                    let pstart = f.stmt_vals.len().saturating_sub(pn);
                    let pv = f.stmt_vals.split_off(pstart);
                    (b, av, raw_rhs, pv)
                };
                let rhs = if *is_set {
                    raw_rhs
                } else {
                    materialize_vba_val(
                        resolve_form_control_if_needed(raw_rhs, &self.state.budget.heap),
                        host,
                    )?
                };
                if !*is_set && matches!(base, VbaVal::Udt { .. }) {
                    if let Some(ref target) = udt_target {
                        let mat_prefix =
                            materialize_vba_vec(&prefix_vals, &self.state.budget.heap, host)?;
                        let mat_leaf =
                            materialize_vba_vec(&arg_vals, &self.state.budget.heap, host)?;
                        if *from_with {
                            assign_udt_in_with_context(
                                self.state.frames.last_mut().expect("frame"),
                                &target.steps,
                                &mat_prefix,
                                &mat_leaf,
                                rhs,
                                self.proj,
                                &mut self.state.budget,
                            )?;
                            let f = self.state.frames.last_mut().expect("frame");
                            f.pc += 1;
                            f.expr_pc = 0;
                            return Ok(None);
                        } else if assign_udt_path_in_frame(
                            self.state.frames.last_mut().expect("frame"),
                            target,
                            &mat_prefix,
                            &mat_leaf,
                            rhs.clone(),
                            self.proj,
                            &mut self.state.budget,
                        )? {
                            sync_with_udt_slots(
                                self.state.frames.last_mut().expect("frame"),
                                target,
                                &mat_prefix,
                                &mat_leaf,
                                &rhs,
                                self.proj,
                            )?;
                            let f = self.state.frames.last_mut().expect("frame");
                            f.pc += 1;
                            f.expr_pc = 0;
                            return Ok(None);
                        }
                    }
                }
                match assign_sync_member(
                    base,
                    member,
                    *has_args,
                    &mut arg_vals,
                    rhs,
                    *is_set,
                    self.proj,
                    &mut self.state.budget,
                    host,
                )? {
                    MemberOutcome::Done(_) => {
                        let f = self.state.frames.last_mut().expect("frame");
                        f.pc += 1;
                        f.expr_pc = 0;
                    }
                    MemberOutcome::PushProc {
                        proc,
                        mod_key,
                        me_obj,
                        mut args,
                        discard_ret,
                        post_init_show_form,
                    } => {
                        let caller_slots: Vec<Option<String>> =
                            metas.iter().map(|m| m.byref_var.clone()).collect();
                        let caller_uid = self.state.frames.last().expect("frame").uid;
                        self.push_proc_frame(
                            &proc,
                            Some(mod_key),
                            me_obj,
                            &mut args,
                            caller_slots,
                            discard_ret,
                            post_init_show_form,
                            host,
                        )?;
                        if let Some(child) = self.state.frames.last_mut() {
                            child.advance_parent_pc_on_uid = Some(caller_uid);
                        }
                    }
                }
            }
            IrKind::AssignWithMember {
                member,
                has_args,
                metas,
                is_set,
            } => {
                let (base, mut arg_vals, raw_rhs) = {
                    let f = self.state.frames.last_mut().expect("frame");
                    let raw_rhs = f.stmt_vals.pop().unwrap_or(VbaVal::Empty);
                    let n = metas.len();
                    let start = f.stmt_vals.len().saturating_sub(n);
                    let av = f.stmt_vals.split_off(start);
                    let base = f.with_stack.last().cloned().ok_or_else(|| {
                        GridError::VbaError("invalid '.Prop =' outside With block".into())
                    })?;
                    (base, av, raw_rhs)
                };
                let rhs = if *is_set {
                    raw_rhs
                } else {
                    materialize_vba_val(
                        resolve_form_control_if_needed(raw_rhs, &self.state.budget.heap),
                        host,
                    )?
                };
                if !*is_set && matches!(base, VbaVal::Udt { .. }) {
                    let mat_leaf = materialize_vba_vec(&arg_vals, &self.state.budget.heap, host)?;
                    let step = UdtPathStep::Field {
                        name: member.to_ascii_lowercase(),
                        idx_count: (*has_args).then_some(mat_leaf.len()),
                    };
                    assign_udt_in_with_context(
                        self.state.frames.last_mut().expect("frame"),
                        &[step],
                        &[],
                        &mat_leaf,
                        rhs,
                        self.proj,
                        &mut self.state.budget,
                    )?;
                    let f = self.state.frames.last_mut().expect("frame");
                    f.pc += 1;
                    f.expr_pc = 0;
                    return Ok(None);
                }
                match assign_sync_member(
                    base,
                    member,
                    *has_args,
                    &mut arg_vals,
                    rhs,
                    *is_set,
                    self.proj,
                    &mut self.state.budget,
                    host,
                )? {
                    MemberOutcome::Done(_) => {
                        let f = self.state.frames.last_mut().expect("frame");
                        f.pc += 1;
                        f.expr_pc = 0;
                    }
                    MemberOutcome::PushProc {
                        proc,
                        mod_key,
                        me_obj,
                        mut args,
                        discard_ret,
                        post_init_show_form,
                    } => {
                        let caller_slots: Vec<Option<String>> =
                            metas.iter().map(|m| m.byref_var.clone()).collect();
                        let caller_uid = self.state.frames.last().expect("frame").uid;
                        self.push_proc_frame(
                            &proc,
                            Some(mod_key),
                            me_obj,
                            &mut args,
                            caller_slots,
                            discard_ret,
                            post_init_show_form,
                            host,
                        )?;
                        if let Some(child) = self.state.frames.last_mut() {
                            child.advance_parent_pc_on_uid = Some(caller_uid);
                        }
                    }
                }
            }
            IrKind::CallMember { member, metas } | IrKind::CallWithMember { member, metas } => {
                let is_with = matches!(kind, IrKind::CallWithMember { .. });
                let (base, mut arg_vals) = {
                    let f = self.state.frames.last_mut().expect("frame");
                    let n = metas.len();
                    let start = f.stmt_vals.len().saturating_sub(n);
                    let av = f.stmt_vals.split_off(start);
                    let base = if is_with {
                        f.with_stack.last().cloned().ok_or_else(|| {
                            GridError::VbaError("invalid '.Method' outside With block".into())
                        })?
                    } else {
                        f.stmt_vals.pop().unwrap_or(VbaVal::Empty)
                    };
                    (base, av)
                };
                match exec_sync_member_call(
                    base,
                    member,
                    &mut arg_vals,
                    metas,
                    self.proj,
                    &mut self.state.budget,
                    host,
                )? {
                    MemberOutcome::Done(_) => {
                        let f = self.state.frames.last_mut().expect("frame");
                        f.pc += 1;
                        f.expr_pc = 0;
                    }
                    MemberOutcome::PushProc {
                        proc,
                        mod_key,
                        me_obj,
                        mut args,
                        discard_ret,
                        post_init_show_form,
                    } => {
                        let caller_slots: Vec<Option<String>> =
                            metas.iter().map(|m| m.byref_var.clone()).collect();
                        let caller_uid = self.state.frames.last().expect("frame").uid;
                        self.push_proc_frame(
                            &proc,
                            Some(mod_key),
                            me_obj,
                            &mut args,
                            caller_slots,
                            discard_ret,
                            post_init_show_form,
                            host,
                        )?;
                        if let Some(child) = self.state.frames.last_mut() {
                            child.advance_parent_pc_on_uid = Some(caller_uid);
                        }
                    }
                }
            }
            IrKind::CallStmt { name, metas } => {
                let low = name.to_ascii_lowercase();
                if super::sandbox::is_blocked_external_name(&low) {
                    return Err(GridError::VbaSecurityError(format!(
                        "External function '{name}' is blocked in VBA sandbox"
                    )));
                }
                let mut eval_args = {
                    let f = self.state.frames.last_mut().expect("frame");
                    let n = metas.len();
                    let start = f.stmt_vals.len().saturating_sub(n);
                    f.stmt_vals.split_off(start)
                };
                if eval_host_or_create_or_builtin(
                    name,
                    &low,
                    &eval_args,
                    &mut self.state.budget,
                    host,
                )?
                .is_some()
                {
                    let f = self.state.frames.last_mut().expect("frame");
                    f.pc += 1;
                    f.expr_pc = 0;
                    return Ok(None);
                }
                let (me_obj, active_mod) = {
                    let f = self.state.frames.last().expect("frame");
                    (f.me_obj, f.module_key.clone())
                };
                if let Some((proc, mod_key, target_me)) = resolve_vba_proc(
                    self.proj,
                    &active_mod,
                    me_obj,
                    &self.state.budget.heap,
                    &low,
                ) {
                    let caller_slots: Vec<Option<String>> =
                        metas.iter().map(|m| m.byref_var.clone()).collect();
                    let caller_uid = self.state.frames.last().expect("frame").uid;
                    self.push_proc_frame(
                        &proc,
                        Some(mod_key),
                        target_me,
                        &mut eval_args,
                        caller_slots,
                        true,
                        None,
                        host,
                    )?;
                    if let Some(child) = self.state.frames.last_mut() {
                        child.advance_parent_pc_on_uid = Some(caller_uid);
                    }
                    return Ok(None);
                }
                if super::sandbox::eval_vba_builtin_resolved(
                    &low,
                    &eval_args,
                    &self.state.budget,
                    host,
                )?
                .is_some()
                {
                    let f = self.state.frames.last_mut().expect("frame");
                    f.pc += 1;
                    f.expr_pc = 0;
                    return Ok(None);
                }
                return Err(GridError::VbaError(format!(
                    "unknown VBA procedure or builtin '{name}'"
                )));
            }
            IrKind::RaiseEvent { name, metas } => {
                let mut eval_args = {
                    let f = self.state.frames.last_mut().expect("frame");
                    let n = metas.len();
                    let start = f.stmt_vals.len().saturating_sub(n);
                    f.stmt_vals.split_off(start)
                };
                let sinks = {
                    let f = self.state.frames.last().expect("frame");
                    match f.me_obj {
                        Some(pub_id) => self
                            .state
                            .budget
                            .heap
                            .find_event_sinks(pub_id, name, self.proj),
                        None => Vec::new(),
                    }
                };
                let f = self.state.frames.last_mut().expect("frame");
                if sinks.is_empty() {
                    f.pc += 1;
                    f.expr_pc = 0;
                } else {
                    let caller_uid = f.uid;
                    let caller_slots: Vec<Option<String>> =
                        metas.iter().map(|m| m.byref_var.clone()).collect();
                    for (proc, sub_mod_key, sub_obj_opt) in sinks.into_iter().rev() {
                        self.push_proc_frame(
                            &proc,
                            Some(sub_mod_key),
                            sub_obj_opt,
                            &mut eval_args,
                            caller_slots.clone(),
                            true,
                            None,
                            host,
                        )?;
                        if let Some(child) = self.state.frames.last_mut() {
                            child.advance_parent_pc_on_uid = Some(caller_uid);
                        }
                    }
                }
            }
            IrKind::Unload => {
                let target = self
                    .state
                    .frames
                    .last_mut()
                    .expect("frame")
                    .stmt_vals
                    .pop()
                    .unwrap_or(VbaVal::Empty);
                exec_unload_val(target, &mut self.state.budget.heap, host);
                let f = self.state.frames.last_mut().expect("frame");
                f.pc += 1;
                f.expr_pc = 0;
            }
            IrKind::WithPush {
                udt_target,
                prefix_idx_total,
            } => {
                let (raw_target, prefix_vals) = {
                    let f = self.state.frames.last_mut().expect("frame");
                    let raw_target = f.stmt_vals.pop().unwrap_or(VbaVal::Empty);
                    let pn = *prefix_idx_total;
                    let pstart = f.stmt_vals.len().saturating_sub(pn);
                    let pv = f.stmt_vals.split_off(pstart);
                    (raw_target, pv)
                };
                let mat_prefix = materialize_vba_vec(&prefix_vals, &self.state.budget.heap, host)?;
                let f = self.state.frames.last_mut().expect("frame");
                let live_opt = if matches!(raw_target, VbaVal::Udt { .. }) {
                    udt_target
                        .as_ref()
                        .and_then(|(root_opt, steps)| match root_opt {
                            Some(root_var) => Some((
                                UdtLvalueTarget {
                                    root_var: root_var.clone(),
                                    steps: steps.clone(),
                                },
                                mat_prefix,
                            )),
                            None => f.with_targets.last().and_then(|o| o.as_ref()).map(
                                |(enc_target, enc_prefix)| {
                                    let mut full_steps = enc_target.steps.clone();
                                    full_steps.extend(steps.iter().cloned());
                                    let mut full_prefix = enc_prefix.clone();
                                    full_prefix.extend(mat_prefix);
                                    (
                                        UdtLvalueTarget {
                                            root_var: enc_target.root_var.clone(),
                                            steps: full_steps,
                                        },
                                        full_prefix,
                                    )
                                },
                            ),
                        })
                } else {
                    None
                };
                f.push_with(raw_target, live_opt);
                f.pc += 1;
                f.expr_pc = 0;
            }
            IrKind::WithPop => {
                let f = self.state.frames.last_mut().expect("frame");
                f.pop_with();
                f.pc += 1;
                f.expr_pc = 0;
            }
            IrKind::SelectPush => {
                let f = self.state.frames.last_mut().expect("frame");
                let raw = f.stmt_vals.pop().unwrap_or(VbaVal::Empty);
                let mat = materialize_vba_val(
                    resolve_form_control_if_needed(raw, &self.state.budget.heap),
                    host,
                )?;
                let f = self.state.frames.last_mut().expect("frame");
                f.loop_stack.push(LoopFrame::Select(mat));
                f.pc += 1;
                f.expr_pc = 0;
            }
            IrKind::SelectCaseMatchJumpIfTrue {
                check,
                target,
                loop_depth,
                with_depth,
            } => {
                let matched = {
                    let f = self.state.frames.last_mut().expect("frame");
                    let sv = match f.loop_stack.last() {
                        Some(LoopFrame::Select(v)) => v.clone(),
                        _ => VbaVal::Empty,
                    };
                    match check {
                        LoweredCaseCheck::Value => {
                            let ev = f.stmt_vals.pop().unwrap_or(VbaVal::Empty);
                            let v = materialize_vba_val(
                                resolve_form_control_if_needed(ev, &self.state.budget.heap),
                                host,
                            )?;
                            super::sandbox::vba_compare(&sv, &v)? == std::cmp::Ordering::Equal
                        }
                        LoweredCaseCheck::Range => {
                            let hv = f.stmt_vals.pop().unwrap_or(VbaVal::Empty);
                            let lv = f.stmt_vals.pop().unwrap_or(VbaVal::Empty);
                            let lo = materialize_vba_val(
                                resolve_form_control_if_needed(lv, &self.state.budget.heap),
                                host,
                            )?;
                            let hi = materialize_vba_val(
                                resolve_form_control_if_needed(hv, &self.state.budget.heap),
                                host,
                            )?;
                            super::sandbox::vba_compare(&sv, &lo)? != std::cmp::Ordering::Less
                                && super::sandbox::vba_compare(&sv, &hi)?
                                    != std::cmp::Ordering::Greater
                        }
                        LoweredCaseCheck::Is(op) => {
                            let rv = f.stmt_vals.pop().unwrap_or(VbaVal::Empty);
                            let rhs = materialize_vba_val(
                                resolve_form_control_if_needed(rv, &self.state.budget.heap),
                                host,
                            )?;
                            eval_cmp_op(op, &sv, &rhs)?
                        }
                    }
                };
                let f = self.state.frames.last_mut().expect("frame");
                if matched {
                    f.loop_stack.truncate(*loop_depth);
                    f.truncate_with(*with_depth);
                    f.pc = *target;
                } else {
                    f.pc += 1;
                }
                f.expr_pc = 0;
            }
            IrKind::ForInit {
                var,
                has_step,
                after_pc,
                after_loop_depth,
                after_with_depth,
            } => {
                self.state.budget.tick()?;
                let (st_v, lim_v, step_opt) = {
                    let f = self.state.frames.last_mut().expect("frame");
                    let step_opt = if *has_step {
                        Some(f.stmt_vals.pop().unwrap_or(VbaVal::Empty))
                    } else {
                        None
                    };
                    let lim_v = f.stmt_vals.pop().unwrap_or(VbaVal::Empty);
                    let st_v = f.stmt_vals.pop().unwrap_or(VbaVal::Empty);
                    (st_v, lim_v, step_opt)
                };
                let cur = materialize_vba_val(st_v, host)?.as_f64()?;
                let limit = materialize_vba_val(lim_v, host)?.as_f64()?;
                let step = match step_opt {
                    Some(sv) => materialize_vba_val(sv, host)?.as_f64()?,
                    None => 1.0,
                };
                let done = if step >= 0.0 {
                    cur > limit
                } else {
                    cur < limit
                };
                let f = self.state.frames.last_mut().expect("frame");
                if done {
                    f.loop_stack.truncate(*after_loop_depth);
                    f.truncate_with(*after_with_depth);
                    f.pc = *after_pc;
                } else {
                    let key = var.to_ascii_lowercase();
                    let val = f64_to_loop_val(cur);
                    super::sandbox::write_frame_var(
                        f,
                        self.proj,
                        &key,
                        val,
                        false,
                        &mut self.state.budget,
                    )?;
                    f.loop_stack.push(LoopFrame::For {
                        var_key: key,
                        limit,
                        step,
                    });
                    f.pc += 1;
                }
                f.expr_pc = 0;
            }
            IrKind::ForNext {
                var,
                body_pc,
                body_loop_depth,
                body_with_depth,
            } => {
                self.state.budget.tick()?;
                let (limit, step, var_key) = {
                    let f = self.state.frames.last().expect("frame");
                    match f.loop_stack.last() {
                        Some(LoopFrame::For {
                            var_key,
                            limit,
                            step,
                        }) => (*limit, *step, var_key.clone()),
                        _ => (0.0, 1.0, var.to_ascii_lowercase()),
                    }
                };
                let f = self.state.frames.last_mut().expect("frame");
                let cur_val =
                    super::sandbox::read_frame_var_slot(f, &var_key, &self.state.budget.heap)
                        .unwrap_or(VbaVal::Int(0));
                let next_cur = cur_val.as_f64()? + step;
                let done = if step >= 0.0 {
                    next_cur > limit
                } else {
                    next_cur < limit
                };
                if done {
                    f.loop_stack.pop();
                    f.pc += 1;
                } else {
                    let val = f64_to_loop_val(next_cur);
                    super::sandbox::write_frame_var(
                        f,
                        self.proj,
                        &var_key,
                        val,
                        false,
                        &mut self.state.budget,
                    )?;
                    f.loop_stack.truncate(*body_loop_depth);
                    f.truncate_with(*body_with_depth);
                    f.pc = *body_pc;
                }
                f.expr_pc = 0;
            }
            IrKind::ForEachInit {
                var,
                after_pc,
                after_loop_depth,
                after_with_depth,
            } => {
                self.state.budget.tick()?;
                let iterable = self
                    .state
                    .frames
                    .last_mut()
                    .expect("frame")
                    .stmt_vals
                    .pop()
                    .unwrap_or(VbaVal::Empty);
                let items = collect_for_each_items(iterable, &self.state.budget.heap, host)?;
                let f = self.state.frames.last_mut().expect("frame");
                if items.is_empty() {
                    f.loop_stack.truncate(*after_loop_depth);
                    f.truncate_with(*after_with_depth);
                    f.pc = *after_pc;
                } else {
                    let key = var.to_ascii_lowercase();
                    super::sandbox::write_frame_var(
                        f,
                        self.proj,
                        &key,
                        items[0].clone(),
                        false,
                        &mut self.state.budget,
                    )?;
                    f.loop_stack.push(LoopFrame::ForEach { items, idx: 0 });
                    f.pc += 1;
                }
                f.expr_pc = 0;
            }
            IrKind::ForEachNext {
                var,
                body_pc,
                body_loop_depth,
                body_with_depth,
            } => {
                self.state.budget.tick()?;
                let f = self.state.frames.last_mut().expect("frame");
                let next_item =
                    if let Some(LoopFrame::ForEach { items, idx }) = f.loop_stack.last_mut() {
                        *idx += 1;
                        items.get(*idx).cloned()
                    } else {
                        None
                    };
                if let Some(item) = next_item {
                    let key = var.to_ascii_lowercase();
                    super::sandbox::write_frame_var(
                        f,
                        self.proj,
                        &key,
                        item,
                        false,
                        &mut self.state.budget,
                    )?;
                    f.loop_stack.truncate(*body_loop_depth);
                    f.truncate_with(*body_with_depth);
                    f.pc = *body_pc;
                } else {
                    f.loop_stack.pop();
                    f.pc += 1;
                }
                f.expr_pc = 0;
            }
            IrKind::LoopPop => {
                let f = self.state.frames.last_mut().expect("frame");
                f.loop_stack.pop();
                f.pc += 1;
                f.expr_pc = 0;
            }
        }
        Ok(None)
    }

    pub(super) fn snapshot(
        &self,
        logs: Vec<String>,
        changed_cells: usize,
        error: Option<String>,
    ) -> VbaDebugSnapshot {
        let finished = self.state.frames.is_empty();
        let top = self.state.frames.last();
        let line = top.and_then(|f| f.ir.get(f.pc).map(|o| o.line));
        let module_name = top.map(|f| f.module_name.clone());
        let proc_name = top.map(|f| f.proc_name.clone());
        let call_stack = self
            .state
            .frames
            .iter()
            .rev()
            .map(|f| VbaDebugFrameInfo {
                module_name: f.module_name.clone(),
                proc_name: f.proc_name.clone(),
                line: f.ir.get(f.pc).map_or(0, |o| o.line),
            })
            .collect();
        let mut locals = Vec::new();
        if let Some(f) = top {
            let mut keys: Vec<&String> = f.locals.keys().collect();
            keys.sort();
            for k in keys {
                let val = &f.locals[k];
                locals.push(VbaDebugVarInfo {
                    name: k.clone(),
                    value: format_debug_val(val),
                    type_name: vba_debug_type_name(val, &self.state.budget.heap),
                });
            }
            if let Some(id) = f.me_obj {
                if let Some(VbaObject::ClassInstance { fields, .. }) =
                    self.state.budget.heap.objs.get(id)
                {
                    let mut fkeys: Vec<&String> = fields.keys().collect();
                    fkeys.sort();
                    for fk in fkeys {
                        let fv = &fields[fk];
                        locals.push(VbaDebugVarInfo {
                            name: format!("Me.{fk}"),
                            value: format_debug_val(fv),
                            type_name: vba_debug_type_name(fv, &self.state.budget.heap),
                        });
                    }
                }
            }
        }
        VbaDebugSnapshot {
            paused: !finished && error.is_none(),
            finished,
            line,
            module_name,
            proc_name,
            call_stack,
            locals,
            logs,
            changed_cells,
            err_number: self.state.budget.err_state.number,
            err_description: self.state.budget.err_state.description.clone(),
            error,
        }
    }

    pub(super) fn eval_immediate_val(
        &mut self,
        expr_text: &str,
        host: &mut Option<&mut dyn VbaWorkbookHost>,
    ) -> Result<VbaVal, GridError> {
        let expr = parse_vba_snippet_expr(expr_text.trim())?;
        let mut ex = Vec::new();
        lower_expr(&expr, &mut ex);
        let active_mod = self
            .state
            .frames
            .last()
            .map(|f| f.module_key.clone())
            .unwrap_or_default();
        let me_obj = self.state.frames.last().and_then(|f| f.me_obj);
        let base_locals = self
            .state
            .frames
            .last()
            .map(|f| f.locals.clone())
            .unwrap_or_default();
        let with_copy = self
            .state
            .frames
            .last()
            .map(|f| f.with_stack.clone())
            .unwrap_or_default();
        let with_targets_copy = self
            .state
            .frames
            .last()
            .map(|f| f.with_targets.clone())
            .unwrap_or_default();
        let proc = CompiledProc {
            name: "__imm__".into(),
            module_name: active_mod.clone(),
            kind: VbaProcedureKind::Function,
            is_function: true,
            params: Vec::new(),
            param_defaults: Vec::new(),
            return_type: None,
            ir: Arc::new(vec![
                IrOp {
                    line: 1,
                    step_eligible: false,
                    exprs: ex,
                    kind: IrKind::AssignVar {
                        name: "__imm__".into(),
                        is_set: false,
                    },
                },
                IrOp {
                    line: 1,
                    step_eligible: false,
                    exprs: Vec::new(),
                    kind: IrKind::ExitProc,
                },
            ]),
            security_block: None,
            compile_error: None,
        };
        let prev_dbg = self.state.debug_enabled;
        let prev_min_depth = self.state.eval_min_frame_depth;
        let saved_err = self.state.budget.err_state.clone();
        self.state.debug_enabled = false;
        let base_depth = self.state.frames.len();
        self.state.eval_min_frame_depth = base_depth;
        self.push_proc_frame(
            &proc,
            Some(active_mod),
            me_obj,
            &mut [],
            Vec::new(),
            false,
            None,
            host,
        )?;
        if let Some(imm_f) = self.state.frames.last_mut() {
            for (k, v) in base_locals {
                imm_f.locals.entry(k).or_insert(v);
            }
            imm_f.with_stack = with_copy;
            imm_f.with_targets = with_targets_copy;
        }
        let mut result_val = VbaVal::Empty;
        let run_res = (|| -> Result<(), GridError> {
            while self.state.frames.len() > base_depth {
                match self.step_one(DebugStepMode::Continue, host)? {
                    StepTick::Continue | StepTick::Paused => {}
                    StepTick::Finished(v) => {
                        result_val = v;
                        break;
                    }
                }
            }
            if self.state.frames.len() == base_depth && base_depth > 0 {
                if let Some(parent) = self.state.frames.last_mut() {
                    result_val = parent.stmt_vals.pop().unwrap_or(VbaVal::Empty);
                }
            }
            Ok(())
        })();
        self.state.frames.truncate(base_depth);
        self.state.eval_min_frame_depth = prev_min_depth;
        self.state.debug_enabled = prev_dbg;
        if run_res.is_err() {
            self.state.budget.err_state = saved_err;
        }
        run_res?;
        materialize_vba_val(
            resolve_form_control_if_needed(result_val, &self.state.budget.heap),
            host,
        )
    }

    pub(super) fn eval_immediate_in_top(
        &mut self,
        snippet: &str,
        host: &mut Option<&mut dyn VbaWorkbookHost>,
    ) -> Result<String, GridError> {
        let trimmed = snippet.trim();
        if trimmed.is_empty() {
            return Ok(String::new());
        }
        if let Some(rest) = trimmed.strip_prefix('?') {
            let mat = self.eval_immediate_val(rest, host)?;
            return Ok(format_debug_val(&mat));
        }

        let active_mod = self
            .state
            .frames
            .last()
            .map(|f| f.module_key.clone())
            .unwrap_or_default();
        let me_obj = self.state.frames.last().and_then(|f| f.me_obj);
        let base_locals = self
            .state
            .frames
            .last()
            .map(|f| f.locals.clone())
            .unwrap_or_default();
        let stmt_opt = parse_vba_snippet_stmt(trimmed)?;
        let Some(sp) = stmt_opt else {
            return Ok(String::new());
        };
        let ir = Arc::new(lower_proc_body(&[sp])?);
        let proc = CompiledProc {
            name: "__imm_stmt__".into(),
            module_name: active_mod.clone(),
            kind: VbaProcedureKind::Sub,
            is_function: false,
            params: Vec::new(),
            param_defaults: Vec::new(),
            return_type: None,
            ir,
            security_block: None,
            compile_error: None,
        };
        let prev_dbg = self.state.debug_enabled;
        let prev_min_depth = self.state.eval_min_frame_depth;
        self.state.debug_enabled = false;
        let base_depth = self.state.frames.len();
        self.state.eval_min_frame_depth = base_depth;
        self.push_proc_frame(
            &proc,
            Some(active_mod),
            me_obj,
            &mut [],
            Vec::new(),
            true,
            None,
            host,
        )?;
        if let Some(imm_f) = self.state.frames.last_mut() {
            for (k, v) in base_locals {
                imm_f.locals.entry(k).or_insert(v);
            }
        }
        let logs_before = host.as_deref().map_or(0, |h| h.captured_logs().len());
        let run_res = (|| -> Result<(), GridError> {
            while self.state.frames.len() > base_depth {
                if self.state.frames.len() == base_depth + 1 {
                    let f = &self.state.frames[base_depth];
                    if f.pc >= f.ir.len() {
                        let updated = f.locals.clone();
                        let _ = self.pop_top_frame(host)?;
                        if let Some(parent) = self.state.frames.last_mut() {
                            for (k, v) in updated {
                                let is_const = !parent.locals.contains_key(&k)
                                    && (self
                                        .proj
                                        .module_consts
                                        .contains_key(&(parent.module_key.clone(), k.clone()))
                                        || self.proj.consts.contains_key(&k));
                                if k != "__imm_stmt__" && !is_const {
                                    parent.locals.insert(k, v);
                                }
                            }
                        }
                        break;
                    }
                }
                match self.step_one(DebugStepMode::Continue, host)? {
                    StepTick::Continue | StepTick::Paused => {}
                    StepTick::Finished(_) => break,
                }
            }
            Ok(())
        })();
        self.state.frames.truncate(base_depth);
        self.state.eval_min_frame_depth = prev_min_depth;
        self.state.debug_enabled = prev_dbg;
        run_res?;
        let all_logs = host
            .as_deref()
            .map(|h| h.captured_logs())
            .unwrap_or_default();
        if all_logs.len() > logs_before {
            return Ok(all_logs[logs_before..].join("\n"));
        }
        Ok(String::new())
    }
}

/// Owned buffered workbook host allowing a resumable `VbaDebugSession` to live across UI calls.
#[derive(Clone)]
pub struct OwnedDebugVbaHost {
    pub wb: Workbook,
    pub active_sheet: String,
    pub pending_order: Vec<(String, CellCoord)>,
    pub pending_map: HashMap<(String, u32, u16), String>,
    pub logs: Vec<String>,
    pub form_states: HashMap<String, HashMap<String, String>>,
    pub shown_forms: Vec<String>,
    pub unloaded_forms: Vec<String>,
    pub input_box_cb: Option<VbaInputBoxFn>,
}

impl OwnedDebugVbaHost {
    pub fn new(wb: Workbook, active_sheet: String) -> Self {
        Self {
            wb,
            active_sheet,
            pending_order: Vec::new(),
            pending_map: HashMap::new(),
            logs: Vec::new(),
            form_states: HashMap::new(),
            shown_forms: Vec::new(),
            unloaded_forms: Vec::new(),
            input_box_cb: None,
        }
    }

    pub fn pending_edits_by_sheet(&self) -> Vec<(String, Vec<(CellCoord, String)>)> {
        let mut by_sheet: HashMap<String, Vec<(CellCoord, String)>> = HashMap::new();
        let mut order = Vec::new();
        for (sh, coord) in &self.pending_order {
            let key = (sh.to_ascii_lowercase(), coord.row, coord.col);
            let input = self.pending_map.get(&key).cloned().unwrap_or_default();
            if !by_sheet.contains_key(sh) {
                order.push(sh.clone());
            }
            by_sheet
                .entry(sh.clone())
                .or_default()
                .push((*coord, input));
        }
        order
            .into_iter()
            .filter_map(|sh| by_sheet.remove(&sh).map(|edits| (sh, edits)))
            .collect()
    }
}

impl VbaWorkbookHost for OwnedDebugVbaHost {
    fn active_sheet(&self) -> String {
        self.active_sheet.clone()
    }

    fn sheet_exists(&self, name: &str) -> bool {
        self.wb.sheet(name).is_ok()
    }

    fn resolve_range(
        &self,
        sheet_override: Option<&str>,
        reference: &str,
    ) -> Result<(String, u32, u16, u32, u16), GridError> {
        super::sandbox::resolve_a1_ref_against_wb(
            &self.wb,
            &self.active_sheet,
            sheet_override,
            reference,
        )
    }

    fn get_cell_value(&self, sheet: &str, r: u32, c: u16) -> CellValue {
        if let Ok(sh) = self.wb.sheet(sheet) {
            let key = (sh.name().to_ascii_lowercase(), r, c);
            if let Some(raw) = self.pending_map.get(&key) {
                return super::sandbox::parse_buffered_scalar_preview(raw);
            }
        }
        self.wb
            .get_cell_value(sheet, r, c)
            .unwrap_or(CellValue::Empty)
    }

    fn get_cell_formula(&self, sheet: &str, r: u32, c: u16) -> Option<String> {
        if let Ok(sh) = self.wb.sheet(sheet) {
            let key = (sh.name().to_ascii_lowercase(), r, c);
            if let Some(raw) = self.pending_map.get(&key) {
                return if raw.starts_with('=') {
                    Some(raw.clone())
                } else {
                    None
                };
            }
            return sh
                .get_record(CellCoord { row: r, col: c })
                .and_then(|rec| rec.formula.clone());
        }
        None
    }

    fn set_cell_input(
        &mut self,
        sheet: &str,
        r: u32,
        c: u16,
        input: &str,
    ) -> Result<(), GridError> {
        let canonical = self.wb.sheet(sheet)?.name().to_string();
        let coord = CellCoord::new(r, c)?;
        self.wb.ensure_cell_editable(&canonical, coord)?;
        let key = (canonical.to_ascii_lowercase(), r, c);
        if !self.pending_map.contains_key(&key) {
            self.pending_order.push((canonical, coord));
        }
        self.pending_map.insert(key, input.to_string());
        Ok(())
    }

    fn emit_log(&mut self, line: String) {
        self.logs.push(line);
    }

    fn sheet_names(&self) -> Vec<String> {
        self.wb
            .sheet_names()
            .into_iter()
            .map(str::to_string)
            .collect()
    }

    fn on_userform_show(
        &mut self,
        form_name: &str,
        controls: &mut HashMap<String, String>,
    ) -> Result<(), GridError> {
        let fkey = form_name.trim().to_ascii_lowercase();
        if !self
            .shown_forms
            .iter()
            .any(|s| s.eq_ignore_ascii_case(&fkey))
        {
            self.shown_forms.push(form_name.to_string());
        }
        if let Some(seed) = self.form_states.get(&fkey) {
            for (k, v) in seed {
                controls.insert(k.to_ascii_lowercase(), v.clone());
            }
        }
        self.form_states.insert(fkey, controls.clone());
        Ok(())
    }

    fn on_userform_unload(&mut self, form_name: &str) {
        let fkey = form_name.trim().to_ascii_lowercase();
        if !self
            .unloaded_forms
            .iter()
            .any(|s| s.eq_ignore_ascii_case(&fkey))
        {
            self.unloaded_forms.push(form_name.to_string());
        }
    }

    fn on_input_box(
        &mut self,
        prompt: &str,
        title: &str,
        default_val: &str,
    ) -> Result<Option<String>, GridError> {
        if let Some(ref cb) = self.input_box_cb {
            return cb.call(prompt, title, default_val);
        }
        Ok(Some(default_val.to_string()))
    }

    fn captured_logs(&self) -> Vec<String> {
        self.logs.clone()
    }
}

/// Stateful, single-threaded VBA Step Debugger session supporting Breakpoints, F8, Step Over,
/// Step Out, Locals, Watch, and Immediate Window evaluation.
pub struct VbaDebugSession {
    proj: CompiledProject,
    state: VbaVmState,
    pub host: OwnedDebugVbaHost,
    pub last_error: Option<String>,
}

impl VbaDebugSession {
    #[allow(clippy::too_many_arguments)]
    pub fn start(
        project: &VbaProjectInfo,
        wb: Workbook,
        active_sheet: String,
        proc_name: &str,
        module_name: Option<&str>,
        args: &[Option<crate::formula::EvalValue>],
        breakpoints: &[(String, u32)],
        input_box_cb: Option<VbaInputBoxFn>,
        pause_on_entry: bool,
    ) -> Result<Self, GridError> {
        let compiled = super::sandbox::compile_vba_project(project)?;
        let proc_key = proc_name.trim().to_ascii_lowercase();
        let proc = if let Some(mn) = module_name {
            let mk = mn.trim().to_ascii_lowercase();
            compiled
                .resolve_module_or_class_proc(&mk, &proc_key)
                .ok_or_else(|| {
                    GridError::VbaError(format!("VBA procedure '{mn}.{proc_name}' not found"))
                })?
        } else {
            compiled.procs.get(&proc_key).cloned().ok_or_else(|| {
                GridError::VbaError(format!("VBA procedure '{proc_name}' not found"))
            })?
        };
        let mut vba_args = Vec::with_capacity(args.len());
        for a in args {
            match a {
                Some(ev) => vba_args.push(VbaVal::from_eval_value(ev.clone())?),
                None => vba_args.push(VbaVal::Missing),
            }
        }
        let mut host = OwnedDebugVbaHost::new(wb, active_sheet);
        host.input_box_cb = input_box_cb;
        let mut state = VbaVmState::new(true);
        for (mn, ln) in breakpoints {
            state
                .breakpoints
                .insert((mn.trim().to_ascii_lowercase(), *ln));
        }
        {
            let mut host_opt: Option<&mut dyn VbaWorkbookHost> = Some(&mut host);
            let mut vm = VbaVm::new(&compiled, &mut state);
            let mod_override = module_name.map(|s| s.trim().to_ascii_lowercase());
            let caller_slots = vec![None; vba_args.len()];
            let uid = vm.push_proc_frame(
                &proc,
                mod_override,
                None,
                &mut vba_args,
                caller_slots,
                false,
                None,
                &mut host_opt,
            )?;
            vm.state.capture_top_frame_uid = Some(uid);
        }
        let mut sess = Self {
            proj: compiled,
            state,
            host,
            last_error: None,
        };
        if !pause_on_entry {
            let _ = sess.continue_run();
        } else {
            // Advance silently past non-step-eligible preambles if first op isn't step_eligible
            let needs_adv = sess
                .state
                .frames
                .last()
                .and_then(|f| f.ir.get(f.pc))
                .is_some_and(|op| !op.step_eligible);
            if needs_adv {
                let _ = sess.step_into();
            }
        }
        Ok(sess)
    }

    pub fn set_breakpoints(&mut self, breakpoints: &[(String, u32)]) {
        self.state.breakpoints.clear();
        for (mn, ln) in breakpoints {
            self.state
                .breakpoints
                .insert((mn.trim().to_ascii_lowercase(), *ln));
        }
    }

    fn advance(&mut self, mode: DebugStepMode) -> VbaDebugSnapshot {
        self.last_error = None;
        let mut host_opt: Option<&mut dyn VbaWorkbookHost> = Some(&mut self.host);
        let mut vm = VbaVm::new(&self.proj, &mut self.state);
        if let Err(err) = vm.run_debug_until_pause(mode, &mut host_opt) {
            self.last_error = Some(err.to_string());
            self.state.frames.clear();
        }
        self.snapshot()
    }

    pub fn step_into(&mut self) -> VbaDebugSnapshot {
        self.advance(DebugStepMode::StepInto)
    }

    pub fn step_over(&mut self) -> VbaDebugSnapshot {
        let depth = self.state.frames.len();
        self.advance(DebugStepMode::StepOver {
            target_depth: depth,
        })
    }

    pub fn step_out(&mut self) -> VbaDebugSnapshot {
        let depth = self.state.frames.len().saturating_sub(1);
        self.advance(DebugStepMode::StepOut {
            target_depth: depth,
        })
    }

    pub fn continue_run(&mut self) -> VbaDebugSnapshot {
        self.advance(DebugStepMode::Continue)
    }

    pub fn eval_immediate(&mut self, snippet: &str) -> Result<String, GridError> {
        let mut host_opt: Option<&mut dyn VbaWorkbookHost> = Some(&mut self.host);
        let mut vm = VbaVm::new(&self.proj, &mut self.state);
        vm.eval_immediate_in_top(snippet, &mut host_opt)
    }

    pub fn enable_events(&self) -> bool {
        self.state.budget.enable_events
    }

    pub fn eval_watches(&mut self, exprs: &[String]) -> Vec<VbaDebugWatchResult> {
        let mut out = Vec::with_capacity(exprs.len());
        for expr in exprs {
            let trimmed = expr.trim();
            if trimmed.is_empty() {
                continue;
            }
            let mut watch_state = self.state.clone();
            let mut watch_host = self.host.clone();
            let mut host_opt: Option<&mut dyn VbaWorkbookHost> = Some(&mut watch_host);
            let mut vm = VbaVm::new(&self.proj, &mut watch_state);
            match vm.eval_immediate_val(trimmed, &mut host_opt) {
                Ok(v) => {
                    let type_name = vba_debug_type_name(&v, &watch_state.budget.heap);
                    out.push(VbaDebugWatchResult {
                        expr: expr.clone(),
                        value: format_debug_val(&v),
                        type_name,
                        error: None,
                    });
                }
                Err(e) => {
                    out.push(VbaDebugWatchResult {
                        expr: expr.clone(),
                        value: "<Error>".into(),
                        type_name: "Error".into(),
                        error: Some(e.to_string()),
                    });
                }
            }
        }
        out
    }

    pub fn snapshot(&self) -> VbaDebugSnapshot {
        let mut cloned_state = self.state.clone();
        let vm = VbaVm {
            proj: &self.proj,
            state: &mut cloned_state,
        };
        let mut snap = vm.snapshot(
            self.host.logs.clone(),
            self.host.pending_order.len(),
            self.last_error.clone(),
        );
        if snap.paused {
            snap.locals.sort_by(|a, b| a.name.cmp(&b.name));
        }
        snap
    }
}

fn f64_to_loop_val(cur: f64) -> VbaVal {
    if cur.fract() == 0.0
        && cur >= (i64::MIN as f64)
        && cur <= (i64::MAX as f64)
        && cur.abs() < 1e15
    {
        VbaVal::Int(cur as i64)
    } else {
        VbaVal::Float(cur)
    }
}

fn is_local_or_field_present(
    f: &VbaFrame,
    proj: &CompiledProject,
    key: &str,
    heap: &super::sandbox::VbaHeap,
) -> bool {
    if f.locals.contains_key(key) {
        return true;
    }
    if let Some(id) = f.me_obj {
        if let Some(VbaObject::ClassInstance { fields, .. }) = heap.objs.get(id) {
            if fields.contains_key(key) {
                return true;
            }
        }
    }
    if let Some(fields) = proj.module_fields.get(&f.module_key) {
        if fields.iter().any(|fd| fd.name.eq_ignore_ascii_case(key)) {
            return true;
        }
    }
    false
}

pub(super) fn format_debug_val(v: &VbaVal) -> String {
    match v {
        VbaVal::Empty => "Empty".into(),
        VbaVal::Null => "Null".into(),
        VbaVal::Missing => "<Missing>".into(),
        VbaVal::Text(s) => format!("\"{s}\""),
        VbaVal::Bool(b) => if *b { "True" } else { "False" }.into(),
        VbaVal::Int(i) => i.to_string(),
        VbaVal::Float(f) => f.to_string(),
        VbaVal::Error(e) => e.as_str().into(),
        VbaVal::ErrObjRef => "<Err>".into(),
        other => other.as_str(),
    }
}

pub(super) fn vba_debug_type_name(v: &VbaVal, heap: &super::sandbox::VbaHeap) -> String {
    match v {
        VbaVal::Empty => "Empty".into(),
        VbaVal::Null => "Null".into(),
        VbaVal::Missing => "Missing".into(),
        VbaVal::Bool(_) => "Boolean".into(),
        VbaVal::Int(_) => "Long".into(),
        VbaVal::Float(_) => "Double".into(),
        VbaVal::Text(_) => "String".into(),
        VbaVal::Error(_) => "Error".into(),
        VbaVal::Array(_) => "Variant()".into(),
        VbaVal::RangeRef { .. } => "Range".into(),
        VbaVal::SheetRef(_) => "Worksheet".into(),
        VbaVal::WorksheetsRef => "Sheets".into(),
        VbaVal::ApplicationRef => "Application".into(),
        VbaVal::ErrObjRef => "ErrObject".into(),
        VbaVal::DebugObjRef => "Debug".into(),
        VbaVal::ModuleRef(_) => "Module".into(),
        VbaVal::FormControlRef { .. } => "Control".into(),
        VbaVal::FormControlsRef(_) => "Controls".into(),
        VbaVal::Udt { type_name, .. } => type_name.clone(),
        VbaVal::ObjectRef(id) => match heap.objs.get(*id) {
            Some(VbaObject::Dictionary { .. }) => "Dictionary".into(),
            Some(VbaObject::Collection { .. }) => "Collection".into(),
            Some(VbaObject::RegExp { .. }) => "IRegExp2".into(),
            Some(VbaObject::RegExpMatchCollection { .. }) => "IMatchCollection2".into(),
            Some(VbaObject::RegExpMatch { .. }) => "IMatch2".into(),
            Some(VbaObject::RegExpSubMatches { .. }) => "ISubMatches".into(),
            Some(VbaObject::FileSystem { .. }) => "FileSystemObject".into(),
            Some(VbaObject::TextStream { .. }) => "TextStream".into(),
            Some(VbaObject::ExternalCom { prog_id, .. }) => prog_id.clone(),
            Some(VbaObject::UserForm { name, .. }) => name.clone(),
            Some(VbaObject::ClassInstance { class_name, .. }) => class_name.clone(),
            None => "Object".into(),
        },
    }
}
