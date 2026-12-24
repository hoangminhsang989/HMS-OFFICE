use std::collections::{HashMap, HashSet};

use quick_xml::events::{BytesDecl, BytesText, Event};
use quick_xml::Writer;
use serde::{Deserialize, Serialize};

use super::cell::{CellValue, ExcelError};
use super::dax::{eval_dax_expr, parse_dax, DaxEvalEnv, FilterContext, RowContext};
use super::pivot::PivotCacheValue;
use super::GridError;

pub const HMS_DATA_MODEL_PART: &str = "customXml/hmsDataModel.xml";

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub enum DataModelValue {
    Blank,
    Number(f64),
    Text(String),
    Bool(bool),
    Error(String),
}

impl DataModelValue {
    pub fn canonical_key(&self) -> String {
        match self {
            Self::Blank => "\0blank".to_string(),
            Self::Number(n) => {
                if !n.is_finite() {
                    return "\0nan".to_string();
                }
                if n.fract() == 0.0 && n.abs() < 9e15 {
                    format!("n:{}", *n as i64)
                } else {
                    format!("n:{n:.12}")
                }
            }
            Self::Text(s) => format!("s:{}", s.to_ascii_lowercase()),
            Self::Bool(b) => format!("b:{b}"),
            Self::Error(e) => format!("e:{e}"),
        }
    }

    pub fn display_string(&self) -> String {
        match self {
            Self::Blank => String::new(),
            Self::Number(n) => {
                if !n.is_finite() {
                    "#NUM!".to_string()
                } else if n.fract() == 0.0 && n.abs() < 1e15 {
                    format!("{}", *n as i64)
                } else {
                    format!("{n}")
                }
            }
            Self::Text(s) => s.clone(),
            Self::Bool(b) => if *b { "TRUE" } else { "FALSE" }.to_string(),
            Self::Error(e) => e.clone(),
        }
    }

    pub fn as_f64(&self) -> Option<f64> {
        match self {
            Self::Number(n) if n.is_finite() => Some(*n),
            Self::Bool(b) => Some(if *b { 1.0 } else { 0.0 }),
            _ => None,
        }
    }

    pub fn as_bool(&self) -> bool {
        match self {
            Self::Blank => false,
            Self::Bool(b) => *b,
            Self::Number(n) => *n != 0.0 && n.is_finite(),
            Self::Text(s) => s.eq_ignore_ascii_case("true"),
            Self::Error(_) => false,
        }
    }

    pub fn is_blank(&self) -> bool {
        matches!(self, Self::Blank) || matches!(self, Self::Text(s) if s.is_empty())
    }

    pub fn from_cell_value(v: &CellValue) -> Self {
        match v {
            CellValue::Empty => Self::Blank,
            CellValue::Number(n) => Self::Number(*n),
            CellValue::Text(s) => Self::Text(s.clone()),
            CellValue::Bool(b) => Self::Bool(*b),
            CellValue::Error(e) => Self::Error(e.as_str().to_string()),
        }
    }

    pub fn to_cell_value(&self) -> CellValue {
        match self {
            Self::Blank => CellValue::Empty,
            Self::Number(n) => CellValue::Number(*n),
            Self::Text(s) => CellValue::Text(s.clone()),
            Self::Bool(b) => CellValue::Bool(*b),
            Self::Error(s) => CellValue::Error(ExcelError::parse(s).unwrap_or(ExcelError::Value)),
        }
    }

    pub fn to_pivot_value(&self) -> PivotCacheValue {
        match self {
            Self::Blank => PivotCacheValue::Missing,
            Self::Number(n) => PivotCacheValue::Number(*n),
            Self::Text(s) => {
                if s.is_empty() {
                    PivotCacheValue::Missing
                } else {
                    PivotCacheValue::String(s.clone())
                }
            }
            Self::Bool(b) => PivotCacheValue::Boolean(*b),
            Self::Error(_) => PivotCacheValue::Missing,
        }
    }

    pub fn from_pivot_label(label: &str) -> Self {
        if label.eq_ignore_ascii_case("(blank)") || label.is_empty() {
            return Self::Blank;
        }
        if label.eq_ignore_ascii_case("TRUE") {
            return Self::Bool(true);
        }
        if label.eq_ignore_ascii_case("FALSE") {
            return Self::Bool(false);
        }
        if let Ok(n) = label.parse::<f64>() {
            if n.is_finite() {
                return Self::Number(n);
            }
        }
        Self::Text(label.to_string())
    }
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct DataModelColumn {
    pub name: String,
    pub values: Vec<DataModelValue>,
    #[serde(default)]
    pub calculated_expr: Option<String>,
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct DataModelTable {
    pub name: String,
    pub columns: Vec<DataModelColumn>,
    pub row_count: usize,
    #[serde(default)]
    pub source_sheet: Option<String>,
    #[serde(default)]
    pub source_ref: Option<String>,
}

impl DataModelTable {
    pub fn new(
        name: impl Into<String>,
        headers: Vec<String>,
        rows: Vec<Vec<DataModelValue>>,
        source_sheet: Option<String>,
        source_ref: Option<String>,
    ) -> Result<Self, GridError> {
        let tname = name.into().trim().to_string();
        if tname.is_empty() {
            return Err(GridError::InvalidDataTool(
                "Data Model table name cannot be empty".into(),
            ));
        }
        if headers.is_empty() {
            return Err(GridError::InvalidDataTool(
                "Data Model table must have at least one column".into(),
            ));
        }
        let mut seen = HashSet::new();
        for h in &headers {
            let trimmed = h.trim();
            if trimmed.is_empty() {
                return Err(GridError::InvalidDataTool(
                    "Data Model column name cannot be empty".into(),
                ));
            }
            if !seen.insert(trimmed.to_ascii_lowercase()) {
                return Err(GridError::InvalidDataTool(format!(
                    "duplicate column '{trimmed}' in Data Model table '{tname}'"
                )));
            }
        }
        let row_count = rows.len();
        let mut columns = Vec::with_capacity(headers.len());
        for (ci, h) in headers.into_iter().enumerate() {
            let mut vals = Vec::with_capacity(row_count);
            for r in &rows {
                vals.push(r.get(ci).cloned().unwrap_or(DataModelValue::Blank));
            }
            columns.push(DataModelColumn {
                name: h.trim().to_string(),
                values: vals,
                calculated_expr: None,
            });
        }
        Ok(Self {
            name: tname,
            columns,
            row_count,
            source_sheet,
            source_ref,
        })
    }

    pub fn column_index(&self, col_name: &str) -> Option<usize> {
        let needle = col_name.trim();
        self.columns
            .iter()
            .position(|c| c.name.eq_ignore_ascii_case(needle))
    }

    pub fn get(&self, row: usize, col_name: &str) -> Option<&DataModelValue> {
        let ci = self.column_index(col_name)?;
        self.columns[ci].values.get(row)
    }
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct DataModelRelationship {
    pub from_table: String,
    pub from_column: String,
    pub to_table: String,
    pub to_column: String,
    #[serde(default = "default_true")]
    pub active: bool,
}

fn default_true() -> bool {
    true
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct DaxMeasure {
    pub name: String,
    pub table: String,
    pub expression: String,
    #[serde(default)]
    pub num_format: Option<String>,
}

/// Workbook relational Data Model supporting tables, Many-to-One relationships,
/// DAX calculated columns, and DAX measures.
#[derive(Debug, Clone, Default, PartialEq, Serialize, Deserialize)]
pub struct DataModel {
    pub tables: Vec<DataModelTable>,
    pub relationships: Vec<DataModelRelationship>,
    pub measures: Vec<DaxMeasure>,
}

impl DataModel {
    pub fn is_empty(&self) -> bool {
        self.tables.is_empty() && self.relationships.is_empty() && self.measures.is_empty()
    }

    pub fn table_index(&self, name: &str) -> Option<usize> {
        let needle = name.trim();
        self.tables
            .iter()
            .position(|t| t.name.eq_ignore_ascii_case(needle))
    }

    pub fn table(&self, name: &str) -> Option<&DataModelTable> {
        self.table_index(name).map(|i| &self.tables[i])
    }

    pub fn measure(&self, name: &str) -> Option<&DaxMeasure> {
        let needle = name.trim();
        self.measures
            .iter()
            .find(|m| m.name.eq_ignore_ascii_case(needle))
    }

    pub fn upsert_table(&mut self, mut table: DataModelTable) -> Result<(), GridError> {
        let existing_calc: Vec<(String, String)> = self
            .table(&table.name)
            .map(|t| {
                t.columns
                    .iter()
                    .filter_map(|c| {
                        c.calculated_expr
                            .as_ref()
                            .map(|expr| (c.name.clone(), expr.clone()))
                    })
                    .collect()
            })
            .unwrap_or_default();

        let tbl_name = if let Some(idx) = self.table_index(&table.name) {
            let canonical = self.tables[idx].name.clone();
            table.name = canonical.clone();
            self.tables[idx] = table;
            canonical
        } else {
            let canonical = table.name.clone();
            self.tables.push(table);
            canonical
        };
        for (col_name, expr) in existing_calc {
            if self
                .table(&tbl_name)
                .and_then(|t| t.column_index(&col_name))
                .is_none()
            {
                let _ = self.add_calculated_column(&tbl_name, &col_name, &expr);
            }
        }
        Ok(())
    }

    pub fn remove_table(&mut self, name: &str) -> bool {
        let Some(idx) = self.table_index(name) else {
            return false;
        };
        let canonical = self.tables[idx].name.clone();
        self.tables.remove(idx);
        self.relationships.retain(|r| {
            !r.from_table.eq_ignore_ascii_case(&canonical)
                && !r.to_table.eq_ignore_ascii_case(&canonical)
        });
        self.measures
            .retain(|m| !m.table.eq_ignore_ascii_case(&canonical));
        true
    }

    pub fn add_relationship(&mut self, mut rel: DataModelRelationship) -> Result<(), GridError> {
        let from_tbl = self.table(&rel.from_table).ok_or_else(|| {
            GridError::InvalidDataTool(format!("source table '{}' not found", rel.from_table))
        })?;
        let to_tbl = self.table(&rel.to_table).ok_or_else(|| {
            GridError::InvalidDataTool(format!("target table '{}' not found", rel.to_table))
        })?;
        if from_tbl.name.eq_ignore_ascii_case(&to_tbl.name) {
            return Err(GridError::InvalidDataTool(
                "self-referential relationships are not supported".into(),
            ));
        }
        let f_ci = from_tbl.column_index(&rel.from_column).ok_or_else(|| {
            GridError::InvalidDataTool(format!(
                "column '{}' not found in '{}'",
                rel.from_column, from_tbl.name
            ))
        })?;
        let t_ci = to_tbl.column_index(&rel.to_column).ok_or_else(|| {
            GridError::InvalidDataTool(format!(
                "column '{}' not found in '{}'",
                rel.to_column, to_tbl.name
            ))
        })?;

        // Enforce Many-to-One uniqueness on the target ("one") side.
        let mut seen = HashSet::new();
        for v in &to_tbl.columns[t_ci].values {
            if v.is_blank() {
                return Err(GridError::InvalidDataTool(format!(
                    "target key '{}.{}' cannot contain blank values for Many-to-One relationship",
                    to_tbl.name, to_tbl.columns[t_ci].name
                )));
            }
            if !seen.insert(v.canonical_key()) {
                return Err(GridError::InvalidDataTool(format!(
                    "target key '{}.{}' contains duplicate value '{}' (must be unique)",
                    to_tbl.name,
                    to_tbl.columns[t_ci].name,
                    v.display_string()
                )));
            }
        }

        rel.from_table = from_tbl.name.clone();
        rel.from_column = from_tbl.columns[f_ci].name.clone();
        rel.to_table = to_tbl.name.clone();
        rel.to_column = to_tbl.columns[t_ci].name.clone();

        // Cycle check: ensure `to_table` cannot already reach `from_table`.
        if self.can_reach_related(&rel.to_table, &rel.from_table, &mut HashSet::new()) {
            return Err(GridError::InvalidDataTool(format!(
                "relationship {} -> {} would create a cycle",
                rel.from_table, rel.to_table
            )));
        }

        if rel.active {
            for existing in &mut self.relationships {
                if existing.from_table.eq_ignore_ascii_case(&rel.from_table)
                    && existing.to_table.eq_ignore_ascii_case(&rel.to_table)
                {
                    existing.active = false;
                }
            }
        }

        self.relationships.retain(|r| {
            !(r.from_table.eq_ignore_ascii_case(&rel.from_table)
                && r.from_column.eq_ignore_ascii_case(&rel.from_column)
                && r.to_table.eq_ignore_ascii_case(&rel.to_table)
                && r.to_column.eq_ignore_ascii_case(&rel.to_column))
        });
        self.relationships.push(rel);
        Ok(())
    }

    pub fn remove_relationship(
        &mut self,
        from_table: &str,
        from_col: &str,
        to_table: &str,
        to_col: &str,
    ) -> bool {
        let before = self.relationships.len();
        self.relationships.retain(|r| {
            !(r.from_table.eq_ignore_ascii_case(from_table.trim())
                && r.from_column.eq_ignore_ascii_case(from_col.trim())
                && r.to_table.eq_ignore_ascii_case(to_table.trim())
                && r.to_column.eq_ignore_ascii_case(to_col.trim()))
        });
        self.relationships.len() != before
    }

    pub fn upsert_measure(&mut self, mut measure: DaxMeasure) -> Result<(), GridError> {
        let name = measure.name.trim().to_string();
        if name.is_empty() {
            return Err(GridError::InvalidDataTool(
                "DAX measure name cannot be empty".into(),
            ));
        }
        let tbl = self.table(&measure.table).ok_or_else(|| {
            GridError::InvalidDataTool(format!(
                "home table '{}' not found for measure '{name}'",
                measure.table
            ))
        })?;
        measure.table = tbl.name.clone();
        measure.name = name.clone();
        parse_dax(&measure.expression)?;

        if let Some(existing) = self
            .measures
            .iter_mut()
            .find(|m| m.name.eq_ignore_ascii_case(&name))
        {
            *existing = measure;
        } else {
            self.measures.push(measure);
        }
        Ok(())
    }

    pub fn remove_measure(&mut self, name: &str) -> bool {
        let before = self.measures.len();
        self.measures
            .retain(|m| !m.name.eq_ignore_ascii_case(name.trim()));
        self.measures.len() != before
    }

    pub fn add_calculated_column(
        &mut self,
        table_name: &str,
        col_name: &str,
        expr: &str,
    ) -> Result<(), GridError> {
        let parsed = parse_dax(expr)?;
        let cname = col_name.trim().to_string();
        if cname.is_empty() {
            return Err(GridError::InvalidDataTool(
                "calculated column name cannot be empty".into(),
            ));
        }
        let (canonical_tbl, row_count) = {
            let t = self.table(table_name).ok_or_else(|| {
                GridError::InvalidDataTool(format!("Data Model table '{table_name}' not found"))
            })?;
            (t.name.clone(), t.row_count)
        };

        let mut new_vals = Vec::with_capacity(row_count);
        let env = DaxEvalEnv::new(self);
        let empty_ctx = FilterContext::default();
        for row_idx in 0..row_count {
            let row_ctx = RowContext {
                table: &canonical_tbl,
                row: row_idx,
            };
            let v = eval_dax_expr(&parsed, &env, &empty_ctx, Some(&row_ctx), None, 0)?;
            new_vals.push(v);
        }

        let ti = self.table_index(&canonical_tbl).ok_or_else(|| {
            GridError::InvalidDataTool(format!("table '{canonical_tbl}' missing"))
        })?;
        let col_idx_opt = self.tables[ti].column_index(&cname);
        if let Some(ci) = col_idx_opt {
            self.tables[ti].columns[ci].values = new_vals;
            self.tables[ti].columns[ci].calculated_expr = Some(expr.to_string());
        } else {
            self.tables[ti].columns.push(DataModelColumn {
                name: cname,
                values: new_vals,
                calculated_expr: Some(expr.to_string()),
            });
        }
        Ok(())
    }

    /// Re-evaluates all stored DAX calculated columns across tables atomically in dimension-first order.
    pub fn recalculate_calculated_columns(&mut self) -> Result<usize, GridError> {
        let mut staged = self.clone();
        let mut order: Vec<String> = Vec::with_capacity(staged.tables.len());
        let mut state: HashMap<String, u8> = HashMap::with_capacity(staged.tables.len());
        let tbl_names: Vec<String> = staged.tables.iter().map(|t| t.name.clone()).collect();

        fn visit(
            dm: &DataModel,
            name: &str,
            state: &mut HashMap<String, u8>,
            order: &mut Vec<String>,
        ) {
            let key = name.to_ascii_lowercase();
            match state.get(&key).copied() {
                Some(1) | Some(2) => return,
                _ => {}
            }
            state.insert(key.clone(), 1);
            for rel in &dm.relationships {
                if rel.active && rel.from_table.eq_ignore_ascii_case(name) {
                    if let Some(dim) = dm.table(&rel.to_table) {
                        visit(dm, &dim.name, state, order);
                    }
                }
            }
            state.insert(key, 2);
            if let Some(t) = dm.table(name) {
                order.push(t.name.clone());
            }
        }

        for name in &tbl_names {
            visit(&staged, name, &mut state, &mut order);
        }

        let mut updated = 0usize;
        for tbl_name in order {
            let calc_cols: Vec<(String, String)> = staged
                .table(&tbl_name)
                .map(|t| {
                    t.columns
                        .iter()
                        .filter_map(|c| {
                            c.calculated_expr
                                .as_ref()
                                .map(|expr| (c.name.clone(), expr.clone()))
                        })
                        .collect()
                })
                .unwrap_or_default();
            for (col_name, expr) in calc_cols {
                staged.add_calculated_column(&tbl_name, &col_name, &expr)?;
                updated += 1;
            }
        }
        *self = staged;
        Ok(updated)
    }

    fn can_reach_related(
        &self,
        from_table: &str,
        target_table: &str,
        visited: &mut HashSet<String>,
    ) -> bool {
        let key = from_table.to_ascii_lowercase();
        if !visited.insert(key) {
            return false;
        }
        for rel in &self.relationships {
            if !rel.active || !rel.from_table.eq_ignore_ascii_case(from_table) {
                continue;
            }
            if rel.to_table.eq_ignore_ascii_case(target_table)
                || self.can_reach_related(&rel.to_table, target_table, visited)
            {
                return true;
            }
        }
        false
    }

    /// Returns whether `rel` is currently active taking `USERELATIONSHIP` overrides into account.
    pub fn is_relationship_active(
        rel: &DataModelRelationship,
        overrides: &HashMap<(String, String), (String, String)>,
    ) -> bool {
        let key = (
            rel.from_table.to_ascii_lowercase(),
            rel.to_table.to_ascii_lowercase(),
        );
        if let Some((fc, tc)) = overrides.get(&key) {
            rel.from_column.eq_ignore_ascii_case(fc) && rel.to_column.eq_ignore_ascii_case(tc)
        } else {
            rel.active
        }
    }

    /// Resolves a `RELATED` lookup starting from `(from_table, from_row)` to `target_table[target_col]`.
    pub fn lookup_related_value(
        &self,
        from_table: &str,
        from_row: usize,
        target_table: &str,
        target_col: &str,
    ) -> Result<DataModelValue, GridError> {
        self.lookup_related_value_with_overrides(
            from_table,
            from_row,
            target_table,
            target_col,
            &HashMap::new(),
        )
    }

    /// Resolves a `RELATED` lookup respecting optional `USERELATIONSHIP` overrides.
    pub fn lookup_related_value_with_overrides(
        &self,
        from_table: &str,
        from_row: usize,
        target_table: &str,
        target_col: &str,
        overrides: &HashMap<(String, String), (String, String)>,
    ) -> Result<DataModelValue, GridError> {
        if from_table.eq_ignore_ascii_case(target_table) {
            let tbl = self.table(target_table).ok_or_else(|| {
                GridError::InvalidDataTool(format!("table '{target_table}' not found"))
            })?;
            return Ok(tbl
                .get(from_row, target_col)
                .cloned()
                .unwrap_or(DataModelValue::Blank));
        }
        let Some((dest_tbl, dest_row)) = self.find_related_row_with_overrides(
            from_table,
            from_row,
            target_table,
            &mut HashSet::new(),
            overrides,
        ) else {
            return Ok(DataModelValue::Blank);
        };
        let tbl = self
            .table(&dest_tbl)
            .ok_or_else(|| GridError::InvalidDataTool(format!("table '{dest_tbl}' not found")))?;
        Ok(tbl
            .get(dest_row, target_col)
            .cloned()
            .unwrap_or(DataModelValue::Blank))
    }

    fn find_related_row_with_overrides(
        &self,
        cur_table: &str,
        cur_row: usize,
        target_table: &str,
        visited: &mut HashSet<String>,
        overrides: &HashMap<(String, String), (String, String)>,
    ) -> Option<(String, usize)> {
        let low = cur_table.to_ascii_lowercase();
        if !visited.insert(low) {
            return None;
        }
        let tbl = self.table(cur_table)?;
        for rel in &self.relationships {
            if !Self::is_relationship_active(rel, overrides)
                || !rel.from_table.eq_ignore_ascii_case(cur_table)
            {
                continue;
            }
            let fk_val = tbl.get(cur_row, &rel.from_column)?;
            if fk_val.is_blank() {
                continue;
            }
            let fk_key = fk_val.canonical_key();
            let to_tbl = self.table(&rel.to_table)?;
            let to_ci = to_tbl.column_index(&rel.to_column)?;
            if let Some(parent_row) = to_tbl.columns[to_ci]
                .values
                .iter()
                .position(|pv| pv.canonical_key() == fk_key)
            {
                if rel.to_table.eq_ignore_ascii_case(target_table) {
                    return Some((to_tbl.name.clone(), parent_row));
                }
                if let Some(found) = self.find_related_row_with_overrides(
                    &to_tbl.name,
                    parent_row,
                    target_table,
                    visited,
                    overrides,
                ) {
                    return Some(found);
                }
            }
        }
        None
    }

    pub fn build_filter_context(
        &self,
        filters: &[(String, String, Vec<DataModelValue>)],
    ) -> Result<FilterContext, GridError> {
        self.build_filter_context_with_scope(filters, &[])
    }

    pub fn build_filter_context_with_scope(
        &self,
        filters: &[(String, String, Vec<DataModelValue>)],
        scope_cols: &[(String, String)],
    ) -> Result<FilterContext, GridError> {
        let mut ctx = FilterContext::default();
        for (tbl_name, col_name, vals) in filters {
            let tbl = self.table(tbl_name).ok_or_else(|| {
                GridError::InvalidDataTool(format!("filter table '{tbl_name}' not found"))
            })?;
            let ci = tbl.column_index(col_name).ok_or_else(|| {
                GridError::InvalidDataTool(format!(
                    "filter column '{col_name}' not found in '{}'",
                    tbl.name
                ))
            })?;
            let allowed: HashSet<String> = vals.iter().map(DataModelValue::canonical_key).collect();
            ctx.col_filters
                .entry((
                    tbl.name.to_ascii_lowercase(),
                    tbl.columns[ci].name.to_ascii_lowercase(),
                ))
                .and_modify(|prev| prev.retain(|k| allowed.contains(k)))
                .or_insert(allowed);
        }
        for (tbl_name, col_name) in scope_cols {
            if let Some(tbl) = self.table(tbl_name) {
                if let Some(ci) = tbl.column_index(col_name) {
                    ctx.scope_columns.insert((
                        tbl.name.to_ascii_lowercase(),
                        tbl.columns[ci].name.to_ascii_lowercase(),
                    ));
                    continue;
                }
            }
            ctx.scope_columns.insert((
                tbl_name.trim().to_ascii_lowercase(),
                col_name.trim().to_ascii_lowercase(),
            ));
        }
        Ok(ctx)
    }

    pub fn evaluate_measure(
        &self,
        measure_name: &str,
        filters: &[(String, String, Vec<DataModelValue>)],
    ) -> Result<DataModelValue, GridError> {
        self.evaluate_measure_with_scope(measure_name, filters, &[])
    }

    pub fn evaluate_measure_with_scope(
        &self,
        measure_name: &str,
        filters: &[(String, String, Vec<DataModelValue>)],
        scope_cols: &[(String, String)],
    ) -> Result<DataModelValue, GridError> {
        let m = self.measure(measure_name).ok_or_else(|| {
            GridError::InvalidDataTool(format!("DAX measure '{measure_name}' not found"))
        })?;
        let parsed = parse_dax(&m.expression)?;
        let ctx = self.build_filter_context_with_scope(filters, scope_cols)?;
        let env = DaxEvalEnv::new(self);
        eval_dax_expr(&parsed, &env, &ctx, None, Some(&m.table), 0)
    }

    pub fn evaluate_dax(
        &self,
        expr: &str,
        default_table: Option<&str>,
        filters: &[(String, String, Vec<DataModelValue>)],
    ) -> Result<DataModelValue, GridError> {
        self.evaluate_dax_with_scope(expr, default_table, filters, &[])
    }

    pub fn evaluate_dax_with_scope(
        &self,
        expr: &str,
        default_table: Option<&str>,
        filters: &[(String, String, Vec<DataModelValue>)],
        scope_cols: &[(String, String)],
    ) -> Result<DataModelValue, GridError> {
        let parsed = parse_dax(expr)?;
        let ctx = self.build_filter_context_with_scope(filters, scope_cols)?;
        let env = DaxEvalEnv::new(self);
        eval_dax_expr(&parsed, &env, &ctx, None, default_table, 0)
    }

    pub fn expand_related_field_map(&self, base_table: &str) -> Vec<(String, String, String)> {
        let Some(tbl) = self.table(base_table) else {
            return Vec::new();
        };
        let mut out = Vec::new();
        for col in &tbl.columns {
            out.push((col.name.clone(), tbl.name.clone(), col.name.clone()));
        }
        let mut queue: Vec<String> = vec![tbl.name.clone()];
        let mut seen: HashSet<String> = HashSet::from([tbl.name.to_ascii_lowercase()]);
        while let Some(cur) = queue.pop() {
            for rel in &self.relationships {
                if !rel.active || !rel.from_table.eq_ignore_ascii_case(&cur) {
                    continue;
                }
                let t_low = rel.to_table.to_ascii_lowercase();
                if !seen.insert(t_low) {
                    continue;
                }
                if let Some(dim) = self.table(&rel.to_table) {
                    for col in &dim.columns {
                        out.push((
                            format!("{}[{}]", dim.name, col.name),
                            dim.name.clone(),
                            col.name.clone(),
                        ));
                    }
                    queue.push(dim.name.clone());
                }
            }
        }
        out
    }

    pub fn to_xml_bytes(&self) -> Result<Vec<u8>, GridError> {
        let json = serde_json::to_string(self)
            .map_err(|e| GridError::Ooxml(format!("serialize DataModel: {e}")))?;
        let mut buf = Vec::with_capacity(json.len() + 128);
        {
            let mut w = Writer::new(&mut buf);
            w.write_event(Event::Decl(BytesDecl::new(
                "1.0",
                Some("UTF-8"),
                Some("yes"),
            )))
            .map_err(|e| GridError::Ooxml(format!("DataModel XML decl: {e}")))?;
            w.create_element("HmsDataModel")
                .with_attribute(("version", "1"))
                .with_attribute(("xmlns", "urn:hms-ecell:data-model:v1"))
                .write_inner_content(|w| {
                    w.create_element("Payload")
                        .write_text_content(BytesText::new(&json))?;
                    Ok(())
                })
                .map_err(|e| GridError::Ooxml(format!("DataModel XML write: {e}")))?;
        }
        Ok(buf)
    }

    pub fn from_xml_bytes(bytes: &[u8]) -> Result<Self, GridError> {
        let mut reader = quick_xml::Reader::from_reader(bytes);
        reader.config_mut().trim_text(false);
        let mut buf = Vec::new();
        let mut in_payload = false;
        let mut payload = String::new();
        loop {
            buf.clear();
            match reader.read_event_into(&mut buf) {
                Ok(Event::Start(e)) if e.name().local_name().as_ref() == "Payload" => {
                    in_payload = true;
                }
                Ok(Event::End(e)) if e.name().local_name().as_ref() == "Payload" => {
                    in_payload = false;
                }
                Ok(ev @ (Event::Text(_) | Event::CData(_) | Event::GeneralRef(_)))
                    if in_payload =>
                {
                    crate::ooxml::push_xml_text_or_ref(&mut payload, &ev)?;
                }
                Ok(Event::Eof) => break,
                Ok(_) => {}
                Err(e) => {
                    return Err(GridError::Ooxml(format!("DataModel XML parse: {e}")));
                }
            }
        }
        if payload.trim().is_empty() {
            return Ok(Self::default());
        }
        serde_json::from_str(&payload)
            .map_err(|e| GridError::Ooxml(format!("deserialize DataModel: {e}")))
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn recalculate_calculated_columns_updates_related_values_after_dimension_refresh() {
        let mut dm = DataModel::default();
        dm.upsert_table(
            DataModelTable::new(
                "DimProd",
                vec!["ProdId".into(), "Cost".into()],
                vec![vec![
                    DataModelValue::Text("P1".into()),
                    DataModelValue::Number(10.0),
                ]],
                None,
                None,
            )
            .expect("dim table"),
        )
        .expect("upsert dim");
        dm.upsert_table(
            DataModelTable::new(
                "FactSales",
                vec!["ProdId".into(), "Qty".into()],
                vec![vec![
                    DataModelValue::Text("P1".into()),
                    DataModelValue::Number(4.0),
                ]],
                None,
                None,
            )
            .expect("fact table"),
        )
        .expect("upsert fact");
        dm.add_relationship(DataModelRelationship {
            from_table: "FactSales".into(),
            from_column: "ProdId".into(),
            to_table: "DimProd".into(),
            to_column: "ProdId".into(),
            active: true,
        })
        .expect("add rel");
        dm.add_calculated_column(
            "FactSales",
            "TotalCost",
            "FactSales[Qty] * RELATED(DimProd[Cost])",
        )
        .expect("calc col");
        assert_eq!(
            dm.evaluate_dax("SUM(FactSales[TotalCost])", None, &[])
                .expect("eval initial")
                .as_f64(),
            Some(40.0)
        );

        // Update dimension cost without recreating FactSales
        dm.upsert_table(
            DataModelTable::new(
                "DimProd",
                vec!["ProdId".into(), "Cost".into()],
                vec![vec![
                    DataModelValue::Text("P1".into()),
                    DataModelValue::Number(25.0),
                ]],
                None,
                None,
            )
            .expect("dim update"),
        )
        .expect("upsert updated dim");

        let recalc_cnt = dm
            .recalculate_calculated_columns()
            .expect("recalc calculated columns");
        assert_eq!(recalc_cnt, 1);
        assert_eq!(
            dm.evaluate_dax("SUM(FactSales[TotalCost])", None, &[])
                .expect("eval updated")
                .as_f64(),
            Some(100.0)
        );

        // Modify DimProd cost -> TotalCost would become 200.0 if committed, then inject syntax-invalid
        // calculated column AFTER it and confirm rollback keeps TotalCost intact at 100.0.
        dm.upsert_table(
            DataModelTable::new(
                "DimProd",
                vec!["ProdId".into(), "Cost".into()],
                vec![vec![
                    DataModelValue::Text("P1".into()),
                    DataModelValue::Number(50.0),
                ]],
                None,
                None,
            )
            .expect("dim update 2"),
        )
        .expect("upsert updated dim 2");
        dm.tables[1].columns.push(DataModelColumn {
            name: "BrokenCol".into(),
            values: vec![DataModelValue::Blank],
            calculated_expr: Some("1 + (".into()),
        });
        assert!(dm.recalculate_calculated_columns().is_err());
        assert_eq!(
            dm.evaluate_dax("SUM(FactSales[TotalCost])", None, &[])
                .expect("still intact after rollback")
                .as_f64(),
            Some(100.0)
        );
    }
}
