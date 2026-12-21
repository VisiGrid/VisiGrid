use std::cell::RefCell;
use std::collections::{BTreeSet, HashMap, HashSet};
use std::sync::Arc;

use serde::{Deserialize, Serialize};

use super::cell::{Alignment, Cell, CellRef, ValueRef, CellBorder, CellFormat, CellStyle, CellValue, NumberFormat, SpillError, SpillInfo, TextOverflow, VerticalAlignment, max_border};
use super::formula::eval::{self, Array2D, CellLookup, EvalResult, LookupWithContext, Value};
use super::formula::parser::{bind_expr_same_sheet, Expr as ExprAst};
use super::validation::ValidationStore;
use super::number_locale::NumberLocale;

// Thread-local set to track cells currently being evaluated (for cycle detection)
thread_local! {
    static EVALUATING: RefCell<HashSet<(usize, usize)>> = RefCell::new(HashSet::new());
}

// =============================================================================
// SheetId - Stable identity for sheets (never changes, never reused)
// =============================================================================

/// A stable, unique identifier for a sheet.
///
/// SheetId is distinct from sheet index (position in the tab bar):
/// - SheetId: Identity - never changes for a sheet's lifetime, never reused after deletion
/// - Index: Position - changes when sheets are reordered, inserted, or deleted
///
/// Use SheetId for:
/// - Cross-sheet formula references
/// - Dependency tracking
/// - Named range targets
///
/// Use index for:
/// - UI tab order
/// - Active sheet selection
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, Serialize, Deserialize)]
pub struct SheetId(pub u64);

impl SheetId {
    /// Create a new SheetId from a raw value (used during deserialization)
    pub fn from_raw(id: u64) -> Self {
        Self(id)
    }

    /// Get the raw u64 value (used during serialization)
    pub fn raw(&self) -> u64 {
        self.0
    }
}

impl std::fmt::Display for SheetId {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        write!(f, "SheetId({})", self.0)
    }
}

// =============================================================================
// SheetRef - Sheet reference in formulas (resolved form)
// =============================================================================

/// A resolved sheet reference in a formula.
///
/// This is the form stored in the AST after binding/resolution.
/// Parser produces `UnboundSheetRef`, which is then resolved to `SheetRef`.
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum SheetRef {
    /// Reference to the current/local sheet (no sheet prefix in formula)
    Current,
    /// Reference to a specific sheet by its stable ID
    Id(SheetId),
    /// Reference to a deleted sheet - shows as #REF! during evaluation
    RefError {
        /// The ID of the deleted sheet (for debugging/logging)
        id: SheetId,
        /// The sheet name at the time of deletion (for display)
        last_known_name: String,
    },
}

impl SheetRef {
    /// Check if this is a reference error (deleted sheet)
    pub fn is_error(&self) -> bool {
        matches!(self, SheetRef::RefError { .. })
    }

    /// Get the SheetId if this is a valid reference
    pub fn sheet_id(&self) -> Option<SheetId> {
        match self {
            SheetRef::Id(id) => Some(*id),
            _ => None,
        }
    }
}

// =============================================================================
// UnboundSheetRef - Sheet reference before resolution
// =============================================================================

/// An unresolved sheet reference from the parser.
///
/// Parser produces this form; it must be resolved to `SheetRef` before evaluation.
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum UnboundSheetRef {
    /// Reference to the current/local sheet (no sheet prefix in formula)
    Current,
    /// Reference to a sheet by name (needs resolution to SheetId)
    Named(String),
}

impl UnboundSheetRef {
    /// Create a reference to the current sheet
    pub fn current() -> Self {
        UnboundSheetRef::Current
    }

    /// Create a reference to a named sheet
    pub fn named(name: impl Into<String>) -> Self {
        UnboundSheetRef::Named(name.into())
    }
}

// =============================================================================
// Sheet Name Normalization
// =============================================================================

/// Normalize a sheet name for case-insensitive comparison.
///
/// Rules:
/// - Trim leading/trailing whitespace
/// - Convert to ASCII lowercase (MVP: ASCII only, documented limitation)
///
/// Future: Could use Unicode casefold for full international support.
pub fn normalize_sheet_name(name: &str) -> String {
    name.trim().to_ascii_lowercase()
}

/// Check if a parsed formula AST contains any cross-sheet references.
fn has_cross_sheet_refs(expr: &ExprAst<UnboundSheetRef>) -> bool {
    match expr {
        ExprAst::CellRef { sheet: UnboundSheetRef::Named(_), .. } => true,
        ExprAst::Range { sheet: UnboundSheetRef::Named(_), .. } => true,
        ExprAst::WholeRange { sheet: UnboundSheetRef::Named(_), .. } => true,
        ExprAst::Function { args, .. } => args.iter().any(has_cross_sheet_refs),
        ExprAst::BinaryOp { left, right, .. } => {
            has_cross_sheet_refs(left) || has_cross_sheet_refs(right)
        }
        _ => false,
    }
}

/// Check if a sheet name is valid.
///
/// Rules:
/// - Cannot be empty after trimming
/// - (Future: could add more restrictions)
pub fn is_valid_sheet_name(name: &str) -> bool {
    !name.trim().is_empty()
}

// =============================================================================
// MergedRegion
// =============================================================================

/// A rectangular merged cell region in a sheet.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct MergedRegion {
    /// Top-left corner (row, col)
    pub start: (usize, usize),
    /// Bottom-right corner (row, col)
    pub end: (usize, usize),
}

impl MergedRegion {
    pub fn new(start_row: usize, start_col: usize, end_row: usize, end_col: usize) -> Self {
        Self {
            start: (start_row, start_col),
            end: (end_row, end_col),
        }
    }

    /// Number of rows spanned
    pub fn rows(&self) -> usize {
        self.end.0 - self.start.0 + 1
    }

    /// Number of columns spanned
    pub fn cols(&self) -> usize {
        self.end.1 - self.start.1 + 1
    }

    /// Whether (row, col) is inside this region
    pub fn contains(&self, row: usize, col: usize) -> bool {
        row >= self.start.0 && row <= self.end.0 && col >= self.start.1 && col <= self.end.1
    }

    /// The top-left (origin) cell
    pub fn top_left(&self) -> (usize, usize) {
        self.start
    }

    /// A degenerate merge spans only 1 cell (1×1) — should be removed
    pub fn is_degenerate(&self) -> bool {
        self.rows() <= 1 && self.cols() <= 1
    }

    /// Total number of cells in the region
    pub fn cell_count(&self) -> usize {
        self.rows() * self.cols()
    }

    /// Whether this merge overlaps a viewport defined by scroll position + visible extent.
    /// Used by the render layer to filter which merges need overlay elements.
    pub fn overlaps_viewport(
        &self,
        scroll_row: usize,
        scroll_col: usize,
        visible_rows: usize,
        visible_cols: usize,
    ) -> bool {
        let max_row = scroll_row + visible_rows;
        let max_col = scroll_col + visible_cols;
        // Overlap iff neither axis is entirely outside
        self.end.0 >= scroll_row && self.start.0 < max_row
            && self.end.1 >= scroll_col && self.start.1 < max_col
    }

    /// Compute the pixel rect of a merge overlay relative to the scroll position.
    ///
    /// Pure geometry — takes closures for col/row dimensions so it's testable
    /// without any UI framework dependency.
    ///
    /// Returns (x, y, width, height) where:
    /// - x = sum of col widths from scroll_col to merge.start_col
    /// - y = sum of row heights from scroll_row to merge.start_row
    /// - width = sum of col widths across the merge span
    /// - height = sum of row heights across the merge span
    pub fn pixel_rect(
        &self,
        scroll_row: usize,
        scroll_col: usize,
        col_width: impl Fn(usize) -> f32,
        row_height: impl Fn(usize) -> f32,
    ) -> (f32, f32, f32, f32) {
        // Keep the original origin even when it is outside this viewport.
        // Clamping it to zero repeats text and stretches the visible merge
        // when a merge crosses a frozen pane or scrolls partially offscreen.
        let x: f32 = if self.start.1 >= scroll_col {
            (scroll_col..self.start.1).map(&col_width).sum()
        } else {
            -(self.start.1..scroll_col).map(&col_width).sum::<f32>()
        };
        let y: f32 = if self.start.0 >= scroll_row {
            (scroll_row..self.start.0).map(&row_height).sum()
        } else {
            -(self.start.0..scroll_row).map(&row_height).sum::<f32>()
        };
        let w: f32 = (self.start.1..=self.end.1).map(col_width).sum();
        let h: f32 = (self.start.0..=self.end.0).map(row_height).sum();
        (x, y, w, h)
    }
}

// =============================================================================
// Sheet
// =============================================================================

/// Rows in a sheet: the grid the desktop app shows, the bound imports clamp or
/// refuse at, the limit on session and paste writes, and the extent whole-column
/// references like `A:A` cover.
///
/// This is the only definition. Copies drifted once: four desktop modules
/// carried 1,000,000 x 16,384 while the grid was 65,536 x 256, so Go To, paste
/// and formula-mode arrowing reached cells the grid could not show.
///
/// Excel's size, and since 0.35.0 ours. The old 65,536 x 256 was Excel 2003's,
/// and it turned away real files: a Parquet or CSV export with more than 65,536
/// rows was refused outright, and an xlsx wider than column IV lost everything
/// past it. Cells are stored sparsely, so an empty grid of any size costs
/// nothing; what the size does bound is imports, session writes and A:A.
pub const NUM_ROWS: usize = 1_048_576;
/// Columns in a sheet. See [`NUM_ROWS`].
pub const NUM_COLS: usize = 16_384;

/// The computed value of every member of a reference cycle.
const CYCLE_ERROR: &str = "#CYCLE!";

/// The cell map's key: two u32 rather than two usize.
///
/// The grid is 1,048,576 x 16,384, so neither coordinate can approach u32, and
/// the map holds one entry per populated cell — 8 bytes of key instead of 16 is
/// the difference between a 1M-row import fitting in memory and not. Public
/// APIs still speak usize; this is the storage shape.
#[derive(Debug, Clone)]
pub struct CanonicalContentProtection {
    pub source: std::sync::Arc<String>,
    pub sheet_ids: Vec<SheetId>,
    pub fingerprint: [u8; 32],
    pub layout: String,
    pub incomplete_bands: bool,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct Sheet {
    /// Stable identity - never changes, never reused after deletion
    pub id: SheetId,
    /// Display name (can be changed via rename)
    pub name: String,
    /// Normalized name for case-insensitive lookup (trimmed + lowercased)
    #[serde(default)]
    pub name_key: String,
    /// Cell storage. Private on purpose: everything outside this file reads
    /// through `CellRef` (`cells_iter`, `get_cell_opt`) so the representation
    /// can change without its readers changing (#18).
    cells: crate::store::CellStore,
    /// Distinct formats in this sheet, so cells that look alike share one
    /// allocation instead of carrying 112 bytes each. Rebuilt on load; never
    /// serialized.
    #[serde(skip)]
    format_pool: HashSet<Arc<CellFormat>>,
    pub rows: usize,
    pub cols: usize,
    /// Spilled values from array formulas: (row, col) -> Value
    #[serde(skip)]
    spill_values: HashMap<(usize, usize), Value>,
    /// Occupancy dependencies are separate from formula value dependencies:
    /// an obstruction can itself refer to its blocked parent without a cycle.
    #[serde(skip)]
    blocked_spills: HashMap<(usize, usize), HashSet<(usize, usize)>>,
    /// Authored writes (including undo) can replace derived receivers. Retry
    /// those parents without treating occupancy as a formula dependency.
    #[serde(skip)]
    edited_spill_parents: HashSet<(usize, usize)>,
    #[serde(skip)]
    retired_spill_cells: HashSet<(usize, usize)>,
    /// Cells whose value was kept because this build could not recompute the
    /// formula — a custom function it has no definition for.
    ///
    /// Recorded so it can be reported rather than restored silently: the value
    /// was computed elsewhere and its inputs may have moved since, so a
    /// consumer needs to know it does not follow from the cells around it.
    #[serde(skip)]
    pub kept_uncomputable: std::collections::HashSet<(usize, usize)>,

    /// Arrays produced during an ordered recompute, awaiting placement.
    ///
    /// Spilling cannot happen while cells are being evaluated: evaluation holds
    /// the sheet immutably, and more importantly a spill must not be placed
    /// until every value it might collide with exists. Recorded here, applied
    /// once the pass is done.
    #[serde(skip)]
    pending_spills: RefCell<Vec<(usize, usize, crate::formula::eval::Array2D)>>,
    /// Anchors currently showing #SPILL!, with the extent they were refused
    /// (rows, cols). A write inside that extent can move the obstruction, so
    /// the workbook re-evaluates the anchor; without this a cleared blocker
    /// left the anchor #SPILL! until a full recalc. Runtime state, rebuilt by
    /// placement; stale entries (the cell is no longer blocked) are ignored.
    #[serde(skip)]
    blocked_spill_extents: HashMap<(usize, usize), (usize, usize)>,
    /// Data validation rules for cells
    #[serde(default)]
    pub validations: ValidationStore,
    /// Conditional formatting rules
    #[serde(default)]
    pub cond_formats: super::cond_format::CondFormatStore,
    /// Column widths, row heights, hidden and frozen lines (replicated in
    /// collaboration; moves with structural edits).
    #[serde(default)]
    pub layout: crate::layout::LineLayout,
    /// Merged cell regions
    #[serde(default)]
    pub merged_regions: Vec<MergedRegion>,
    /// Tab colour as RGBA, None for the theme default. Purely presentational,
    /// but users colour-code tabs to mean something (red = don't touch,
    /// green = reconciled), so losing it on import loses information.
    #[serde(default)]
    pub tab_color: Option<[u8; 4]>,
    /// Sparse defaults for cells not explicitly formatted. Row styles win over columns.
    #[serde(default)]
    pub row_formats: HashMap<usize, CellFormat>,
    #[serde(default)]
    pub col_formats: HashMap<usize, CellFormat>,
    /// Initial/saved freeze configuration (rows, columns).
    #[serde(default)]
    pub frozen_panes: (usize, usize),
    /// Per-sheet print presentation, excluded from semantic fingerprints.
    #[serde(default)]
    pub print_setup: crate::print_setup::PrintSetup,
    /// Pivot tables whose output this sheet shows. Each owns its output
    /// rectangle: ordinary value writes inside it are refused here, at the
    /// engine boundary, whatever the caller (typing, paste, fill, scripts,
    /// plans, undo of unrelated edits). Only the pivot writer changes them.
    #[serde(default)]
    pub pivots: Vec<crate::pivot::PivotTable>,
    /// Editable Tables. Mutation goes through workbook-level schema commits.
    #[serde(default)]
    pub(crate) data_tables: Vec<crate::table::DataTable>,
    /// Saved Table view intent. Hosts rebuild projections after calculation;
    /// storing this does not install a display mapping or mutation guard.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub(crate) table_view_spec: Option<crate::table_view::TableViewSpec>,
    /// Canonical worksheet rows hidden manually, independent of filter masks.
    /// Native/full-JSON use their existing layout fields for persistence.
    #[serde(default, skip_serializing_if = "BTreeSet::is_empty")]
    pub(crate) manual_hidden_rows: BTreeSet<usize>,
    /// Cells recovered without their Table definitions. Never save this view.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub read_only_reason: Option<String>,
    /// Original canonical document retained when this build cannot represent
    /// all its content. Never serialize this recursively into engine state.
    #[serde(skip)]
    pub canonical_content_protection: Option<CanonicalContentProtection>,
    #[serde(skip)]
    pub canonical_wire_identity: bool,
    #[serde(default)]
    pub(crate) table_id_high_water: u64,
    #[serde(default)]
    pub(crate) table_column_allocators: std::collections::BTreeMap<u64, u64>,
    /// Bumped on every accepted value write. Pivots compare it with the
    /// generation recorded at refresh to know their source may have changed.
    #[serde(skip)]
    edit_generation: u64,
    /// Fast lookup: (row, col) → index into merged_regions
    #[serde(skip)]
    merge_index: HashMap<(usize, usize), usize>,
    /// Conservative flag: true once any cell has had a non-None border set.
    /// Never cleared (except by `scan_border_flag()`). Used by the renderer
    /// to skip border computation on sheets that have never had borders.
    #[serde(skip)]
    pub has_any_borders: bool,
}

impl CellLookup for Sheet {
    fn subtotal_skip_cell(&self, sheet: &SheetRef, row: usize, col: usize, ignore_hidden: bool) -> bool {
        if !matches!(sheet, SheetRef::Current) && *sheet != SheetRef::Id(self.id) { return false; }
        self.subtotal_excluded(row, col, ignore_hidden)
    }

    fn is_table_name(&self, name: &str) -> bool { self.tables().iter().any(|t| t.name.eq_ignore_ascii_case(name)) }
    fn resolve_table_reference(&self, reference: &crate::formula::structured::StructuredReference, cell: Option<(usize, usize)>) -> crate::formula::parser::BoundExpr {
        let target = match &reference.table {
            Some(name) => self.tables().iter().find(|t| t.name.eq_ignore_ascii_case(name)),
            None => cell.and_then(|(row,col)| self.table_at(row,col)),
        };
        match target {
            Some(table) => {
                use crate::formula::parser::Expr;
                let mut resolved = crate::formula::structured::resolve_region(table, self.id, self.id, cell, reference);
                // A standalone Sheet lookup has no cross-sheet ID registry.
                match &mut resolved {
                    Expr::CellRef { sheet, .. } | Expr::Range { sheet, .. } => *sheet = SheetRef::Current,
                    _ => {}
                }
                resolved
            }
            None => crate::formula::parser::Expr::ReferenceError(if reference.table.is_some() { "#NAME? Unknown table" } else { "#VALUE! Structured reference requires a table context" }.into()),
        }
    }

    fn data_bounds(&self, sheet: &SheetRef) -> (usize, usize) {
        match sheet { SheetRef::Current => self.data_bounds(), _ => (0, 0) }
    }

    /// The value with its type, rather than its text.
    ///
    /// get_computed_value already returns a typed Value and handles spill
    /// receivers, so this is the type the sheet actually holds — a text cell
    /// containing "102" stays text here, where get_text would render it
    /// indistinguishable from the number.
    fn get_typed(&self, row: usize, col: usize) -> crate::formula::eval::Value {
        self.get_computed_value(row, col)
    }


    fn get_value(&self, row: usize, col: usize) -> f64 {
        // Check for circular reference
        let is_cycle = EVALUATING.with(|eval| {
            let set = eval.borrow();
            set.contains(&(row, col))
        });
        if is_cycle {
            return 0.0; // Circular reference - return 0
        }

        // CRITICAL: Check spill_values first for receiver cells
        // This enables formulas like =B2 to work when B2 is a spill receiver
        if let Some(spill_value) = self.spill_values.get(&(row, col)) {
            return spill_value.to_number().unwrap_or(0.0);
        }

        match self.cells.get(row, col) {
            Some(cell) => match cell.value() {
                ValueRef::Empty => 0.0,
                ValueRef::Number(n) => n,
                ValueRef::Text(s) => crate::cell::parse_finite(s).unwrap_or(0.0),
                ValueRef::Formula { ast: Some(_), .. } => {
                    // Cache-only: never evaluate on cache miss.
                    // Topo recalc populates the cache; miss means not yet computed.
                    self.cells.with_computed(row, col, |v| {
                        v.map(|v| v.to_number().unwrap_or(0.0)).unwrap_or(0.0)
                    })
                }
                ValueRef::Formula { ast: None, .. } => 0.0,
            },
            None => 0.0,
        }
    }

    fn get_text(&self, row: usize, col: usize) -> String {
        // Check for circular reference
        let is_cycle = EVALUATING.with(|eval| {
            let set = eval.borrow();
            set.contains(&(row, col))
        });
        if is_cycle {
            return "#CIRC!".to_string(); // Circular reference error
        }

        // CRITICAL: Check spill_values first for receiver cells
        if let Some(spill_value) = self.spill_values.get(&(row, col)) {
            return spill_value.to_text();
        }

        match self.cells.get(row, col) {
            Some(cell) => match cell.value() {
                ValueRef::Empty => String::new(),
                ValueRef::Text(s) => s.to_string(),
                ValueRef::Number(n) => {
                    if n.fract() == 0.0 {
                        format!("{}", n as i64)
                    } else {
                        format!("{}", n)
                    }
                }
                ValueRef::Formula { ast: Some(_), .. } => {
                    // Cache-only: never evaluate on cache miss.
                    // Topo recalc populates the cache; miss means not yet computed.
                    self.cells.with_computed(row, col, |v| v.map(|v| v.to_text()).unwrap_or_default())
                }
                ValueRef::Formula { ast: None, .. } => String::new(),
            },
            None => String::new(),
        }
    }

    fn checked_numbers_in_range(
        &self, sheet: &SheetRef, start_row: usize, start_col: usize,
        end_row: usize, end_col: usize, out: &mut Vec<f64>,
    ) -> Result<(), String> {
        match sheet {
            SheetRef::Current => self.checked_numbers_in(start_row, start_col, end_row, end_col, out),
            _ => Err("#REF!".to_string()),
        }
    }

    fn numbers_in_range(
        &self,
        sheet: &SheetRef,
        start_row: usize,
        start_col: usize,
        end_row: usize,
        end_col: usize,
        out: &mut Vec<f64>,
    ) -> Result<(), String> {
        match sheet {
            SheetRef::Current => {
                self.numbers_in(start_row, start_col, end_row, end_col, out);
                Ok(())
            }
            SheetRef::RefError { .. } => Err("#REF!".to_string()),
            // A bare sheet cannot see other sheets: their text reads "#REF!",
            // which contributes nothing.
            SheetRef::Id(_) => Ok(()),
        }
    }

    fn debug_context(&self) -> String {
        format!(
            "Sheet(name=\"{}\", ptr={:p}, cache_len={})",
            self.name, self as *const Sheet, self.computed_cache_len()
        )
    }

    fn get_merge_start(&self, row: usize, col: usize) -> Option<(usize, usize)> {
        self.get_merge(row, col).map(|m| m.start)
    }

    fn get_cell_value(&self, row: usize, col: usize) -> Value {
        self.get_computed_value(row, col)
    }
}

impl Sheet {
    pub(crate) fn exceptional_reference_sources(&self) -> Vec<(usize, usize)> {
        if self.cells.has_unparsed_formulas() {
            self.cells_iter().filter(|(_, c)| c.frozen_formula().is_some() || matches!(c.value(), ValueRef::Formula { ast: None, .. })).map(|(p, _)| p).collect()
        } else { self.cells.frozen_positions().collect() }
    }

    /// Create a new sheet with the given dimensions and a unique ID
    /// Number of cells actually stored (non-empty or formatted), not the grid size.
    pub fn populated_cell_count(&self) -> usize {
        self.cells.len()
    }

    /// Make room for about `additional` more cells up front. An importer that
    /// knows roughly how many cells are coming avoids the table doubling
    /// mid-load, when the old and new tables are both alive (#18).
    pub fn reserve_cells(&mut self, additional: usize) {
        self.cells.reserve(additional);
    }

    pub fn new(id: SheetId, rows: usize, cols: usize) -> Self {
        let name = String::from("Sheet1");
        let name_key = normalize_sheet_name(&name);
        Self {
            id,
            name,
            name_key,
            cells: crate::store::CellStore::default(),
            format_pool: HashSet::new(),
            rows,
            cols,
            spill_values: HashMap::new(),
            blocked_spills: HashMap::new(),
            edited_spill_parents: HashSet::new(),
            retired_spill_cells: HashSet::new(),
            kept_uncomputable: std::collections::HashSet::new(),
            pending_spills: RefCell::new(Vec::new()),
            blocked_spill_extents: HashMap::new(),
            validations: ValidationStore::new(),
            cond_formats: super::cond_format::CondFormatStore::new(),
            tab_color: None,
            row_formats: HashMap::new(),
            col_formats: HashMap::new(),
            frozen_panes: (0, 0),
            print_setup: Default::default(),
            merged_regions: Vec::new(),
            pivots: Vec::new(),
            data_tables: Vec::new(),
            table_view_spec: None,
            manual_hidden_rows: BTreeSet::new(),
            read_only_reason: None,
            canonical_content_protection: None,
            canonical_wire_identity: false,
            table_id_high_water: 0,
            table_column_allocators: Default::default(),
            edit_generation: 0,
            merge_index: HashMap::new(),
            layout: crate::layout::LineLayout::default(),
            has_any_borders: false,
        }
    }

    /// Create a new sheet with the given dimensions, ID, and name
    pub fn new_with_name(id: SheetId, rows: usize, cols: usize, name: &str) -> Self {
        let name = name.trim().to_string();
        let name_key = normalize_sheet_name(&name);
        Self {
            id,
            name,
            name_key,
            cells: crate::store::CellStore::default(),
            format_pool: HashSet::new(),
            rows,
            cols,
            spill_values: HashMap::new(),
            blocked_spills: HashMap::new(),
            edited_spill_parents: HashSet::new(),
            retired_spill_cells: HashSet::new(),
            kept_uncomputable: std::collections::HashSet::new(),
            pending_spills: RefCell::new(Vec::new()),
            blocked_spill_extents: HashMap::new(),
            validations: ValidationStore::new(),
            cond_formats: super::cond_format::CondFormatStore::new(),
            tab_color: None,
            row_formats: HashMap::new(),
            col_formats: HashMap::new(),
            frozen_panes: (0, 0),
            print_setup: Default::default(),
            merged_regions: Vec::new(),
            pivots: Vec::new(),
            data_tables: Vec::new(),
            table_view_spec: None,
            manual_hidden_rows: BTreeSet::new(),
            read_only_reason: None,
            canonical_content_protection: None,
            canonical_wire_identity: false,
            table_id_high_water: 0,
            table_column_allocators: Default::default(),
            edit_generation: 0,
            merge_index: HashMap::new(),
            layout: crate::layout::LineLayout::default(),
            has_any_borders: false,
        }
    }

    /// Cache a computed Value for a formula cell.
    /// Called ONLY during topological recalc (workbook.evaluate_cell).
    /// Getters read from this cache but never write to it.
    ///
    /// Results live with their formulas in the cell store (#18 phase 2), so
    /// a value cached where there is no formula is dropped: every reader
    /// consults results only for formula cells.
    pub fn cache_computed(&self, row: usize, col: usize, value: Value) {
        self.cells.set_computed(row, col, value);
    }

    /// Get the number of entries in the computed cache (for diagnostics).
    pub fn computed_cache_len(&self) -> usize {
        self.cells.computed_count()
    }

    /// Clear the computed value cache (before a new recalc pass).
    pub fn clear_computed_cache(&self) {
        self.cells.clear_all_computed();
    }

    /// Clear a single entry from the computed cache (for incremental recalc).
    pub fn clear_cached(&self, row: usize, col: usize) {
        self.cells.clear_computed(row, col);
    }

    /// Get a cached computed value (for iterative calculation snapshot).
    pub fn get_cached_value(&self, row: usize, col: usize) -> Option<Value> {
        self.cells.with_computed(row, col, |v| v.cloned())
    }

    /// The pivot table whose owned output contains this cell, if any.
    pub fn pivot_at(&self, row: usize, col: usize) -> Option<&crate::pivot::PivotTable> {
        self.pivots.iter().find(|p| p.contains(row, col))
    }

    /// Is this cell inside a pivot table's owned output?
    #[inline]
    pub fn is_pivot_owned(&self, row: usize, col: usize) -> bool {
        !self.pivots.is_empty() && self.pivots.iter().any(|p| p.contains(row, col))
    }

    /// The first pivot whose owned output intersects the rectangle (inclusive).
    pub fn pivot_in_rect(&self, r0: usize, c0: usize, r1: usize, c1: usize) -> Option<&crate::pivot::PivotTable> {
        self.pivots.iter().find(|p| p.intersects(r0, c0, r1, c1))
    }

    /// Counter of accepted value writes on this sheet (runtime only).
    pub fn edit_generation(&self) -> u64 {
        self.edit_generation
    }

    /// Guard for ordinary value writes: refuse inside a pivot's output, and
    /// count the write otherwise.
    #[inline]
    fn accept_value_write(&mut self, row: usize, col: usize) -> bool {
        if self.is_pivot_owned(row, col) || self.table_at(row, col).is_some_and(|t| row == t.range.start_row || t.totals_row() == Some(row)) {
            return false;
        }
        self.edit_generation = self.edit_generation.wrapping_add(1);
        true
    }

    pub fn tables(&self) -> &[crate::table::DataTable] { &self.data_tables }

    /// Includes the legacy copy retained in totals metadata for old files.
    pub fn manual_hidden_rows(&self) -> BTreeSet<usize> {
        self.manual_hidden_rows.iter().copied().chain(self.tables().iter()
            .filter_map(|t| t.totals.as_ref()).flat_map(|t| t.hidden_rows.iter().copied())).collect()
    }

    /// Import/host synchronization. Callers recalculate the workbook after a
    /// change; live edits use Workbook::prepare_table_row_visibility for history.
    pub fn set_manual_hidden_rows(&mut self, hidden: BTreeSet<usize>) -> Result<(), String> {
        if let Some(reason) = &self.read_only_reason { return Err(format!("Read-only recovery: {reason}")); }
        if hidden.iter().any(|row| *row >= NUM_ROWS) {
            return Err("Hidden rows exceed the worksheet boundary.".into());
        }
        let legacy: BTreeSet<_> = hidden.iter().copied().filter(|row| *row < self.rows).collect();
        if self.manual_hidden_rows == hidden && self.tables().iter().all(|t| t.totals.as_ref().is_none_or(|t| t.hidden_rows == legacy)) {
            return Ok(());
        }
        let values_changed = self.manual_hidden_rows() != hidden;
        for table in &mut self.data_tables {
            if let Some(totals) = &mut table.totals { totals.hidden_rows = legacy.clone(); }
        }
        self.manual_hidden_rows = hidden;
        self.mark_table_changed();
        if values_changed { self.clear_computed_cache(); }
        Ok(())
    }

    pub fn has_table_history(&self) -> bool { self.table_id_high_water > 0 || !self.data_tables.is_empty() }

    pub(crate) fn subtotal_excluded(&self, row: usize, col: usize, ignore_hidden: bool) -> bool {
        if ignore_hidden && (self.manual_hidden_rows.contains(&row) || self.tables().iter().any(|t| t.totals.as_ref().is_some_and(|t| t.hidden_rows.contains(&row)))) { return true; }
        if self.get_cell_opt(row, col).is_some_and(|cell| {
            matches!(cell.value(), crate::cell::ValueRef::Formula { ast: Some(ast), .. }
                if crate::formula::eval_subtotal::contains_subtotal(ast))
        }) { return true; }
        let Some(spec) = self.table_view_spec() else { return false; };
        let Some(table) = self.tables().iter().find(|t| t.id == spec.table) else { return false; };
        if row <= table.range.start_row || row > table.range.end_row { return false; }
        spec.filters.iter().any(|f| {
            table.columns.iter().position(|c| c.id == f.column).is_some_and(|offset| {
                !f.criteria.passes(&crate::filter::FilterKey::from_value(
                    &self.get_computed_value(row, table.range.start_col + offset)))
            })
        })
    }

    pub fn table_at(&self, row: usize, col: usize) -> Option<&crate::table::DataTable> {
        self.data_tables.iter().find(|t| t.full_range().contains(row, col))
    }

    pub fn table_header_at(&self, row: usize, col: usize) -> Option<&crate::table::DataTable> {
        self.data_tables.iter().find(|t| t.range.start_row == row && t.range.contains(row, col))
    }

    /// Shared preflight for hosts. Low-level void setters additionally refuse
    /// these writes; callers use this to reject an entire batch with a reason.
    pub fn table_value_write_error(&self, row: usize, col: usize) -> Option<String> {
        if let Some(t) = self.tables().iter().find(|t| t.totals_row() == Some(row) && t.full_range().contains(row, col)) {
            return Some(format!("{} has a protected totals row. Use the Table’s Edit total control to change its function, label or formula.", t.name));
        }
        self.table_header_at(row, col).map(|t| format!(
            "'{}' has a protected table header; use the table column rename operation.", t.name
        ))
    }

    /// Derived from authoritative cell contents, so clear/paste/undo and load
    /// cannot leave a second exception registry out of sync.
    pub fn is_calculated_exception(&self, row: usize, col: usize) -> bool {
        let Some(table) = self.table_at(row, col) else { return false; };
        if row == table.range.start_row || table.totals_row() == Some(row) { return false; }
        let Some(expected) = table.formula_at(row, col) else { return false; };
        let actual = self.get_raw(row, col);
        actual != expected && !(actual.starts_with('=')
            && crate::formula::parser::parse(&actual).ok() == crate::formula::parser::parse(&expected).ok())
    }

    pub fn table_structural_error(&self, is_row: bool, at: usize, count: usize, delete: bool) -> Option<String> {
        if count == 0 { return None; }
        let Some(end) = at.checked_add(count) else { return Some("Structural edit overflows the sheet bounds.".into()); };
        if is_row && !delete && self.manual_hidden_rows.last().is_some_and(|row| *row >= at && row.checked_add(count).is_none_or(|r| r >= NUM_ROWS)) {
            return Some("This would push manually hidden rows past the worksheet boundary.".into());
        }
        for t in self.tables() {
            let (start, last) = if is_row { (t.range.start_row, t.range.end_row) }
                else { (t.range.start_col, t.range.end_col) };
            if delete && at <= last && end > start && (if is_row { at <= start } else { at <= start && end > last }) {
                return Some(format!("This would remove {}'s schema. Resize or remove the Table first.", t.name));
            }
            if !delete {
                let limit = if is_row { self.rows } else { self.cols };
                let edge = if is_row { t.full_range().end_row.max(t.totals.as_ref()
                    .and_then(|totals| totals.hidden_rows.last().copied()).unwrap_or(0)) } else { last };
                if at <= edge && edge.checked_add(count).is_none_or(|v| v >= limit) {
                    return Some(format!("This would push {} past the sheet boundary.", t.name));
                }
            }
        }
        None
    }

    pub(crate) fn tables_after_row_edit(&self, at: usize, count: usize, delete: bool) -> Result<Vec<crate::table::DataTable>, String> {
        if let Some(error) = self.table_structural_error(true, at, count, delete) { return Err(error); }
        let mut tables = self.tables().to_vec();
        if count == 0 { return Ok(tables); }
        let end = at.checked_add(count).filter(|end| *end <= self.rows)
            .ok_or("Structural edit exceeds the sheet boundary.")?;
        for t in &mut tables {
            let footer = t.totals_row();
            let (start, last) = crate::structural::shift_span(t.range.start_row, t.range.end_row, at, count, delete)
                .ok_or("Cannot remove a Table header. Convert to a range first.")?;
            t.range.start_row = start;
            t.range.end_row = if !delete && footer == Some(at) { last + count } else { last };
            if let Some(totals) = &mut t.totals {
                if delete && footer.is_some_and(|row| row >= at && row < end) {
                    // Removing the footer hides it but retains its settings.
                    totals.visible = false;
                    totals.shown = Some(false);
                }
                totals.hidden_rows = totals.hidden_rows.iter().filter_map(|row| {
                    crate::structural::shift_span(*row, *row, at, count, delete)
                        .map(|(row, _)| row).filter(|row| *row < self.rows)
                }).collect();
            }
        }
        Ok(tables)
    }

    pub(crate) fn mark_table_changed(&mut self) {
        self.edit_generation = self.edit_generation.wrapping_add(1);
    }

    pub(crate) fn write_table_header(&mut self, row: usize, col: usize, value: CellValue) {
        self.note_spill_write(row, col);
        self.clear_spill_error(row, col);
        self.clear_spill_from(row, col);
        self.cells.clear_computed(row, col);
        self.with_cell(row, col, |cell| { cell.value = value; cell.clear_spill_state(); });
    }

    pub(crate) fn empty_table_footer_cell(&self, row: usize, col: usize) -> Cell {
        Cell::with_format(std::sync::Arc::new(self.inherited_format(row, col)))
    }

    /// Write one pivot output cell, bypassing the ownership guard. Numbers stay
    /// numbers; text is stored as text without type inference (numeric-looking
    /// labels stay text); booleans and errors are written the way Paste Values
    /// writes them. `Value::Empty` clears the cell.
    pub(crate) fn write_pivot_cell(&mut self, row: usize, col: usize, value: &crate::formula::eval::Value) {
        use crate::formula::eval::Value;
        self.note_spill_write(row, col);
        self.clear_spill_error(row, col);
        self.clear_spill_from(row, col);
        self.cells.clear_computed(row, col);
        match value {
            Value::Empty => {
                // Keep the cell's formatting: a blank result inside the output
                // (a missing intersection) must not strip the user's styling.
                self.spill_values.remove(&(row, col));
                self.cells.update(row, col, |cell| {
                    cell.value = CellValue::Empty;
                    cell.clear_spill_state();
                });
            }
            Value::Number(n) => {
                let n = *n;
                self.with_cell(row, col, |cell| {
                    cell.value = CellValue::Number(n);
                    cell.clear_spill_state();
                });
            }
            Value::Text(t) => {
                self.with_cell(row, col, |cell| {
                    cell.value = CellValue::Text(t.clone());
                    cell.clear_spill_state();
                });
            }
            Value::Boolean(b) => {
                let b = *b;
                self.with_cell(row, col, |cell| cell.set(if b { "TRUE" } else { "FALSE" }));
            }
            Value::Error(e) => {
                self.with_cell(row, col, |cell| {
                    cell.value = CellValue::Text(e.clone());
                    cell.clear_spill_state();
                });
            }
        }
    }

    /// Update the sheet name (also updates name_key)
    pub fn set_name(&mut self, name: &str) {
        let trimmed = name.trim();
        self.name = trimmed.to_string();
        self.name_key = normalize_sheet_name(trimmed);
    }

    pub fn set_value(&mut self, row: usize, col: usize, value: &str) {
        // Redirect hidden merge cells to the merge origin
        let (row, col) = self.merge_origin_coord(row, col);
        self.set_value_at(row, col, value);
    }

    /// `set_value` at exactly (`row`, `col`), even inside a merge. Writes
    /// whose meaning must not depend on where merges are (collaboration
    /// operations, which are transformed by position) use this.
    pub fn set_value_at(&mut self, row: usize, col: usize, value: &str) {
        if !self.accept_value_write(row, col) {
            return;
        }

        // Clear any existing spill from this cell before setting new value
        self.note_spill_write(row, col);
        self.clear_spill_error(row, col);
        self.clear_spill_from(row, col);

        // Invalidate computed cache (cell changed, dependents may need recompute)
        self.cells.clear_computed(row, col);

        self.with_cell(row, col, |cell| cell.set(value));

        // If this is a formula, evaluate it and apply spill if it returns an array
        self.evaluate_and_spill(row, col);
    }

    /// Set a cell to text without inferring a type from it.
    ///
    /// For values arriving from a source that already declared them as strings
    /// — see `Cell::set_text`. No spill evaluation, because text cannot spill.
    pub fn set_text(&mut self, row: usize, col: usize, text: &str) {
        self.set_text_exact(row, col, text.trim());
    }

    /// Import text whose source declared its type; keep whitespace verbatim.
    /// Ordinary typed entry and set_text retain their existing trimming behavior.
    pub fn set_text_exact(&mut self, row: usize, col: usize, text: &str) {
        let (row, col) = self.merge_origin_coord(row, col);
        self.set_text_at(row, col, text);
    }

    /// `set_text` at exactly (`row`, `col`), even inside a merge (see
    /// `set_value_at`).
    pub fn set_text_at(&mut self, row: usize, col: usize, text: &str) {
        if !self.accept_value_write(row, col) {
            return;
        }
        self.note_spill_write(row, col);
        self.clear_spill_error(row, col);
        self.clear_spill_from(row, col);
        self.cells.clear_computed(row, col);
        self.with_cell(row, col, |cell| cell.set_text_exact(text));
    }

    /// Set a cell without evaluating it.
    ///
    /// `set_value` evaluates as it writes, which is right for a person typing
    /// into a cell. During a bulk load it is wrong twice over: the cell's
    /// dependencies may not have been loaded yet, so the result is wrong and is
    /// discarded by the ordered recompute that follows — and any spill it
    /// produces is placed against a half-built sheet, which is how the same
    /// document could mean different things depending on the order its cells
    /// happened to be listed in.
    ///
    /// Callers must run an ordered recompute afterwards.
    pub fn set_value_deferred(&mut self, row: usize, col: usize, value: &str) {
        let (row, col) = self.merge_origin_coord(row, col);
        if !self.accept_value_write(row, col) {
            return;
        }
        self.note_spill_write(row, col);
        self.clear_spill_error(row, col);
        self.clear_spill_from(row, col);
        self.cells.clear_computed(row, col);
        self.with_cell(row, col, |cell| cell.set(value));
    }

    /// Note that a formula evaluated to an array, for placement after the pass.
    pub fn record_pending_spill(
        &self,
        row: usize,
        col: usize,
        array: crate::formula::eval::Array2D,
    ) {
        self.pending_spills.borrow_mut().push((row, col, array));
    }

    /// Take the recorded arrays, ordered so placement never depends on the
    /// order cells were inserted or on hash iteration. Top-left first, so when
    /// two spills contend the earlier cell wins and the later one reports
    /// #SPILL! — arbitrary, but the same every time.
    pub fn take_pending_spills(&mut self) -> Vec<(usize, usize, crate::formula::eval::Array2D)> {
        let mut pending = std::mem::take(&mut *self.pending_spills.borrow_mut());
        pending.sort_by_key(|(row, col, _)| (*row, *col));
        pending
    }

    /// Mark a cell as a member of a reference cycle.
    ///
    /// The formula stays the cell's content; `#CYCLE!` is only its computed
    /// value, as Excel shows a circular reference. Writing the error into the
    /// content (as this did until #95) destroyed every member's formula, so a
    /// cycle could never be repaired by editing one cell.
    pub fn set_cycle_error(&mut self, row: usize, col: usize) {
        // Redirect hidden merge cells to the merge origin
        let (row, col) = self.merge_origin_coord(row, col);
        // This updates a computed cache, not authored content. In particular,
        // protected Table totals still need to display calculation errors.
        // Cached as text, exactly what the cell used to hold, so everything
        // downstream (#VALUE! in arithmetic, inspectors, exports) behaves as
        // before. Only the formula is no longer lost.
        self.cells.set_computed(row, col, Value::Text(CYCLE_ERROR.to_string()));
    }

    /// Whether this cell is a reference-cycle member: a formula whose computed
    /// value is the `#CYCLE!` marker, or the literal `#CYCLE!` text that files
    /// saved before #95 contain in place of the lost formula.
    pub fn is_cycle_error(&self, row: usize, col: usize) -> bool {
        match self.cells.get(row, col) {
            Some(cell) => match cell.value() {
                ValueRef::Formula { ast: Some(_), .. } => self.cells.with_computed(row, col, |v| {
                    matches!(v, Some(Value::Text(t)) if t == CYCLE_ERROR)
                }),
                other => other.is_cycle_error(),
            },
            None => false,
        }
    }

    /// Replace a formula cell with a static cached value, preserving the
    /// original formula as audit metadata. Used during cycle freeze on import.
    pub fn freeze_cell(&mut self, row: usize, col: usize, cached: CellValue, formula_source: String) {
        if self.table_header_at(row, col).is_some() { return; }
        self.with_cell(row, col, |cell| {
            cell.value = cached;
            cell.clear_spill_state(); // Runtime state only — must not touch frozen_formula
            cell.set_frozen_formula(Some(formula_source)); // Set AFTER clearing runtime state
        });
    }

    /// Return the (max_row, max_col) of the last cell with non-empty data.
    /// Returns (0, 0) if the sheet has no data. O(n) over stored cells.
    pub fn data_extent(&self) -> (usize, usize) {
        let mut max_row: usize = 0;
        let mut max_col: usize = 0;
        let mut has_data = false;
        for ((r, c), cell) in self.cells.iter() {
            if !cell.value().is_empty() {
                if !has_data || r > max_row { max_row = r; }
                if !has_data || c > max_col { max_col = c; }
                has_data = true;
            }
        }
        // Also consider spill values
        for &(r, c) in self.spill_values.keys() {
            if !has_data || r > max_row { max_row = r; }
            if !has_data || c > max_col { max_col = c; }
            has_data = true;
        }
        // Also consider merged regions
        for merge in &self.merged_regions {
            if !has_data || merge.end.0 > max_row { max_row = merge.end.0; }
            if !has_data || merge.end.1 > max_col { max_col = merge.end.1; }
            has_data = true;
        }
        (max_row, max_col)
    }

    /// Exclusive `(rows, cols)` bounds of the sheet's data: `(0, 0)` when the
    /// sheet holds nothing, `(1, 1)` when only A1 does.
    ///
    /// Exporters and CLI views used to find this by walking the grid, which is
    /// 17 billion lookups at full size and was already 16.7 million at the old
    /// one. Cells are sparse; ask them.
    pub fn data_bounds(&self) -> (usize, usize) {
        let mut bounds: Option<(usize, usize)> = None;
        let mut widen = |r: usize, c: usize| {
            let (mr, mc) = bounds.get_or_insert((0, 0));
            *mr = (*mr).max(r + 1);
            *mc = (*mc).max(c + 1);
        };
        for ((r, c), cell) in self.cells.iter() {
            if !cell.value().is_empty() {
                widen(r, c);
            }
        }
        for (r, c) in self.spill_receiver_coords() {
            widen(r, c);
        }
        bounds.unwrap_or((0, 0))
    }

    /// Borrow a cell if it exists, without creating one.
    pub fn get_cell_opt(&self, row: usize, col: usize) -> Option<CellRef<'_>> {
        self.cells.get(row, col)
    }

    /// Evaluate a cell's formula and apply spill if it returns an array
    fn evaluate_and_spill(&mut self, row: usize, col: usize) {
        // Get the AST if this is a formula
        let ast = match self.cells.get(row, col) {
            Some(cell) => match cell.value() {
                ValueRef::Formula { ast: Some(ast), .. } => ast.clone(),
                _ => return, // Not a formula or no AST
            },
            None => return,
        };

        // Skip sheet-local evaluation for cross-sheet formulas.
        // bind_expr_same_sheet treats all Named sheet refs as #REF!, which would
        // cache a bogus error. The workbook-level recalc (evaluate_cell) will
        // handle these with the real sheet resolver.
        if has_cross_sheet_refs(&ast) {
            return;
        }

        // Evaluate the formula with current cell context for ROW()/COLUMN()
        let lookup = LookupWithContext::new(self, row, col);
        let bound_ast = bind_expr_same_sheet(&ast);
        let result = eval::evaluate(&bound_ast, &lookup);

        // Cache the scalar result so getters can read it without re-evaluating.
        // For arrays, the top-left value is cached; spill receivers are stored in spill_values.
        // Topo recalc (workbook.evaluate_cell) will overwrite this with the authoritative result.
        self.cache_computed(row, col, result.to_value());

        // If it's an array, try to apply spill
        if let EvalResult::Array(array) = result {
            let rows = array.rows();
            let cols = array.cols();

            let _ = (rows, cols);
            self.place_spill(row, col, &array);
        }
    }

    /// Put an array on the sheet, or report that it cannot go there.
    ///
    /// Collision is checked first: a spill never overwrites an occupied cell,
    /// it reports #SPILL! and leaves the occupant alone. Shared by the insert
    /// path and by the ordered recompute, so both answer the question the same
    /// way — placing an array is one rule and belongs in one place.
    pub fn place_spill(&mut self, row: usize, col: usize, array: &crate::formula::eval::Array2D) {
        self.clear_spill_error(row, col);
        match self.check_spill_collision(row, col, array.rows(), array.cols()) {
            Ok(()) => {
                self.apply_spill(row, col, array);
            }
            Err(blocked_by) => {
                self.blocked_spills.entry(blocked_by).or_default().insert((row, col));
                self.cells.update(row, col, |cell| {
                    cell.set_spill_error(Some(SpillError { blocked_by,
                        dimensions: Some(SpillInfo { rows: array.rows(), cols: array.cols() }) }));
                });
                self.blocked_spill_extents.insert((row, col), (array.rows(), array.cols()));
            }
        }
    }

    // =========================================================================
    // Spill Management
    // =========================================================================

    /// Every cell currently holding a spilled value (receivers, not parents).
    pub fn spill_receiver_coords(&self) -> impl Iterator<Item = (usize, usize)> + '_ {
        self.spill_values.keys().copied()
    }

    /// Forget a #SPILL! on a cell, whatever it currently holds.
    pub fn clear_spill_error(&mut self, row: usize, col: usize) {
        if let Some(blocker) = self.cells.get(row, col).and_then(|c| c.spill_error()).map(|e| e.blocked_by) {
            if let Some(parents) = self.blocked_spills.get_mut(&blocker) {
                parents.remove(&(row, col));
                if parents.is_empty() { self.blocked_spills.remove(&blocker); }
            }
        }
        self.blocked_spill_extents.remove(&(row, col));
        self.cells.update(row, col, |cell| {
            cell.set_spill_error(None);
        });
    }

    pub(crate) fn reset_spill_blockers(&mut self) {
        self.blocked_spills.clear();
        self.edited_spill_parents.clear();
        self.retired_spill_cells.clear();
    }

    fn note_spill_write(&mut self, row: usize, col: usize) {
        if let Some(info) = self.get_cell_opt(row, col).and_then(|c| c.spill_info().cloned()) {
            for dr in 0..info.rows {
                for dc in 0..info.cols {
                    if dr != 0 || dc != 0 { self.retired_spill_cells.insert((row + dr, col + dc)); }
                }
            }
        }
        if let Some(parent) = self.get_spill_parent(row, col) {
            self.edited_spill_parents.insert(parent);
        }
    }

    pub(crate) fn take_edited_spill_parents(&mut self) -> HashSet<(usize, usize)> {
        std::mem::take(&mut self.edited_spill_parents)
    }

    pub(crate) fn take_retired_spill_cells(&mut self) -> HashSet<(usize, usize)> {
        std::mem::take(&mut self.retired_spill_cells)
    }

    pub(crate) fn spills_blocked_by(&self, row: usize, col: usize) -> impl Iterator<Item=(usize, usize)> + '_ {
        self.blocked_spills.get(&(row, col)).into_iter().flatten().copied().filter(move |(r, c)| {
            self.cells.get(*r, *c).and_then(|cell| cell.spill_error()).is_some_and(|e| e.blocked_by == (row, col))
        })
    }

    /// Anchors showing #SPILL! whose refused extent contains (row, col): the
    /// anchors a write there could unblock (or newly block). Excludes the
    /// cell itself. Ordered, so the caller's recalc order is stable.
    pub fn blocked_spill_anchors_covering(&self, row: usize, col: usize) -> Vec<(usize, usize)> {
        let mut anchors: Vec<(usize, usize)> = self
            .blocked_spill_extents
            .iter()
            .filter(|(&(ar, ac), &(rows, cols))| {
                (ar, ac) != (row, col)
                    && row >= ar
                    && row < ar + rows
                    && col >= ac
                    && col < ac + cols
                    && self.cells.get(ar, ac).is_some_and(|c| c.spill_error().is_some())
            })
            .map(|(&anchor, _)| anchor)
            .collect();
        anchors.sort_unstable();
        anchors
    }

    /// Retire every spill on the sheet: receivers emptied, parents no longer
    /// marked as spilling, the blocked-spill index forgotten. Spill state is
    /// keyed by absolute position, so a structural edit must drop it before
    /// cells move; the recompute that follows re-places each array from its
    /// anchor's new position.
    pub fn retire_all_spills(&mut self) {
        let mut parents: Vec<(usize, usize)> = self
            .cells_iter()
            .filter(|(_, cell)| cell.spill_info().is_some())
            .map(|(pos, _)| pos)
            .collect();
        parents.sort_unstable();
        for (row, col) in parents {
            self.clear_spill_from(row, col);
        }
        self.spill_values.clear();
        self.blocked_spill_extents.clear();
    }

    /// The cells a spill parent currently fills, excluding the parent itself.
    pub fn spill_receivers_of(&self, row: usize, col: usize) -> Vec<(usize, usize)> {
        let Some(info) = self.cells.get(row, col).and_then(|c| c.spill_info().cloned()) else {
            return Vec::new();
        };
        let mut out = Vec::with_capacity(info.rows * info.cols);
        for dr in 0..info.rows {
            for dc in 0..info.cols {
                if dr != 0 || dc != 0 {
                    out.push((row + dr, col + dc));
                }
            }
        }
        out
    }

    /// Whether any array recorded during evaluation is still waiting to be placed.
    pub fn has_pending_spills(&self) -> bool {
        !self.pending_spills.borrow().is_empty()
    }

    /// Clear spill data originating from a specific cell
    pub fn clear_spill_from(&mut self, parent_row: usize, parent_col: usize) {
        // Get the spill info from the parent cell
        let spill_info = match self.cells.get(parent_row, parent_col) {
            Some(cell) => cell.spill_info().cloned(),
            None => return,
        };

        if let Some(info) = spill_info {
            // Clear all receiving cells
            for dr in 0..info.rows {
                for dc in 0..info.cols {
                    if dr == 0 && dc == 0 {
                        continue; // Skip the parent cell itself
                    }
                    let r = parent_row + dr;
                    let c = parent_col + dc;

                    // Remove spill value
                    self.spill_values.remove(&(r, c));

                    // Clear spill_parent reference
                    self.cells.update(r, c, |cell| {
                        if cell.spill_parent() == Some((parent_row, parent_col)) {
                            cell.set_spill_parent(None);
                        }
                    });
                }
            }

            // Clear spill_info on parent
            self.cells.update(parent_row, parent_col, |cell| {
                cell.set_spill_info(None);
            });
        }
    }

    /// Check if spill from (parent_row, parent_col) with given dimensions would collide
    /// Returns Ok(()) if no collision, Err with blocking cell position if collision
    pub fn check_spill_collision(
        &self,
        parent_row: usize,
        parent_col: usize,
        rows: usize,
        cols: usize,
    ) -> Result<(), (usize, usize)> {
        // A formula in a Table may compute a scalar, but cannot own an array
        // spill. Check the anchor too, including a one-cell array result.
        if self.table_at(parent_row, parent_col).is_some() {
            return Err((parent_row, parent_col));
        }
        for dr in 0..rows {
            for dc in 0..cols {
                if dr == 0 && dc == 0 {
                    continue; // Skip the parent cell
                }
                let r = parent_row + dr;
                let c = parent_col + dc;

                // A pivot's owned output blocks a spill, blank cells included.
                if self.is_pivot_owned(r, c) || self.table_at(r, c).is_some() {
                    return Err((r, c));
                }

                // Check if cell exists and has content
                if let Some(cell) = self.cells.get(r, c) {
                    // Check if it has its own value (not a spill receiver from us)
                    let is_our_receiver = cell.spill_parent() == Some((parent_row, parent_col));
                    if !is_our_receiver {
                        match cell.value() {
                            ValueRef::Empty => {}
                            _ => return Err((r, c)),
                        }
                        // Also blocked if it's receiving spill from another cell
                        if cell.spill_parent().is_some() {
                            return Err((r, c));
                        }
                    }
                }

                // Check if there's a spill value from another parent
                if self.spill_values.get(&(r, c)).is_some() {
                    // Check if this spill is from us or another parent
                    if let Some(cell) = self.cells.get(r, c) {
                        if cell.spill_parent() != Some((parent_row, parent_col)) {
                            return Err((r, c));
                        }
                    } else {
                        return Err((r, c));
                    }
                }
            }
        }
        Ok(())
    }

    /// Apply spill from an array result at (parent_row, parent_col)
    /// Returns true if spill was successful, false if blocked (#SPILL!)
    pub fn apply_spill(
        &mut self,
        parent_row: usize,
        parent_col: usize,
        array: &Array2D,
    ) -> bool {
        let rows = array.rows();
        let cols = array.cols();

        // Check for collision first
        if self.check_spill_collision(parent_row, parent_col, rows, cols).is_err() {
            return false;
        }

        // Clear any existing spill from this parent
        self.clear_spill_from(parent_row, parent_col);

        // Apply new spill
        for dr in 0..rows {
            for dc in 0..cols {
                let r = parent_row + dr;
                let c = parent_col + dc;

                if let Some(value) = array.get(dr, dc) {
                    if dr == 0 && dc == 0 {
                        // Parent cell - just set spill_info
                        self.with_cell(r, c, |cell| cell.set_spill_info(Some(SpillInfo { rows, cols })));
                    } else {
                        // Receiving cell
                        self.spill_values.insert((r, c), value.clone());
                        self.with_cell(r, c, |cell| cell.set_spill_parent(Some((parent_row, parent_col))));
                    }
                }
            }
        }

        true
    }

    /// Get the spilled value at a position (if any)
    pub fn get_spill_value(&self, row: usize, col: usize) -> Option<&Value> {
        self.spill_values.get(&(row, col))
    }

    /// Check if a cell is receiving spill data
    pub fn is_spill_receiver(&self, row: usize, col: usize) -> bool {
        self.cells
            .get(row, col)
            .map(|c| c.is_spill_receiver())
            .unwrap_or(false)
    }

    /// Check if a cell is a spill parent
    pub fn is_spill_parent(&self, row: usize, col: usize) -> bool {
        self.cells
            .get(row, col)
            .map(|c| c.is_spill_parent())
            .unwrap_or(false)
    }

    /// Get the spill parent for a cell (if it's a spill receiver)
    pub fn get_spill_parent(&self, row: usize, col: usize) -> Option<(usize, usize)> {
        self.cells
            .get(row, col)
            .and_then(|c| c.spill_parent())
    }

    /// Get spill info for a cell (if it's a spill parent)
    pub fn get_spill_info(&self, row: usize, col: usize) -> Option<SpillInfo> {
        self.cells
            .get(row, col)
            .and_then(|c| c.spill_info().cloned())
    }

    /// Check if a cell has a spill error
    pub fn has_spill_error(&self, row: usize, col: usize) -> bool {
        self.cells
            .get(row, col)
            .map(|c| c.has_spill_error())
            .unwrap_or(false)
    }

    pub fn get_display(&self, row: usize, col: usize) -> String {
        // Check for spilled value first
        if let Some(spill_value) = self.spill_values.get(&(row, col)) {
            return spill_value.to_text();
        }

        match self.cells.get(row, col) {
            Some(cell) => {
                // Check for spill error
                if cell.spill_error().is_some() {
                    return "#SPILL!".to_string();
                }
                self.display_cell_value(cell.value(), row, col)
            }
            None => String::new(),
        }
    }

    /// Cell text with numbers in full: the display, except that a number is
    /// written so it parses back to the same f64 (`0.062`, not the `0.06` that
    /// `get_display` shows). For anything that reads values rather than showing
    /// them — inspect, JSON, diff, filters, `calc` — where rounding loses data.
    pub fn get_exact_display(&self, row: usize, col: usize) -> String {
        match self.get_computed_value(row, col) {
            Value::Number(n) => crate::cell::interchange_number(n),
            _ => self.get_display(row, col),
        }
    }

    /// Cell text for interchange formats (CSV, TSV).
    ///
    /// The raw display, except that a number formatted as a date, time, or
    /// date-time is written as ISO 8601 — `2026-09-01`, `14:02:00`,
    /// `2026-09-01 14:02:00` — instead of a serial like `46266.58` that nothing
    /// outside a spreadsheet can read. Milliseconds appear only when non-zero.
    ///
    /// Every other format stays raw on purpose: currency and percent cells are
    /// written as plain numbers so the file remains machine-readable.
    pub fn get_interchange_display(&self, row: usize, col: usize) -> String {
        let iso = match self.cells.get(row, col).map(|c| &c.format().number_format) {
            Some(NumberFormat::Date { .. }) => TemporalFormat::Date,
            Some(NumberFormat::Time) => TemporalFormat::Time,
            Some(NumberFormat::DateTime) => TemporalFormat::DateTime,
            Some(NumberFormat::Custom(code)) => match custom_code_iso(code) {
                Some(iso) => iso,
                None => return self.get_display(row, col),
            },
            // An unformatted number is written in full. Its on-screen form is
            // rounded to two decimals, and exporting that turned 1.234 into 1.23
            // on every CSV save (#65). Explicit number formats still export as
            // shown, as Excel's do.
            None | Some(NumberFormat::General) => {
                return match self.get_computed_value(row, col) {
                    Value::Number(n) => crate::cell::interchange_number(n),
                    _ => self.get_display(row, col),
                };
            }
            _ => return self.get_display(row, col),
        };
        let serial = match self.get_computed_value(row, col) {
            Value::Number(n) if n.is_finite() && n >= 0.0 => n,
            _ => return self.get_display(row, col),
        };

        let mut day = serial.floor();
        let mut ms = ((serial - day) * 86_400_000.0).round() as i64;
        if ms >= 86_400_000 {
            day += 1.0;
            ms -= 86_400_000;
        }
        let date = || {
            let (y, m, d) = super::cell::serial_to_date(day);
            format!("{:04}-{:02}-{:02}", y, m, d)
        };
        let time = || {
            let (h, mi, s, frac) = (ms / 3_600_000, ms / 60_000 % 60, ms / 1000 % 60, ms % 1000);
            if frac == 0 {
                format!("{:02}:{:02}:{:02}", h, mi, s)
            } else {
                format!("{:02}:{:02}:{:02}.{:03}", h, mi, s, frac)
            }
        };
        match iso {
            TemporalFormat::Date => date(),
            TemporalFormat::Time => time(),
            TemporalFormat::DateTime => format!("{} {}", date(), time()),
        }
    }

    /// Get display value with number formatting applied
    pub fn get_formatted_display(&self, row: usize, col: usize) -> String {
        self.get_formatted_display_locale(row, col, NumberLocale::Point)
    }

    /// [`get_formatted_display`](Self::get_formatted_display) with the
    /// decimal and thousands separators of `locale`. For what the desktop
    /// app shows a person; everything that writes or compares values uses
    /// the invariant form.
    pub fn get_formatted_display_locale(&self, row: usize, col: usize, locale: NumberLocale) -> String {
        // Check for spilled value first
        if let Some(spill_value) = self.spill_values.get(&(row, col)) {
            // Apply formatting from the cell if it exists
            if let Some(cell) = self.cells.get(row, col) {
                match spill_value {
                    Value::Number(n) => return CellValue::format_number_locale(*n, &cell.format().number_format, locale),
                    _ => return spill_value.to_text(),
                }
            }
            return spill_value.to_text();
        }

        match self.cells.get(row, col) {
            Some(cell) => {
                // Check for spill error
                if cell.spill_error().is_some() {
                    return "#SPILL!".to_string();
                }
                // Get the cached Value for formatting (never evaluate on cache miss)
                let value = match cell.value() {
                    ValueRef::Number(n) => Value::Number(n),
                    ValueRef::Formula { ast: Some(_), .. } => {
                        // Cache-only: never evaluate on cache miss.
                        self.cells.with_computed(row, col, |v| v.cloned().unwrap_or(Value::Empty))
                    }
                    ValueRef::Text(s) => Value::Text(s.to_string()),
                    ValueRef::Empty => return String::new(),
                    ValueRef::Formula { ast: None, .. } => return "#ERR".to_string(),
                };

                match value {
                    Value::Number(n) => {
                        // Apply number formatting
                        CellValue::format_number_locale(n, &cell.format().number_format, locale)
                    }
                    Value::Text(s) => s,
                    Value::Boolean(b) => if b { "TRUE".to_string() } else { "FALSE".to_string() },
                    Value::Error(e) => e,
                    Value::Empty => String::new(),
                }
            }
            None => String::new(),
        }
    }

    pub fn get_raw(&self, row: usize, col: usize) -> String {
        self.cells
            .get(row, col)
            .map(|c| c.value().raw_display())
            .unwrap_or_default()
    }

    /// The text a person edits: [`get_raw`](Self::get_raw), except that a
    /// stored number is written with `locale`'s decimal separator, so that
    /// committing it unchanged under the same locale reads back the same
    /// number. Formulas and text are returned as stored.
    pub fn get_edit_text(&self, row: usize, col: usize, locale: NumberLocale) -> String {
        match self.cells.get(row, col).map(|c| c.value()) {
            Some(ValueRef::Number(n)) => locale.localize(&crate::cell::format_f64_display(n)),
            Some(value) => value.raw_display(),
            None => String::new(),
        }
    }

    /// Get the computed Value for a cell (typed, not formatted string).
    /// Used for Paste Values to preserve types without display formatting.
    pub fn get_computed_value(&self, row: usize, col: usize) -> Value {
        // Check for spilled value first
        if let Some(spill_value) = self.spill_values.get(&(row, col)) {
            return spill_value.clone();
        }

        match self.cells.get(row, col) {
            Some(cell) => {
                // Check for spill error
                if cell.spill_error().is_some() {
                    return Value::Error("#SPILL!".to_string());
                }
                // Evaluate the cell value
                match cell.value() {
                    ValueRef::Empty => Value::Empty,
                    ValueRef::Text(s) => Value::Text(s.to_string()),
                    ValueRef::Number(n) => Value::Number(n),
                    ValueRef::Formula { ast: Some(_), .. } => {
                        // Cache-only: never evaluate on cache miss.
                        self.cells.with_computed(row, col, |v| v.cloned().unwrap_or(Value::Empty))
                    }
                    ValueRef::Formula { ast: None, .. } => Value::Error("#ERR".to_string()),
                }
            }
            None => Value::Empty,
        }
    }

    /// The numbers in a rectangle, ignoring errors, in row-major order (#18).
    /// COUNT uses this; other aggregates use `checked_numbers_in`.
    ///
    /// Exactly what `get_text` then `parse::<f64>()` yields for each cell,
    /// without formatting a string per cell or visiting empty ones: a cell
    /// being evaluated is skipped (it reads "#CIRC!"); a spill receiver gives
    /// its spilled value; text counts if it parses as a number; a formula
    /// gives its computed result; booleans, errors and blanks give nothing.
    ///
    /// One deliberate difference: a stored integer at or above 2^63 comes
    /// back as itself. `get_text` formats integers through `i64`, which
    /// saturated them, so SUM disagreed with `=A1+A2` for those values.
    pub fn numbers_in(&self, start_row: usize, start_col: usize, end_row: usize, end_col: usize, out: &mut Vec<f64>) {
        let _ = self.numbers_in_impl(start_row, start_col, end_row, end_col, out, false);
    }

    pub(crate) fn checked_numbers_in(&self, start_row: usize, start_col: usize, end_row: usize, end_col: usize, out: &mut Vec<f64>) -> Result<(), String> {
        self.numbers_in_impl(start_row, start_col, end_row, end_col, out, true)
    }

    fn numbers_in_impl(&self, start_row: usize, start_col: usize, end_row: usize, end_col: usize, out: &mut Vec<f64>, propagate_errors: bool) -> Result<(), String> {
        // The old path formatted integers through i64, which also turned
        // -0.0 into "0". Keep that: SUM of a -0 cell is 0, not -0.
        fn unsigned_zero(n: f64) -> f64 {
            if n == 0.0 { 0.0 } else { n }
        }
        // Storage and spill iteration need not be row-major. Preserve the
        // first error in row-major order, just like the numeric values.
        let mut first_error: Option<((usize, usize), String)> = None;
        let mut error_at = |r: usize, c: usize, error: &str| {
            if propagate_errors && first_error.as_ref().is_none_or(|(pos, _)| (r, c) < *pos) {
                first_error = Some(((r, c), error.to_string()));
            }
        };
        let mut number = |r: usize, c: usize, value: &Value| -> Option<f64> {
            match value {
                Value::Number(n) => Some(unsigned_zero(*n)),
                Value::Text(s) => crate::cell::parse_finite(s),
                Value::Error(error) => { error_at(r, c, error); None }
                Value::Boolean(_) | Value::Empty => None,
            }
        };
        let inside = |r: usize, c: usize| (start_row..=end_row).contains(&r) && (start_col..=end_col).contains(&c);
        EVALUATING.with(|evaluating| {
            let evaluating = evaluating.borrow();
            let skip = |r: usize, c: usize| !evaluating.is_empty() && evaluating.contains(&(r, c));
            // Spill receivers inside the rectangle, found by whichever is
            // smaller: checking each position of the rectangle, or scanning
            // the sheet's spill cells. Many small SUMs beside a large spill
            // then cost their own size, not the spill's.
            let area = (end_row - start_row + 1).saturating_mul(end_col - start_col + 1);
            let spills: Vec<(usize, usize)> = if self.spill_values.is_empty() {
                Vec::new()
            } else if area <= self.spill_values.len() {
                (start_row..=end_row)
                    .flat_map(|r| (start_col..=end_col).map(move |c| (r, c)))
                    .filter(|pos| self.spill_values.contains_key(pos))
                    .collect()
            } else {
                self.spill_values.keys().copied().filter(|&(r, c)| inside(r, c)).collect()
            };
            let spills_inside = !spills.is_empty();
            // One column with no spill receivers arrives in row order already.
            let in_order = start_col == end_col && !spills_inside;
            let mut found: Vec<(usize, usize, f64)> = Vec::new();
            let mut take = |r: usize, c: usize, n: f64| {
                if in_order {
                    out.push(n);
                } else {
                    found.push((r, c, n));
                }
            };
            let no_spills = self.spill_values.is_empty();
            self.cells.for_each_scalar_in(start_row, end_row, start_col, end_col, |(r, c), cell| {
                if skip(r, c) || (!no_spills && self.spill_values.contains_key(&(r, c))) {
                    return;
                }
                use crate::store::Scalar;
                let n = if propagate_errors && self.blocked_spill_extents.contains_key(&(r, c)) {
                    number(r, c, &Value::Error("#SPILL!".into()))
                } else { match cell {
                    Scalar::Number(n) => Some(unsigned_zero(n)),
                    Scalar::Text(s) => crate::cell::parse_finite(s),
                    Scalar::Computed(value) => value.and_then(|v| number(r, c, v)),
                    Scalar::InvalidFormula => number(r, c, &Value::Error("#ERR".into())),
                    Scalar::Empty => None,
                } };
                if let Some(n) = n {
                    take(r, c, n);
                }
            });
            for &(r, c) in &spills {
                if !skip(r, c) {
                    if let Some(n) = self.spill_values.get(&(r, c)).and_then(|v| number(r, c, v)) {
                        take(r, c, n);
                    }
                }
            }
            if !in_order {
                found.sort_unstable_by_key(|&(r, c, _)| (r, c));
                out.extend(found.into_iter().map(|(_, _, n)| n));
            }
        });
        match first_error {
            Some((_, error)) => Err(error),
            None => Ok(()),
        }
    }

    /// Get a reference to a cell (returns default empty cell if not found)
    pub fn get_cell(&self, row: usize, col: usize) -> Cell {
        self.cells
            .get(row, col)
            .map(|cell| cell.to_cell())
            .unwrap_or_else(|| Cell::with_format(Arc::new(self.inherited_format(row, col))))
    }

    fn display_cell_value(&self, value: ValueRef<'_>, row: usize, col: usize) -> String {
        match value {
            ValueRef::Empty => String::new(),
            ValueRef::Text(s) => s.to_string(),
            ValueRef::Number(n) => {
                if n.fract() == 0.0 {
                    format!("{}", n as i64)
                } else {
                    format!("{:.2}", n)
                }
            }
            ValueRef::Formula { ast: Some(_), .. } => {
                // Cache-only: never evaluate on cache miss.
                self.cells.with_computed(row, col, |v| match v {
                    Some(Value::Number(n)) => {
                        if n.fract() == 0.0 {
                            format!("{}", *n as i64)
                        } else {
                            format!("{:.2}", n)
                        }
                    }
                    Some(Value::Error(e)) => e.clone(),
                    Some(v) => v.to_text(),
                    None => String::new(),
                })
            }
            ValueRef::Formula { ast: None, .. } => "#ERR".to_string(),
        }
    }

    fn inherited_format(&self, row: usize, col: usize) -> CellFormat {
        self.row_formats.get(&row).or_else(|| self.col_formats.get(&col))
            .cloned().unwrap_or_default()
    }

    /// Give a cell a new format without rebuilding its value, creating it
    /// (with any inherited row/column format) if it does not exist.
    fn set_cell_format(&mut self, row: usize, col: usize, format: Arc<CellFormat>) {
        let row_formats = &self.row_formats;
        let col_formats = &self.col_formats;
        self.cells.set_format(
            row,
            col,
            || match row_formats.get(&row).or_else(|| col_formats.get(&col)) {
                Some(inherited) => Cell::with_format(Arc::new(inherited.clone())),
                None => Cell::default(),
            },
            format,
        );
    }

    fn with_cell<R>(&mut self, row: usize, col: usize, f: impl FnOnce(&mut Cell) -> R) -> R {
        let row_formats = &self.row_formats;
        let col_formats = &self.col_formats;
        self.cells.upsert(
            row,
            col,
            || match row_formats.get(&row).or_else(|| col_formats.get(&col)) {
                // Inherited formats are shared per row/column already, so one
                // Arc here covers every cell that inherits it.
                Some(inherited) => Cell::with_format(Arc::new(inherited.clone())),
                None => Cell::default(),
            },
            f,
        )
    }

    /// Restore an authoritative cell image for guarded history replay. Derived
    /// spill state and computed caches are rebuilt by the workbook, never saved.
    pub(crate) fn restore_history_cell(&mut self, row: usize, col: usize, image: Option<Cell>) {
        self.note_spill_write(row, col);
        self.clear_spill_error(row, col);
        self.clear_spill_from(row, col);
        self.cells.remove(row, col);
        self.spill_values.remove(&(row, col));
        if let Some(mut cell) = image {
            cell.clear_spill_state();
            cell.format = self.intern_format((*cell.format).clone());
            self.has_any_borders |= cell.format.has_any_border();
            self.with_cell(row, col, |target| *target = cell);
        }
        self.edit_generation = self.edit_generation.wrapping_add(1);
    }

    /// Comments do not affect the cell value, format, or calculation graph.
    pub fn comment(&self, row: usize, col: usize) -> Option<&crate::cell::CellComment> {
        self.cells.get(row, col).and_then(|c| c.comment())
    }

    pub fn set_comment(&mut self, row: usize, col: usize, comment: Option<crate::cell::CellComment>) {
        if comment.is_none() && self.cells.get(row, col).is_none() { return; }
        self.with_cell(row, col, |cell| cell.set_comment(comment));
    }

    /// Undo materializing a previously absent cell solely for cell metadata.
    /// Preserve any intervening value/format/other metadata and all derived
    /// spill state: removing this metadata slot must not clear a spill receiver.
    pub fn remove_empty_metadata_cell(&mut self, row: usize, col: usize) {
        let empty = self.cells.get(row, col).is_some_and(|cell| {
            matches!(cell.value(), ValueRef::Empty)
                && *cell.format() == self.inherited_format(row, col)
                && cell.comment().is_none()
                && cell.style_id().is_none()
                && cell.frozen_formula().is_none()
                && cell.spill_parent().is_none()
                && cell.spill_info().is_none()
                && cell.spill_error().is_none()
        });
        if empty { self.cells.remove(row, col); }
    }

    pub fn comments(&self) -> impl Iterator<Item = ((usize, usize), &crate::cell::CellComment)> {
        self.cells.iter().filter_map(|(pos, cell)| cell.comment().map(|comment| (pos, comment)))
    }

    pub(crate) fn shares_plan_cells(&self, other: &Sheet) -> bool {
        self.cells.shares_snapshot(&other.cells)
            && self.spill_values == other.spill_values
            && self.row_formats == other.row_formats
            && self.col_formats == other.col_formats
    }

    pub(crate) fn share_cell_cow_from(&mut self, other: &Sheet) {
        self.cells.share_cow_from(&other.cells);
    }

    pub(crate) fn reset_cell_cow(&self) {
        self.cells.reset_cow();
    }

    /// Bytes of this sheet's shared storage that `live` no longer holds, plus
    /// the maps cloned outright at capture.
    pub(crate) fn unshared_cow_bytes(&self, live: &Sheet) -> usize {
        self.cells.unshared_bytes(&live.cells).saturating_add(self.rewind_private_maps())
    }

    /// Every copy-on-write allocation, as when `live` has no matching sheet.
    pub(crate) fn all_cow_bytes(&self) -> usize {
        self.cells.unshared_bytes(&Default::default()).saturating_add(self.rewind_private_maps())
    }

    fn rewind_private_maps(&self) -> usize {
        let spills: usize = self.spill_values.iter().map(|(_, value)| match value {
            crate::formula::eval::Value::Text(text) | crate::formula::eval::Value::Error(text) => text.len(),
            _ => 0,
        }).sum();
        let blocked: usize = self.blocked_spills.values()
            .map(|set| set.capacity().saturating_mul(std::mem::size_of::<(usize, usize)>()))
            .sum();
        let map = |capacity: usize, item: usize, extra: usize| capacity.saturating_mul(item).saturating_add(extra);
        map(self.spill_values.capacity(), std::mem::size_of::<((usize, usize), crate::formula::eval::Value)>(), spills)
            .saturating_add(map(self.blocked_spills.capacity(), std::mem::size_of::<((usize, usize), std::collections::HashSet<(usize, usize)>)>(), blocked))
            .saturating_add(self.format_pool.capacity().saturating_mul(std::mem::size_of::<std::sync::Arc<CellFormat>>()))
            .saturating_add(self.row_formats.capacity().saturating_mul(std::mem::size_of::<(usize, CellFormat)>()))
            .saturating_add(self.col_formats.capacity().saturating_mul(std::mem::size_of::<(usize, CellFormat)>()))
    }

    pub fn get_format(&self, row: usize, col: usize) -> CellFormat {
        self.cells
            .get(row, col)
            .map(|c| (*c.format()).clone())
            .unwrap_or_else(|| self.inherited_format(row, col))
    }

    /// The shared format for `fmt`, adding it to the pool the first time it is
    /// seen. Two cells formatted alike end up pointing at the same allocation.
    fn intern_format(&mut self, fmt: CellFormat) -> Arc<CellFormat> {
        if let Some(existing) = self.format_pool.get(&fmt) {
            return existing.clone();
        }
        let shared = Arc::new(fmt);
        self.format_pool.insert(shared.clone());
        shared
    }

    /// Change one cell's format: copy it out, edit, re-intern. Editing in
    /// place would fork the shared allocation and lose the sharing.
    fn edit_format(&mut self, row: usize, col: usize, edit: impl FnOnce(&mut CellFormat)) {
        let mut fmt = match self.cells.get(row, col) {
            Some(cell) => cell.format().clone(),
            None => self.inherited_format(row, col),
        };
        edit(&mut fmt);
        if !self.has_any_borders && fmt.has_any_border() {
            self.has_any_borders = true;
        }
        let shared = self.intern_format(fmt);
        self.set_cell_format(row, col, shared);
    }

    /// Cells in `count` rows from `start_row` that carry a value or a
    /// non-default format, as `(row, col, raw, format)` in row-major order.
    ///
    /// The sparse counterpart to walking the band cell by cell: a one-row
    /// delete on a full-width grid is 256 lookups this way and 256 the other,
    /// but the column form below is 65,536 either way — and both scale with the
    /// grid rather than with the data, which is what made deletes slow.
    pub fn occupied_cells_in_rows(
        &self,
        start_row: usize,
        count: usize,
    ) -> Vec<(usize, usize, String, CellFormat)> {
        let end_row = start_row.saturating_add(count);
        self.occupied_cells(|(r, _)| (start_row..end_row).contains(r))
    }

    /// Columns form of [`Sheet::occupied_cells_in_rows`].
    pub fn occupied_cells_in_cols(
        &self,
        start_col: usize,
        count: usize,
    ) -> Vec<(usize, usize, String, CellFormat)> {
        let end_col = start_col.saturating_add(count);
        self.occupied_cells(|(_, c)| (start_col..end_col).contains(c))
    }

    fn occupied_cells(
        &self,
        in_band: impl Fn(&(usize, usize)) -> bool,
    ) -> Vec<(usize, usize, String, CellFormat)> {
        let mut found: Vec<_> = self
            .cells
            .iter()
            .filter(|(pos, _)| in_band(pos))
            .filter(|(_, cell)| {
                !cell.value().raw_display().is_empty() || *cell.format() != CellFormat::default()
            })
            .map(|((r, c), cell)| (r, c, cell.value().raw_display(), cell.format().clone()))
            .collect();
        // Undo restores in this order; a HashMap would hand back a different
        // one every run.
        found.sort_unstable_by_key(|(r, c, _, _)| (*r, *c));
        found
    }

    /// Iterate over all populated cells.
    ///
    /// Yields owned coordinates, not a reference to them: storage keys are
    /// u32 pairs and callers speak usize.
    pub fn cells_iter(&self) -> impl Iterator<Item = ((usize, usize), CellRef<'_>)> {
        self.cells.iter()
    }

    /// Get coordinates of non-empty cells within a range
    pub fn cells_in_range(&self, min_row: usize, max_row: usize, min_col: usize, max_col: usize) -> Vec<(usize, usize)> {
        self.cells.positions_in(min_row, max_row, min_col, max_col)
    }

    /// Clear a cell's contents.
    ///
    /// The value, format, and spill state go away with the cell record.
    /// A comment stays: Excel's Delete key clears contents and leaves the
    /// note. Removing a note is `set_comment(..., None)`.
    pub fn clear_cell(&mut self, row: usize, col: usize) {
        // Redirect hidden merge cells to the merge origin
        let (row, col) = self.merge_origin_coord(row, col);
        if !self.accept_value_write(row, col) {
            return;
        }

        self.note_spill_write(row, col);
        self.clear_spill_error(row, col);
        self.clear_spill_from(row, col);
        let comment = self
            .cells
            .remove(row, col)
            .and_then(|cell| cell.comment().cloned());
        self.spill_values.remove(&(row, col));
        if let Some(comment) = comment {
            self.set_comment(row, col, Some(comment));
        }
    }

    pub fn set_format(&mut self, row: usize, col: usize, format: CellFormat) {
        if !self.has_any_borders && format.has_any_border() {
            self.has_any_borders = true;
        }
        let shared = self.intern_format(format);
        self.set_cell_format(row, col, shared);
    }

    /// Set the style_id on a cell (imported style provenance).
    pub fn set_style_id(&mut self, row: usize, col: usize, style_id: u32) {
        self.with_cell(row, col, |cell| cell.set_style_id(Some(style_id)));
    }

    /// Set format from import: applies the full CellFormat as the resolved format
    /// and does NOT touch style_id (caller sets that separately).
    pub fn set_format_from_import(&mut self, row: usize, col: usize, format: CellFormat) {
        if !self.has_any_borders && format.has_any_border() {
            self.has_any_borders = true;
        }
        let shared = self.intern_format(format);
        self.set_cell_format(row, col, shared);
    }

    pub fn toggle_bold(&mut self, row: usize, col: usize) {
        self.edit_format(row, col, |f| {
            f.bold = !f.bold;
        });
    }

    pub fn toggle_italic(&mut self, row: usize, col: usize) {
        self.edit_format(row, col, |f| {
            f.italic = !f.italic;
        });
    }

    pub fn toggle_underline(&mut self, row: usize, col: usize) {
        self.edit_format(row, col, |f| {
            f.underline = !f.underline;
        });
    }

    pub fn toggle_strikethrough(&mut self, row: usize, col: usize) {
        self.edit_format(row, col, |f| {
            f.strikethrough = !f.strikethrough;
        });
    }

    pub fn set_bold(&mut self, row: usize, col: usize, value: bool) {
        self.edit_format(row, col, |f| {
            f.bold = value;
        });
    }

    pub fn set_italic(&mut self, row: usize, col: usize, value: bool) {
        self.edit_format(row, col, |f| {
            f.italic = value;
        });
    }

    pub fn set_underline(&mut self, row: usize, col: usize, value: bool) {
        self.edit_format(row, col, |f| {
            f.underline = value;
        });
    }

    pub fn set_strikethrough(&mut self, row: usize, col: usize, value: bool) {
        self.edit_format(row, col, |f| {
            f.strikethrough = value;
        });
    }

    pub fn set_alignment(&mut self, row: usize, col: usize, alignment: Alignment) {
        self.edit_format(row, col, |f| {
            f.alignment = alignment;
        });
    }

    pub fn set_vertical_alignment(&mut self, row: usize, col: usize, vertical_alignment: VerticalAlignment) {
        self.edit_format(row, col, |f| {
            f.vertical_alignment = vertical_alignment;
        });
    }

    pub fn set_text_overflow(&mut self, row: usize, col: usize, text_overflow: TextOverflow) {
        self.edit_format(row, col, |f| {
            f.text_overflow = text_overflow;
        });
    }

    pub fn set_number_format(&mut self, row: usize, col: usize, number_format: NumberFormat) {
        self.edit_format(row, col, |f| {
            f.number_format = number_format;
        });
    }

    pub fn get_number_format(&self, row: usize, col: usize) -> NumberFormat {
        self.get_format(row, col).number_format
    }

    pub fn set_font_family(&mut self, row: usize, col: usize, font_family: Option<String>) {
        self.edit_format(row, col, |f| {
            f.font_family = font_family;
        });
    }

    pub fn get_font_family(&self, row: usize, col: usize) -> Option<String> {
        self.get_format(row, col).font_family
    }

    pub fn set_background_color(&mut self, row: usize, col: usize, color: Option<[u8; 4]>) {
        self.edit_format(row, col, |f| {
            f.background_color = color;
        });
    }

    pub fn get_background_color(&self, row: usize, col: usize) -> Option<[u8; 4]> {
        self.get_format(row, col).background_color
    }

    pub fn set_font_size(&mut self, row: usize, col: usize, size: Option<f32>) {
        self.edit_format(row, col, |f| {
            f.font_size = size;
        });
    }

    pub fn set_font_color(&mut self, row: usize, col: usize, color: Option<[u8; 4]>) {
        self.edit_format(row, col, |f| {
            f.font_color = color;
        });
    }

    pub fn set_cell_style(&mut self, row: usize, col: usize, style: CellStyle) {
        self.edit_format(row, col, |f| {
            f.cell_style = style;
        });
    }

    /// Set all 4 borders on a cell at once
    pub fn set_borders(
        &mut self,
        row: usize,
        col: usize,
        top: CellBorder,
        right: CellBorder,
        bottom: CellBorder,
        left: CellBorder,
    ) {
        if !self.has_any_borders && (top.is_set() || right.is_set() || bottom.is_set() || left.is_set()) {
            self.has_any_borders = true;
        }
        self.edit_format(row, col, |f| {
            f.border_top = top;
            f.border_right = right;
            f.border_bottom = bottom;
            f.border_left = left;
        });
    }

    /// Set the top border on a cell
    pub fn set_border_top(&mut self, row: usize, col: usize, border: CellBorder) {
        if !self.has_any_borders && border.is_set() { self.has_any_borders = true; }
        self.edit_format(row, col, |f| {
            f.border_top = border;
        });
    }

    /// Set the right border on a cell
    pub fn set_border_right(&mut self, row: usize, col: usize, border: CellBorder) {
        if !self.has_any_borders && border.is_set() { self.has_any_borders = true; }
        self.edit_format(row, col, |f| {
            f.border_right = border;
        });
    }

    /// Set the bottom border on a cell
    pub fn set_border_bottom(&mut self, row: usize, col: usize, border: CellBorder) {
        if !self.has_any_borders && border.is_set() { self.has_any_borders = true; }
        self.edit_format(row, col, |f| {
            f.border_bottom = border;
        });
    }

    /// Set the left border on a cell
    pub fn set_border_left(&mut self, row: usize, col: usize, border: CellBorder) {
        if !self.has_any_borders && border.is_set() { self.has_any_borders = true; }
        self.edit_format(row, col, |f| {
            f.border_left = border;
        });
    }

    /// Rescan all cells to recompute `has_any_borders`.
    /// Call after bulk operations that may have cleared borders (e.g., undo/redo
    /// restoring a previous workbook snapshot).
    pub fn scan_border_flag(&mut self) {
        self.has_any_borders = self.cells.iter().any(|(_, c)| c.format().has_any_border())
            || self.row_formats.values().chain(self.col_formats.values()).any(CellFormat::has_any_border);
    }

    // =========================================================================
    // Merged Regions
    // =========================================================================

    /// Replace all merged regions and rebuild the lookup index.
    /// Used by undo/redo to restore merge state.
    pub fn set_merges(&mut self, regions: Vec<MergedRegion>) {
        if regions.iter().any(|m| self.tables().iter().any(|t| t.full_range().intersects(crate::table::TableRange {
            start_row: m.start.0, start_col: m.start.1, end_row: m.end.0, end_col: m.end.1,
        }))) { return; }
        self.merged_regions = regions;
        self.rebuild_merge_index();
    }

    /// Rebuild the merge_index from merged_regions (O(total cells in merges)).
    /// Must be called after any mutation of merged_regions.
    pub fn rebuild_merge_index(&mut self) {
        self.merge_index.clear();
        for (idx, region) in self.merged_regions.iter().enumerate() {
            for r in region.start.0..=region.end.0 {
                for c in region.start.1..=region.end.1 {
                    self.merge_index.insert((r, c), idx);
                }
            }
        }
    }

    /// O(1) lookup: get the merged region containing (row, col), if any.
    pub fn get_merge(&self, row: usize, col: usize) -> Option<&MergedRegion> {
        self.merge_index
            .get(&(row, col))
            .and_then(|&idx| self.merged_regions.get(idx))
    }

    /// Redirect hidden merge cells to their origin for single-cell value writes
    /// (set_value, clear_cell, set_cycle_error). Formula CellRef redirect is
    /// handled separately in eval.rs. NOT for format ops or range iteration.
    pub fn merge_origin_coord(&self, row: usize, col: usize) -> (usize, usize) {
        if let Some(merge) = self.get_merge(row, col) {
            merge.start
        } else {
            (row, col)
        }
    }

    /// Is (row, col) the top-left origin of a merged region?
    pub fn is_merge_origin(&self, row: usize, col: usize) -> bool {
        self.get_merge(row, col)
            .map(|m| m.start == (row, col))
            .unwrap_or(false)
    }

    /// Is (row, col) inside a merge but NOT the origin (i.e., should be hidden)?
    pub fn is_merge_hidden(&self, row: usize, col: usize) -> bool {
        self.get_merge(row, col)
            .map(|m| m.start != (row, col))
            .unwrap_or(false)
    }

    /// Add a merged region. Returns Err if it overlaps an existing merge.
    pub fn add_merge(&mut self, region: MergedRegion) -> Result<(), String> {
        let range = crate::table::TableRange { start_row: region.start.0, start_col: region.start.1, end_row: region.end.0, end_col: region.end.1 };
        if self.tables().iter().any(|t| t.full_range().intersects(range)) {
            return Err("Cannot merge cells inside a Table.".into());
        }
        if region.is_degenerate() {
            return Ok(()); // silently ignore 1×1 merges
        }
        // Check for overlaps
        for r in region.start.0..=region.end.0 {
            for c in region.start.1..=region.end.1 {
                if self.merge_index.contains_key(&(r, c)) {
                    return Err(format!(
                        "merge ({},{})→({},{}) overlaps existing merge at ({},{})",
                        region.start.0, region.start.1, region.end.0, region.end.1, r, c
                    ));
                }
            }
        }
        // Incremental index update — no full rebuild
        let idx = self.merged_regions.len();
        for r in region.start.0..=region.end.0 {
            for c in region.start.1..=region.end.1 {
                self.merge_index.insert((r, c), idx);
            }
        }
        self.merged_regions.push(region);
        Ok(())
    }

    /// Remove the merge whose origin is `start`. Returns the removed region, if any.
    pub fn remove_merge(&mut self, start: (usize, usize)) -> Option<MergedRegion> {
        if let Some(pos) = self
            .merged_regions
            .iter()
            .position(|m| m.start == start)
        {
            let removed = self.merged_regions.remove(pos);
            // Incremental: clear removed region's entries, then fix indices
            // shifted by the Vec::remove. Cheaper than full rebuild for small
            // merge counts; normalize_merges still does full rebuild for bulk ops.
            for r in removed.start.0..=removed.end.0 {
                for c in removed.start.1..=removed.end.1 {
                    self.merge_index.remove(&(r, c));
                }
            }
            // Indices above `pos` shifted down by 1 after Vec::remove
            for v in self.merge_index.values_mut() {
                if *v > pos {
                    *v -= 1;
                }
            }
            Some(removed)
        } else {
            None
        }
    }

    /// Remove degenerate (1×1) merges and rebuild the index.
    pub fn normalize_merges(&mut self) {
        // Insertion can extend metadata past the fixed worksheet boundary.
        self.merged_regions.retain_mut(|m| {
            if m.start.0 >= self.rows || m.start.1 >= self.cols { return false; }
            m.end.0 = m.end.0.min(self.rows - 1);
            m.end.1 = m.end.1.min(self.cols - 1);
            !m.is_degenerate()
        });
        self.rebuild_merge_index();
        #[cfg(debug_assertions)]
        self.debug_assert_no_merge_overlap();
    }

    /// Debug-only: assert that no two merges overlap.
    #[cfg(debug_assertions)]
    fn debug_assert_no_merge_overlap(&self) {
        let mut seen: HashSet<(usize, usize)> = HashSet::new();
        for region in &self.merged_regions {
            for r in region.start.0..=region.end.0 {
                for c in region.start.1..=region.end.1 {
                    assert!(
                        seen.insert((r, c)),
                        "merge overlap detected at ({}, {})",
                        r,
                        c
                    );
                }
            }
        }
    }

    /// Compute the resolved border for each side of a merged region (edge consolidation).
    ///
    /// Scans edge cells along each side and returns the max-precedence border:
    /// - Top: scan border_top of (start_row, col) for col in start_col..=end_col
    /// - Right: scan border_right of (row, end_col) for row in start_row..=end_row
    /// - Bottom: scan border_bottom of (end_row, col) for col in start_col..=end_col
    /// - Left: scan border_left of (row, start_col) for row in start_row..=end_row
    ///
    /// Edge consolidation: the entire edge uses a single, consistent border style —
    /// the strongest found on any cell along that edge. This differs from Excel's
    /// per-cell-segment model but produces cleaner visuals for financial models.
    ///
    /// Returns (top, right, bottom, left) resolved borders.
    pub fn resolve_merge_borders(&self, merge: &MergedRegion) -> (CellBorder, CellBorder, CellBorder, CellBorder) {
        let mut top = CellBorder::default();
        for c in merge.start.1..=merge.end.1 {
            top = max_border(top, self.get_format(merge.start.0, c).border_top);
        }

        let mut right = CellBorder::default();
        for r in merge.start.0..=merge.end.0 {
            right = max_border(right, self.get_format(r, merge.end.1).border_right);
        }

        let mut bottom = CellBorder::default();
        for c in merge.start.1..=merge.end.1 {
            bottom = max_border(bottom, self.get_format(merge.end.0, c).border_bottom);
        }

        let mut left = CellBorder::default();
        for r in merge.start.0..=merge.end.0 {
            left = max_border(left, self.get_format(r, merge.start.1).border_left);
        }

        (top, right, bottom, left)
    }

    /// Insert rows at the specified position, shifting existing rows down
    pub fn insert_rows(&mut self, at_row: usize, count: usize) {
        if self.table_structural_error(true, at_row, count, false).is_some() { return; }
        let Ok(tables) = self.tables_after_row_edit(at_row, count, false) else { return; };
        self.install_column_tables(tables);
        self.print_setup.adjust(true, at_row, count, false);
        self.manual_hidden_rows = self.manual_hidden_rows.iter().filter_map(|row| {
            crate::structural::shift_span(*row, *row, at_row, count, false)
                .map(|(row, _)| row).filter(|row| *row < NUM_ROWS)
        }).collect();
        self.cells.insert_rows(at_row, count, self.rows);

        // Adjust merged regions (grid-line semantics)
        for m in &mut self.merged_regions {
            if at_row <= m.start.0 {
                // Insertion at or above merge → shift entire merge down
                m.start.0 = m.start.0.saturating_add(count);
                m.end.0 = m.end.0.saturating_add(count);
            } else if at_row <= m.end.0 {
                // Insertion inside merge → expand merge
                m.end.0 = m.end.0.saturating_add(count);
            }
        }
        self.normalize_merges();
        self.row_formats = self.row_formats.drain().map(|(i, f)|
            (if i >= at_row { i + count } else { i }, f)).collect();
        self.cond_formats.insert_rows(at_row, count);
    }

    /// Delete rows at the specified position, shifting remaining rows up
    pub fn delete_rows(&mut self, start_row: usize, count: usize) {
        if self.table_structural_error(true, start_row, count, true).is_some() { return; }
        let Ok(tables) = self.tables_after_row_edit(start_row, count, true) else { return; };
        self.install_column_tables(tables);
        self.print_setup.adjust(true, start_row, count, true);
        self.manual_hidden_rows = self.manual_hidden_rows.iter().filter_map(|row| {
            crate::structural::shift_span(*row, *row, start_row, count, true)
                .map(|(row, _)| row).filter(|row| *row < NUM_ROWS)
        }).collect();

        // Remove cells in the deleted rows; those below move up
        self.cells.delete_rows(start_row, count);

        self.merged_regions.retain_mut(|m| {
            if let Some((start, end)) = crate::structural::shift_edge_span(m.start.0, m.end.0, start_row, count, true, self.rows) {
                m.start.0 = start; m.end.0 = end; true
            } else { false }
        });
        self.normalize_merges();
        self.row_formats = self.row_formats.drain().filter_map(|(i, f)| {
            if i >= start_row && i < start_row + count { None }
            else { Some((if i >= start_row + count { i - count } else { i }, f)) }
        }).collect();
        self.cond_formats.delete_rows(start_row, count);
        // Deleted rows may have removed the only bordered cells.
        // Only rescan when the flag is currently true (can't flip false→false).
        // TODO(perf): if delete_rows on a 50k+ row bordered sheet causes >16ms frame hitch
        // in debug builds, add a per-row border bitset to check deleted band intersection
        // before doing the full scan.
        if self.has_any_borders {
            self.scan_border_flag();
        }
    }

    /// Insert columns at the specified position, shifting existing columns right
    pub fn insert_cols(&mut self, at_col: usize, count: usize) {
        if self.table_structural_error(false, at_col, count, false).is_some() { return; }
        let Ok(tables) = self.tables_after_column_edit(at_col, count, false) else { return; };
        self.install_column_tables(tables);
        self.print_setup.adjust(false, at_col, count, false);
        // Shift cells right of the insertion
        self.cells.insert_cols(at_col, count, self.cols);
        self.sync_table_headers();

        // Adjust merged regions (grid-line semantics)
        for m in &mut self.merged_regions {
            if at_col <= m.start.1 {
                m.start.1 = m.start.1.saturating_add(count);
                m.end.1 = m.end.1.saturating_add(count);
            } else if at_col <= m.end.1 {
                m.end.1 = m.end.1.saturating_add(count);
            }
        }
        self.normalize_merges();
        self.col_formats = self.col_formats.drain().map(|(i, f)|
            (if i >= at_col { i + count } else { i }, f)).collect();
        self.cond_formats.insert_cols(at_col, count);
    }

    /// Delete columns at the specified position, shifting remaining columns left
    pub fn delete_cols(&mut self, start_col: usize, count: usize) {
        if self.table_structural_error(false, start_col, count, true).is_some() { return; }
        let Ok(tables) = self.tables_after_column_edit(start_col, count, true) else { return; };
        self.install_column_tables(tables);
        self.print_setup.adjust(false, start_col, count, true);

        // Remove cells in the deleted columns; those right of them move left
        self.cells.delete_cols(start_col, count);

        self.merged_regions.retain_mut(|m| {
            if let Some((start, end)) = crate::structural::shift_edge_span(m.start.1, m.end.1, start_col, count, true, self.cols) {
                m.start.1 = start; m.end.1 = end; true
            } else { false }
        });
        self.normalize_merges();
        self.col_formats = self.col_formats.drain().filter_map(|(i, f)| {
            if i >= start_col && i < start_col + count { None }
            else { Some((if i >= start_col + count { i - count } else { i }, f)) }
        }).collect();
        self.cond_formats.delete_cols(start_col, count);
        // Deleted columns may have removed the only bordered cells.
        // Only rescan when the flag is currently true (can't flip false→false).
        // TODO(perf): if delete_cols on a 50k+ col bordered sheet causes >16ms frame hitch
        // in debug builds, add a per-col border bitset to check deleted band intersection
        // before doing the full scan.
        if self.has_any_borders {
            self.scan_border_flag();
        }
    }

    // =========================================================================
    // Conditional Formatting
    // =========================================================================

    /// Cell format with conditional formatting applied.
    ///
    /// Cheap for cells no enabled rule targets (the common case); for
    /// covered cells, evaluates the rules' predicates against this sheet.
    /// Render paths should cache results and invalidate on cell or rule
    /// changes — never call this per frame for the whole sheet.
    pub fn get_effective_format(&self, row: usize, col: usize) -> CellFormat {
        let base = self.get_format(row, col);
        if !self.cond_formats.any_rule_covers(row, col) {
            return base;
        }
        self.cond_formats.effective_format(row, col, &base, self)
    }

    /// Does conditional formatting change this cell's format right now?
    pub fn has_cond_format(&self, row: usize, col: usize) -> bool {
        self.cond_formats.any_rule_covers(row, col)
            && self.cond_formats.override_for_cell(row, col, self).is_some()
    }

    // =========================================================================
    // Data Validation
    // =========================================================================

    /// Set a validation rule for a range of cells.
    pub fn set_validation(
        &mut self,
        start_row: usize,
        start_col: usize,
        end_row: usize,
        end_col: usize,
        rule: super::validation::ValidationRule,
    ) {
        use super::validation::CellRange;
        let range = CellRange::new(start_row, start_col, end_row, end_col);
        self.validations.set(range, rule);
    }

    /// Set a validation rule for a single cell.
    pub fn set_cell_validation(
        &mut self,
        row: usize,
        col: usize,
        rule: super::validation::ValidationRule,
    ) {
        self.set_validation(row, col, row, col, rule);
    }

    /// Clear validation rules for a range.
    pub fn clear_validation(&mut self, start_row: usize, start_col: usize, end_row: usize, end_col: usize) {
        use super::validation::CellRange;
        let range = CellRange::new(start_row, start_col, end_row, end_col);
        self.validations.clear_range(&range);
    }

    /// Get the validation rule for a cell (if any).
    pub fn get_validation(&self, row: usize, col: usize) -> Option<&super::validation::ValidationRule> {
        self.validations.get(row, col)
    }

    /// Check if a cell has validation.
    pub fn has_validation(&self, row: usize, col: usize) -> bool {
        self.validations.has_validation(row, col)
    }

    /// Validate a proposed value without changing this sheet. Workbook callers
    /// should use Workbook::validate_cell_input for cross-sheet/name resolution.
    pub fn validate_cell_input(&self, row: usize, col: usize, value: &str) -> super::validation::ValidationResult {
        use crate::validation::evaluation::{input_value, validate_rule};
        use crate::validation::ValidationResult;
        let Some(rule) = self.validations.get(row, col) else { return ValidationResult::Valid; };
        let rule = rule.at(row, col);
        if rule.ignore_blank && value.trim().is_empty() { return ValidationResult::Valid; }
        let typed = match input_value(&rule, value) {
            Ok(value) => value,
            Err(result) => return result,
        };
        if rule.has_reference_sources() || value.trim_start().starts_with('=') {
            let workbook = crate::workbook::Workbook::from_sheets(vec![self.clone()], 0);
            return workbook.validate_cell_input(0, row, col, value);
        }
        validate_rule(&rule, &typed, value, |source| self.validation_formula(row, col, source),
            |source| self.resolve_list_source_at(row, col, source))
    }

    /// Validate the current typed value, without copying or mutating the sheet.
    pub fn validate_cell(&self, row: usize, col: usize) -> super::validation::ValidationResult {
        let Some(rule) = self.validations.get(row, col) else { return super::validation::ValidationResult::Valid; };
        crate::validation::evaluation::validate_rule(&rule.at(row, col), &self.get_computed_value(row, col),
            &self.get_display(row, col), |source| self.validation_formula(row, col, source),
            |source| self.resolve_list_source_at(row, col, source))
    }

    fn validation_formula(&self, row: usize, col: usize, source: &str) -> crate::formula::eval::EvalResult {
        use crate::formula::{eval::{evaluate, EvalResult, LookupWithContext}, parser::{parse, bind_expr_same_sheet}};
        let formula = format!("={}", source.trim().trim_start_matches('='));
        crate::formula::eval_budget::validation(|| match parse(&formula) {
            Ok(expr) => evaluate(&bind_expr_same_sheet(&expr), &LookupWithContext::new(self, row, col)),
            Err(error) => EvalResult::Error(error),
        })
    }

    /// Resolve a list source to its items.
    ///
    /// Returns a ResolvedList with normalized items (trimmed whitespace).
    /// For range sources, reads cell values. For named ranges, looks up the range first.
    fn resolve_list_source_at(&self, row: usize, col: usize, source: &super::validation::ListSource) -> super::validation::ResolvedList {
        use super::validation::{ListSource, ResolvedList};
        match source {
            ListSource::Inline(values) => ResolvedList::from_items(values.clone()),
            ListSource::Range(source) | ListSource::NamedRange(source) => self.resolve_validation_list_at(row, col, source),
        }
    }

    /// Resolve a range/formula source without workbook name/cross-sheet context.
    pub fn resolve_range_to_list(&self, source: &str) -> super::validation::ResolvedList {
        self.resolve_validation_list_at(0, 0, source)
    }

    fn resolve_validation_list_at(&self, row: usize, col: usize, source: &str) -> super::validation::ResolvedList {
        use crate::formula::eval::LookupWithContext;
        crate::validation::list_source::resolve(source, &LookupWithContext::new(self, row, col),
            |target, range| match target {
                SheetRef::Current => self.resolve_list_cells(range),
                _ => super::validation::ResolvedList::failed("#REF! List source requires workbook context"),
            })
    }

    pub(crate) fn resolve_list_cells(&self, range: &super::validation::CellRange) -> super::validation::ResolvedList {
        use super::validation::{ResolvedList, MAX_LIST_ITEMS};
        // Read occupied cells in worksheet order; never enumerate a whole grid
        // for an imported whole-column or otherwise mostly-empty list source.
        let mut positions = self.cells_in_range(range.start_row, range.end_row, range.start_col, range.end_col);
        positions.extend(self.spill_values.keys().copied().filter(|&(r,c)| range.contains(r,c)));
        positions.sort_unstable();
        positions.dedup();
        let mut items = Vec::new();
        for (r,c) in positions {
            if let Value::Error(error) = self.get_computed_value(r,c) { return ResolvedList::failed(error); }
            let display = self.get_display(r,c);
            if !display.is_empty() {
                items.push(display);
                // One extra item lets ResolvedList preserve its truncated flag.
                if items.len() > MAX_LIST_ITEMS { break; }
            }
        }
        ResolvedList::from_items(items)
    }

    /// Get the list items for a cell with list validation.
    ///
    /// Returns None if the cell has no validation or non-list validation.
    /// Returns Some(ResolvedList) with the dropdown items.
    pub fn get_list_items(&self, row: usize, col: usize) -> Option<super::validation::ResolvedList> {
        use super::validation::ValidationType;

        let rule = self.validations.get(row, col)?;
        let resolved_rule = rule.at(row, col);
        let rule = resolved_rule.as_ref();

        match &rule.rule_type {
            ValidationType::List(source) => {
                Some(self.resolve_list_source_at(row, col, source))
            }
            _ => None,
        }
    }

    /// Check if a cell has list validation with dropdown enabled.
    pub fn has_list_dropdown(&self, row: usize, col: usize) -> bool {
        use super::validation::ValidationType;

        if let Some(rule) = self.validations.get(row, col) {
            rule.show_dropdown && matches!(rule.rule_type, ValidationType::List(_))
        } else {
            false
        }
    }

    /// Parse a simple cell reference like "A1" or "B10".
    pub fn parse_cell_ref(&self, ref_str: &str) -> Option<(usize, usize)> {
        let formula = format!("={}", ref_str.trim().trim_start_matches('='));
        match crate::formula::parser::parse(&formula) {
            Ok(crate::formula::parser::Expr::CellRef { sheet: UnboundSheetRef::Current, row, col, .. }) => Some((row, col)),
            _ => None,
        }
    }
}

/// Calendar/clock semantics shared by interchange writers.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum TemporalFormat { Date, Time, DateTime }

/// Which ISO form a custom format code's cells take in CSV/TSV.
///
/// Date and time codes imported from xlsx (`d-mmm`, `h:mm AM/PM`,
/// `m/d/yyyy h:mm`) are dates just as much as the native styles are.
/// Elapsed codes (`[h]:mm:ss`) are durations, not times of day, and stay raw.
fn custom_code_iso(code: &str) -> Option<TemporalFormat> {
    let fmt = ssfmt::NumberFormat::parse(code).ok()?;
    section_temporal_format(&fmt.sections().first()?.parts)
}

/// Strict classification for typed export. All numeric sections must agree:
/// a conditional format cannot turn half a column into unlabeled serials.
pub fn custom_code_temporal_format(code: &str) -> Result<Option<TemporalFormat>, &'static str> {
    let fmt = ssfmt::NumberFormat::parse(code).map_err(|_| "unsupported custom number format; simplify it or export as text")?;
    let kinds: Vec<_> = fmt.sections().iter().take(3)
        .map(|section| section_temporal_format(&section.parts)).collect();
    let temporal = kinds.iter().flatten().copied().next();
    if temporal.is_some() && kinds.iter().any(|kind| *kind != temporal) {
        return Err("custom format mixes date/time and other sections; use one date/time format or export as text");
    }
    Ok(temporal)
}

fn section_temporal_format(parts: &[ssfmt::ast::FormatPart]) -> Option<TemporalFormat> {
    use ssfmt::ast::{DatePart as P, FormatPart};
    let (mut calendar, mut clock) = (false, false);
    for part in parts {
        match part {
            FormatPart::Elapsed(_) => return None,
            FormatPart::AmPm(_) => clock = true,
            FormatPart::DatePart(P::Hour | P::Hour2 | P::Minute | P::Minute2 | P::Second
                | P::Second2 | P::SubSecond(_)) => clock = true,
            FormatPart::DatePart(_) => calendar = true,
            _ => {}
        }
    }
    match (calendar, clock) {
        (true, true) => Some(TemporalFormat::DateTime),
        (true, false) => Some(TemporalFormat::Date),
        (false, true) => Some(TemporalFormat::Time),
        (false, false) => None,
    }
}

#[cfg(test)]
mod tests {
    #[test]
    fn issue_17_axis_styles_follow_edits_and_structure() {
        let mut sheet = super::Sheet::new(super::SheetId(1), 1000, 100);
        let mut column = super::CellFormat::default();
        column.background_color = Some([128, 128, 128, 255]);
        sheet.col_formats.insert(0, column.clone());
        let mut row = super::CellFormat::default();
        row.background_color = Some([0, 0, 100, 255]);
        row.bold = true;
        sheet.row_formats.insert(5, row.clone());
        assert_eq!(sheet.get_format(500, 0), column);
        assert_eq!(sheet.get_format(5, 0), row);
        sheet.set_value(500, 0, "new value");
        assert_eq!(sheet.get_format(500, 0), column);
        sheet.toggle_italic(5, 20);
        assert!(sheet.get_format(5, 20).bold);
        assert!(sheet.get_format(5, 20).italic);
        // An explicit default is a real override, not a missing style.
        sheet.set_format(5, 0, super::CellFormat::default());
        assert_eq!(sheet.get_format(5, 0), super::CellFormat::default());
        sheet.insert_rows(2, 2);
        assert_eq!(sheet.get_format(7, 90), row);
        sheet.delete_rows(2, 2);
        assert_eq!(sheet.get_format(5, 90), row);
        sheet.insert_cols(0, 2);
        assert_eq!(sheet.get_format(900, 2), column);
        sheet.delete_cols(0, 2);
        assert_eq!(sheet.get_format(900, 0), column);
        assert!(sheet.cells_iter().count() < 10);
    }

    /// #18 phase 2, through the public API: results live with their
    /// formulas. Replacing the formula drops the result; restyling keeps it.
    #[test]
    fn formula_results_follow_the_formula_not_the_cell() {
        use crate::formula::eval::Value;
        let mut sheet = Sheet::new(SheetId(1), 100, 10);
        sheet.set_value(0, 0, "2");
        sheet.set_value(1, 0, "=A1*21");
        sheet.cache_computed(1, 0, Value::Number(42.0));

        sheet.toggle_bold(1, 0);
        sheet.set_style_id(1, 0, 7);
        assert_eq!(sheet.get_cached_value(1, 0), Some(Value::Number(42.0)), "restyling keeps the result");

        // set_value evaluates on the spot: the new formula's value, not 42.
        sheet.set_value(1, 0, "=A1*3");
        assert_eq!(sheet.get_cached_value(1, 0), Some(Value::Number(6.0)), "the new formula's own result");
        // set_value_deferred (bulk loads) leaves it for the ordered recompute.
        sheet.set_value_deferred(1, 0, "=A1*4");
        assert_eq!(sheet.get_cached_value(1, 0), None, "a deferred formula starts uncomputed");

        sheet.cache_computed(5, 5, Value::Number(1.0));
        assert_eq!(sheet.get_cached_value(5, 5), None, "no formula there, nothing kept");
    }

    use super::*;
    use crate::cell::{DateStyle, NegativeStyle};

    fn formatted(value: &str, number_format: NumberFormat) -> Sheet {
        let mut sheet = Sheet::new(SheetId(1), 2, 2);
        sheet.set_value(0, 0, value);
        let mut format = sheet.get_format(0, 0);
        format.number_format = number_format;
        sheet.set_format(0, 0, format);
        sheet
    }

    #[test]
    fn interchange_display_writes_dates_and_times_as_iso_8601() {
        // 46266 is 2026-09-01; .584722… is 14:02:00.
        let dt = formatted("46266.58472222222", NumberFormat::DateTime);
        assert_eq!(dt.get_interchange_display(0, 0), "2026-09-01 14:02:00");

        let d = formatted("46266", NumberFormat::Date { style: DateStyle::Short });
        assert_eq!(d.get_interchange_display(0, 0), "2026-09-01");

        let t = formatted("0.5", NumberFormat::Time);
        assert_eq!(t.get_interchange_display(0, 0), "12:00:00");

        // Sub-second precision survives; whole seconds carry no ".000".
        let ms = formatted(&format!("{}", 46266.0 + 0.25 + 0.123 / 86_400.0), NumberFormat::DateTime);
        assert_eq!(ms.get_interchange_display(0, 0), "2026-09-01 06:00:00.123");

        // A fraction that rounds up to midnight rolls into the next day.
        let roll = formatted(&format!("{}", 46266.0 + 0.9999999999), NumberFormat::DateTime);
        assert_eq!(roll.get_interchange_display(0, 0), "2026-09-02 00:00:00");
    }

    #[test]
    fn interchange_display_treats_custom_date_codes_as_dates() {
        let custom = |code: &str| formatted("46266.58472222222", NumberFormat::Custom(code.into()));
        assert_eq!(custom("d-mmm").get_interchange_display(0, 0), "2026-09-01");
        assert_eq!(custom("m/d/yyyy").get_interchange_display(0, 0), "2026-09-01");
        assert_eq!(custom("h:mm AM/PM").get_interchange_display(0, 0), "14:02:00");
        assert_eq!(custom("m/d/yyyy h:mm").get_interchange_display(0, 0), "2026-09-01 14:02:00");
        // Durations and number codes stay raw.
        let elapsed = custom("[h]:mm:ss");
        assert_eq!(elapsed.get_interchange_display(0, 0), elapsed.get_display(0, 0));
        let number = custom("#,##0.00");
        assert_eq!(number.get_interchange_display(0, 0), number.get_display(0, 0));
    }

    #[test]
    fn interchange_display_leaves_other_formats_raw() {
        let currency = formatted("1234.5", NumberFormat::Currency { decimals: 2, thousands: true, negative: NegativeStyle::default(), symbol: None });
        assert_eq!(currency.get_interchange_display(0, 0), currency.get_display(0, 0));

        let percent = formatted("0.12", NumberFormat::Percent { decimals: 0 });
        assert_eq!(percent.get_interchange_display(0, 0), "0.12");

        // Text in a date-formatted cell is not a date.
        let text = formatted("not a date", NumberFormat::DateTime);
        assert_eq!(text.get_interchange_display(0, 0), "not a date");
    }

    #[test]
    fn occupied_cells_in_band_finds_values_and_formats_in_order() {
        let mut sheet = Sheet::new(SheetId(1), NUM_ROWS, NUM_COLS);
        sheet.set_value(5, 2, "b");
        sheet.set_value(5, 0, "a");
        sheet.set_value(9, 0, "outside");
        // Formatting alone counts: an empty but filled cell is worth restoring.
        let mut fmt = sheet.get_format(6, 1);
        fmt.background_color = Some([1, 2, 3, 255]);
        sheet.set_format(6, 1, fmt);

        let rows = sheet.occupied_cells_in_rows(5, 2);
        assert_eq!(
            rows.iter().map(|(r, c, raw, _)| (*r, *c, raw.as_str())).collect::<Vec<_>>(),
            vec![(5, 0, "a"), (5, 2, "b"), (6, 1, "")],
        );
        assert_eq!(rows[2].3.background_color, Some([1, 2, 3, 255]));

        let cols = sheet.occupied_cells_in_cols(0, 1);
        assert_eq!(
            cols.iter().map(|(r, c, raw, _)| (*r, *c, raw.as_str())).collect::<Vec<_>>(),
            vec![(5, 0, "a"), (9, 0, "outside")],
        );

        assert!(sheet.occupied_cells_in_rows(NUM_ROWS - 1, 1).is_empty());
        assert!(sheet.occupied_cells_in_rows(5, 0).is_empty());
    }

    #[test]
    fn grid_constants_match_excel_limits() {
        // Changing these is a product decision, not a refactor: imports clamp
        // here, session writes are bounded here, and A:A covers this many rows.
        assert_eq!((NUM_ROWS, NUM_COLS), (1_048_576, 16_384));
        // XFD is Excel's last column; a two-letter scheme would stop at ZZ.
        assert_eq!(crate::formula::parser::col_to_letters(NUM_COLS - 1), "XFD");
    }

    #[test]
    fn test_set_text_overflow() {
        let mut sheet = Sheet::new(SheetId(1), 10, 10);

        // Default should be Clip
        let format = sheet.get_format(0, 0);
        assert_eq!(format.text_overflow, TextOverflow::Clip);

        // Set to Wrap
        sheet.set_text_overflow(0, 0, TextOverflow::Wrap);
        let format = sheet.get_format(0, 0);
        assert_eq!(format.text_overflow, TextOverflow::Wrap);

        // Set to Overflow (Spill)
        sheet.set_text_overflow(0, 0, TextOverflow::Overflow);
        let format = sheet.get_format(0, 0);
        assert_eq!(format.text_overflow, TextOverflow::Overflow);
    }

    #[test]
    fn test_set_vertical_alignment() {
        let mut sheet = Sheet::new(SheetId(1), 10, 10);

        // Default should be Middle
        let format = sheet.get_format(0, 0);
        assert_eq!(format.vertical_alignment, VerticalAlignment::Middle);

        // Set to Top
        sheet.set_vertical_alignment(0, 0, VerticalAlignment::Top);
        let format = sheet.get_format(0, 0);
        assert_eq!(format.vertical_alignment, VerticalAlignment::Top);

        // Set to Bottom
        sheet.set_vertical_alignment(0, 0, VerticalAlignment::Bottom);
        let format = sheet.get_format(0, 0);
        assert_eq!(format.vertical_alignment, VerticalAlignment::Bottom);
    }

    #[test]
    fn test_format_persists_with_value() {
        let mut sheet = Sheet::new(SheetId(1), 10, 10);

        // Set format first
        sheet.set_text_overflow(0, 0, TextOverflow::Wrap);
        sheet.set_vertical_alignment(0, 0, VerticalAlignment::Top);

        // Then set value
        sheet.set_value(0, 0, "Hello");

        // Format should persist
        let format = sheet.get_format(0, 0);
        assert_eq!(format.text_overflow, TextOverflow::Wrap);
        assert_eq!(format.vertical_alignment, VerticalAlignment::Top);
    }

    #[test]
    fn test_spill_stops_at_nonempty_cell() {
        // This tests the data model aspect - the renderer logic is tested elsewhere
        let mut sheet = Sheet::new(SheetId(1), 10, 10);

        // Cell A1 has long text with Spill mode
        sheet.set_value(0, 0, "This is a very long text that should spill");
        sheet.set_text_overflow(0, 0, TextOverflow::Overflow);

        // Cell C1 has content - should stop spill
        sheet.set_value(0, 2, "Block");

        // Verify setup
        assert!(!sheet.get_raw(0, 0).is_empty());
        assert!(sheet.get_raw(0, 1).is_empty()); // B1 is empty
        assert!(!sheet.get_raw(0, 2).is_empty()); // C1 blocks
    }

    #[test]
    fn test_spill_stops_at_formatted_cell() {
        let mut sheet = Sheet::new(SheetId(1), 10, 10);

        // Cell A1 has Spill mode
        sheet.set_value(0, 0, "Long text here");
        sheet.set_text_overflow(0, 0, TextOverflow::Overflow);

        // Cell B1 is empty but has formatting
        sheet.toggle_bold(0, 1);

        // Verify setup
        let b1_format = sheet.get_format(0, 1);
        assert!(b1_format.bold);
        assert!(sheet.get_raw(0, 1).is_empty());
    }

    #[test]
    fn test_format_painter_copy_paste() {
        let mut sheet = Sheet::new(SheetId(1), 10, 10);

        // Set up source cell with complex formatting
        sheet.set_value(0, 0, "Source");
        sheet.toggle_bold(0, 0);
        sheet.toggle_italic(0, 0);
        sheet.set_vertical_alignment(0, 0, VerticalAlignment::Top);
        sheet.set_text_overflow(0, 0, TextOverflow::Wrap);
        sheet.set_number_format(0, 0, NumberFormat::currency_compat(2));

        // Get the source format
        let source_format = sheet.get_format(0, 0);

        // Apply to destination cells
        for row in 1..5 {
            for col in 0..5 {
                sheet.set_format(row, col, source_format.clone());
            }
        }

        // Verify format was copied correctly
        for row in 1..5 {
            for col in 0..5 {
                let fmt = sheet.get_format(row, col);
                assert!(fmt.bold, "Cell ({}, {}) should be bold", row, col);
                assert!(fmt.italic, "Cell ({}, {}) should be italic", row, col);
                assert_eq!(fmt.vertical_alignment, VerticalAlignment::Top);
                assert_eq!(fmt.text_overflow, TextOverflow::Wrap);
                assert!(matches!(fmt.number_format, NumberFormat::Currency { decimals: 2, .. }));
            }
        }

        // Verify source cell value wasn't affected
        assert_eq!(sheet.get_raw(0, 0), "Source");

        // Verify destination cells have no values (only format)
        for row in 1..5 {
            for col in 0..5 {
                assert!(sheet.get_raw(row, col).is_empty());
            }
        }
    }

    #[test]
    fn test_format_painter_large_selection() {
        let mut sheet = Sheet::new(SheetId(1), 100, 100);

        // Set up source format
        sheet.toggle_bold(0, 0);
        sheet.set_text_overflow(0, 0, TextOverflow::Overflow);
        let source_format = sheet.get_format(0, 0);

        // Apply to 500 cells (10 rows x 50 cols)
        for row in 1..11 {
            for col in 0..50 {
                sheet.set_format(row, col, source_format.clone());
            }
        }

        // Spot check some cells
        assert!(sheet.get_format(1, 0).bold);
        assert!(sheet.get_format(5, 25).bold);
        assert!(sheet.get_format(10, 49).bold);
        assert_eq!(sheet.get_format(10, 49).text_overflow, TextOverflow::Overflow);
    }

    #[test]
    fn test_sequence_spill() {
        let mut sheet = Sheet::new(SheetId(1), 10, 10);

        // Enter SEQUENCE formula that should create a 3x2 array
        sheet.set_value(0, 0, "=SEQUENCE(3,2)");

        // Check that parent cell is marked as spill parent
        assert!(sheet.is_spill_parent(0, 0));

        // Check that values spilled correctly
        // SEQUENCE(3,2) should produce:
        // 1 2
        // 3 4
        // 5 6
        assert_eq!(sheet.get_display(0, 0), "1");
        assert_eq!(sheet.get_display(0, 1), "2");
        assert_eq!(sheet.get_display(1, 0), "3");
        assert_eq!(sheet.get_display(1, 1), "4");
        assert_eq!(sheet.get_display(2, 0), "5");
        assert_eq!(sheet.get_display(2, 1), "6");

        // Check that receiving cells are marked
        assert!(sheet.is_spill_receiver(0, 1));
        assert!(sheet.is_spill_receiver(1, 0));
        assert!(sheet.is_spill_receiver(1, 1));
        assert!(sheet.is_spill_receiver(2, 0));
        assert!(sheet.is_spill_receiver(2, 1));

        // Parent cell should not be a receiver
        assert!(!sheet.is_spill_receiver(0, 0));
    }

    #[test]
    fn test_sequence_with_start_and_step() {
        let mut sheet = Sheet::new(SheetId(1), 10, 10);

        // SEQUENCE(3, 1, 10, 5) should produce: 10, 15, 20
        sheet.set_value(0, 0, "=SEQUENCE(3,1,10,5)");

        assert_eq!(sheet.get_display(0, 0), "10");
        assert_eq!(sheet.get_display(1, 0), "15");
        assert_eq!(sheet.get_display(2, 0), "20");
    }

    // XLOOKUP with a multi-column return array became a spilling formula in
    // 0.22.0, where it previously returned only the first column. That is the
    // one change in that release able to turn a formula that appeared to work
    // into a visible error, so the behaviour when the landing cells are already
    // occupied is worth pinning down: it must refuse, not overwrite, and not
    // quietly fall back to a single value.
    #[test]
    fn test_xlookup_multi_column_return_refuses_to_overwrite() {
        let mut sheet = Sheet::new(SheetId(1), 10, 10);

        // A1:C2 — ids in A, two columns of data to return.
        sheet.set_value(0, 0, "101");
        sheet.set_value(0, 1, "West");
        sheet.set_value(0, 2, "Bo");
        sheet.set_value(1, 0, "102");
        sheet.set_value(1, 1, "East");
        sheet.set_value(1, 2, "Ana");

        // Something already sitting where the second returned cell would land.
        sheet.set_value(5, 1, "occupied");
        sheet.set_value(5, 0, "=XLOOKUP(102, A1:A2, B1:C2)");

        assert!(sheet.has_spill_error(5, 0), "a blocked spill must report an error");
        assert_eq!(sheet.get_display(5, 0), "#SPILL!");
        assert_eq!(
            sheet.get_display(5, 1),
            "occupied",
            "the blocking cell must keep its value"
        );
    }

    #[test]
    fn test_xlookup_multi_column_return_spills_when_clear() {
        let mut sheet = Sheet::new(SheetId(1), 10, 10);

        sheet.set_value(0, 0, "101");
        sheet.set_value(0, 1, "West");
        sheet.set_value(0, 2, "Bo");
        sheet.set_value(1, 0, "102");
        sheet.set_value(1, 1, "East");
        sheet.set_value(1, 2, "Ana");

        sheet.set_value(5, 0, "=XLOOKUP(102, A1:A2, B1:C2)");

        assert!(!sheet.has_spill_error(5, 0));
        assert_eq!(sheet.get_display(5, 0), "East");
        assert_eq!(sheet.get_display(5, 1), "Ana");
    }

    #[test]
    fn test_spill_collision_shows_error() {
        let mut sheet = Sheet::new(SheetId(1), 10, 10);

        // Put a value in the way of where spill would go
        sheet.set_value(1, 0, "blocker");

        // Now enter SEQUENCE that would need to spill to (1, 0)
        sheet.set_value(0, 0, "=SEQUENCE(3,1)");

        // Parent cell should show #SPILL! error
        assert!(sheet.has_spill_error(0, 0));
        assert_eq!(sheet.get_display(0, 0), "#SPILL!");

        // The blocking cell should still have its value
        assert_eq!(sheet.get_display(1, 0), "blocker");
    }

    #[test]
    fn test_spill_cleared_when_formula_changes() {
        let mut sheet = Sheet::new(SheetId(1), 10, 10);

        // Enter SEQUENCE that spills
        sheet.set_value(0, 0, "=SEQUENCE(3,2)");

        // Verify initial spill
        assert!(sheet.is_spill_parent(0, 0));
        assert!(sheet.is_spill_receiver(1, 0));

        // Change the formula to a scalar value
        sheet.set_value(0, 0, "42");

        // Spill should be cleared
        assert!(!sheet.is_spill_parent(0, 0));
        assert!(!sheet.is_spill_receiver(1, 0));
        assert!(!sheet.is_spill_receiver(0, 1));

        // Receiving cells should now be empty
        assert_eq!(sheet.get_display(1, 0), "");
        assert_eq!(sheet.get_display(0, 1), "");
    }

    #[test]
    fn test_transpose_spill() {
        let mut sheet = Sheet::new(SheetId(1), 10, 10);

        // Set up a column of values
        sheet.set_value(0, 0, "1");
        sheet.set_value(1, 0, "2");
        sheet.set_value(2, 0, "3");

        // TRANSPOSE should turn the column into a row
        sheet.set_value(0, 2, "=TRANSPOSE(A1:A3)");

        // Should spill horizontally: 1, 2, 3
        assert_eq!(sheet.get_display(0, 2), "1");
        assert_eq!(sheet.get_display(0, 3), "2");
        assert_eq!(sheet.get_display(0, 4), "3");
    }

    #[test]
    fn test_reference_to_spill_receiver() {
        let mut sheet = Sheet::new(SheetId(1), 10, 10);

        // Create a SEQUENCE that spills to multiple cells
        // A1: =SEQUENCE(3,1) produces 1, 2, 3 in A1:A3
        sheet.set_value(0, 0, "=SEQUENCE(3,1)");

        // Verify spill works
        assert_eq!(sheet.get_display(0, 0), "1"); // A1 (parent)
        assert_eq!(sheet.get_display(1, 0), "2"); // A2 (receiver)
        assert_eq!(sheet.get_display(2, 0), "3"); // A3 (receiver)

        // Now reference a spill receiver from another formula
        // B1: =A2 should return 2 (the spilled value)
        sheet.set_value(0, 1, "=A2");
        assert_eq!(sheet.get_display(0, 1), "2");

        // B2: =A2+A3 should return 5 (2+3)
        sheet.set_value(1, 1, "=A2+A3");
        assert_eq!(sheet.get_display(1, 1), "5");

        // B3: =SUM(A1:A3) should return 6 (1+2+3)
        sheet.set_value(2, 1, "=SUM(A1:A3)");
        assert_eq!(sheet.get_display(2, 1), "6");
    }

    #[test]
    fn test_spill_receiver_in_range_functions() {
        let mut sheet = Sheet::new(SheetId(1), 10, 10);

        // Create sequence in A1:A5
        sheet.set_value(0, 0, "=SEQUENCE(5,1,10,10)"); // 10, 20, 30, 40, 50

        // Verify spill
        assert_eq!(sheet.get_display(0, 0), "10");
        assert_eq!(sheet.get_display(4, 0), "50");

        // Test various functions that read from spill receivers
        sheet.set_value(0, 2, "=AVERAGE(A1:A5)");  // Should be 30
        sheet.set_value(1, 2, "=MIN(A1:A5)");     // Should be 10
        sheet.set_value(2, 2, "=MAX(A1:A5)");     // Should be 50
        sheet.set_value(3, 2, "=COUNT(A1:A5)");   // Should be 5

        assert_eq!(sheet.get_display(0, 2), "30");
        assert_eq!(sheet.get_display(1, 2), "10");
        assert_eq!(sheet.get_display(2, 2), "50");
        assert_eq!(sheet.get_display(3, 2), "5");
    }

    #[test]
    fn test_sort_numeric_ascending() {
        let mut sheet = Sheet::new(SheetId(1), 10, 10);

        // Set up data: unsorted numbers in A1:A5
        sheet.set_value(0, 0, "30");
        sheet.set_value(1, 0, "10");
        sheet.set_value(2, 0, "50");
        sheet.set_value(3, 0, "20");
        sheet.set_value(4, 0, "40");

        // SORT ascending (default)
        sheet.set_value(0, 2, "=SORT(A1:A5)");

        // Should be sorted: 10, 20, 30, 40, 50
        assert_eq!(sheet.get_display(0, 2), "10");
        assert_eq!(sheet.get_display(1, 2), "20");
        assert_eq!(sheet.get_display(2, 2), "30");
        assert_eq!(sheet.get_display(3, 2), "40");
        assert_eq!(sheet.get_display(4, 2), "50");
    }

    #[test]
    fn test_sort_numeric_descending() {
        let mut sheet = Sheet::new(SheetId(1), 10, 10);

        // Set up data: unsorted numbers in A1:A5
        sheet.set_value(0, 0, "30");
        sheet.set_value(1, 0, "10");
        sheet.set_value(2, 0, "50");
        sheet.set_value(3, 0, "20");
        sheet.set_value(4, 0, "40");

        // SORT descending (is_asc = FALSE)
        sheet.set_value(0, 2, "=SORT(A1:A5,1,FALSE)");

        // Should be sorted descending: 50, 40, 30, 20, 10
        assert_eq!(sheet.get_display(0, 2), "50");
        assert_eq!(sheet.get_display(1, 2), "40");
        assert_eq!(sheet.get_display(2, 2), "30");
        assert_eq!(sheet.get_display(3, 2), "20");
        assert_eq!(sheet.get_display(4, 2), "10");
    }

    #[test]
    fn test_sort_multi_column_by_second_column() {
        let mut sheet = Sheet::new(SheetId(1), 10, 10);

        // Set up 2-column data
        // A1:B3: (Alice, 30), (Bob, 10), (Charlie, 20)
        sheet.set_value(0, 0, "Alice");   sheet.set_value(0, 1, "30");
        sheet.set_value(1, 0, "Bob");     sheet.set_value(1, 1, "10");
        sheet.set_value(2, 0, "Charlie"); sheet.set_value(2, 1, "20");

        // SORT by column 2 (the numbers)
        sheet.set_value(0, 3, "=SORT(A1:B3,2)");

        // Should be sorted by score: Bob(10), Charlie(20), Alice(30)
        assert_eq!(sheet.get_display(0, 3), "Bob");
        assert_eq!(sheet.get_display(0, 4), "10");
        assert_eq!(sheet.get_display(1, 3), "Charlie");
        assert_eq!(sheet.get_display(1, 4), "20");
        assert_eq!(sheet.get_display(2, 3), "Alice");
        assert_eq!(sheet.get_display(2, 4), "30");
    }

    #[test]
    fn test_sort_text_alphabetical() {
        let mut sheet = Sheet::new(SheetId(1), 10, 10);

        // Set up text data
        sheet.set_value(0, 0, "Banana");
        sheet.set_value(1, 0, "Apple");
        sheet.set_value(2, 0, "Cherry");

        // SORT alphabetically
        sheet.set_value(0, 2, "=SORT(A1:A3)");

        // Should be: Apple, Banana, Cherry
        assert_eq!(sheet.get_display(0, 2), "Apple");
        assert_eq!(sheet.get_display(1, 2), "Banana");
        assert_eq!(sheet.get_display(2, 2), "Cherry");
    }

    #[test]
    fn sort_order_minus_one_is_descending() {
        // Excel's sort_order is 1 or -1. It was read as a boolean, and -1 is
        // truthy, so this sorted ascending.
        let mut sheet = Sheet::new(SheetId(1), 10, 10);
        sheet.set_value(0, 0, "10");
        sheet.set_value(1, 0, "30");
        sheet.set_value(2, 0, "20");
        sheet.set_value(0, 2, "=SORT(A1:A3,1,-1)");
        assert_eq!(sheet.get_display(0, 2), "30");
        assert_eq!(sheet.get_display(1, 2), "20");
        assert_eq!(sheet.get_display(2, 2), "10");
        sheet.set_value(0, 3, "=SORT(A1:A3,1,1)");
        assert_eq!(sheet.get_display(0, 3), "10");
        sheet.set_value(0, 4, "=SORT(A1:A3,1,2)");
        assert!(sheet.get_display(0, 4).starts_with("#"), "sort_order 2 is an error");
    }

    #[test]
    fn sort_descending_keeps_ties_in_order() {
        // Reversing an ascending sort also reversed rows with equal keys.
        let mut sheet = Sheet::new(SheetId(1), 10, 10);
        for (r, (name, score)) in [("Ana", "2"), ("Bo", "1"), ("Cy", "2"), ("Di", "1")].iter().enumerate() {
            sheet.set_value(r, 0, name);
            sheet.set_value(r, 1, score);
        }
        sheet.set_value(0, 3, "=SORT(A1:B4,2,-1)");
        let names: Vec<String> = (0..4).map(|r| sheet.get_display(r, 3)).collect();
        assert_eq!(names, ["Ana", "Cy", "Bo", "Di"]);
    }

    #[test]
    fn transpose_keeps_text() {
        // Every cell used to be read as a number, so text became 0.
        let mut sheet = Sheet::new(SheetId(1), 10, 10);
        sheet.set_value(0, 0, "Ana");
        sheet.set_value(0, 1, "10");
        sheet.set_value(1, 0, "Bo");
        sheet.set_value(0, 3, "=TRANSPOSE(A1:B2)");
        assert_eq!(sheet.get_display(0, 3), "Ana");
        assert_eq!(sheet.get_display(0, 4), "Bo");
        assert_eq!(sheet.get_display(1, 3), "10");
        // A blank cell transposes to 0, as in Excel.
        assert_eq!(sheet.get_display(1, 4), "0");
    }

    #[test]
    fn filter_include_column_of_typed_booleans() {
        // A typed TRUE is stored as text, and the include column was read as
        // numbers, so this selected nothing.
        let mut sheet = Sheet::new(SheetId(1), 10, 10);
        for (r, (name, keep)) in [("Ana", "TRUE"), ("Bo", "FALSE"), ("Cy", "true")].iter().enumerate() {
            sheet.set_value(r, 0, name);
            sheet.set_value(r, 1, keep);
        }
        sheet.set_value(0, 3, "=FILTER(A1:A3,B1:B3)");
        assert_eq!(sheet.get_display(0, 3), "Ana");
        assert_eq!(sheet.get_display(1, 3), "Cy");
    }

    #[test]
    fn test_unique_single_column() {
        let mut sheet = Sheet::new(SheetId(1), 10, 10);

        // Set up data with duplicates
        sheet.set_value(0, 0, "Apple");
        sheet.set_value(1, 0, "Banana");
        sheet.set_value(2, 0, "Apple");  // duplicate
        sheet.set_value(3, 0, "Cherry");
        sheet.set_value(4, 0, "Banana"); // duplicate

        // UNIQUE should return: Apple, Banana, Cherry (first occurrence order)
        sheet.set_value(0, 2, "=UNIQUE(A1:A5)");

        assert_eq!(sheet.get_display(0, 2), "Apple");
        assert_eq!(sheet.get_display(1, 2), "Banana");
        assert_eq!(sheet.get_display(2, 2), "Cherry");
        // No more rows
        assert_eq!(sheet.get_display(3, 2), "");
    }

    #[test]
    fn test_unique_multi_column() {
        let mut sheet = Sheet::new(SheetId(1), 10, 10);

        // Set up 2-column data with duplicate rows
        sheet.set_value(0, 0, "Alice");   sheet.set_value(0, 1, "30");
        sheet.set_value(1, 0, "Bob");     sheet.set_value(1, 1, "20");
        sheet.set_value(2, 0, "Alice");   sheet.set_value(2, 1, "30"); // duplicate row
        sheet.set_value(3, 0, "Alice");   sheet.set_value(3, 1, "25"); // different score

        // UNIQUE should return 3 rows: (Alice,30), (Bob,20), (Alice,25)
        sheet.set_value(0, 3, "=UNIQUE(A1:B4)");

        assert_eq!(sheet.get_display(0, 3), "Alice");
        assert_eq!(sheet.get_display(0, 4), "30");
        assert_eq!(sheet.get_display(1, 3), "Bob");
        assert_eq!(sheet.get_display(1, 4), "20");
        assert_eq!(sheet.get_display(2, 3), "Alice");
        assert_eq!(sheet.get_display(2, 4), "25");
        // No fourth row
        assert_eq!(sheet.get_display(3, 3), "");
    }

    #[test]
    fn test_unique_case_insensitive() {
        let mut sheet = Sheet::new(SheetId(1), 10, 10);

        // Set up data with case differences
        sheet.set_value(0, 0, "Apple");
        sheet.set_value(1, 0, "APPLE");  // same word, different case
        sheet.set_value(2, 0, "Banana");

        // UNIQUE should treat as duplicates (case-insensitive)
        sheet.set_value(0, 2, "=UNIQUE(A1:A3)");

        // Should return: Apple (first occurrence), Banana
        assert_eq!(sheet.get_display(0, 2), "Apple");
        assert_eq!(sheet.get_display(1, 2), "Banana");
        assert_eq!(sheet.get_display(2, 2), "");
    }

    #[test]
    fn test_unique_numeric() {
        let mut sheet = Sheet::new(SheetId(1), 10, 10);

        // Set up numeric data with duplicates
        sheet.set_value(0, 0, "10");
        sheet.set_value(1, 0, "20");
        sheet.set_value(2, 0, "10");  // duplicate
        sheet.set_value(3, 0, "30");

        sheet.set_value(0, 2, "=UNIQUE(A1:A4)");

        assert_eq!(sheet.get_display(0, 2), "10");
        assert_eq!(sheet.get_display(1, 2), "20");
        assert_eq!(sheet.get_display(2, 2), "30");
        assert_eq!(sheet.get_display(3, 2), "");
    }

    #[test]
    fn test_filter_basic() {
        let mut sheet = Sheet::new(SheetId(1), 10, 10);

        // Set up data: names in A, scores in B, pass/fail in C (1=pass, 0=fail)
        sheet.set_value(0, 0, "Alice");   sheet.set_value(0, 1, "85"); sheet.set_value(0, 2, "1");
        sheet.set_value(1, 0, "Bob");     sheet.set_value(1, 1, "45"); sheet.set_value(1, 2, "0");
        sheet.set_value(2, 0, "Charlie"); sheet.set_value(2, 1, "72"); sheet.set_value(2, 2, "1");
        sheet.set_value(3, 0, "Diana");   sheet.set_value(3, 1, "38"); sheet.set_value(3, 2, "0");

        // FILTER by pass column (C1:C4)
        sheet.set_value(0, 4, "=FILTER(A1:B4,C1:C4)");

        // Should return only passing students: Alice, Charlie
        assert_eq!(sheet.get_display(0, 4), "Alice");
        assert_eq!(sheet.get_display(0, 5), "85");
        assert_eq!(sheet.get_display(1, 4), "Charlie");
        assert_eq!(sheet.get_display(1, 5), "72");
        // No third row
        assert_eq!(sheet.get_display(2, 4), "");
    }

    #[test]
    fn test_filter_no_matches() {
        let mut sheet = Sheet::new(SheetId(1), 10, 10);

        // Set up data where all fail filter
        sheet.set_value(0, 0, "Apple");  sheet.set_value(0, 1, "0");
        sheet.set_value(1, 0, "Banana"); sheet.set_value(1, 1, "0");

        // FILTER with all zeros (no matches)
        sheet.set_value(0, 3, "=FILTER(A1:A2,B1:B2)");

        // Should return #CALC! error
        assert!(sheet.get_display(0, 3).contains("#CALC!"));
    }

    #[test]
    fn test_filter_single_column() {
        let mut sheet = Sheet::new(SheetId(1), 10, 10);

        // Set up single column with filter criteria
        sheet.set_value(0, 0, "10"); sheet.set_value(0, 1, "1");
        sheet.set_value(1, 0, "20"); sheet.set_value(1, 1, "0");
        sheet.set_value(2, 0, "30"); sheet.set_value(2, 1, "1");
        sheet.set_value(3, 0, "40"); sheet.set_value(3, 1, "1");

        // FILTER numbers where criteria is true
        sheet.set_value(0, 3, "=FILTER(A1:A4,B1:B4)");

        assert_eq!(sheet.get_display(0, 3), "10");
        assert_eq!(sheet.get_display(1, 3), "30");
        assert_eq!(sheet.get_display(2, 3), "40");
        assert_eq!(sheet.get_display(3, 3), "");
    }

    #[test]
    fn test_filter_combined_with_sort() {
        let mut sheet = Sheet::new(SheetId(1), 15, 15);

        // Set up data
        sheet.set_value(0, 0, "Alice");   sheet.set_value(0, 1, "85"); sheet.set_value(0, 2, "1");
        sheet.set_value(1, 0, "Bob");     sheet.set_value(1, 1, "92"); sheet.set_value(1, 2, "1");
        sheet.set_value(2, 0, "Charlie"); sheet.set_value(2, 1, "45"); sheet.set_value(2, 2, "0");
        sheet.set_value(3, 0, "Diana");   sheet.set_value(3, 1, "78"); sheet.set_value(3, 2, "1");

        // First filter passing students
        sheet.set_value(0, 5, "=FILTER(A1:B4,C1:C4)");
        // Then reference that spilled range to sort by score
        // Note: This tests that SORT can work with spilled data

        // Verify filter works
        assert_eq!(sheet.get_display(0, 5), "Alice");
        assert_eq!(sheet.get_display(1, 5), "Bob");
        assert_eq!(sheet.get_display(2, 5), "Diana");
    }

    #[test]
    fn test_filter_include_semantics() {
        // Lock behavior: FILTER treats non-zero as TRUE, zero as FALSE
        // Text is NOT coerced - it evaluates to 0.0 (FALSE)
        let mut sheet = Sheet::new(SheetId(1), 10, 10);

        // Test with various include values
        sheet.set_value(0, 0, "A"); sheet.set_value(0, 1, "1");      // 1 = TRUE
        sheet.set_value(1, 0, "B"); sheet.set_value(1, 1, "0");      // 0 = FALSE
        sheet.set_value(2, 0, "C"); sheet.set_value(2, 1, "-1");     // -1 = TRUE (non-zero)
        sheet.set_value(3, 0, "D"); sheet.set_value(3, 1, "0.001");  // 0.001 = TRUE (non-zero)

        sheet.set_value(0, 3, "=FILTER(A1:A4,B1:B4)");

        // Should include: A (1), C (-1), D (0.001)
        assert_eq!(sheet.get_display(0, 3), "A");
        assert_eq!(sheet.get_display(1, 3), "C");
        assert_eq!(sheet.get_display(2, 3), "D");
        assert_eq!(sheet.get_display(3, 3), ""); // No fourth row
    }

    #[test]
    fn test_spill_shrinks_clears_old_receivers() {
        // When a spill range shrinks, old receivers outside the new range must be cleared
        let mut sheet = Sheet::new(SheetId(1), 10, 10);

        // Create a 5-row spill
        sheet.set_value(0, 0, "=SEQUENCE(5,1)");

        // Verify all 5 rows are filled
        assert_eq!(sheet.get_display(0, 0), "1");
        assert_eq!(sheet.get_display(4, 0), "5");
        assert!(sheet.is_spill_receiver(4, 0));

        // Now change to a 2-row spill
        sheet.set_value(0, 0, "=SEQUENCE(2,1)");

        // Verify new spill is 2 rows
        assert_eq!(sheet.get_display(0, 0), "1");
        assert_eq!(sheet.get_display(1, 0), "2");

        // Old receivers (rows 2, 3, 4) should be cleared
        assert_eq!(sheet.get_display(2, 0), "");
        assert_eq!(sheet.get_display(3, 0), "");
        assert_eq!(sheet.get_display(4, 0), "");

        // Old receivers should no longer be marked as receivers
        assert!(!sheet.is_spill_receiver(2, 0));
        assert!(!sheet.is_spill_receiver(3, 0));
        assert!(!sheet.is_spill_receiver(4, 0));
    }

    #[test]
    fn test_row_column_without_arguments() {
        let mut sheet = Sheet::new(SheetId(1), 10, 10);

        // ROW() without argument should return the current row (1-indexed)
        sheet.set_value(0, 0, "=ROW()");      // A1 -> 1
        sheet.set_value(4, 0, "=ROW()");      // A5 -> 5
        sheet.set_value(9, 2, "=ROW()");      // C10 -> 10

        assert_eq!(sheet.get_display(0, 0), "1");
        assert_eq!(sheet.get_display(4, 0), "5");
        assert_eq!(sheet.get_display(9, 2), "10");

        // COLUMN() without argument should return the current column (1-indexed)
        sheet.set_value(0, 0, "=COLUMN()");   // A1 -> 1
        sheet.set_value(0, 2, "=COLUMN()");   // C1 -> 3
        sheet.set_value(0, 9, "=COLUMN()");   // J1 -> 10

        assert_eq!(sheet.get_display(0, 0), "1");
        assert_eq!(sheet.get_display(0, 2), "3");
        assert_eq!(sheet.get_display(0, 9), "10");

        // Combined usage
        sheet.set_value(3, 4, "=ROW()+COLUMN()");  // E4 -> 4+5=9
        assert_eq!(sheet.get_display(3, 4), "9");

        // ROW/COLUMN with argument should still work
        sheet.set_value(0, 5, "=ROW(B3)");    // Row of B3 -> 3
        sheet.set_value(0, 6, "=COLUMN(D1)"); // Column of D1 -> 4
        assert_eq!(sheet.get_display(0, 5), "3");
        assert_eq!(sheet.get_display(0, 6), "4");
    }

    // =========================================================================
    // Data Validation Tests
    // =========================================================================

    #[test]
    fn test_validation_list_inline() {
        use crate::validation::ValidationRule;

        let mut sheet = Sheet::new(SheetId(1), 10, 10);

        // Set validation for column A: only "Yes", "No", "Maybe" allowed
        let rule = ValidationRule::list_inline(vec![
            "Yes".into(),
            "No".into(),
            "Maybe".into(),
        ]);
        sheet.set_validation(0, 0, 9, 0, rule);

        // Valid values (case-sensitive match)
        assert!(sheet.validate_cell_input(0, 0, "Yes").is_valid());
        assert!(sheet.validate_cell_input(0, 0, "No").is_valid());
        assert!(sheet.validate_cell_input(0, 0, "Maybe").is_valid());
        assert!(sheet.validate_cell_input(0, 0, "  Yes  ").is_valid()); // Whitespace trimmed

        // Invalid values (case-sensitive - "yes" != "Yes")
        assert!(sheet.validate_cell_input(0, 0, "yes").is_invalid());
        assert!(sheet.validate_cell_input(0, 0, "YES").is_invalid());
        assert!(sheet.validate_cell_input(0, 0, "Invalid").is_invalid());
        assert!(sheet.validate_cell_input(0, 0, "yess").is_invalid());
        assert!(sheet.validate_cell_input(0, 0, "123").is_invalid());

        // Blank is valid by default (ignore_blank = true)
        assert!(sheet.validate_cell_input(0, 0, "").is_valid());
        assert!(sheet.validate_cell_input(0, 0, "  ").is_valid());

        // Cell without validation always valid
        assert!(sheet.validate_cell_input(0, 1, "Anything").is_valid());
    }

    #[test]
    fn test_validation_whole_number_between() {
        use crate::validation::{ValidationRule, NumericConstraint};

        let mut sheet = Sheet::new(SheetId(1), 10, 10);

        // Set validation: whole number between 1 and 100
        let rule = ValidationRule::whole_number(NumericConstraint::between(1, 100));
        sheet.set_cell_validation(0, 0, rule);

        // Valid values
        assert!(sheet.validate_cell_input(0, 0, "1").is_valid());
        assert!(sheet.validate_cell_input(0, 0, "50").is_valid());
        assert!(sheet.validate_cell_input(0, 0, "100").is_valid());

        // Invalid values
        assert!(sheet.validate_cell_input(0, 0, "0").is_invalid());
        assert!(sheet.validate_cell_input(0, 0, "101").is_invalid());
        assert!(sheet.validate_cell_input(0, 0, "-5").is_invalid());
        assert!(sheet.validate_cell_input(0, 0, "50.5").is_invalid()); // Not whole number
        assert!(sheet.validate_cell_input(0, 0, "abc").is_invalid());
    }

    #[test]
    fn test_validation_decimal_greater_than() {
        use crate::validation::{ValidationRule, NumericConstraint};

        let mut sheet = Sheet::new(SheetId(1), 10, 10);

        // Set validation: decimal > 0
        let rule = ValidationRule::decimal(NumericConstraint::greater_than(0));
        sheet.set_cell_validation(0, 0, rule);

        // Valid values
        assert!(sheet.validate_cell_input(0, 0, "0.001").is_valid());
        assert!(sheet.validate_cell_input(0, 0, "1").is_valid());
        assert!(sheet.validate_cell_input(0, 0, "100.5").is_valid());

        // Invalid values
        assert!(sheet.validate_cell_input(0, 0, "0").is_invalid());
        assert!(sheet.validate_cell_input(0, 0, "-1").is_invalid());
        assert!(sheet.validate_cell_input(0, 0, "-0.5").is_invalid());
    }

    #[test]
    fn test_validation_text_length() {
        use crate::validation::{ValidationRule, NumericConstraint, ValidationType};

        let mut sheet = Sheet::new(SheetId(1), 10, 10);

        // Set validation: text length between 3 and 10
        let rule = ValidationRule::new(ValidationType::TextLength(
            NumericConstraint::between(3, 10)
        ));
        sheet.set_cell_validation(0, 0, rule);

        // Valid values
        assert!(sheet.validate_cell_input(0, 0, "abc").is_valid());       // 3 chars
        assert!(sheet.validate_cell_input(0, 0, "hello").is_valid());     // 5 chars
        assert!(sheet.validate_cell_input(0, 0, "0123456789").is_valid()); // 10 chars

        // Invalid values
        assert!(sheet.validate_cell_input(0, 0, "ab").is_invalid());      // 2 chars
        assert!(sheet.validate_cell_input(0, 0, "01234567890").is_invalid()); // 11 chars
    }

    #[test]
    fn test_validation_ignore_blank_false() {
        use crate::validation::{ValidationRule, NumericConstraint};

        let mut sheet = Sheet::new(SheetId(1), 10, 10);

        // Set validation with ignore_blank = false
        let rule = ValidationRule::whole_number(NumericConstraint::between(1, 100))
            .with_ignore_blank(false);
        sheet.set_cell_validation(0, 0, rule);

        // Blank is now invalid
        assert!(sheet.validate_cell_input(0, 0, "").is_invalid());
        assert!(sheet.validate_cell_input(0, 0, "  ").is_invalid());

        // Normal values still validated
        assert!(sheet.validate_cell_input(0, 0, "50").is_valid());
    }

    #[test]
    fn test_validation_clear() {
        use crate::validation::{ValidationRule, NumericConstraint};

        let mut sheet = Sheet::new(SheetId(1), 10, 10);

        // Set validation
        let rule = ValidationRule::whole_number(NumericConstraint::between(1, 100));
        sheet.set_validation(0, 0, 5, 0, rule);

        // Validation active
        assert!(sheet.validate_cell_input(0, 0, "invalid").is_invalid());
        assert!(sheet.has_validation(0, 0));

        // Clear validation
        sheet.clear_validation(0, 0, 5, 0);

        // Validation removed
        assert!(sheet.validate_cell_input(0, 0, "invalid").is_valid());
        assert!(!sheet.has_validation(0, 0));
    }

    #[test]
    fn test_validation_cell_ref_constraint() {
        use crate::validation::{ValidationRule, NumericConstraint, ConstraintValue};

        let mut sheet = Sheet::new(SheetId(1), 10, 10);

        // Set A1 = 100 (the max value)
        sheet.set_value(0, 0, "100");

        // Set validation on B1: value must be <= A1
        let constraint = NumericConstraint {
            operator: crate::validation::ComparisonOperator::LessThanOrEqual,
            value1: ConstraintValue::CellRef("A1".to_string()),
            value2: None,
        };
        let rule = ValidationRule::decimal(constraint);
        sheet.set_cell_validation(0, 1, rule);

        // Valid: <= 100
        assert!(sheet.validate_cell_input(0, 1, "50").is_valid());
        assert!(sheet.validate_cell_input(0, 1, "100").is_valid());

        // Invalid: > 100
        assert!(sheet.validate_cell_input(0, 1, "101").is_invalid());

        // Change A1 to 50, validation should reflect new value
        sheet.set_value(0, 0, "50");
        assert!(sheet.validate_cell_input(0, 1, "50").is_valid());
        assert!(sheet.validate_cell_input(0, 1, "51").is_invalid());
    }

    #[test]
    fn test_validation_cell_ref_constraint_non_numeric() {
        use crate::validation::{ValidationRule, NumericConstraint, ConstraintValue};

        let mut sheet = Sheet::new(SheetId(1), 10, 10);

        // Set A1 = "abc" (non-numeric)
        sheet.set_value(0, 0, "abc");

        // Set validation on B1: value must be <= A1
        let constraint = NumericConstraint {
            operator: crate::validation::ComparisonOperator::LessThanOrEqual,
            value1: ConstraintValue::CellRef("A1".to_string()),
            value2: None,
        };
        let rule = ValidationRule::decimal(constraint);
        sheet.set_cell_validation(0, 1, rule);

        // Any valid number should fail because constraint is not numeric
        let result = sheet.validate_cell_input(0, 1, "50");
        assert!(result.is_invalid());

        // Check error message mentions constraint error
        if let crate::validation::ValidationResult::Invalid { reason, .. } = result {
            assert!(reason.contains("not numeric") || reason.contains("constraint"));
        }
    }

    #[test]
    fn test_validation_cell_ref_constraint_blank() {
        use crate::validation::{ValidationRule, NumericConstraint, ConstraintValue};

        let mut sheet = Sheet::new(SheetId(1), 10, 10);

        // A1 is blank (no value set)

        // Set validation on B1: value must be <= A1
        let constraint = NumericConstraint {
            operator: crate::validation::ComparisonOperator::LessThanOrEqual,
            value1: ConstraintValue::CellRef("A1".to_string()),
            value2: None,
        };
        let rule = ValidationRule::decimal(constraint);
        sheet.set_cell_validation(0, 1, rule);

        // Any valid number should fail because constraint is blank
        let result = sheet.validate_cell_input(0, 1, "50");
        assert!(result.is_invalid());

        // Check error message mentions blank constraint
        if let crate::validation::ValidationResult::Invalid { reason, .. } = result {
            assert!(reason.contains("blank") || reason.contains("constraint"));
        }
    }

    #[test]
    fn test_get_list_items_inline() {
        use crate::validation::ValidationRule;

        let mut sheet = Sheet::new(SheetId(1), 10, 10);

        // Set list validation
        let rule = ValidationRule::list_inline(vec![
            "  Open  ".into(),  // Will be trimmed
            "In Progress".into(),
            "Closed".into(),
        ]);
        sheet.set_cell_validation(0, 0, rule);

        // Get list items
        let list = sheet.get_list_items(0, 0).expect("Should have list");
        assert_eq!(list.items, vec!["Open", "In Progress", "Closed"]);
        assert!(!list.is_truncated);

        // Cell without validation returns None
        assert!(sheet.get_list_items(0, 1).is_none());
    }

    #[test]
    fn test_get_list_items_range() {
        use crate::validation::ValidationRule;

        let mut sheet = Sheet::new(SheetId(1), 10, 10);

        // Set source values in A1:A5
        sheet.set_value(0, 0, "Red");
        sheet.set_value(1, 0, "Green");
        sheet.set_value(2, 0, "Blue");
        // Row 3 is empty
        sheet.set_value(4, 0, "Yellow");

        // Set list validation from range
        let rule = ValidationRule::list_range("A1:A5");
        sheet.set_cell_validation(0, 1, rule);

        // Get list items - should resolve range, skip empty cells
        let list = sheet.get_list_items(0, 1).expect("Should have list");
        assert_eq!(list.items, vec!["Red", "Green", "Blue", "Yellow"]);
        assert!(!list.is_truncated);
    }

    #[test]
    fn test_list_validation_with_range_source() {
        use crate::validation::ValidationRule;

        let mut sheet = Sheet::new(SheetId(1), 10, 10);

        // Set source values
        sheet.set_value(0, 0, "Apple");
        sheet.set_value(1, 0, "Banana");
        sheet.set_value(2, 0, "Cherry");

        // Set list validation from range
        let rule = ValidationRule::list_range("=A1:A3");
        sheet.set_cell_validation(0, 1, rule);

        // Valid values
        assert!(sheet.validate_cell_input(0, 1, "Apple").is_valid());
        assert!(sheet.validate_cell_input(0, 1, "Banana").is_valid());
        assert!(sheet.validate_cell_input(0, 1, "Cherry").is_valid());

        // Invalid values
        assert!(sheet.validate_cell_input(0, 1, "apple").is_invalid()); // Case sensitive
        assert!(sheet.validate_cell_input(0, 1, "Orange").is_invalid());

        // Update source - validation should reflect new values
        sheet.set_value(0, 0, "Orange");
        assert!(sheet.validate_cell_input(0, 1, "Orange").is_valid());
        assert!(sheet.validate_cell_input(0, 1, "Apple").is_invalid());
    }

    #[test]
    fn test_has_list_dropdown() {
        use crate::validation::{ValidationRule, NumericConstraint};

        let mut sheet = Sheet::new(SheetId(1), 10, 10);

        // List validation with dropdown
        let list_rule = ValidationRule::list_inline(vec!["A".into(), "B".into()]);
        sheet.set_cell_validation(0, 0, list_rule);
        assert!(sheet.has_list_dropdown(0, 0));

        // List validation with dropdown disabled
        let list_no_dropdown = ValidationRule::list_inline(vec!["A".into()])
            .with_show_dropdown(false);
        sheet.set_cell_validation(0, 1, list_no_dropdown);
        assert!(!sheet.has_list_dropdown(0, 1));

        // Non-list validation
        let num_rule = ValidationRule::whole_number(NumericConstraint::between(1, 10));
        sheet.set_cell_validation(0, 2, num_rule);
        assert!(!sheet.has_list_dropdown(0, 2));

        // No validation
        assert!(!sheet.has_list_dropdown(0, 3));
    }

    #[test]
    fn test_resolved_list_fingerprint_changes_with_source() {
        use crate::validation::ValidationRule;

        let mut sheet = Sheet::new(SheetId(1), 10, 10);

        // Set source values
        sheet.set_value(0, 0, "A");
        sheet.set_value(1, 0, "B");

        // Set validation
        let rule = ValidationRule::list_range("A1:A2");
        sheet.set_cell_validation(0, 1, rule);

        let list1 = sheet.get_list_items(0, 1).unwrap();
        let fp1 = list1.source_fingerprint;

        // Change source - fingerprint should change
        sheet.set_value(0, 0, "X");
        let list2 = sheet.get_list_items(0, 1).unwrap();
        let fp2 = list2.source_fingerprint;

        assert_ne!(fp1, fp2);
    }

    // ===== Text Spillover Tests =====
    // These verify the engine's cell emptiness detection used by gpui-app's text spill feature.

    /// Regression test: get_formatted_display returns empty for empty cells.
    /// This is critical for text spillover to work correctly - spill should stop
    /// at the first non-empty cell.
    #[test]
    fn test_text_spill_empty_cell_detection() {
        let mut sheet = Sheet::new(SheetId(1), 10, 10);

        // Empty cell should have empty display
        assert!(sheet.get_formatted_display(0, 0).is_empty(),
            "Empty cell should return empty display");

        // Cell with text should have non-empty display
        sheet.set_value(0, 0, "Hello");
        assert!(!sheet.get_formatted_display(0, 0).is_empty(),
            "Text cell should return non-empty display");

        // Cell with number should have non-empty display
        sheet.set_value(0, 1, "42");
        assert!(!sheet.get_formatted_display(0, 1).is_empty(),
            "Number cell should return non-empty display");

        // Cell with formula should have non-empty display
        sheet.set_value(0, 2, "=1+1");
        assert!(!sheet.get_formatted_display(0, 2).is_empty(),
            "Formula cell should return non-empty display");

        // Cell with zero should have non-empty display (zero is a value)
        sheet.set_value(0, 3, "0");
        assert!(!sheet.get_formatted_display(0, 3).is_empty(),
            "Zero cell should return non-empty display");
    }

    /// Test that spill scenario setup is correct: A1 has text, B1 empty, C1 blocks.
    #[test]
    fn test_text_spill_scenario() {
        let mut sheet = Sheet::new(SheetId(1), 10, 10);

        // A1: long text that would spill
        sheet.set_value(0, 0, "This is a very long text that should spill over");

        // B1: empty (should allow spill)
        // (no set_value needed)

        // C1: has value (should block spill)
        sheet.set_value(0, 2, "Block");

        // Verify the spill scenario
        assert!(!sheet.get_formatted_display(0, 0).is_empty(), "A1 should have text");
        assert!(sheet.get_formatted_display(0, 1).is_empty(), "B1 should be empty (allows spill)");
        assert!(!sheet.get_formatted_display(0, 2).is_empty(), "C1 should block spill");
    }

    /// Alignment affects spill: General alignment with number should NOT spill.
    #[test]
    fn test_text_spill_alignment_with_number() {
        use crate::formula::eval::Value;

        let mut sheet = Sheet::new(SheetId(1), 10, 10);

        // Set a number with General alignment (default)
        sheet.set_value(0, 0, "12345.67");
        let format = sheet.get_format(0, 0);
        assert_eq!(format.alignment, crate::cell::Alignment::General);

        // Check computed value is a number
        let value = sheet.get_computed_value(0, 0);
        assert!(matches!(value, Value::Number(_)),
            "12345.67 should be computed as a number");
    }

    // ========== Ellipsis semantics tests ==========
    // These test the conditions that determine whether ellipsis shows vs spill.
    // UI layer shows ellipsis when: text_overflows AND !spill_eligible
    // Spill eligible = left-aligned (or General for text) + adjacent empty cells

    /// Center alignment should NOT spill, so ellipsis should show (if text overflows).
    #[test]
    fn test_ellipsis_shown_when_center_aligned_no_spill() {
        use crate::cell::Alignment;

        let mut sheet = Sheet::new(SheetId(1), 10, 10);

        // Long text in A1 with Center alignment
        sheet.set_value(0, 0, "This is a very long text that would overflow");
        sheet.set_alignment(0, 0, Alignment::Center);

        // B1 is empty (spill would be possible if alignment allowed)
        assert!(sheet.get_formatted_display(0, 1).is_empty());

        // With Center alignment, spill is NOT eligible
        // (resolved alignment is Center, which doesn't spill)
        let format = sheet.get_format(0, 0);
        assert_eq!(format.alignment, Alignment::Center);

        // In UI layer: text_overflows=true, spill_eligible=false → ellipsis shows
    }

    /// Right alignment should NOT spill, so ellipsis should show (if text overflows).
    #[test]
    fn test_ellipsis_shown_when_right_aligned_no_spill() {
        use crate::cell::Alignment;

        let mut sheet = Sheet::new(SheetId(1), 10, 10);

        // Long text in A1 with Right alignment
        sheet.set_value(0, 0, "This is a very long text that would overflow");
        sheet.set_alignment(0, 0, Alignment::Right);

        // B1 is empty
        assert!(sheet.get_formatted_display(0, 1).is_empty());

        // With Right alignment, spill is NOT eligible
        let format = sheet.get_format(0, 0);
        assert_eq!(format.alignment, Alignment::Right);

        // In UI layer: text_overflows=true, spill_eligible=false → ellipsis shows
    }

    /// Left alignment with empty neighbor SHOULD spill, so ellipsis should NOT show.
    #[test]
    fn test_ellipsis_not_shown_when_left_aligned_spill_active() {
        use crate::cell::Alignment;

        let mut sheet = Sheet::new(SheetId(1), 10, 10);

        // Long text in A1 with Left alignment
        sheet.set_value(0, 0, "This is a very long text that would overflow");
        sheet.set_alignment(0, 0, Alignment::Left);

        // B1 is empty - spill is possible
        assert!(sheet.get_formatted_display(0, 1).is_empty());

        // With Left alignment + empty neighbor, spill IS eligible
        let format = sheet.get_format(0, 0);
        assert_eq!(format.alignment, Alignment::Left);

        // In UI layer: text_overflows=true, spill_eligible=true → NO ellipsis (spill active)
    }

    /// General alignment for text should resolve to Left and spill.
    #[test]
    fn test_ellipsis_not_shown_when_general_text_spills() {
        use crate::cell::Alignment;

        let mut sheet = Sheet::new(SheetId(1), 10, 10);

        // Long text in A1 with General alignment (default)
        sheet.set_value(0, 0, "This is a very long text that would overflow");

        // B1 is empty - spill is possible
        assert!(sheet.get_formatted_display(0, 1).is_empty());

        // General alignment
        let format = sheet.get_format(0, 0);
        assert_eq!(format.alignment, Alignment::General);

        // For text values, General resolves to Left → spill IS eligible
        // In UI layer: text_overflows=true, spill_eligible=true → NO ellipsis (spill active)
    }

    /// Left-aligned text with non-empty neighbor should NOT spill, so ellipsis shows.
    #[test]
    fn test_ellipsis_shown_when_left_aligned_blocked_by_neighbor() {
        use crate::cell::Alignment;

        let mut sheet = Sheet::new(SheetId(1), 10, 10);

        // Long text in A1 with Left alignment
        sheet.set_value(0, 0, "This is a very long text that would overflow");
        sheet.set_alignment(0, 0, Alignment::Left);

        // B1 has content - blocks spill
        sheet.set_value(0, 1, "Blocker");
        assert!(!sheet.get_formatted_display(0, 1).is_empty());

        // With Left alignment but blocked neighbor, spill is NOT possible
        // In UI layer: text_overflows=true, spill_eligible=false (blocked) → ellipsis shows
    }

    // =========================================================================
    // Border ship-gate tests (match apply_borders semantics)
    // =========================================================================

    /// Helper: apply "Outline" borders on selection (min_row..=max_row, min_col..=max_col)
    fn apply_outline(sheet: &mut Sheet, min_row: usize, min_col: usize, max_row: usize, max_col: usize) {
        let thin = CellBorder::thin();
        for row in min_row..=max_row {
            for col in min_col..=max_col {
                if row == min_row { sheet.set_border_top(row, col, thin); }
                if row == max_row { sheet.set_border_bottom(row, col, thin); }
                if col == min_col { sheet.set_border_left(row, col, thin); }
                if col == max_col { sheet.set_border_right(row, col, thin); }
            }
        }
    }

    /// Helper: apply "All" borders on selection
    fn apply_all(sheet: &mut Sheet, min_row: usize, min_col: usize, max_row: usize, max_col: usize) {
        let thin = CellBorder::thin();
        for row in min_row..=max_row {
            for col in min_col..=max_col {
                sheet.set_borders(row, col, thin, thin, thin, thin);
            }
        }
    }

    /// Helper: apply "Inside" borders on selection (internal edges only)
    fn apply_inside(sheet: &mut Sheet, min_row: usize, min_col: usize, max_row: usize, max_col: usize) {
        let thin = CellBorder::thin();
        for row in min_row..=max_row {
            for col in min_col..=max_col {
                if row < max_row { sheet.set_border_bottom(row, col, thin); }
                if col < max_col { sheet.set_border_right(row, col, thin); }
            }
        }
    }

    /// Helper: apply "Clear" borders on selection + canonicalize neighbors
    fn apply_clear(sheet: &mut Sheet, min_row: usize, min_col: usize, max_row: usize, max_col: usize) {
        let none = CellBorder::default();
        for row in min_row..=max_row {
            for col in min_col..=max_col {
                sheet.set_borders(row, col, none, none, none, none);
            }
        }
        // Canonicalize: clear inward-facing edges of neighbors
        if min_row > 0 {
            for col in min_col..=max_col {
                sheet.set_border_bottom(min_row - 1, col, none);
            }
        }
        for col in min_col..=max_col {
            if max_row + 1 < sheet.rows {
                sheet.set_border_top(max_row + 1, col, none);
            }
        }
        if min_col > 0 {
            for row in min_row..=max_row {
                sheet.set_border_right(row, min_col - 1, none);
            }
        }
        for row in min_row..=max_row {
            if max_col + 1 < sheet.cols {
                sheet.set_border_left(row, max_col + 1, none);
            }
        }
    }

    #[test]
    fn test_border_outline_single_cell_full_box() {
        let mut sheet = Sheet::new(SheetId(1), 10, 10);
        apply_outline(&mut sheet, 2, 3, 2, 3);
        let f = sheet.get_format(2, 3);
        assert!(f.border_top.is_set(), "top");
        assert!(f.border_right.is_set(), "right");
        assert!(f.border_bottom.is_set(), "bottom");
        assert!(f.border_left.is_set(), "left");
    }

    #[test]
    fn test_border_inside_1xn_vertical_only() {
        // 1×3 selection: (0,0)-(0,2) — inside should produce vertical separators only
        let mut sheet = Sheet::new(SheetId(1), 10, 10);
        apply_inside(&mut sheet, 0, 0, 0, 2);
        // No outer edges
        assert!(!sheet.get_format(0, 0).border_top.is_set(), "no top");
        assert!(!sheet.get_format(0, 0).border_left.is_set(), "no left");
        assert!(!sheet.get_format(0, 0).border_bottom.is_set(), "no bottom on (0,0)");
        assert!(!sheet.get_format(0, 2).border_right.is_set(), "no right on last");
        assert!(!sheet.get_format(0, 2).border_top.is_set(), "no top on last");
        assert!(!sheet.get_format(0, 2).border_bottom.is_set(), "no bottom on last");
        // Internal verticals (written as right edges per precedence)
        assert!(sheet.get_format(0, 0).border_right.is_set(), "right on (0,0)");
        assert!(sheet.get_format(0, 1).border_right.is_set(), "right on (0,1)");
    }

    #[test]
    fn test_border_inside_nx1_horizontal_only() {
        // 3×1 selection: (0,0)-(2,0) — inside should produce horizontal separators only
        let mut sheet = Sheet::new(SheetId(1), 10, 10);
        apply_inside(&mut sheet, 0, 0, 2, 0);
        // No outer edges
        assert!(!sheet.get_format(0, 0).border_top.is_set(), "no top");
        assert!(!sheet.get_format(0, 0).border_left.is_set(), "no left");
        assert!(!sheet.get_format(0, 0).border_right.is_set(), "no right on (0,0)");
        assert!(!sheet.get_format(2, 0).border_bottom.is_set(), "no bottom on last");
        assert!(!sheet.get_format(2, 0).border_left.is_set(), "no left on last");
        assert!(!sheet.get_format(2, 0).border_right.is_set(), "no right on last");
        // Internal horizontals (written as bottom edges per precedence)
        assert!(sheet.get_format(0, 0).border_bottom.is_set(), "bottom on (0,0)");
        assert!(sheet.get_format(1, 0).border_bottom.is_set(), "bottom on (1,0)");
    }

    #[test]
    fn test_border_2x2_inside_cross_outline_box_all_both() {
        // 2×2 selection: (0,0)-(1,1)
        let mut sheet = Sheet::new(SheetId(1), 10, 10);

        // --- Inside: cross only ---
        apply_inside(&mut sheet, 0, 0, 1, 1);
        // Vertical internal: right edge on column 0
        assert!(sheet.get_format(0, 0).border_right.is_set(), "inside: (0,0) right");
        assert!(sheet.get_format(1, 0).border_right.is_set(), "inside: (1,0) right");
        // Horizontal internal: bottom edge on row 0
        assert!(sheet.get_format(0, 0).border_bottom.is_set(), "inside: (0,0) bottom");
        assert!(sheet.get_format(0, 1).border_bottom.is_set(), "inside: (0,1) bottom");
        // No outer edges
        assert!(!sheet.get_format(0, 0).border_top.is_set(), "inside: no top");
        assert!(!sheet.get_format(0, 0).border_left.is_set(), "inside: no left");
        assert!(!sheet.get_format(1, 1).border_bottom.is_set(), "inside: no bottom");
        assert!(!sheet.get_format(1, 1).border_right.is_set(), "inside: no right");

        // Reset
        let mut sheet = Sheet::new(SheetId(1), 10, 10);

        // --- Outline: box only ---
        apply_outline(&mut sheet, 0, 0, 1, 1);
        // Outer edges
        assert!(sheet.get_format(0, 0).border_top.is_set(), "outline: top-left top");
        assert!(sheet.get_format(0, 0).border_left.is_set(), "outline: top-left left");
        assert!(sheet.get_format(1, 1).border_bottom.is_set(), "outline: bot-right bottom");
        assert!(sheet.get_format(1, 1).border_right.is_set(), "outline: bot-right right");
        // No internal edges
        assert!(!sheet.get_format(0, 0).border_right.is_set(), "outline: no internal right");
        assert!(!sheet.get_format(0, 0).border_bottom.is_set(), "outline: no internal bottom");

        // Reset
        let mut sheet = Sheet::new(SheetId(1), 10, 10);

        // --- All: box + cross ---
        apply_all(&mut sheet, 0, 0, 1, 1);
        for row in 0..=1 {
            for col in 0..=1 {
                let f = sheet.get_format(row, col);
                assert!(f.border_top.is_set(), "all: ({},{}) top", row, col);
                assert!(f.border_right.is_set(), "all: ({},{}) right", row, col);
                assert!(f.border_bottom.is_set(), "all: ({},{}) bottom", row, col);
                assert!(f.border_left.is_set(), "all: ({},{}) left", row, col);
            }
        }
    }

    #[test]
    fn test_border_clear_canonicalizes_neighbors() {
        let mut sheet = Sheet::new(SheetId(1), 10, 10);
        let thin = CellBorder::thin();

        // Set up: borders on (1,1) and its neighbors
        sheet.set_borders(1, 1, thin, thin, thin, thin);
        // Neighbor above has bottom border pointing into selection
        sheet.set_border_bottom(0, 1, thin);
        // Neighbor below has top border pointing into selection
        sheet.set_border_top(2, 1, thin);
        // Neighbor left has right border pointing into selection
        sheet.set_border_right(1, 0, thin);
        // Neighbor right has left border pointing into selection
        sheet.set_border_left(1, 2, thin);

        // Clear selection (1,1)-(1,1)
        apply_clear(&mut sheet, 1, 1, 1, 1);

        // Selection cell cleared
        let f = sheet.get_format(1, 1);
        assert!(!f.border_top.is_set(), "sel top cleared");
        assert!(!f.border_right.is_set(), "sel right cleared");
        assert!(!f.border_bottom.is_set(), "sel bottom cleared");
        assert!(!f.border_left.is_set(), "sel left cleared");

        // Neighbor inward edges cleared (canonicalization)
        assert!(!sheet.get_format(0, 1).border_bottom.is_set(), "above bottom cleared");
        assert!(!sheet.get_format(2, 1).border_top.is_set(), "below top cleared");
        assert!(!sheet.get_format(1, 0).border_right.is_set(), "left right cleared");
        assert!(!sheet.get_format(1, 2).border_left.is_set(), "right left cleared");
    }

    #[test]
    fn test_border_undo_restores_via_set_format() {
        // Simulates undo by saving before/after format and restoring
        let mut sheet = Sheet::new(SheetId(1), 10, 10);

        // Record "before" format
        let before_00 = sheet.get_format(0, 0);
        let before_01 = sheet.get_format(0, 1);
        let before_10 = sheet.get_format(1, 0);
        let before_11 = sheet.get_format(1, 1);

        // Apply All borders to 2×2
        apply_all(&mut sheet, 0, 0, 1, 1);

        // Verify borders are set
        assert!(sheet.get_format(0, 0).border_top.is_set());
        assert!(sheet.get_format(1, 1).border_bottom.is_set());

        // Simulate undo: restore "before" formats
        sheet.set_format(0, 0, before_00.clone());
        sheet.set_format(0, 1, before_01.clone());
        sheet.set_format(1, 0, before_10.clone());
        sheet.set_format(1, 1, before_11.clone());

        // All borders removed (back to default)
        for row in 0..=1 {
            for col in 0..=1 {
                let f = sheet.get_format(row, col);
                assert!(!f.border_top.is_set(), "undo ({},{}) top", row, col);
                assert!(!f.border_right.is_set(), "undo ({},{}) right", row, col);
                assert!(!f.border_bottom.is_set(), "undo ({},{}) bottom", row, col);
                assert!(!f.border_left.is_set(), "undo ({},{}) left", row, col);
            }
        }
    }

    // =========================================================================
    // Merged Regions
    // =========================================================================

    #[test]
    fn test_merged_region_basic() {
        let m = MergedRegion::new(1, 2, 3, 5);
        assert_eq!(m.top_left(), (1, 2));
        assert_eq!(m.rows(), 3);
        assert_eq!(m.cols(), 4);
        assert_eq!(m.cell_count(), 12);
        assert!(!m.is_degenerate());

        assert!(m.contains(1, 2));
        assert!(m.contains(3, 5));
        assert!(m.contains(2, 3));
        assert!(!m.contains(0, 2));
        assert!(!m.contains(1, 6));
        assert!(!m.contains(4, 2));

        let single = MergedRegion::new(0, 0, 0, 0);
        assert!(single.is_degenerate());
    }

    #[test]
    fn test_merge_index_lookup() {
        let mut sheet = Sheet::new(SheetId(1), 10, 10);
        sheet.add_merge(MergedRegion::new(0, 0, 2, 2)).unwrap();

        // All 9 cells in the 3×3 region should find the merge
        for r in 0..=2 {
            for c in 0..=2 {
                assert!(
                    sheet.get_merge(r, c).is_some(),
                    "expected merge at ({}, {})",
                    r,
                    c
                );
            }
        }
        // Outside the region
        assert!(sheet.get_merge(3, 0).is_none());
        assert!(sheet.get_merge(0, 3).is_none());

        // Origin vs hidden
        assert!(sheet.is_merge_origin(0, 0));
        assert!(!sheet.is_merge_hidden(0, 0));
        assert!(!sheet.is_merge_origin(1, 1));
        assert!(sheet.is_merge_hidden(1, 1));
    }

    #[test]
    fn test_add_merge_overlap_rejected() {
        let mut sheet = Sheet::new(SheetId(1), 10, 10);
        sheet.add_merge(MergedRegion::new(0, 0, 2, 2)).unwrap();

        // Overlapping merge should fail
        let result = sheet.add_merge(MergedRegion::new(1, 1, 3, 3));
        assert!(result.is_err());
        assert!(result.unwrap_err().contains("overlaps"));

        // Non-overlapping merge should succeed
        assert!(sheet.add_merge(MergedRegion::new(0, 3, 2, 5)).is_ok());
    }

    #[test]
    fn test_add_merge_degenerate_ignored() {
        let mut sheet = Sheet::new(SheetId(1), 10, 10);
        // 1×1 merge is silently ignored
        sheet.add_merge(MergedRegion::new(0, 0, 0, 0)).unwrap();
        assert!(sheet.merged_regions.is_empty());
    }

    #[test]
    fn test_remove_merge() {
        let mut sheet = Sheet::new(SheetId(1), 10, 10);
        sheet.add_merge(MergedRegion::new(0, 0, 2, 2)).unwrap();
        assert_eq!(sheet.merged_regions.len(), 1);

        let removed = sheet.remove_merge((0, 0));
        assert!(removed.is_some());
        assert!(sheet.merged_regions.is_empty());
        assert!(sheet.get_merge(0, 0).is_none());

        // Removing non-existent merge returns None
        assert!(sheet.remove_merge((5, 5)).is_none());
    }

    #[test]
    fn test_merge_insert_row_shift() {
        let mut sheet = Sheet::new(SheetId(1), 20, 10);
        // Merge at rows 5-7
        sheet.add_merge(MergedRegion::new(5, 0, 7, 2)).unwrap();

        // Insert 2 rows at row 3 (above merge) → merge shifts to 7-9
        sheet.insert_rows(3, 2);
        let m = &sheet.merged_regions[0];
        assert_eq!(m.start, (7, 0));
        assert_eq!(m.end, (9, 2));
    }

    #[test]
    fn test_merge_insert_row_expand() {
        let mut sheet = Sheet::new(SheetId(1), 20, 10);
        // Merge at rows 5-7
        sheet.add_merge(MergedRegion::new(5, 0, 7, 2)).unwrap();

        // Insert 2 rows at row 6 (inside merge) → merge expands to 5-9
        sheet.insert_rows(6, 2);
        let m = &sheet.merged_regions[0];
        assert_eq!(m.start, (5, 0));
        assert_eq!(m.end, (9, 2));
    }

    #[test]
    fn test_merge_insert_row_below() {
        let mut sheet = Sheet::new(SheetId(1), 20, 10);
        sheet.add_merge(MergedRegion::new(5, 0, 7, 2)).unwrap();

        // Insert below merge → no change
        sheet.insert_rows(8, 2);
        let m = &sheet.merged_regions[0];
        assert_eq!(m.start, (5, 0));
        assert_eq!(m.end, (7, 2));
    }

    #[test]
    fn test_merge_delete_row_shrink() {
        let mut sheet = Sheet::new(SheetId(1), 20, 10);
        // Merge at rows 5-9 (5 rows)
        sheet.add_merge(MergedRegion::new(5, 0, 9, 2)).unwrap();

        // Delete 2 rows at row 6 (inside merge) → merge shrinks to 5-7
        sheet.delete_rows(6, 2);
        let m = &sheet.merged_regions[0];
        assert_eq!(m.start, (5, 0));
        assert_eq!(m.end, (7, 2));
    }

    #[test]
    fn test_merge_delete_row_degenerate() {
        let mut sheet = Sheet::new(SheetId(1), 20, 10);
        // Merge at rows 5-6, cols 0-0 (2×1)
        sheet.add_merge(MergedRegion::new(5, 0, 6, 0)).unwrap();

        // Delete row 5 → merge becomes 1×1 → removed as degenerate
        sheet.delete_rows(5, 1);
        assert!(sheet.merged_regions.is_empty());
    }

    #[test]
    fn test_merge_delete_row_above() {
        let mut sheet = Sheet::new(SheetId(1), 20, 10);
        sheet.add_merge(MergedRegion::new(5, 0, 7, 2)).unwrap();

        // Delete 2 rows above merge → merge shifts up
        sheet.delete_rows(2, 2);
        let m = &sheet.merged_regions[0];
        assert_eq!(m.start, (3, 0));
        assert_eq!(m.end, (5, 2));
    }

    #[test]
    fn test_merge_insert_col_shift() {
        let mut sheet = Sheet::new(SheetId(1), 10, 20);
        sheet.add_merge(MergedRegion::new(0, 5, 2, 7)).unwrap();

        // Insert 2 cols at col 3 (left of merge) → merge shifts right
        sheet.insert_cols(3, 2);
        let m = &sheet.merged_regions[0];
        assert_eq!(m.start, (0, 7));
        assert_eq!(m.end, (2, 9));
    }

    #[test]
    fn test_merge_insert_col_expand() {
        let mut sheet = Sheet::new(SheetId(1), 10, 20);
        sheet.add_merge(MergedRegion::new(0, 5, 2, 7)).unwrap();

        // Insert 2 cols at col 6 (inside merge) → merge expands
        sheet.insert_cols(6, 2);
        let m = &sheet.merged_regions[0];
        assert_eq!(m.start, (0, 5));
        assert_eq!(m.end, (2, 9));
    }

    #[test]
    fn test_merge_delete_col_shrink() {
        let mut sheet = Sheet::new(SheetId(1), 10, 20);
        sheet.add_merge(MergedRegion::new(0, 5, 2, 9)).unwrap();

        // Delete 2 cols at col 6 (inside merge) → merge shrinks
        sheet.delete_cols(6, 2);
        let m = &sheet.merged_regions[0];
        assert_eq!(m.start, (0, 5));
        assert_eq!(m.end, (2, 7));
    }

    #[test]
    fn test_merge_delete_band_clips_top() {
        let mut sheet = Sheet::new(SheetId(1), 20, 10);
        // Merge at rows 5-9, cols 0-2
        sheet.add_merge(MergedRegion::new(5, 0, 9, 2)).unwrap();

        // Delete rows 3-6 (band starts above merge, extends into it)
        sheet.delete_rows(3, 4);
        let m = &sheet.merged_regions[0];
        // Top rows clipped: merge origin moves to row 3, bottom shifts up by 4
        assert_eq!(m.start, (3, 0));
        assert_eq!(m.end, (5, 2));
        assert_eq!(m.rows(), 3); // 5 rows → lost 2 inside → 3 remain
    }

    #[test]
    fn test_merge_delete_band_clips_bottom() {
        let mut sheet = Sheet::new(SheetId(1), 20, 10);
        // Merge at rows 5-9, cols 0-2
        sheet.add_merge(MergedRegion::new(5, 0, 9, 2)).unwrap();

        // Delete rows 8-11 (band starts inside merge, extends below)
        sheet.delete_rows(8, 4);
        let m = &sheet.merged_regions[0];
        assert_eq!(m.start, (5, 0));
        assert_eq!(m.end, (7, 2));
        assert_eq!(m.rows(), 3); // bottom clipped
    }

    #[test]
    fn test_merge_delete_band_degenerates_wide() {
        let mut sheet = Sheet::new(SheetId(1), 20, 10);
        // 3×4 merge
        sheet.add_merge(MergedRegion::new(5, 0, 7, 3)).unwrap();

        // Delete all 3 rows of the merge → fully consumed → gone
        sheet.delete_rows(5, 3);
        assert!(sheet.merged_regions.is_empty());
    }

    #[test]
    fn test_merge_delete_col_band_degenerates() {
        let mut sheet = Sheet::new(SheetId(1), 10, 20);
        // 2×2 merge
        sheet.add_merge(MergedRegion::new(0, 5, 1, 6)).unwrap();

        // Delete both columns → degenerate → removed
        sheet.delete_cols(5, 2);
        assert!(sheet.merged_regions.is_empty());
    }

    #[test]
    fn test_merge_serde_roundtrip() {
        let mut sheet = Sheet::new(SheetId(1), 10, 10);
        sheet.add_merge(MergedRegion::new(0, 0, 2, 3)).unwrap();
        sheet.add_merge(MergedRegion::new(5, 5, 7, 8)).unwrap();

        let json = serde_json::to_string(&sheet).unwrap();
        let mut loaded: Sheet = serde_json::from_str(&json).unwrap();

        // merged_regions should be preserved
        assert_eq!(loaded.merged_regions.len(), 2);
        assert_eq!(loaded.merged_regions[0], MergedRegion::new(0, 0, 2, 3));
        assert_eq!(loaded.merged_regions[1], MergedRegion::new(5, 5, 7, 8));

        // merge_index is serde(skip), so rebuild it
        loaded.rebuild_merge_index();
        assert!(loaded.get_merge(0, 0).is_some());
        assert!(loaded.get_merge(6, 6).is_some());
        assert!(loaded.get_merge(3, 3).is_none());
    }

    // =========================================================================
    // set_merges() + undo/value restoration tests
    // =========================================================================

    /// Trust anchor: merge with data loss → undo restores values and topology.
    /// Simulates the app-level undo sequence using only engine APIs:
    ///   1. Put values in A1 ("keep") and B1 ("lose")
    ///   2. Snapshot before merges, clear B1, add merge A1:C1
    ///   3. Undo: set_merges(before), restore B1 value
    ///   4. Assert: B1 == "lose", no merge exists
    #[test]
    fn test_set_merges_undo_restores_values_and_topology() {
        let mut sheet = Sheet::new(SheetId(1), 10, 10);

        // Step 1: populate cells
        sheet.set_value(0, 0, "keep");
        sheet.set_value(0, 1, "lose");
        assert_eq!(sheet.get_raw(0, 0), "keep");
        assert_eq!(sheet.get_raw(0, 1), "lose");

        // Step 2: merge A1:C1 (simulating merge_cells_confirmed)
        let before = sheet.merged_regions.clone();
        assert!(before.is_empty());

        // Record cleared values (B1 has data)
        let cleared_values: Vec<(usize, usize, String)> = vec![(0, 1, "lose".to_string())];

        // Clear non-origin values
        sheet.set_value(0, 1, "");

        // Add merge
        sheet.add_merge(MergedRegion::new(0, 0, 0, 2)).unwrap();
        let after = sheet.merged_regions.clone();
        assert_eq!(after.len(), 1);

        // Verify merged state
        assert_eq!(sheet.get_raw(0, 0), "keep");
        assert_eq!(sheet.get_raw(0, 1), "");
        assert!(sheet.get_merge(0, 1).is_some());

        // Step 3: undo — restore topology first, then values
        sheet.set_merges(before);
        for (row, col, value) in &cleared_values {
            sheet.set_value(*row, *col, value);
        }

        // Step 4: assert fully restored
        assert!(sheet.merged_regions.is_empty());
        assert!(sheet.get_merge(0, 1).is_none());
        assert_eq!(sheet.get_raw(0, 0), "keep");
        assert_eq!(sheet.get_raw(0, 1), "lose");
    }

    /// Redo after undo: clear values first, then set merges.
    #[test]
    fn test_set_merges_redo_clears_values_and_reapplies_topology() {
        let mut sheet = Sheet::new(SheetId(1), 10, 10);
        sheet.set_value(0, 0, "keep");
        sheet.set_value(0, 1, "lose");

        // Merge
        let before = sheet.merged_regions.clone();
        sheet.set_value(0, 1, "");
        sheet.add_merge(MergedRegion::new(0, 0, 0, 2)).unwrap();
        let after = sheet.merged_regions.clone();
        let cleared_values: Vec<(usize, usize, String)> = vec![(0, 1, "lose".to_string())];

        // Undo
        sheet.set_merges(before);
        sheet.set_value(0, 1, "lose");
        assert_eq!(sheet.get_raw(0, 1), "lose");
        assert!(sheet.merged_regions.is_empty());

        // Redo: clear values first, then apply merge topology
        for (row, col, _) in &cleared_values {
            sheet.set_value(*row, *col, "");
        }
        sheet.set_merges(after);

        // Assert redo state
        assert_eq!(sheet.merged_regions.len(), 1);
        assert_eq!(sheet.get_raw(0, 0), "keep");
        assert_eq!(sheet.get_raw(0, 1), "");
        assert!(sheet.get_merge(0, 1).is_some());
    }

    /// set_merges replaces contained merges correctly during undo.
    #[test]
    fn test_set_merges_contained_merge_undo_restores_inner() {
        let mut sheet = Sheet::new(SheetId(1), 10, 10);

        // Create inner merge B2:C3 with value "inner"
        sheet.set_value(1, 1, "inner");
        sheet.add_merge(MergedRegion::new(1, 1, 2, 2)).unwrap();
        let before = sheet.merged_regions.clone();
        assert_eq!(before.len(), 1);

        // Merge A1:D4 (contains B2:C3)
        // Cleared values: B2 has "inner"
        let cleared_values: Vec<(usize, usize, String)> = vec![(1, 1, "inner".to_string())];

        // Remove contained merge, clear values, add new merge
        sheet.remove_merge((1, 1));
        sheet.set_value(1, 1, "");
        sheet.add_merge(MergedRegion::new(0, 0, 3, 3)).unwrap();
        let after = sheet.merged_regions.clone();
        assert_eq!(after.len(), 1);

        // Undo: restore before topology + values
        sheet.set_merges(before);
        for (row, col, value) in &cleared_values {
            sheet.set_value(*row, *col, value);
        }

        // Assert: inner merge restored with value
        assert_eq!(sheet.merged_regions.len(), 1);
        assert_eq!(sheet.merged_regions[0], MergedRegion::new(1, 1, 2, 2));
        assert_eq!(sheet.get_raw(1, 1), "inner");
        assert!(sheet.get_merge(0, 0).is_none()); // A1:D4 merge gone
    }

    // =========================================================================
    // Merge border resolution tests
    // =========================================================================

    #[test]
    fn test_resolve_merge_borders_no_borders() {
        let mut sheet = Sheet::new(SheetId(1), 10, 10);
        sheet.add_merge(MergedRegion::new(1, 1, 3, 3)).unwrap();
        let merge = sheet.get_merge(1, 1).unwrap().clone();
        let (top, right, bottom, left) = sheet.resolve_merge_borders(&merge);
        assert!(!top.is_set());
        assert!(!right.is_set());
        assert!(!bottom.is_set());
        assert!(!left.is_set());
    }

    #[test]
    fn test_resolve_merge_borders_uniform_thin() {
        use crate::cell::{CellBorder, BorderStyle};
        let mut sheet = Sheet::new(SheetId(1), 10, 10);
        sheet.add_merge(MergedRegion::new(1, 1, 3, 3)).unwrap();

        // Set thin borders on all edge cells
        for c in 1..=3 {
            let mut fmt = sheet.get_format(1, c);
            fmt.border_top = CellBorder::thin();
            sheet.set_format(1, c, fmt);
            let mut fmt = sheet.get_format(3, c);
            fmt.border_bottom = CellBorder::thin();
            sheet.set_format(3, c, fmt);
        }
        for r in 1..=3 {
            let mut fmt = sheet.get_format(r, 1);
            fmt.border_left = CellBorder::thin();
            sheet.set_format(r, 1, fmt);
            let mut fmt = sheet.get_format(r, 3);
            fmt.border_right = CellBorder::thin();
            sheet.set_format(r, 3, fmt);
        }

        let merge = sheet.get_merge(1, 1).unwrap().clone();
        let (top, right, bottom, left) = sheet.resolve_merge_borders(&merge);
        assert_eq!(top.style, BorderStyle::Thin);
        assert_eq!(right.style, BorderStyle::Thin);
        assert_eq!(bottom.style, BorderStyle::Thin);
        assert_eq!(left.style, BorderStyle::Thin);
    }

    #[test]
    fn test_resolve_merge_borders_mixed_precedence() {
        use crate::cell::{CellBorder, BorderStyle};
        let mut sheet = Sheet::new(SheetId(1), 10, 10);
        sheet.add_merge(MergedRegion::new(2, 2, 4, 5)).unwrap();

        // Top edge: col 2 = Thin, col 3 = Medium, col 4 = None, col 5 = Thick
        let mut fmt = sheet.get_format(2, 2);
        fmt.border_top = CellBorder::thin();
        sheet.set_format(2, 2, fmt);

        let mut fmt = sheet.get_format(2, 3);
        fmt.border_top = CellBorder { style: BorderStyle::Medium, color: None };
        sheet.set_format(2, 3, fmt);

        // col 4: no border (default)

        let mut fmt = sheet.get_format(2, 5);
        fmt.border_top = CellBorder { style: BorderStyle::Thick, color: None };
        sheet.set_format(2, 5, fmt);

        let merge = sheet.get_merge(2, 2).unwrap().clone();
        let (top, _right, _bottom, _left) = sheet.resolve_merge_borders(&merge);
        // Thick wins: it's the strongest
        assert_eq!(top.style, BorderStyle::Thick);
    }

    #[test]
    fn test_resolve_merge_borders_single_styled_cell() {
        use crate::cell::{CellBorder, BorderStyle};
        let mut sheet = Sheet::new(SheetId(1), 10, 10);
        sheet.add_merge(MergedRegion::new(0, 0, 2, 4)).unwrap();

        // Only one cell on the right edge has a border
        let mut fmt = sheet.get_format(1, 4);
        fmt.border_right = CellBorder { style: BorderStyle::Medium, color: None };
        sheet.set_format(1, 4, fmt);

        let merge = sheet.get_merge(0, 0).unwrap().clone();
        let (_top, right, _bottom, _left) = sheet.resolve_merge_borders(&merge);
        // Medium wins even though other right-edge cells have no border
        assert_eq!(right.style, BorderStyle::Medium);
    }

    #[test]
    fn test_adjacent_merges_shared_border() {
        use crate::cell::{CellBorder, BorderStyle};
        let mut sheet = Sheet::new(SheetId(1), 10, 10);
        // Merge A: (1,1)→(2,3), Merge B: (3,1)→(4,3) — share horizontal border
        sheet.add_merge(MergedRegion::new(1, 1, 2, 3)).unwrap();
        sheet.add_merge(MergedRegion::new(3, 1, 4, 3)).unwrap();

        // Set bottom border on merge A (via edge cell)
        let mut fmt = sheet.get_format(2, 2);
        fmt.border_bottom = CellBorder { style: BorderStyle::Medium, color: None };
        sheet.set_format(2, 2, fmt);

        // Set top border on merge B (via edge cell) — thinner than A's bottom
        let mut fmt = sheet.get_format(3, 1);
        fmt.border_top = CellBorder::thin();
        sheet.set_format(3, 1, fmt);

        // Merge A's resolved bottom should be Medium
        let merge_a = sheet.get_merge(1, 1).unwrap().clone();
        let (_, _, a_bottom, _) = sheet.resolve_merge_borders(&merge_a);
        assert_eq!(a_bottom.style, BorderStyle::Medium);

        // Merge B's resolved top should be Thin
        let merge_b = sheet.get_merge(3, 1).unwrap().clone();
        let (b_top, _, _, _) = sheet.resolve_merge_borders(&merge_b);
        assert_eq!(b_top.style, BorderStyle::Thin);

        // At the renderer level, single-ownership (top+left) means:
        // - Merge A's bottom cells never draw bottom (right+bottom not drawn)
        // - Merge B's top cells draw top = max(B_resolved_top, A_resolved_bottom)
        //   = max(Thin, Medium) = Medium
        // This is validated in the app layer, not here. But the resolution data
        // for both merges is independently correct.
    }

    #[test]
    fn test_edge_consolidation_intentional() {
        use crate::cell::{CellBorder, BorderStyle};
        // Lock-in test: edge consolidation is deliberate.
        // Only one cell on the top edge has Thick; the resolved top is Thick for
        // the entire edge, not piecewise.
        let mut sheet = Sheet::new(SheetId(1), 10, 10);
        sheet.add_merge(MergedRegion::new(2, 2, 4, 6)).unwrap(); // 3×5 merge

        // Only one cell on the top edge gets a thick border
        let mut fmt = sheet.get_format(2, 4);
        fmt.border_top = CellBorder { style: BorderStyle::Thick, color: None };
        sheet.set_format(2, 4, fmt);

        let merge = sheet.get_merge(2, 2).unwrap().clone();
        let (top, _, _, _) = sheet.resolve_merge_borders(&merge);

        // Edge consolidation: entire top edge is Thick (not just the segment at col 4)
        assert_eq!(top.style, BorderStyle::Thick);
    }

    #[test]
    fn test_outer_border_draw() {
        use crate::cell::{CellBorder, BorderStyle, max_border};
        // Verify that bottom/right borders are resolvable for cells at the boundary.
        // In the single-ownership model, a cell normally doesn't draw its bottom/right.
        // At the viewport boundary, we resolve bottom as max(own_bottom, below_top)
        // and right as max(own_right, right_left). This test verifies the resolution.
        let mut sheet = Sheet::new(SheetId(1), 10, 10);

        // Set a bottom border on cell (5, 3)
        let mut fmt = sheet.get_format(5, 3);
        fmt.border_bottom = CellBorder { style: BorderStyle::Thin, color: None };
        sheet.set_format(5, 3, fmt);

        // Set a top border on cell (6, 3) — this would normally draw the shared edge
        let mut fmt = sheet.get_format(6, 3);
        fmt.border_top = CellBorder { style: BorderStyle::Medium, color: None };
        sheet.set_format(6, 3, fmt);

        // At the viewport boundary (row 5 is last visible), cell (5,3) must draw bottom.
        // Resolution: max(own_bottom=Thin, below_top=Medium) = Medium
        let own_bottom = sheet.get_format(5, 3).border_bottom;
        let below_top = sheet.get_format(6, 3).border_top;
        let resolved = max_border(own_bottom, below_top);
        assert_eq!(resolved.style, BorderStyle::Medium);
        assert!(resolved.is_set());

        // Similarly for right border: set right on (3,5) and left on (3,6)
        let mut fmt = sheet.get_format(3, 5);
        fmt.border_right = CellBorder { style: BorderStyle::Thick, color: None };
        sheet.set_format(3, 5, fmt);

        let mut fmt = sheet.get_format(3, 6);
        fmt.border_left = CellBorder { style: BorderStyle::Thin, color: None };
        sheet.set_format(3, 6, fmt);

        let own_right = sheet.get_format(3, 5).border_right;
        let right_left = sheet.get_format(3, 6).border_left;
        let resolved = max_border(own_right, right_left);
        assert_eq!(resolved.style, BorderStyle::Thick);
    }

    #[test]
    fn test_merge_at_viewport_boundary() {
        use crate::cell::{CellBorder, BorderStyle};
        // A merge touching the viewport edge must expose its resolved bottom/right
        // borders for boundary drawing. The renderer calls resolve_merge_borders()
        // and uses the bottom/right edges when the merge perimeter is at the boundary.
        let mut sheet = Sheet::new(SheetId(1), 20, 20);
        sheet.add_merge(MergedRegion::new(3, 5, 7, 9)).unwrap(); // 5×5 merge

        // Set bottom border on the merge's bottom edge cells
        let mut fmt = sheet.get_format(7, 6);
        fmt.border_bottom = CellBorder { style: BorderStyle::Medium, color: None };
        sheet.set_format(7, 6, fmt);

        // Set right border on the merge's right edge cells
        let mut fmt = sheet.get_format(5, 9);
        fmt.border_right = CellBorder { style: BorderStyle::Thick, color: None };
        sheet.set_format(5, 9, fmt);

        let merge = sheet.get_merge(3, 5).unwrap().clone();
        let (_, right, bottom, _) = sheet.resolve_merge_borders(&merge);

        // Edge consolidation: the entire bottom edge gets Medium,
        // the entire right edge gets Thick
        assert_eq!(bottom.style, BorderStyle::Medium);
        assert_eq!(right.style, BorderStyle::Thick);

        // is_merge_hidden returns true for all non-origin cells (text suppression).
        // The origin is (3,5); all others are hidden for text purposes.
        assert!(sheet.is_merge_origin(3, 5));
        assert!(!sheet.is_merge_origin(3, 6));
        assert!(sheet.is_merge_hidden(6, 7)); // interior — text hidden
        assert!(sheet.is_merge_hidden(7, 7)); // perimeter but not origin — text hidden

        // Borders are drawn on perimeter cells by the renderer using
        // get_merge() + resolve_merge_borders(), not is_merge_hidden().
        // Verify perimeter cells are in the merge and can access resolved borders.
        assert!(sheet.get_merge(7, 7).is_some()); // bottom-edge cell is in merge
        assert!(sheet.get_merge(5, 9).is_some()); // right-edge cell is in merge
    }

    #[test]
    fn test_gridline_suppression_boundary_guard() {
        // Verify the invariants for gridline suppression at data boundaries:
        // - At data_row == 0: no top gridline (header provides separation)
        // - At col == 0: no left gridline (row header provides separation)
        // These are renderer-level guards (data_row > 0, col > 0) documented here
        // as regression protection. The boundary pass (is_last_visible_row/col)
        // handles the opposite edge (viewport bottom/right).
        let sheet = Sheet::new(SheetId(1), 10, 10);

        // At row 0: top border is structurally absent (no cell above)
        // The renderer guards with `if data_row > 0 { draw top gridline }`
        assert!(sheet.get_format(0, 0).border_top.style == crate::cell::BorderStyle::None);

        // At col 0: left border is structurally absent (no cell left)
        assert!(sheet.get_format(0, 0).border_left.style == crate::cell::BorderStyle::None);

        // Merge at row 0: interior gridlines still suppressed
        let mut sheet = Sheet::new(SheetId(1), 10, 10);
        sheet.add_merge(MergedRegion::new(0, 0, 2, 2)).unwrap();
        // Interior cell (1,1) is hidden — no gridlines drawn here
        assert!(sheet.is_merge_hidden(1, 1));
        // Origin (0,0) is not hidden — it's the merge anchor
        assert!(!sheet.is_merge_hidden(0, 0));
        // Perimeter cell (2,1) is hidden for text but borders are resolved
        // via get_merge() in the renderer. Verify it's in the merge.
        assert!(sheet.is_merge_hidden(2, 1)); // non-origin = hidden for text
        let merge = sheet.get_merge(2, 1).unwrap();
        assert_eq!(merge.start, (0, 0));
        assert_eq!(merge.end, (2, 2));
        // Bottom edge cell: renderer checks `data_row < merge.end.0` for interior suppression
        // (2,1) has data_row == merge.end.0, so bottom_in_merge is false — gridline not suppressed
        assert_eq!(2, merge.end.0); // at bottom edge, not interior
    }

    /// Deterministic test: has_any_borders goes true→false through clear paths.
    /// Locks in the invariant that scan_border_flag() is called after border removal.
    #[test]
    fn test_has_any_borders_true_to_false() {
        let mut sheet = Sheet::new(SheetId(99), 100, 100);
        assert!(!sheet.has_any_borders, "new sheet should have no borders");

        // Set a border → flag goes true
        let thin = CellBorder::thin();
        let none = CellBorder::default();
        sheet.set_borders(3, 3, thin, none, none, none);
        assert!(sheet.has_any_borders, "flag should be true after setting a border");

        // Clear that border → flag should still be true (set_borders doesn't auto-clear flag)
        sheet.set_borders(3, 3, none, none, none, none);
        assert!(sheet.has_any_borders, "flag stays true until scan (conservative)");

        // Rescan → flag goes false (the only bordered cell was cleared)
        sheet.scan_border_flag();
        assert!(!sheet.has_any_borders, "flag should be false after scan with no borders");

        // Set border again, then clear via set_format(default) → same pattern
        sheet.set_border_top(5, 5, thin);
        assert!(sheet.has_any_borders);
        sheet.set_format(5, 5, CellFormat::default());
        sheet.scan_border_flag();
        assert!(!sheet.has_any_borders, "flag should be false after clearing format + scan");

        // Multiple bordered cells: clearing one leaves flag true
        sheet.set_borders(0, 0, thin, thin, thin, thin);
        sheet.set_borders(1, 1, thin, none, none, none);
        assert!(sheet.has_any_borders);
        sheet.set_borders(0, 0, none, none, none, none);
        sheet.scan_border_flag();
        assert!(sheet.has_any_borders, "flag stays true: cell (1,1) still has a border");
        sheet.set_borders(1, 1, none, none, none, none);
        sheet.scan_border_flag();
        assert!(!sheet.has_any_borders, "flag false after all borders cleared + scan");
    }

    /// has_any_borders stays correct through delete_rows (which calls scan_border_flag).
    #[test]
    fn test_has_any_borders_after_delete_rows() {
        let mut sheet = Sheet::new(SheetId(99), 100, 100);
        let thin = CellBorder::thin();

        // Border on row 5 only
        sheet.set_border_top(5, 0, thin);
        assert!(sheet.has_any_borders);

        // Delete rows 0..5 (includes row 5) → border is gone, flag should clear
        sheet.delete_rows(0, 6);
        assert!(!sheet.has_any_borders, "flag should be false after deleting the only bordered row");

        // Border on row 10, delete rows 0..3 (doesn't touch row 10) → flag stays true
        sheet.set_border_top(10, 0, thin);
        assert!(sheet.has_any_borders);
        sheet.delete_rows(0, 3);
        assert!(sheet.has_any_borders, "flag stays true: bordered row shifted but still exists");
    }

    /// has_any_borders stays correct through delete_cols (which calls scan_border_flag).
    #[test]
    fn test_has_any_borders_after_delete_cols() {
        let mut sheet = Sheet::new(SheetId(99), 100, 100);
        let thin = CellBorder::thin();

        // Border on col 5 only
        sheet.set_border_left(0, 5, thin);
        assert!(sheet.has_any_borders);

        // Delete cols 0..6 (includes col 5) → border is gone
        sheet.delete_cols(0, 6);
        assert!(!sheet.has_any_borders, "flag should be false after deleting the only bordered col");
    }

    // ========================================================================
    // Merged cell redirect tests
    // ========================================================================

    #[test]
    fn test_merge_origin_coord() {
        let mut sheet = Sheet::new(SheetId(1), 10, 10);
        // Merge A1:C1 (row 0, cols 0..2)
        sheet.add_merge(MergedRegion::new(0, 0, 0, 2)).unwrap();

        // Non-merged cell passes through
        assert_eq!(sheet.merge_origin_coord(5, 5), (5, 5));

        // Merge origin passes through (start == coord, no-op)
        assert_eq!(sheet.merge_origin_coord(0, 0), (0, 0));

        // Hidden cells redirect to origin
        assert_eq!(sheet.merge_origin_coord(0, 1), (0, 0));
        assert_eq!(sheet.merge_origin_coord(0, 2), (0, 0));
    }

    #[test]
    fn test_set_value_redirects_to_origin() {
        let mut sheet = Sheet::new(SheetId(1), 10, 10);
        sheet.set_value(0, 0, "Hello");
        sheet.add_merge(MergedRegion::new(0, 0, 0, 2)).unwrap();

        // Write to hidden cell B1 — should land on A1
        sheet.set_value(0, 1, "World");
        assert_eq!(sheet.get_display(0, 0), "World"); // A1 changed
        assert_eq!(sheet.get_display(0, 1), "");       // B1 stays empty
    }

    #[test]
    fn test_clear_cell_redirects_to_origin() {
        let mut sheet = Sheet::new(SheetId(1), 10, 10);
        sheet.set_value(0, 0, "Hello");
        sheet.add_merge(MergedRegion::new(0, 0, 0, 2)).unwrap();

        // Clear hidden cell B1 — should clear A1
        sheet.clear_cell(0, 1);
        assert_eq!(sheet.get_display(0, 0), ""); // A1 cleared
    }

    #[test]
    fn test_set_value_preserves_hidden_style() {
        let mut sheet = Sheet::new(SheetId(1), 10, 10);
        sheet.add_merge(MergedRegion::new(0, 0, 0, 2)).unwrap();

        // Set bold on hidden cell B1
        sheet.toggle_bold(0, 1);
        assert!(sheet.get_format(0, 1).bold);

        // Write value to B1 — redirects to A1
        sheet.set_value(0, 1, "123");

        // A1 has the value
        assert_eq!(sheet.get_display(0, 0), "123");
        // B1 still has bold format
        assert!(sheet.get_format(0, 1).bold);
        // B1 has no stored value
        assert_eq!(sheet.get_display(0, 1), "");
    }

    #[test]
    fn test_set_format_no_redirect() {
        let mut sheet = Sheet::new(SheetId(1), 10, 10);
        sheet.add_merge(MergedRegion::new(0, 0, 0, 2)).unwrap();

        // Set format on hidden cell B1 → should stay on B1, not redirect to A1
        sheet.toggle_bold(0, 1);
        assert!(sheet.get_format(0, 1).bold);
        assert!(!sheet.get_format(0, 0).bold); // A1 is NOT affected
    }

    #[test]
    fn test_clear_cell_preserves_hidden_style() {
        let mut sheet = Sheet::new(SheetId(1), 10, 10);
        sheet.set_value(0, 0, "Hello");
        sheet.add_merge(MergedRegion::new(0, 0, 0, 2)).unwrap();

        // Set bold on hidden cell B1
        sheet.toggle_bold(0, 1);
        assert!(sheet.get_format(0, 1).bold);

        // Clear B1 — redirects to A1, clears origin value
        sheet.clear_cell(0, 1);

        // A1 value cleared
        assert_eq!(sheet.get_display(0, 0), "");
        // B1 format still bold (clear_cell only removes value, not sibling formats)
        assert!(sheet.get_format(0, 1).bold);
    }

    #[test]
    fn test_set_cycle_error_preserves_hidden_style() {
        let mut sheet = Sheet::new(SheetId(1), 10, 10);
        sheet.add_merge(MergedRegion::new(0, 0, 0, 2)).unwrap();

        // Only formula cells can be cycle members: give the origin one.
        sheet.set_value(0, 0, "=A1+1");

        // Set bold on hidden cell B1
        sheet.toggle_bold(0, 1);
        assert!(sheet.get_format(0, 1).bold);

        // Cycle error on B1 — redirects to origin A1
        sheet.set_cycle_error(0, 1);

        // Origin shows the cycle error and keeps its formula (#95)
        assert_eq!(sheet.get_display(0, 0), "#CYCLE!");
        assert_eq!(sheet.get_raw(0, 0), "=A1+1");
        // B1 style unchanged
        assert!(sheet.get_format(0, 1).bold);
        // B1 has no stored value
        assert_eq!(sheet.get_display(0, 1), "");
    }

    #[test]
    fn test_range_clear_preserves_hidden_styles() {
        let mut sheet = Sheet::new(SheetId(1), 10, 10);
        sheet.set_value(0, 0, "Hello");
        sheet.add_merge(MergedRegion::new(0, 0, 0, 2)).unwrap();

        // Set bold on hidden cell B1
        sheet.toggle_bold(0, 1);
        assert!(sheet.get_format(0, 1).bold);

        // Simulate a range clear: clear each cell in A1:C1
        // This is what delete_selection does (loops over selection calling clear_cell)
        for col in 0..=2 {
            sheet.clear_cell(0, col);
        }

        // A1 value should be cleared (cleared directly + redirects from B1/C1)
        assert_eq!(sheet.get_display(0, 0), "");
        // B1 format still bold — clear_cell only removes the value at origin,
        // it does NOT touch sibling cell formats
        assert!(sheet.get_format(0, 1).bold);
    }

    // =========================================================================
    // Merge rendering ship-gate tests
    // =========================================================================

    #[test]
    fn test_merge_overlaps_viewport_fully_inside() {
        // Merge (2,2)→(4,5), viewport scroll=(0,0) visible=(10,10)
        let m = MergedRegion::new(2, 2, 4, 5);
        assert!(m.overlaps_viewport(0, 0, 10, 10));
    }

    #[test]
    fn test_merge_overlaps_viewport_partially_visible_top_left() {
        // Merge starts above and left of viewport, extends into it
        let m = MergedRegion::new(0, 0, 3, 3);
        assert!(m.overlaps_viewport(2, 2, 10, 10)); // bottom-right quadrant visible
    }

    #[test]
    fn test_merge_overlaps_viewport_partially_visible_bottom_right() {
        // Merge extends past viewport bottom-right
        let m = MergedRegion::new(8, 8, 15, 15);
        assert!(m.overlaps_viewport(5, 5, 10, 10)); // top-left quadrant visible
    }

    #[test]
    fn test_merge_overlaps_viewport_entirely_above() {
        let m = MergedRegion::new(0, 0, 2, 5);
        assert!(!m.overlaps_viewport(5, 0, 10, 10));
    }

    #[test]
    fn test_merge_overlaps_viewport_entirely_below() {
        let m = MergedRegion::new(20, 0, 22, 5);
        assert!(!m.overlaps_viewport(5, 0, 10, 10));
    }

    #[test]
    fn test_merge_overlaps_viewport_entirely_left() {
        let m = MergedRegion::new(0, 0, 5, 2);
        assert!(!m.overlaps_viewport(0, 5, 10, 10));
    }

    #[test]
    fn test_merge_overlaps_viewport_entirely_right() {
        let m = MergedRegion::new(0, 20, 5, 25);
        assert!(!m.overlaps_viewport(0, 5, 10, 10));
    }

    #[test]
    fn test_merge_overlaps_viewport_edge_touching_bottom() {
        // Merge end row == scroll_row (just barely visible)
        let m = MergedRegion::new(3, 0, 5, 3);
        assert!(m.overlaps_viewport(5, 0, 10, 10)); // row 5 is first visible
    }

    #[test]
    fn test_merge_overlaps_viewport_edge_just_outside() {
        // Merge end row == scroll_row - 1 (just outside)
        let m = MergedRegion::new(0, 0, 4, 3);
        assert!(!m.overlaps_viewport(5, 0, 10, 10));
    }

    #[test]
    fn test_merge_overlaps_viewport_single_cell_merge() {
        // 1x1 merges are degenerate and ignored, but test the geometry anyway
        let m = MergedRegion::new(5, 5, 5, 5);
        assert!(m.overlaps_viewport(5, 5, 1, 1));
        assert!(!m.overlaps_viewport(6, 5, 1, 1));
    }

    #[test]
    fn test_merge_get_merge_covers_all_cells() {
        // Ship-gate: the spill overlay guard is:
        //   if sheet.get_merge(row, col).is_some() { continue; }
        // This test verifies get_merge() returns Some for EVERY cell inside a
        // merge (origin + all hidden), and None for cells outside.
        let mut sheet = Sheet::new(SheetId(1), 10, 10);
        sheet.add_merge(MergedRegion::new(2, 3, 4, 6)).unwrap();

        // Every cell inside the merge must return Some
        for r in 2..=4 {
            for c in 3..=6 {
                assert!(
                    sheet.get_merge(r, c).is_some(),
                    "get_merge({}, {}) should be Some (inside merge)",
                    r, c
                );
            }
        }
        // Cells adjacent to the merge must return None
        assert!(sheet.get_merge(1, 3).is_none(), "above merge");
        assert!(sheet.get_merge(2, 7).is_none(), "right of merge");
        assert!(sheet.get_merge(5, 3).is_none(), "below merge");
        assert!(sheet.get_merge(2, 2).is_none(), "left of merge");
    }

    #[test]
    fn test_merge_with_text_still_detected_by_get_merge() {
        // Ship-gate: even after setting a value on a merged cell,
        // get_merge() must still return Some. This is the actual predicate
        // the spill overlay uses to skip merged cells.
        let mut sheet = Sheet::new(SheetId(1), 10, 10);
        sheet.add_merge(MergedRegion::new(1, 1, 3, 4)).unwrap();

        // Set a long text value on the origin cell
        sheet.set_value(1, 1, "This is a very long text that would normally spill");

        // Origin still detected as merged
        assert!(sheet.get_merge(1, 1).is_some());
        assert!(sheet.is_merge_origin(1, 1));

        // Hidden cells still detected as merged
        assert!(sheet.get_merge(2, 3).is_some());
        assert!(sheet.is_merge_hidden(2, 3));

        // Value redirects to origin — hidden cells have no independent value
        assert_eq!(sheet.get_display(1, 1), "This is a very long text that would normally spill");
    }

    #[test]
    fn test_merge_pixel_rect_uniform_widths() {
        // Ship-gate: verify x/y offsets with uniform column/row sizes.
        // Merge (2,3)→(4,5), scroll at (0,0), all cols=80px, all rows=25px
        let m = MergedRegion::new(2, 3, 4, 5);
        let (x, y, w, h) = m.pixel_rect(0, 0, |_| 80.0, |_| 25.0);

        // x = cols 0,1,2 before merge start = 3 * 80 = 240
        assert_eq!(x, 240.0);
        // y = rows 0,1 before merge start = 2 * 25 = 50
        assert_eq!(y, 50.0);
        // width = cols 3,4,5 = 3 * 80 = 240
        assert_eq!(w, 240.0);
        // height = rows 2,3,4 = 3 * 25 = 75
        assert_eq!(h, 75.0);
    }

    #[test]
    fn test_merge_pixel_rect_with_scroll_offset() {
        // Ship-gate: when scrolled, x/y should only sum widths/heights
        // from scroll position to merge start — not from col 0.
        let m = MergedRegion::new(5, 8, 7, 10);
        // Scroll at row 3, col 5. All cols=100px, all rows=20px.
        let (x, y, w, h) = m.pixel_rect(3, 5, |_| 100.0, |_| 20.0);

        // x = cols 5,6,7 before merge start at col 8 = 3 * 100 = 300
        assert_eq!(x, 300.0);
        // y = rows 3,4 before merge start at row 5 = 2 * 20 = 40
        assert_eq!(y, 40.0);
        // width = cols 8,9,10 = 3 * 100 = 300
        assert_eq!(w, 300.0);
        // height = rows 5,6,7 = 3 * 20 = 60
        assert_eq!(h, 60.0);
    }

    #[test]
    fn test_merge_pixel_rect_variable_widths() {
        // Ship-gate: non-uniform col widths (resized columns).
        // Merge (1,2)→(3,4), scroll at (0,0).
        let m = MergedRegion::new(1, 2, 3, 4);
        let col_widths = [60.0, 80.0, 120.0, 50.0, 90.0]; // cols 0-4
        let row_heights = [20.0, 30.0, 25.0, 35.0]; // rows 0-3
        let (x, y, w, h) = m.pixel_rect(
            0, 0,
            |c| col_widths.get(c).copied().unwrap_or(80.0),
            |r| row_heights.get(r).copied().unwrap_or(25.0),
        );

        // x = col 0 (60) + col 1 (80) = 140
        assert_eq!(x, 140.0);
        // y = row 0 (20) = 20
        assert_eq!(y, 20.0);
        // width = col 2 (120) + col 3 (50) + col 4 (90) = 260
        assert_eq!(w, 260.0);
        // height = row 1 (30) + row 2 (25) + row 3 (35) = 90
        assert_eq!(h, 90.0);
    }

    #[test]
    fn test_merge_pixel_rect_scroll_past_merge_start() {
        // Edge case: scroll position is past the merge start.
        // Preserve negative origins so viewport clipping does not relocate text.
        let m = MergedRegion::new(2, 3, 5, 6);
        let (x, y, _w, _h) = m.pixel_rect(4, 5, |_| 80.0, |_| 25.0);

        assert_eq!(y, -50.0);
        assert_eq!(x, -160.0);
    }

    #[test]
    fn merge_across_frozen_column_keeps_one_text_origin_and_right_edge() {
        let m = MergedRegion::new(10, 0, 10, 2);
        let widths = [210.0, 168.0, 70.0];
        let (x, _, width, _) = m.pixel_rect(1, 1, |c| widths[c], |_| 20.0);
        assert_eq!(x, -210.0);
        assert_eq!(x + width, 238.0); // Only columns B and C remain in this pane.
    }

    #[test]
    fn test_merge_rect_width_height_span() {
        // Lock-in: the range iteration for width/height covers exactly the right cells.
        let m = MergedRegion::new(2, 3, 5, 7);
        assert_eq!(m.rows(), 4); // rows 2,3,4,5
        assert_eq!(m.cols(), 5); // cols 3,4,5,6,7

        let cols: Vec<usize> = (m.start.1..=m.end.1).collect();
        assert_eq!(cols, vec![3, 4, 5, 6, 7]);
        let rows: Vec<usize> = (m.start.0..=m.end.0).collect();
        assert_eq!(rows, vec![2, 3, 4, 5]);
    }

    #[test]
    fn test_get_merge_returns_canonical_origin() {
        // For every cell (r, c) inside a merge, get_merge(r, c).unwrap().start
        // must equal the merge origin. This is the invariant that navigation
        // depends on: "snap to merge.start from any cell" always yields the origin.
        let mut sheet = Sheet::new(SheetId(1), 20, 20);
        sheet.add_merge(MergedRegion::new(1, 1, 3, 4)).unwrap(); // B2:E4
        sheet.add_merge(MergedRegion::new(5, 0, 5, 2)).unwrap(); // A6:C6

        // Every cell in first merge should resolve to origin (1, 1)
        for r in 1..=3 {
            for c in 1..=4 {
                let merge = sheet.get_merge(r, c)
                    .unwrap_or_else(|| panic!("get_merge({}, {}) should return Some", r, c));
                assert_eq!(merge.start, (1, 1), "cell ({}, {}) should have origin (1, 1)", r, c);
            }
        }

        // Every cell in second merge should resolve to origin (5, 0)
        for c in 0..=2 {
            let merge = sheet.get_merge(5, c)
                .unwrap_or_else(|| panic!("get_merge(5, {}) should return Some", c));
            assert_eq!(merge.start, (5, 0), "cell (5, {}) should have origin (5, 0)", c);
        }

        // Cell outside any merge should return None
        assert!(sheet.get_merge(0, 0).is_none());
        assert!(sheet.get_merge(4, 0).is_none());
        assert!(sheet.get_merge(6, 0).is_none());
    }

    /// Regression: set_font_size must persist and be visible to get_format,
    /// and the before/after PartialEq comparison must detect the change.
    /// This is the engine contract that set_font_size_selection relies on.
    #[test]
    fn test_set_font_size_roundtrip_and_partial_eq() {
        let mut sheet = Sheet::new(SheetId(1), 100, 100);

        // Before: default format has no font_size
        let before = sheet.get_format(0, 0);
        assert_eq!(before.font_size, None);

        // Set font_size = 24
        sheet.set_font_size(0, 0, Some(24.0));
        let after = sheet.get_format(0, 0);
        assert_eq!(after.font_size, Some(24.0));

        // PartialEq must detect the change (critical for undo patch generation)
        assert_ne!(before, after, "CellFormat PartialEq must detect font_size change");

        // Clear font_size back to None
        sheet.set_font_size(0, 0, None);
        let cleared = sheet.get_format(0, 0);
        assert_eq!(cleared.font_size, None);
        assert_eq!(before, cleared, "Clearing font_size should restore default equality");
    }

    // ========================================================================
    // Border tests
    // ========================================================================

    #[test]
    fn test_border_set_all_edges() {
        use crate::cell::{BorderStyle, CellBorder};
        let mut sheet = Sheet::new(SheetId(1), 10, 10);

        let red = CellBorder { style: BorderStyle::Thin, color: Some([0xFF, 0x00, 0x00, 0xFF]) };
        sheet.set_borders(0, 0, red, red, red, red);

        let fmt = sheet.get_format(0, 0);
        assert_eq!(fmt.border_top.style, BorderStyle::Thin);
        assert_eq!(fmt.border_top.color, Some([0xFF, 0x00, 0x00, 0xFF]));
        assert_eq!(fmt.border_right.color, Some([0xFF, 0x00, 0x00, 0xFF]));
        assert_eq!(fmt.border_bottom.color, Some([0xFF, 0x00, 0x00, 0xFF]));
        assert_eq!(fmt.border_left.color, Some([0xFF, 0x00, 0x00, 0xFF]));
    }

    #[test]
    fn test_border_individual_edges() {
        use crate::cell::{BorderStyle, CellBorder};
        let mut sheet = Sheet::new(SheetId(1), 10, 10);

        let thin = CellBorder { style: BorderStyle::Thin, color: Some([0x00, 0x00, 0x00, 0xFF]) };

        // Set only top border
        sheet.set_border_top(0, 0, thin);
        let fmt = sheet.get_format(0, 0);
        assert_eq!(fmt.border_top.style, BorderStyle::Thin);
        assert_eq!(fmt.border_right.style, BorderStyle::None);
        assert_eq!(fmt.border_bottom.style, BorderStyle::None);
        assert_eq!(fmt.border_left.style, BorderStyle::None);

        // Set only right border
        sheet.set_border_right(1, 1, thin);
        let fmt = sheet.get_format(1, 1);
        assert_eq!(fmt.border_top.style, BorderStyle::None);
        assert_eq!(fmt.border_right.style, BorderStyle::Thin);
    }

    #[test]
    fn test_border_clear() {
        use crate::cell::{BorderStyle, CellBorder};
        let mut sheet = Sheet::new(SheetId(1), 10, 10);

        let thin = CellBorder { style: BorderStyle::Thin, color: None };
        let none = CellBorder::default();

        // Set borders
        sheet.set_borders(0, 0, thin, thin, thin, thin);

        // Clear them
        sheet.set_borders(0, 0, none, none, none, none);

        let fmt = sheet.get_format(0, 0);
        assert_eq!(fmt.border_top.style, BorderStyle::None);
        assert_eq!(fmt.border_right.style, BorderStyle::None);
        assert_eq!(fmt.border_bottom.style, BorderStyle::None);
        assert_eq!(fmt.border_left.style, BorderStyle::None);
    }

    #[test]
    fn test_border_auto_color_none() {
        use crate::cell::{BorderStyle, CellBorder};
        let mut sheet = Sheet::new(SheetId(1), 10, 10);

        // Auto color = None (theme default)
        let auto = CellBorder { style: BorderStyle::Thin, color: None };
        sheet.set_borders(0, 0, auto, auto, auto, auto);

        let fmt = sheet.get_format(0, 0);
        assert_eq!(fmt.border_top.style, BorderStyle::Thin);
        assert_eq!(fmt.border_top.color, None, "Auto border should have None color");
    }
}
