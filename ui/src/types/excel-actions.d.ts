/**
 * Excel Action and Execution Types
 */

export type ExcelActionType =
  // Read operations
  | "read_range"
  | "read_sheet_names"
  | "read_table"
  | "read_selection"

  // Write operations
  | "write_range"
  | "write_formula"
  | "insert_picture"
  | "split_cell_text"
  | "fill_range"
  | "edit_range_outline"
  | "edit_table_columns"
  | "edit_sheet_link"
  | "copy_range"
  | "manage_names"
  | "find_replace_range"
  | "remove_duplicates"
  | "freeze_worksheet"
  | "sort_range"
  | "filter_range"
  | "clear_range"
  | "edit_worksheet"
  | "visual_conditional_format"
  | "edit_pivot"
  | "edit_power_query"
  | "checkpoint_workbook"

  // Worksheet operations
  | "create_sheet"
  | "rename_sheet"
  | "delete_sheet"

  // Formatting
  | "format_range"
  | "auto_fit"

  // Tables
  | "create_table"
  | "add_table_row"
  | "sort_table"

  // Charts
  | "create_chart"
  | "configure_chart"

  // Utility
  | "calculate"

  // Pro actions (executed natively via COM in the host VSTO add-in)
  | "ping"
  | "undo"
  | "evaluate"
  | "insert_equation"
  | "execute_mso"
  | "goal_seek"
  | "export_pdf"
  | "create_pivot_table"
  | "capture_range"
  | "add_power_query"
  | "configure_chart_pro"
  | "create_slicer"
  | "protect_sheet"
  | "protect_workbook"
  | "page_setup"

  // Internal host actions (not documented in the agent prompt — used by the UI
  // itself for workbook context, like `ping`)
  | "read_workbook_context"
  | "read_workbook_snapshot"

export interface ExcelAction {
  id: string
  action: ExcelActionType
  params: Record<string, unknown>
  label?: string
}

export interface StepResult {
  id: string
  status: "success" | "error"
  summary: string
  data?: unknown
}
