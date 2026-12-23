//! # sheets_mcp
//!
//! A high-performance MCP server for reading and writing Excel spreadsheets.
//!
//! ## Architecture
//!
//! ```text
//! LLM Client (stdio) → rmcp server → Tool handlers → reader (calamine/umya) / writer (umya)
//! ```
//!
//! Two read paths:
//! - **Fast path (calamine)**: Values only, ~1M cells/sec.
//! - **Format path (umya-spreadsheet)**: Values + formatting.
//!
//! One write path:
//! - **umya-spreadsheet**: Read-modify-write for `.xlsx`. Preserves formulas and formatting.
//!
//! ## MCP Tools (7)
//!
//! | Tool | Description |
//! |------|-------------|
//! | `read_structure` | Workbook structure with preview rows |
//! | `count_sheet_rows` | Fast row/column count |
//! | `get_sheet_range` | Cell values from a range |
//! | `update_cell` | Update a single cell value |
//! | `update_cells` | Paste a 2D array of values |
//! | `insert_rows` | Insert rows copying a template row's format and formulas |
//! | `read_template_metadata` | Drawing text boxes, comments, merged ranges and list validations |

mod drawing_texts;
pub mod error;
pub mod file_source;
pub mod metadata;
pub mod reader;
pub mod rows;
pub mod tools;
pub mod types;
mod validations;
pub mod writer;
