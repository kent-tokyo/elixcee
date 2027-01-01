//! The runtime: `Engine` runs VBA over a [`Backend`].

use std::collections::{HashMap, HashSet, VecDeque};
use std::sync::atomic::Ordering;
use std::sync::{Arc, Mutex};

use crate::formula;
use crate::parser::ast::{
    AccessModifier, ArrayDim, CalcModeValue, CaseMatch, ClassFieldDef, CollectionTarget, EventDef,
    Expr, ForEachSource, FuncDef, NAV_MEMBERS, ObjectExpr, ObjectTarget, OptionCompare, ParamMode,
    Program, PropertyDef, PropertyKind, RANGE_ADDR_SLOT, SourceSpan, SpannedStmt, Stmt, SubDef,
    VbaBinOp, WithMember, WithTarget,
};
use crate::parser::{self, EntrypointResolution};
pub use elixcee_types::{
    ArrayBound, ArrayShape, CellContent, ExcelError, MAX_ARRAY_ELEMENTS, SpillRect, Text, ThinVec,
    Variant, VbaArray, parse_cell_addr, parse_range_addr, serial_to_display,
};

mod arrays;
mod backend;
mod binding;
mod builtins;
mod calls;
mod class_members;
mod class_objects;
mod engine;
mod eval_expr;
mod exec;
mod exec_control;
mod exec_declare;
mod exec_object;
mod helpers;
mod host_io;
mod host_object;
mod model;
mod record_path;
mod run;
mod state;
mod trace;
mod vba_collections;
mod vba_values;
mod with_blocks;

pub use arrays::*;
pub use backend::*;
pub use binding::*;
pub use engine::*;
pub use helpers::*;
#[doc(hidden)]
pub use host_io::InputBoxAnswer;
#[doc(hidden)]
pub use host_io::dir_wildcard_match;
pub use host_io::*;
#[doc(hidden)]
pub use host_object::host_id;
pub use host_object::*;
pub use model::*;
pub use state::*;
pub use vba_values::*;
