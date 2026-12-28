//! The VBA lexer, parser and syntax tree, from the `elixcee-vba` crate.

#[cfg(feature = "host")]
pub use elixcee_vba::parser::parse_for_host;
pub use elixcee_vba::parser::{
    EntrypointResolution, ParseErrorWithSpan, ast, ast::*, bare_statement_reason,
    find_cross_module_func_collisions, find_cross_module_sub_collisions,
    find_cross_module_type_collisions, find_type_collisions, parse, parse_with_span,
    resolve_entrypoint,
};

// Shared with the runtime; not part of the public API.
pub(crate) use elixcee_vba::parser::{normalize_range_span, range_addr_part};
