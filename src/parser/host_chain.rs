//! Host mode: multi-step object chains for host applications
//! (`app.ActivePage.Shapes(1).Text`), built from the existing general AST
//! nodes, and hiding Excel's objects. Only `parse_for_host` turns this on; ordinary parsing is unchanged.

use super::*;

/// The first place a macro reaches for one of Excel's global objects.
pub(super) fn excel_object_use(
    tokens: &[Tok],
    spans: &[(u32, u32)],
) -> Option<(String, SourceSpan)> {
    let ident = |at: usize| match tokens.get(at) {
        Some(Tok::Ident(name)) => Some(name.as_str()),
        _ => None,
    };
    (0..tokens.len()).find_map(|at| {
        let name = ident(at)?;
        let previous = at.checked_sub(1).and_then(|before| tokens.get(before));
        // A member of some other object (`shape.Cells`) is the host's.
        if previous == Some(&Tok::Dot) && at.checked_sub(2).and_then(ident) != Some("application") {
            return None;
        }
        let used = match name {
            "activesheet" | "activecell" | "thisworkbook" | "activeworkbook" | "selection" => true,
            "range" | "cells" | "rows" | "columns" | "worksheets" | "sheets" | "workbooks"
            | "worksheetfunction" | "evaluate" => {
                !matches!(tokens.get(at + 1), Some(Tok::Eq))
                    && !matches!(at.checked_sub(1).and_then(ident), Some("as" | "dim"))
            }
            _ => false,
        };
        let (start, end) = *spans.get(at)?;
        used.then(|| (name.to_string(), SourceSpan { start, end }))
    })
}

impl Parser {
    /// Whether the tokens at the cursor are `name.a.b…` or `name.a(…).b…`:
    /// a chain the ordinary parser has no general form for.
    pub(super) fn at_host_chain(&self) -> bool {
        if !self.host_mode || !matches!(self.peek(), Tok::Ident(_)) {
            return false;
        }
        let (mut at, mut members) = (1, 0);
        while *self.peek_at(at) == Tok::Dot && matches!(self.peek_at(at + 1), Tok::Ident(_)) {
            members += 1;
            at += 2;
            if *self.peek_at(at) == Tok::LParen {
                let mut depth = 0usize;
                loop {
                    match self.peek_at(at) {
                        Tok::LParen => depth += 1,
                        Tok::RParen => depth -= 1,
                        Tok::Newline | Tok::Eof => return false,
                        _ => {}
                    }
                    at += 1;
                    if depth == 0 {
                        break;
                    }
                }
            }
        }
        // `Application` is the host's here, so even one member goes to it.
        members >= 2 || (members == 1 && self.is_ident("application"))
    }

    /// Consumes a chain, returning the object in front of the last member,
    /// that member's name and its arguments.
    pub(super) fn parse_host_chain(&mut self) -> Result<(ObjectExpr, String, Vec<Expr>), String> {
        let mut object = ObjectExpr::Var(self.consume_ident()?);
        loop {
            self.expect_tok(Tok::Dot)?;
            let member = self.consume_ident()?;
            let args = if *self.peek() == Tok::LParen {
                self.advance();
                let args = self.parse_arg_list()?;
                self.expect_tok(Tok::RParen)?;
                args
            } else {
                Vec::new()
            };
            if *self.peek() != Tok::Dot {
                return Ok((object, member, args));
            }
            object = ObjectExpr::Nav {
                base: Box::new(object),
                member,
                args,
            };
        }
    }

    /// A chain in statement position: a property write or a method call.
    pub(super) fn parse_host_stmt(&mut self) -> Result<Stmt, String> {
        let (object, member, mut args) = self.parse_host_chain()?;
        if *self.peek() == Tok::Eq {
            if !args.is_empty() {
                return Err(format!("'{member}(…) =' is not supported"));
            }
            self.advance();
            let value = self.parse_expr()?;
            return Ok(Stmt::ObjectPropertySet {
                object,
                property: member,
                value,
            });
        }
        if args.is_empty() && !self.is_stmt_end() {
            args = self.parse_method_call_args()?;
        }
        Ok(Stmt::ObjectMethod {
            object,
            method: member,
            args,
        })
    }
}
