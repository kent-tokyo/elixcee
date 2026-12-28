//! Prototype: multi-step object chains for host applications
//! (`app.ActivePage.Shapes(1).Text`), built from the existing general AST
//! nodes. Only `parse_for_host` turns this on; ordinary parsing is unchanged.

use super::*;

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
        members >= 2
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
