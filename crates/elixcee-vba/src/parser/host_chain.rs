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
    /// Skips a balanced `(…)` starting at offset `at`, returning the offset
    /// after it, or `None` when the line ends first.
    fn after_parens(&self, mut at: usize) -> Option<usize> {
        let mut depth = 0usize;
        loop {
            match self.peek_at(at) {
                Tok::LParen => depth += 1,
                Tok::RParen => depth -= 1,
                Tok::Newline | Tok::Eof => return None,
                _ => {}
            }
            at += 1;
            if depth == 0 {
                return Some(at);
            }
        }
    }

    /// Whether no white space separates token `at` from the next one.
    fn adjacent(&self, at: usize) -> bool {
        matches!(
            (self.spans.get(at), self.spans.get(at + 1)),
            (Some(first), Some(next)) if first.1 == next.0
        )
    }

    /// Whether the tokens at the cursor are a chain the ordinary parser has
    /// no general form for: `name.a.b…`, `name.a(…).b…`, `name(…).a.b…` or,
    /// inside `With`, `.a(…).b…`.
    pub(super) fn at_host_chain(&self) -> bool {
        self.host_chain_members()
            .is_some_and(|(members, application)| members >= 2 || (members == 1 && application))
    }

    /// The number of members of the chain at the cursor, and whether it
    /// starts at `Application`, which is the host's even for one member.
    pub(super) fn host_chain_members(&self) -> Option<(usize, bool)> {
        if !self.host_mode {
            return None;
        }
        let mut at = 0;
        let mut application = false;
        if let Tok::Ident(name) = self.peek() {
            application = name == "application";
            at = 1;
            if *self.peek_at(at) == Tok::LParen {
                at = self.after_parens(at)?;
            }
        } else if *self.peek() != Tok::Dot {
            return None;
        }
        let mut members = 0;
        while *self.peek_at(at) == Tok::Dot
            && matches!(self.peek_at(at + 1), Tok::Ident(_))
            // `MsgBox .Name` is a call with a `With` argument, not a chain.
            && (at == 0 || self.adjacent(self.pos + at - 1))
        {
            members += 1;
            at += 2;
            if *self.peek_at(at) == Tok::LParen {
                at = self.after_parens(at)?;
            }
        }
        Some((members, application))
    }

    fn parse_optional_args(&mut self) -> Result<Vec<Expr>, String> {
        if *self.peek() != Tok::LParen {
            return Ok(Vec::new());
        }
        self.advance();
        let args = self.parse_arg_list()?;
        self.expect_tok(Tok::RParen)?;
        Ok(args)
    }

    /// Consumes a chain, returning the object in front of the last member
    /// (`None` for a single member of the `With` object), that member's
    /// name and its arguments.
    fn parse_host_parts(&mut self) -> Result<(Option<ObjectExpr>, String, Vec<Expr>), String> {
        let mut object = None;
        if *self.peek() != Tok::Dot {
            let root = self.consume_ident()?;
            object = Some(if *self.peek() == Tok::LParen {
                ObjectExpr::ObjectArrayItem {
                    name: root,
                    indices: self.parse_optional_args()?,
                }
            } else {
                ObjectExpr::Var(root)
            });
        }
        loop {
            self.expect_tok(Tok::Dot)?;
            let member = self.consume_ident()?;
            let args = self.parse_optional_args()?;
            if *self.peek() != Tok::Dot {
                return Ok((object, member, args));
            }
            object = Some(chain_step(object, member, args));
        }
    }

    pub(super) fn parse_host_chain(&mut self) -> Result<(ObjectExpr, String, Vec<Expr>), String> {
        let (object, member, args) = self.parse_host_parts()?;
        let object = object.ok_or("expected an object in front of the member")?;
        Ok((object, member, args))
    }

    /// The whole chain as one object, for `Set`, `With` and `For Each`.
    pub(super) fn parse_host_object(&mut self) -> Result<ObjectExpr, String> {
        let (object, member, args) = self.parse_host_parts()?;
        Ok(chain_step(object, member, args))
    }

    /// A chain in statement position: a property write or a method call.
    pub(super) fn parse_host_stmt(&mut self) -> Result<Stmt, String> {
        let (object, member, mut args) = self.parse_host_chain()?;
        if *self.peek() == Tok::Eq {
            self.advance();
            let value = self.parse_expr()?;
            return Ok(if args.is_empty() {
                Stmt::ObjectPropertySet {
                    object,
                    property: member,
                    value,
                }
            } else {
                Stmt::HostPropertySet {
                    object,
                    property: member,
                    args,
                    value,
                }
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

/// `member(args)` of `base`, or of the `With` object when there is no base.
fn chain_step(base: Option<ObjectExpr>, member: String, args: Vec<Expr>) -> ObjectExpr {
    match base {
        Some(base) => ObjectExpr::Nav {
            base: Box::new(base),
            member,
            args,
        },
        None if args.is_empty() => ObjectExpr::Member {
            target: ObjectTarget::CurrentWith,
            member,
        },
        None => ObjectExpr::MethodCall {
            target: ObjectTarget::CurrentWith,
            method: member,
            args,
        },
    }
}
