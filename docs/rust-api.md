# Rust API compatibility

This applies to `elixcee`, `elixcee-types` and `elixcee-vba`. Python and the
CLI are covered by the [v1 support contract](v1-support-contract.md).

## Policy

- A patch release does not break the public Rust API.
- A minor release of 1.x may, when the change is listed under "Breaking" in the
  [changelog](../CHANGELOG.md). Changes that can wait are kept for 2.0.
- CI runs `cargo semver-checks` on every pull request against its base. A pull
  request that breaks the API on purpose carries the `breaking-change` label and
  adds the changelog entry. The tool does not catch every break (a changed field
  type, for example), so review still has to.
- `elixcee` is the crate to depend on. Depend on `elixcee-vba` only for a host
  other than a spreadsheet.

## Moving to 1.8.0

Code that only calls methods on `Vm` needs no change.

**Destructuring a `Vm`.** `Vm` now wraps the engine in `elixcee-vba` and reaches
its fields through `Deref`, so `let Vm { .. } = vm;` does not compile. Read the
fields one by one: `vm.variables`.

**Borrowing two fields mutably.** Through `DerefMut` the compiler borrows the
whole `Vm`. Borrow the engine once, then its fields:

```rust,ignore
let engine = &mut *vm;
let (variables, named_ranges) = (&mut engine.variables, &mut engine.named_ranges);
```

**`Vm::variables`.** It is a `VariableMap` (hashed with foldhash). Build it from
entries instead of assigning a `HashMap`:

```rust,ignore
vm.variables = my_hash_map.into_iter().collect();
```

**Matching the syntax tree.** `Stmt`, `Expr`, `Program` and `ClassFieldDef` are
`#[non_exhaustive]`: add a `_` arm to matches, and build programs with the
parser instead of struct literals.
