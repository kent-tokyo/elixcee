# Host API (experimental)

Run VBA macros against another application's objects, such as a diagramming
application, instead of Excel's. Enable it with the `host` cargo feature.

```toml
elixcee = { version = "1.6", features = ["host"] }
```

The API may change in a minor release while it is experimental. New methods on
`VbaHost` will have default bodies.

```rust
use elixcee::parser::parse_for_host;
use elixcee::types::Variant;
use elixcee::vm::Vm;
use elixcee::vm::host::{HostError, HostValue, VbaHost};

struct App;

impl VbaHost for App {
    fn global(&mut self, name: &str) -> Option<u64> {
        (name == "application").then_some(1)
    }

    fn get(&mut self, _object: u64, member: &str, _args: &[HostValue])
        -> Result<HostValue, HostError> {
        match member {
            "version" => Ok(HostValue::Value(Variant::Str("1.0".into()))),
            _ => Err(HostError::new(438, format!("unknown member '{member}'"))),
        }
    }
}

let program = parse_for_host("Sub Main()\n    v = Application.Version\nEnd Sub\n")?;
let mut vm = Vm::new();
vm.set_host(Box::new(App));
vm.run_sub(&program, "Main")?;
```

## What the host provides

| Method | Used for |
| --- | --- |
| `global` | `Application`, `ThisDocument` and other global objects |
| `constant` | Named constants such as `visSectionObject` |
| `get` | Property reads and method calls; `item` for `shapes(1)` |
| `set` | Property writes |
| `items` | `For Each` |
| `type_name` | `TypeName` and declared types |

`HostError::new(number, message)` sets `Err.Number`. Raise events with
`Vm::run_host_sub`.

## Host mode

`parser::parse_for_host` accepts multi-step chains such as
`app.ActivePage.Shapes(1).Text`, sends `Application.*` to the host, and rejects
Excel's global objects (`Range`, `Cells`, `ActiveSheet` and so on). This is a
check on the source text. It is not a sandbox: macros parsed with `parse` can
still use the Excel objects.

The VM's usual limits apply: external effects are blocked, `Dir` is off unless
allowed, and budget errors are not swallowed by `On Error Resume Next`.

## Limitations

- A chain cannot start from a function's result (`f().Name`).
- A host object cannot be stored in a Variant array or in a user-defined type.
- A class-module Sub or Property takes a host object only in a parameter
  declared `As Object`.
- Clones of a `Vm` share one host.
