# Host API (experimental)

Run VBA macros against another application's objects, such as a diagramming
application, instead of Excel's. Enable it with the `host` cargo feature.

```toml
elixcee = { version = "1.8", features = ["host"] }
```

A complete program is in [`examples/host_app.rs`](../examples/host_app.rs):
`cargo run --example host_app --features host`.

## A first host

A host gives its objects ids of its own choosing and answers for them.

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

let program = parse_for_host("Sub Main()\n    MsgBox Application.Version\nEnd Sub\n")?;
let mut vm = Vm::new();
vm.print_msgbox = false;
vm.set_host(Box::new(App));
vm.run_sub(&program, "Main")?;
assert_eq!(vm.take_messages(), ["1.0"]);
# Ok::<(), String>(())
```

## What the host provides

Only `global` and `get` are required. Names arrive lowercased.

| Method | Used for | Default |
| --- | --- | --- |
| `global` | `Application`, `ThisDocument` and other global objects | required |
| `get` | Property reads and method calls; `item` for `shapes(1)` | required |
| `set` | Property writes, including `Cells(1) = x` | error 438 |
| `items` | `For Each` | error 438 |
| `constant` | Named constants such as `visSectionObject` | none |
| `type_name` | `TypeName`, `TypeOf … Is` and declared types: `As Visio.Shape` accepts only `"Shape"` | `"Object"` |
| `is_object_type` | Whether `As Name` holds an object; return `false` for your enumeration types | `true` |
| `parameter_names` | Named arguments (`Drop master, x:=1`) | error 448 |
| `take_events` | Events raised while a macro runs | none |

`HostError::new(number, message)` sets `Err.Number`. Object ids must be below
`1 << 63`.

## Running a project

A Visio-style project is several modules: `ThisDocument`, standard modules and
classes. Parse each with `parse_for_host` and pass them as
`(module name, program)` pairs. A source that starts with
`VERSION 1.0 CLASS` is a class module.

| Call | Use |
| --- | --- |
| `run_sub`, `run_host_sub` | One module |
| `run_sub_multi`, `run_host_sub_multi` | A project; `run_host_sub_multi` passes arguments, for document events such as `ThisDocument.Document_ShapeAdded` |
| `raise_host_event` | An event of one of your objects, for `WithEvents` variables |

A `Vm` keeps module variables and the objects they hold between calls, so a
macro can connect its event sinks once. Procedure locals do not survive.

## Events

A macro listens with a `WithEvents` variable in a class module:

```vb
VERSION 1.0 CLASS
Private WithEvents pg As Visio.Page

Public Sub Watch()
    Set pg = ActivePage
End Sub

Private Sub pg_ShapeAdded(ByVal shape As Visio.Shape)
    shape.Text = "new"
End Sub
```

Report events in one of two ways:

- For something the user did, call `vm.raise_host_event(&modules, &event)`.
  The outcome tells how many handlers ran and, for a handler written as a
  `Function` (such as `QueryCancel…`), what it returned.
- For something a macro caused (it called `DrawRectangle`), queue the event and
  return it from `take_events`. It is handled before the macro's next step.

`Vm::enable_events = false` stops both. A `ByRef` argument changed by a host
event handler is not returned to the host; use a `Function` to answer.

## Host mode

`parser::parse_for_host` accepts chains such as `app.ActivePage.Shapes(1).Text`
(also after `With`, an array element or a function call), sends `Application.*`
to the host, and rejects Excel's global objects (`Range`, `Cells`,
`ActiveSheet` and so on). This is a check on the source text. It is not a
sandbox: macros parsed with `parse` can still use the Excel objects.

The VM's usual limits apply: external effects are blocked, `Dir` is off unless
allowed, and budget errors are not swallowed by `On Error Resume Next`.

## Compatibility

For the rest of 1.x, apart from security fixes:

- Existing `VbaHost` methods keep their signatures. New methods have default
  bodies, so your host keeps compiling.
- `HostValue`, `HostError`, `HostEvent`, `HostEventOutcome` and the syntax tree
  types are `#[non_exhaustive]`: match them with a wildcard arm and build
  `HostEvent` and `HostError` with `new`.
- The `host` feature stays.

The API is still marked experimental: how a macro behaves can change in a minor
release where it did not match VBA.

## Limitations

- `Shapes!Name` (bang syntax) is not parsed; write `Shapes("Name")`.
- A host object cannot be stored in a Variant array or in a user-defined type.
  An array declared with an object type (`Dim a(3) As Visio.Shape`) works.
- `AddressOf` and `UserForm`s are not supported.
- Clones of a `Vm` share one host.
