"""Check that elixcee.pyi matches the compiled extension module.

Every public method and module-level function the extension exposes must be
declared in the stub, every stub declaration must exist at runtime, and the
parameter names and defaults must agree wherever the runtime publishes a
signature. This keeps IDE completion and type checking honest.

Run after installing the package:  python -I tests/python/test_stub_parity.py
"""

from __future__ import annotations

import ast
import inspect
import sys
from pathlib import Path

import elixcee

STUB = Path(__file__).resolve().parents[2] / "elixcee.pyi"
_MISSING = object()


def stub_params(node: ast.FunctionDef) -> list[tuple[str, object]]:
    args = node.args
    positional = args.posonlyargs + args.args
    defaults: list[object] = [_MISSING] * (len(positional) - len(args.defaults))
    defaults += [ast.literal_eval(d) for d in args.defaults]
    params = list(zip((a.arg for a in positional), defaults))
    for arg, default in zip(args.kwonlyargs, args.kw_defaults):
        params.append((arg.arg, _MISSING if default is None else ast.literal_eval(default)))
    if params and params[0][0] in ("self", "cls"):
        params = params[1:]
    return params


def runtime_params(obj: object) -> list[tuple[str, object]] | None:
    try:
        sig = inspect.signature(obj)  # type: ignore[arg-type]
    except (TypeError, ValueError):
        return None
    params = []
    for p in sig.parameters.values():
        if p.name in ("self", "$self", "cls") or p.kind in (p.VAR_POSITIONAL, p.VAR_KEYWORD):
            continue
        params.append((p.name, _MISSING if p.default is p.empty else p.default))
    return params


def public(names: object) -> set[str]:
    return {n for n in names if not n.startswith("_")}  # type: ignore[union-attr]


def compare_function(label: str, node: ast.FunctionDef, obj: object, errors: list[str]) -> None:
    if node.name.startswith("__"):
        return
    runtime = runtime_params(obj)
    if runtime is None:
        return
    declared = stub_params(node)
    if [n for n, _ in declared] != [n for n, _ in runtime]:
        errors.append(
            f"{label}: parameters differ: stub {[n for n, _ in declared]} vs runtime {[n for n, _ in runtime]}"
        )
        return
    for (name, sd), (_, rd) in zip(declared, runtime):
        if sd is _MISSING and rd is _MISSING:
            continue
        # ``...`` in the stub means "has a default"; pyo3 publishes defaults it
        # cannot spell as a literal as ``...``, which inspect turns into a
        # bare object() sentinel.
        if sd is Ellipsis and rd is not _MISSING:
            continue
        if type(rd) is object and sd is not _MISSING:
            continue
        if sd is _MISSING or rd is _MISSING or sd != rd:
            errors.append(f"{label}({name}): default differs: stub {sd!r} vs runtime {rd!r}")


def main() -> int:
    tree = ast.parse(STUB.read_text(encoding="utf-8"))
    errors: list[str] = []
    stub_module: set[str] = set()

    for node in tree.body:
        if isinstance(node, ast.FunctionDef):
            stub_module.add(node.name)
            obj = getattr(elixcee, node.name, None)
            if obj is None:
                errors.append(f"stub declares missing function {node.name}")
            else:
                compare_function(node.name, node, obj, errors)
        elif isinstance(node, ast.ClassDef):
            stub_module.add(node.name)
            cls = getattr(elixcee, node.name, None)
            if cls is None:
                if not any(isinstance(b, ast.Name) and b.id == "TypedDict" for b in node.bases):
                    errors.append(f"stub declares missing class {node.name}")
                continue
            if not isinstance(cls, type) or issubclass(cls, BaseException):
                continue
            declared: dict[str, ast.FunctionDef | None] = {}
            for item in node.body:
                if isinstance(item, ast.FunctionDef):
                    declared[item.name] = item
                elif isinstance(item, ast.AnnAssign) and isinstance(item.target, ast.Name):
                    declared[item.target.id] = None
            runtime_names = public(dir(cls))
            for name in sorted(runtime_names - public(declared)):
                errors.append(f"{node.name}.{name} exists at runtime but is missing from elixcee.pyi")
            for name in sorted(public(declared) - runtime_names):
                errors.append(f"{node.name}.{name} is declared in elixcee.pyi but missing at runtime")
            for name, item in declared.items():
                if item is not None and hasattr(cls, name):
                    compare_function(f"{node.name}.{name}", item, getattr(cls, name), errors)

    for name in sorted(public(dir(elixcee)) - stub_module):
        obj = getattr(elixcee, name)
        if inspect.ismodule(obj):
            continue
        errors.append(f"module attribute {name} exists at runtime but is missing from elixcee.pyi")

    import importlib
    import importlib.resources

    for module_name in ("jsonl", "parquet"):
        module = importlib.import_module(f"elixcee.{module_name}")
        stub_path = importlib.resources.files("elixcee").joinpath(f"{module_name}.pyi")
        stub_source = stub_path.read_text(encoding="utf-8")
        for node in ast.parse(stub_source).body:
            if isinstance(node, ast.FunctionDef):
                if not hasattr(module, node.name):
                    errors.append(f"{module_name}.{node.name} missing at runtime")
                else:
                    compare_function(f"{module_name}.{node.name}", node, getattr(module, node.name), errors)

    for error in errors:
        print(f"FAIL: {error}")
    if errors:
        print(f"{len(errors)} stub mismatch(es)")
        return 1
    print("elixcee.pyi matches the compiled module")
    return 0


if __name__ == "__main__":
    sys.exit(main())
