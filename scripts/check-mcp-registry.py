#!/usr/bin/env python3
"""Validate MCP Registry metadata and optionally smoke-test the installed server."""

import argparse
import json
import re
import subprocess
import tempfile
import tomllib
import urllib.request
from pathlib import Path
from urllib.parse import urlparse

ROOT = Path(__file__).resolve().parent.parent
CRATE = ROOT / "crates/elixcee-mcp"
SCHEMA = "https://static.modelcontextprotocol.io/schemas/2025-12-11/server.schema.json"
NAME = "io.github.kent-tokyo/elixcee"
USER_AGENT = "elixcee-ci (https://github.com/kent-tokyo/elixcee)"


def download(url, accept="application/json"):
    request = urllib.request.Request(
        url, headers={"User-Agent": USER_AGENT, "Accept": accept}
    )
    with urllib.request.urlopen(request, timeout=30) as response:
        return response.read()


def require(condition, message):
    if not condition:
        raise SystemExit(message)


def check_metadata():
    import jsonschema

    manifest = json.loads((CRATE / "server.json").read_text(encoding="utf-8"))
    cargo = tomllib.loads((CRATE / "Cargo.toml").read_text(encoding="utf-8"))
    lock = tomllib.loads((ROOT / "Cargo.lock").read_text(encoding="utf-8"))
    require(manifest["$schema"] == SCHEMA, "Unexpected schema revision")
    jsonschema.validate(manifest, json.loads(download(SCHEMA)))
    require(manifest["name"] == NAME, "Unexpected public MCP name")
    package = manifest["packages"][0]
    version = cargo["package"]["version"]
    require(
        package["registryType"] == "cargo"
        and package["identifier"] == cargo["package"]["name"] == "elixcee-mcp"
        and package["transport"]["type"] == "stdio"
        and package["version"] == manifest["version"] == version,
        "server.json must describe the exact elixcee-mcp crate version",
    )
    require(
        any(
            entry["name"] == "elixcee-mcp" and entry["version"] == version
            for entry in lock["package"]
        ),
        "Cargo.lock missing matching elixcee-mcp version",
    )
    require(
        any(binary["name"] == package["identifier"] for binary in cargo["bin"]),
        "Cargo install binary name must match registry identifier",
    )
    marker = f"mcp-name: {NAME}"
    readme = CRATE / cargo["package"]["readme"]
    require(
        marker in re.sub(r"<!--.*?-->", "", readme.read_text(encoding="utf-8"), flags=re.S),
        "Package README missing visible ownership marker",
    )
    return package


def check_released_readme(package):
    identifier, version = package["identifier"], package["version"]
    base = f"https://crates.io/api/v1/crates/{identifier}/{version}"
    metadata = json.loads(download(base))
    release = metadata["version"]
    require(release["num"] == version and not release["yanked"], "Missing or yanked release")
    readme_url = json.loads(download(base + "/readme"))["url"]
    parsed = urlparse(readme_url)
    require(
        parsed.scheme == "https" and parsed.hostname == "static.crates.io",
        "Unexpected README CDN",
    )
    rendered = download(readme_url, "text/html").decode("utf-8")
    require(
        re.search(r"mcp-name:\s+" + re.escape(NAME) + r"(?=\s|<|$)", rendered),
        "Released crate's rendered README has no ownership marker",
    )


def smoke(binary, package):
    # Build the actual command from the manifest. Test both typical named
    # argument encodings; pass argv directly, never through a shell.
    with tempfile.TemporaryDirectory(prefix="elixcee mcp ") as temp:
        root = Path(temp)
        sample = root / "sample.csv"
        sample.write_text("21,42\n", encoding="utf-8")
        for equals in (False, True):
            command = [str(binary)]
            for arg in package["packageArguments"]:
                if arg["type"] == "positional":
                    command.append(arg["value"])
                elif arg["type"] == "named" and arg["name"] == "--root":
                    require(arg["isRequired"] is True, "Registry root must be required")
                    if equals:
                        command.append(f"--root={root}")
                    else:
                        command.extend(["--root", str(root)])
                else:
                    raise SystemExit(f"Unsupported registry argument: {arg}")
            messages = [
                {
                    "jsonrpc": "2.0", "id": 1, "method": "initialize",
                    "params": {
                        "protocolVersion": "2025-11-25",
                        "capabilities": {},
                        "clientInfo": {"name": "registry-smoke", "version": "1"},
                    },
                },
                {"jsonrpc": "2.0", "method": "notifications/initialized"},
                {"jsonrpc": "2.0", "id": 2, "method": "tools/list"},
                {
                    "jsonrpc": "2.0", "id": 3, "method": "tools/call",
                    "params": {"name": "open_workbook", "arguments": {"path": sample.name}},
                },
                {
                    "jsonrpc": "2.0", "id": 4, "method": "tools/call",
                    "params": {
                        "name": "read_range",
                        "arguments": {"workbook_id": "wb1", "range": "A1:B1"},
                    },
                },
            ]
            result = subprocess.run(
                command, input="\n".join(map(json.dumps, messages)) + "\n",
                capture_output=True, text=True, check=True, timeout=60,
            )
            replies = [json.loads(line) for line in result.stdout.splitlines()]
            require([reply["id"] for reply in replies] == [1, 2, 3, 4], "Bad MCP reply IDs")
            init, tools, opened, read = (reply["result"] for reply in replies)
            require(init["protocolVersion"] == "2025-11-25", "Unexpected protocol version")
            require(init["serverInfo"]["version"] == package["version"], "Wrong server version")
            names = {tool["name"] for tool in tools["tools"]}
            require(
                {"open_workbook", "read_range"} <= names and "save_workbook" not in names,
                "Expected inspection tools and no saving",
            )
            require(not opened["isError"] and not read["isError"], "Workbook inspection failed")
            values = read["structuredContent"]["values"]
            require([[float(v) for v in row] for row in values] == [[21.0, 42.0]], "Wrong cells")
            require(sample.read_text(encoding="utf-8") == "21,42\n", "Source file changed")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--released", action="store_true")
    parser.add_argument("--binary", type=Path)
    args = parser.parse_args()
    package = check_metadata()
    if args.released:
        check_released_readme(package)
    if args.binary:
        smoke(args.binary.resolve(), package)
    print(f"MCP Registry preflight OK: {NAME} {package['version']}")


if __name__ == "__main__":
    main()
