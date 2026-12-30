#!/usr/bin/env python3
"""Validate MCP Registry metadata and optionally smoke-test the installed server."""

import argparse
import hashlib
import json
import re
import subprocess
import sys
import tempfile
import tomllib
import urllib.request
from pathlib import Path
from urllib.parse import urlparse

ROOT = Path(__file__).resolve().parent.parent
CRATE = ROOT / "crates/elixcee-mcp"
SCHEMA = "https://static.modelcontextprotocol.io/schemas/2025-12-11/server.schema.json"
NAME = "io.github.kent-tokyo/elixcee"
RELEASES = "https://github.com/kent-tokyo/elixcee/releases/download"
BUNDLE_NAME = "elixcee-mcp.mcpb"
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


def validate_schema(manifest):
    import jsonschema

    jsonschema.validate(manifest, json.loads(download(SCHEMA)))


def check_metadata():
    manifest = json.loads((CRATE / "server.json").read_text(encoding="utf-8"))
    cargo = tomllib.loads((CRATE / "Cargo.toml").read_text(encoding="utf-8"))
    lock = tomllib.loads((ROOT / "Cargo.lock").read_text(encoding="utf-8"))
    require(manifest["$schema"] == SCHEMA, "Unexpected schema revision")
    validate_schema(manifest)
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
    bundle = json.loads((CRATE / "mcpb/manifest.json").read_text(encoding="utf-8"))
    require(bundle["version"] == version, "mcpb/manifest.json must have the crate version")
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


def registry_arguments(package, root, equals):
    """Arguments an MCP client builds from server.json."""
    args = []
    for arg in package["packageArguments"]:
        if arg["type"] == "positional":
            args.append(arg["value"])
        elif arg["type"] == "named" and arg["name"] == "--root":
            require(arg["isRequired"] is True, "Registry root must be required")
            args.extend([f"--root={root}"] if equals else ["--root", str(root)])
        else:
            raise SystemExit(f"Unsupported registry argument: {arg}")
    return args


def bundle_command(bundle, root, read_only):
    """Command an MCP client builds from the bundle's manifest.json."""
    manifest = json.loads((bundle / "manifest.json").read_text(encoding="utf-8"))
    config = manifest["server"]["mcp_config"]
    override = config["platform_overrides"].get(sys.platform, {})
    values = {
        "${__dirname}": str(bundle),
        "${user_config.root}": str(root),
        "${user_config.read_only}": "true" if read_only else "false",
    }
    command = [override.get("command", config["command"]), *config["args"]]
    for name, value in values.items():
        command = [part.replace(name, value) for part in command]
    require(not any("${" in part for part in command), f"Unfilled variable: {command}")
    return command


def smoke_binary(binary, package):
    # Test both typical named argument encodings.
    for equals in (False, True):
        smoke(
            lambda root: [str(binary), *registry_arguments(package, root, equals)],
            package["version"],
            can_save=False,
        )


def smoke_bundle(bundle, package):
    for read_only in (True, False):
        smoke(
            lambda root: bundle_command(bundle, root, read_only),
            package["version"],
            can_save=not read_only,
        )


def smoke(make_command, version, can_save):
    # Pass argv directly, never through a shell.
    with tempfile.TemporaryDirectory(prefix="elixcee mcp ") as temp:
        root = Path(temp)
        sample = root / "sample.csv"
        sample.write_text("21,42\n", encoding="utf-8")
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
            make_command(root), input="\n".join(map(json.dumps, messages)) + "\n",
            capture_output=True, text=True, check=True, timeout=60,
        )
        replies = [json.loads(line) for line in result.stdout.splitlines()]
        require([reply["id"] for reply in replies] == [1, 2, 3, 4], "Bad MCP reply IDs")
        init, tools, opened, read = (reply["result"] for reply in replies)
        require(init["protocolVersion"] == "2025-11-25", "Unexpected protocol version")
        require(init["serverInfo"]["version"] == version, "Wrong server version")
        names = {tool["name"] for tool in tools["tools"]}
        require({"open_workbook", "read_range"} <= names, "Expected inspection tools")
        require(("save_workbook" in names) == can_save, "Wrong save_workbook availability")
        require(not opened["isError"] and not read["isError"], "Workbook inspection failed")
        values = read["structuredContent"]["values"]
        require([[float(v) for v in row] for row in values] == [[21.0, 42.0]], "Wrong cells")
        require(sample.read_text(encoding="utf-8") == "21,42\n", "Source file changed")


def write_server_json(package, bundle_file, output):
    """server.json with the published bundle listed before the Cargo package."""
    manifest = json.loads((CRATE / "server.json").read_text(encoding="utf-8"))
    digest = hashlib.sha256(bundle_file.read_bytes()).hexdigest()
    manifest["packages"].insert(0, {
        "registryType": "mcpb",
        "identifier": f"{RELEASES}/mcp-v{package['version']}/{BUNDLE_NAME}",
        "fileSha256": digest,
        "transport": {"type": "stdio"},
    })
    validate_schema(manifest)
    output.write_text(json.dumps(manifest, indent=2) + "\n", encoding="utf-8")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--released", action="store_true")
    parser.add_argument("--binary", type=Path)
    parser.add_argument("--bundle", type=Path, help="unpacked .mcpb folder to start")
    parser.add_argument(
        "--server-json", type=Path, nargs=2, metavar=("MCPB", "OUTPUT"),
        help="write server.json with this .mcpb file added",
    )
    args = parser.parse_args()
    package = check_metadata()
    if args.released:
        check_released_readme(package)
    if args.binary:
        smoke_binary(args.binary.resolve(), package)
    if args.bundle:
        smoke_bundle(args.bundle.resolve(), package)
    if args.server_json:
        write_server_json(package, *args.server_json)
    print(f"MCP Registry preflight OK: {NAME} {package['version']}")


if __name__ == "__main__":
    main()
