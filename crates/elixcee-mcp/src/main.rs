//! `elixcee-mcp`: an MCP server over stdio. See the crate README.

use std::io::{self, BufRead, Write};
use std::path::PathBuf;
use std::process;

use elixcee_mcp::{Config, Server};

const USAGE: &str = "\
Usage: elixcee-mcp [OPTIONS]

An MCP (Model Context Protocol) server for elixcee over stdio. Add it to an
MCP client such as Claude Desktop or Claude Code; it is not meant to be run
by hand.

Options:
  --root <dir>         Folder the server may read and write (repeatable).
                       Defaults to the current directory. --root=<dir> also works.
  --read-only          Do not offer save_workbook. --read-only=true and
                       --read-only=false also work.
  --max-cells <n>      Most cells one read_range / write_range call may
                       touch (default 10000).
  --timeout-ms <n>     Default VBA time limit in milliseconds (default 30000).
  --max-workbooks <n>  Most workbooks open at once (default 16).
  --tools <a,b,...>    Offer only these tools, to keep the assistant's context small.
  --allow-external-formulas
                       Let the assistant write WEBSERVICE, DDE and other formulas
                       that reach outside the workbook (refused by default).
  --version, -V        Print the version and exit.
  --help, -h           Print this help and exit.
";

fn die(message: &str) -> ! {
    eprintln!("elixcee-mcp: {message}");
    process::exit(2);
}

fn number(args: &mut impl Iterator<Item = String>, flag: &str) -> u64 {
    args.next()
        .and_then(|v| v.parse::<u64>().ok())
        .filter(|&v| v > 0)
        .unwrap_or_else(|| die(&format!("{flag} needs a positive integer")))
}

fn main() {
    let mut roots = Vec::new();
    let mut read_only = false;
    let mut max_cells = None;
    let mut timeout_ms = None;
    let mut max_workbooks = None;
    let mut allow_external_formulas = false;
    let mut tools = Vec::new();
    let mut args = std::env::args().skip(1);
    while let Some(arg) = args.next() {
        match arg.as_str() {
            "--root" => roots.push(PathBuf::from(
                args.next().unwrap_or_else(|| die("--root needs a folder")),
            )),
            "--read-only" | "--read-only=true" => read_only = true,
            "--read-only=false" => read_only = false,
            "--max-cells" => max_cells = Some(number(&mut args, "--max-cells") as usize),
            "--timeout-ms" => timeout_ms = Some(number(&mut args, "--timeout-ms")),
            "--max-workbooks" => {
                max_workbooks = Some(number(&mut args, "--max-workbooks") as usize)
            }
            "--allow-external-formulas" => allow_external_formulas = true,
            "--tools" => {
                let list = args.next().unwrap_or_else(|| die("--tools needs a list"));
                tools.extend(list.split(',').map(|t| t.trim().to_string()));
            }
            "--version" | "-V" => {
                println!("elixcee-mcp {}", env!("CARGO_PKG_VERSION"));
                return;
            }
            "--help" | "-h" => {
                print!("{USAGE}");
                return;
            }
            other => {
                if let Some(root) = other.strip_prefix("--root=") {
                    if root.is_empty() {
                        die("--root needs a folder");
                    }
                    roots.push(PathBuf::from(root));
                } else {
                    die(&format!("unknown option: {other} (see --help)"));
                }
            }
        }
    }
    if roots.is_empty() {
        roots.push(std::env::current_dir().unwrap_or_else(|e| die(&e.to_string())));
    }
    let mut config = Config::new(&roots).unwrap_or_else(|e| die(&e));
    config.read_only = read_only;
    config.allow_external_formulas = allow_external_formulas;
    config.tools = tools;
    if let Some(n) = max_cells {
        config.max_cells = n;
    }
    if let Some(ms) = timeout_ms {
        config.default_timeout_ms = ms;
        config.max_timeout_ms = config.max_timeout_ms.max(ms);
    }
    if let Some(n) = max_workbooks {
        config.max_workbooks = n;
    }

    let mut server = Server::new(config);
    let stdin = io::stdin();
    let stdout = io::stdout();
    for line in stdin.lock().lines() {
        let line = match line {
            Ok(line) => line,
            Err(e) => die(&format!("cannot read stdin: {e}")),
        };
        if line.trim().is_empty() {
            continue;
        }
        if let Some(reply) = server.handle_line(&line) {
            let mut out = stdout.lock();
            if writeln!(out, "{reply}").and_then(|()| out.flush()).is_err() {
                // The client went away.
                return;
            }
        }
    }
}
