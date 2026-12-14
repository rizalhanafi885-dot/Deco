import builtins
import sys

_original_print = builtins.print

def _stderr_print(*args, **kwargs):
    kwargs["file"] = sys.stderr
    return _original_print(*args, **kwargs)

# This server emits startup diagnostics with print(); stdio MCP reserves stdout
# for JSON-RPC messages, so route those diagnostics to stderr.
builtins.print = _stderr_print

from word_document_server.main import run_server

if __name__ == "__main__":
    run_server()
