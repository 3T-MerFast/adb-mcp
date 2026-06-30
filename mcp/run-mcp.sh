#!/bin/bash
cd "$(dirname "$0")"
exec /opt/homebrew/bin/fastmcp run ps-mcp.py --transport stdio
