#!/bin/bash
# Start Photoshop MCP proxy — run this before using Claude to control Photoshop
# After running, open Photoshop, go to Plugins → Photoshop MCP Agent → Photoshop MCP Agent, click Connect

set -e
DIR="$(cd "$(dirname "$0")" && pwd)"

echo "Starting Photoshop MCP Proxy on ws://localhost:3001..."
cd "$DIR/adb-proxy-socket"
node proxy.js
