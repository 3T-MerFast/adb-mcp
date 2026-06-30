#!/bin/bash
# Start adb-mcp Node.js proxy — must be running before using Photoshop MCP in Claude
echo "Starting Adobe MCP Proxy (port 3001)..."
cd "$(dirname "$0")/adb-proxy-socket"
node proxy.js
