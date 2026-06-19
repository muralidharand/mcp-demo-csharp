# MCP Demo — C# Math Calculator

A complete Model Context Protocol (MCP) demo in .NET 9 with three components:

| Project | Role |
|---------|------|
| `McpDemoServer` | MCP Server — exposes 7 math tools via stdio |
| `McpDemoClient` | MCP Client app — connects, lists tools, runs demos + interactive mode |
| `CallerApp` | Caller app — orchestrates the server directly via MCP client library |

---

## Tools exposed by the MCP Server

| Tool | Input | Description |
|------|-------|-------------|
| `add` | `a`, `b` | Addition |
| `subtract` | `a`, `b` | Subtraction |
| `multiply` | `a`, `b` | Multiplication |
| `divide` | `a`, `b` | Division (handles divide-by-zero) |
| `sin` | `degrees` | Sine of angle in degrees |
| `cos` | `degrees` | Cosine of angle in degrees |
| `tan` | `degrees` | Tangent of angle in degrees (handles undefined angles) |

---

## Quick Start

### Prerequisites
- .NET 9 SDK

### Build all projects
```bash
dotnet build
```

### Run the Caller App (full demo)
```bash
dotnet run --project CallerApp/
```

### Run the interactive MCP Client
```bash
# First build the server
dotnet build McpDemoServer/

# Then run the client
dotnet run --project McpDemoClient/
```

---

## AWS Kiro Integration

### Step 1 — Build the server binary
```bash
dotnet build McpDemoServer/ -c Release
```

### Step 2 — Configure Kiro
The `.kiro/mcp.json` file in this repo is already configured.
Kiro picks it up automatically from the workspace root.

To verify, open your workspace in Kiro and check:
**Settings → MCP Servers** — you should see `math-calculator` listed.

### Step 3 — Use it in a Kiro chat prompt

**Sample prompts:**

> "What is sin(45) + cos(30)? Use the math-calculator MCP tool."

> "Calculate the result of (12 × 15) ÷ (100 - 40) using the math tools."

> "What is tan(60 degrees)? Then multiply that result by 100."

> "Using the math-calculator tools, compute: sin²(30°) + cos²(30°) and verify it equals 1."

### Manual Kiro config (if .kiro/mcp.json is not picked up)
Open Kiro → Settings → MCP Servers → Add Server:

```json
{
  "math-calculator": {
    "command": "dotnet",
    "args": ["run", "--project", "/full/path/to/McpDemoServer/McpDemoServer.csproj", "--no-build"],
    "env": { "DOTNET_ENVIRONMENT": "Production" }
  }
}
```

---

## Architecture

```
CallerApp  ──(MCP/stdio)──►  McpDemoServer
McpDemoClient  ──(MCP/stdio)──►  McpDemoServer
AWS Kiro IDE  ──(MCP/stdio)──►  McpDemoServer
```

All communication uses the **stdio transport** — the client spawns the server as a child process and exchanges JSON-RPC messages over stdin/stdout.
