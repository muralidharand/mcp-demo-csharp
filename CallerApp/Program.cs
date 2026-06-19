using ModelContextProtocol.Client;
using ModelContextProtocol.Protocol;
using System.Text.Json;
using System.Linq;

Console.WriteLine("╔══════════════════════════════════════╗");
Console.WriteLine("║     MCP Math Calculator - Caller     ║");
Console.WriteLine("╚══════════════════════════════════════╝\n");

// Resolve the server binary path relative to this project's output
var serverBinary = ResolveServerPath();
Console.WriteLine($"Server binary: {serverBinary}\n");

// Connect to the MCP server via stdio
Console.WriteLine("Connecting to MCP server...");
await using var client = await McpClientFactory.CreateAsync(
    new StdioClientTransport(new StdioClientTransportOptions
    {
        Name    = "McpMathServer",
        Command = serverBinary,
    }));

Console.WriteLine("Connected!\n");

// Discover what tools the server exposes
var tools = await client.ListToolsAsync();
Console.WriteLine($"Server exposes {tools.Count} tool(s):");
foreach (var t in tools)
    Console.WriteLine($"  [{t.Name}] - {t.Description}");

Console.WriteLine();

// Run a batch of calculations and print results
var calculations = new[]
{
    ("Addition",       "add",      Args(a: 45, b: 55)),
    ("Subtraction",    "subtract", Args(a: 200, b: 87)),
    ("Multiplication", "multiply", Args(a: 12, b: 15)),
    ("Division",       "divide",   Args(a: 355, b: 113)),
    ("Divide by zero", "divide",   Args(a: 1, b: 0)),
    ("sin(30°)",       "sin",      Trig(30)),
    ("sin(90°)",       "sin",      Trig(90)),
    ("cos(0°)",        "cos",      Trig(0)),
    ("cos(60°)",       "cos",      Trig(60)),
    ("tan(45°)",       "tan",      Trig(45)),
    ("tan(90°)",       "tan",      Trig(90)),
};

Console.WriteLine("Results:");
Console.WriteLine(new string('─', 45));

foreach (var (label, tool, argDict) in calculations)
{
    var callResult = await client.CallToolAsync(tool, argDict);
    var value = callResult.Content
        .OfType<TextContentBlock>()
        .Select(c => c.Text)
        .FirstOrDefault() ?? "(empty)";

    Console.WriteLine($"  {label,-18} → {value}");
}

Console.WriteLine(new string('─', 45));
Console.WriteLine("\nCallerApp finished successfully.");

// ── helpers ────────────────────────────────────────────────────────────────

static IReadOnlyDictionary<string, object?> Args(double a, double b)
{
    var json = JsonSerializer.Serialize(new { a, b });
    var d = JsonSerializer.Deserialize<Dictionary<string, JsonElement>>(json)!;
    return d.ToDictionary(kv => kv.Key, kv => (object?)kv.Value);
}

static IReadOnlyDictionary<string, object?> Trig(double degrees)
{
    var json = JsonSerializer.Serialize(new { degrees });
    var d = JsonSerializer.Deserialize<Dictionary<string, JsonElement>>(json)!;
    return d.ToDictionary(kv => kv.Key, kv => (object?)kv.Value);
}

static string ResolveServerPath()
{
    // Walk up from CallerApp output to find McpDemoServer binary
    var baseDir = AppContext.BaseDirectory; // e.g. .../CallerApp/bin/Debug/net9.0/
    var root = Path.GetFullPath(Path.Combine(baseDir, "..", "..", "..", ".."));
    var candidate = Path.Combine(root, "McpDemoServer", "bin", "Debug", "net9.0", "McpDemoServer");

    if (File.Exists(candidate)) return candidate;

    // Fallback: accept path from env var for CI/Docker scenarios
    var envPath = Environment.GetEnvironmentVariable("MCP_SERVER_PATH");
    if (!string.IsNullOrEmpty(envPath) && File.Exists(envPath)) return envPath;

    throw new FileNotFoundException(
        $"McpDemoServer binary not found at '{candidate}'. " +
        "Build it first: dotnet build McpDemoServer/ " +
        "or set MCP_SERVER_PATH environment variable.");
}
