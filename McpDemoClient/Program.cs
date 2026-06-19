using McpDemoClient;
using Microsoft.Extensions.Logging;

Console.WriteLine("=== MCP Demo Client ===");
Console.WriteLine("Connecting to MCP Math Server...\n");

var serverPath = args.Length > 0
    ? args[0]
    : Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..",
                   "McpDemoServer", "bin", "Debug", "net9.0", "McpDemoServer");

var client = new MathMcpClient(serverPath);

try
{
    await client.ConnectAsync();

    Console.WriteLine("Available tools on server:");
    var tools = await client.ListToolsAsync();
    foreach (var tool in tools)
        Console.WriteLine($"  - {tool.Name}: {tool.Description}");

    Console.WriteLine();
    await RunDemoAsync(client);
}
finally
{
    await client.DisposeAsync();
}

static async Task RunDemoAsync(MathMcpClient client)
{
    Console.WriteLine("--- Running demo calculations ---\n");

    var demos = new (string label, string tool, object args)[]
    {
        ("10 + 25",      "add",      new { a = 10.0, b = 25.0 }),
        ("100 - 37",     "subtract", new { a = 100.0, b = 37.0 }),
        ("6 × 7",        "multiply", new { a = 6.0, b = 7.0 }),
        ("22 ÷ 7",       "divide",   new { a = 22.0, b = 7.0 }),
        ("10 ÷ 0",       "divide",   new { a = 10.0, b = 0.0 }),
        ("sin(30°)",     "sin",      new { degrees = 30.0 }),
        ("cos(60°)",     "cos",      new { degrees = 60.0 }),
        ("tan(45°)",     "tan",      new { degrees = 45.0 }),
        ("tan(90°)",     "tan",      new { degrees = 90.0 }),
    };

    foreach (var (label, tool, toolArgs) in demos)
    {
        var result = await client.CallToolAsync(tool, toolArgs);
        Console.WriteLine($"  {label,-12} = {result}");
    }

    Console.WriteLine("\n--- Interactive mode (type 'exit' to quit) ---");
    while (true)
    {
        Console.Write("\nEnter operation (add/subtract/multiply/divide/sin/cos/tan): ");
        var op = Console.ReadLine()?.Trim().ToLower();
        if (op == "exit" || op == null) break;

        string toolName = op switch
        {
            "add" or "subtract" or "multiply" or "divide"
            or "sin" or "cos" or "tan" => op,
            _ => ""
        };

        if (string.IsNullOrEmpty(toolName))
        {
            Console.WriteLine("Unknown operation.");
            continue;
        }

        object? callArgs = null;
        if (op is "add" or "subtract" or "multiply" or "divide")
        {
            Console.Write("Enter first number (a): ");
            if (!double.TryParse(Console.ReadLine(), out double a)) { Console.WriteLine("Invalid number."); continue; }
            Console.Write("Enter second number (b): ");
            if (!double.TryParse(Console.ReadLine(), out double b)) { Console.WriteLine("Invalid number."); continue; }
            callArgs = new { a, b };
        }
        else
        {
            Console.Write("Enter angle in degrees: ");
            if (!double.TryParse(Console.ReadLine(), out double deg)) { Console.WriteLine("Invalid number."); continue; }
            callArgs = new { degrees = deg };
        }

        var result = await client.CallToolAsync(toolName, callArgs!);
        Console.WriteLine($"Result: {result}");
    }
}
