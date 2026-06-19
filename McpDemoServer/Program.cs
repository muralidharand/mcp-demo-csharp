using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Hosting;
using ModelContextProtocol.Server;
using System.ComponentModel;

var builder = Host.CreateApplicationBuilder(args);

builder.Services
    .AddMcpServer()
    .WithStdioServerTransport()
    .WithToolsFromAssembly();

await builder.Build().RunAsync();

[McpServerToolType]
public static class MathTools
{
    [McpServerTool, Description("Adds two numbers together.")]
    public static double Add(
        [Description("First number")] double a,
        [Description("Second number")] double b) => a + b;

    [McpServerTool, Description("Subtracts the second number from the first.")]
    public static double Subtract(
        [Description("First number")] double a,
        [Description("Second number")] double b) => a - b;

    [McpServerTool, Description("Multiplies two numbers.")]
    public static double Multiply(
        [Description("First number")] double a,
        [Description("Second number")] double b) => a * b;

    [McpServerTool, Description("Divides the first number by the second.")]
    public static string Divide(
        [Description("Dividend")] double a,
        [Description("Divisor")] double b)
    {
        if (b == 0) return "Error: Division by zero is not allowed.";
        return (a / b).ToString("G");
    }

    [McpServerTool, Description("Returns the sine of an angle given in degrees.")]
    public static double Sin([Description("Angle in degrees")] double degrees) =>
        Math.Round(Math.Sin(degrees * Math.PI / 180.0), 10);

    [McpServerTool, Description("Returns the cosine of an angle given in degrees.")]
    public static double Cos([Description("Angle in degrees")] double degrees) =>
        Math.Round(Math.Cos(degrees * Math.PI / 180.0), 10);

    [McpServerTool, Description("Returns the tangent of an angle given in degrees.")]
    public static string Tan([Description("Angle in degrees")] double degrees)
    {
        double radians = degrees * Math.PI / 180.0;
        double cos = Math.Cos(radians);
        if (Math.Abs(cos) < 1e-10) return "Error: Tangent is undefined at this angle.";
        return Math.Round(Math.Tan(radians), 10).ToString("G");
    }
}
