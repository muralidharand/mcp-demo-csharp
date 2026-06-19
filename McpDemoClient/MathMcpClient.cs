using ModelContextProtocol.Client;
using ModelContextProtocol.Protocol;
using System.Text.Json;
using System.Linq;

namespace McpDemoClient;

public sealed class MathMcpClient : IAsyncDisposable
{
    private readonly string _serverExecutablePath;
    private IMcpClient? _client;

    public MathMcpClient(string serverExecutablePath)
    {
        _serverExecutablePath = serverExecutablePath;
    }

    public async Task ConnectAsync()
    {
        _client = await McpClientFactory.CreateAsync(
            new StdioClientTransport(new StdioClientTransportOptions
            {
                Name = "McpMathServer",
                Command = _serverExecutablePath,
            }));
    }

    public async Task<IList<McpClientTool>> ListToolsAsync()
    {
        EnsureConnected();
        return await _client!.ListToolsAsync();
    }

    public async Task<string> CallToolAsync(string toolName, object arguments)
    {
        EnsureConnected();

        var json = JsonSerializer.Serialize(arguments);
        var jsonDict = JsonSerializer.Deserialize<Dictionary<string, JsonElement>>(json)!;
        var dict = jsonDict.ToDictionary(
            kv => kv.Key,
            kv => (object?)kv.Value);

        var result = await _client!.CallToolAsync(toolName, dict);

        var text = result.Content
            .OfType<TextContentBlock>()
            .Select(c => c.Text)
            .FirstOrDefault() ?? "(no result)";

        return text ?? "(no result)";
    }

    private void EnsureConnected()
    {
        if (_client is null)
            throw new InvalidOperationException("Not connected. Call ConnectAsync() first.");
    }

    public async ValueTask DisposeAsync()
    {
        if (_client is IAsyncDisposable d)
            await d.DisposeAsync();
    }
}
