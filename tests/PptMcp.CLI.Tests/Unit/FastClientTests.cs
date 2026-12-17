using System.IO.Pipes;
using FastCli;
using PptMcp.CLI.Infrastructure;
using PptMcp.Service;
using PptMcp.Service.Rpc;
using StreamJsonRpc;
using Xunit;

namespace PptMcp.CLI.Tests.Unit;

[Trait("Layer", "CLI")]
[Trait("Category", "Unit")]
[Trait("Feature", "FastClient")]
[Trait("Speed", "Fast")]
[Trait("RequiresPowerPoint", "false")]
public sealed class FastClientTests
{
    [Fact]
    public async Task RoundTrip_UsesRealDaemonTargetAndNeverStartsOffice()
    {
        using var service = new PptMcpService { FastCli = FastInvocation.RunAsync };
        var target = new DaemonRpcTarget(service);
        var reply = await ExchangeAsync(target, ["session", "list"], TextReader.Null);
        Assert.NotNull(reply);
        Assert.Equal(0, reply.ExitCode);
        Assert.Contains("\"sessions\"", reply.Output);
        Assert.Empty(reply.Error);
    }

    [Theory]
    [InlineData(null)]
    [InlineData("--input")]
    [InlineData("-i")]
    public async Task Batch_CapturesAndClearsSessionAndStopsOnFailure(string? option)
    {
        const string input = """
            {"command":"session.create","args":{"filePath":"sample.pptx"}}
            {"command":"session.save"}
            {"command":"session.close"}
            {"command":"session.save"}
            {"command":"session.list"}
            """;
        List<string?> sessions = [];
        var reply = await FastInvocation.RunAsync(option is null ? ["batch", "--stop-on-error"]
            : ["batch", option, "-", "--stop-on-error"], input, request =>
            {
                sessions.Add(request.SessionId);
                return Task.FromResult(new ServiceResponse
                {
                    Success = sessions.Count < 4,
                    Result = """{"success":true,"sessionId":"captured"}""",
                    ErrorMessage = sessions.Count < 4 ? null : "No active session"
                });
            }, CancellationToken.None);
        Assert.Equal("1", reply[0]);
        Assert.Equal([null, "captured", "captured", null], sessions);
        Assert.Equal(4, reply[1].Split('\n', StringSplitOptions.RemoveEmptyEntries).Length);
        Assert.Contains("No active session", reply[1]);
    }

    [Fact]
    public async Task ConcurrentCommands_DoNotShareOutput()
    {
        async Task<string[]> Invoke(string id) => await FastInvocation.RunAsync(["batch", "-s", id],
            """{"command":"session.save"}""", async request =>
            {
                await Task.Yield();
                return new ServiceResponse { Success = true, Result = $"{{\"success\":true,\"id\":\"{request.SessionId}\"}}" };
            }, CancellationToken.None);
        var replies = await Task.WhenAll(Invoke("first"), Invoke("second"));
        Assert.Contains("first", replies[0][1]);
        Assert.DoesNotContain("second", replies[0][1]);
        Assert.Contains("second", replies[1][1]);
        Assert.DoesNotContain("first", replies[1][1]);
    }

    [Fact]
    public async Task UnsupportedRoutes_NeverEnterCommandRunner()
    {
        Assert.True(FastRoute.Eligible(["run", "--allowed", "[]"]));
        Assert.True(FastRoute.Eligible(["choose", "--model", "ms11"]));
        Assert.True(FastRoute.Eligible(["verify", "--expect", "done"]));
        Assert.False(FastRoute.Eligible(["run", "--output", "file"]));
        Assert.False(FastRoute.Eligible(["batch", "--help"]));
        Assert.False(FastRoute.Eligible(["batch", "--stop-on-eror"]));
        Assert.False(FastRoute.Eligible(["batch", "--input", "--stop-on-error"]));
        Assert.False(FastRoute.Eligible(["batch", "--input=-", "-i", "other.json"]));
        await Assert.ThrowsAsync<ArgumentException>(() => FastInvocation.RunAsync(
            ["service", "run"], "", _ => throw new InvalidOperationException(), CancellationToken.None));
    }

    [Fact]
    public async Task MissingOrIncompatibleDaemon_LeavesStdinForManagedFallback()
    {
        using var input = new StringReader("untouched");
        using var missing = Client(Guid.NewGuid().ToString("N"));
        Assert.Null(await FastClient.TryRunAsync(missing, ["batch"], input));
        Assert.Null(await ExchangeAsync(new object(), ["batch"], input));
        Assert.Null(await ExchangeAsync(new Probe("different"), ["batch"], input));
        Assert.Equal("untouched", input.ReadToEnd());
    }

    [Fact]
    public async Task FailureAfterDispatch_DoesNotReturnFallback()
    {
        var probe = new Probe(FastRoute.Fingerprint());
        using var input = new StringReader("one write");
        await Assert.ThrowsAsync<IOException>(() => ExchangeAsync(probe, ["batch"], input));
        Assert.Equal(["one write"], probe.Received);
    }

    private sealed class Probe(string fingerprint)
    {
        internal List<string> Received { get; } = [];

        [JsonRpcMethod("fastCli.v1")]
        public string[] Invoke(string[] args, string stdin)
        {
            if (args.Length == 0)
                return [fingerprint];
            Received.Add(stdin);
            throw new IOException("Lost the result.");
        }
    }

    private static NamedPipeClientStream Client(string name) =>
        new(".", name, PipeDirection.InOut, PipeOptions.Asynchronous | PipeOptions.CurrentUserOnly);

    private static async Task<FastClient.Reply?> ExchangeAsync(object target, string[] args, TextReader reader)
    {
        var name = Guid.NewGuid().ToString("N");
        using var server = new NamedPipeServerStream(name, PipeDirection.InOut, 1, PipeTransmissionMode.Byte,
            PipeOptions.Asynchronous | PipeOptions.CurrentUserOnly);
        using var pipe = Client(name);
        using var timeout = new CancellationTokenSource(TimeSpan.FromSeconds(8));
        var connected = server.WaitForConnectionAsync(timeout.Token);
        var pending = FastClient.TryRunAsync(pipe, args, reader);
        await connected;
        using var rpc = JsonRpc.Attach(server, target);
        return await pending.WaitAsync(timeout.Token);
    }
}
