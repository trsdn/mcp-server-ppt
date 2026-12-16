using System.IO.Pipes;
using PptMcp.Service;
using PptMcp.Service.Rpc;
using StreamJsonRpc;
using Xunit;

namespace PptMcp.CLI.Tests.Unit;

[Trait("Layer", "Service")]
[Trait("Category", "Integration")]
[Trait("Feature", "StreamJsonRpc")]
[Trait("Speed", "Fast")]
public sealed class ServiceClientPipeTests
{
    [Fact]
    public async Task SendAsync_UsesOneConnectionPerSingleCommand()
    {
        var pipeName = $"PptMcpTest-{Guid.NewGuid():N}";
        var connectionCount = 0;
        var target = new TestRpcTarget(request =>
            Task.FromResult(new ServiceResponse { Success = true, Result = request.Command }));
        var serverTask = ServeConnectionsAsync(pipeName, target, 2, () => Interlocked.Increment(ref connectionCount));
        using var client = new ServiceClient(pipeName, requestTimeout: TimeSpan.FromSeconds(5));

        var first = await client.SendAsync(new ServiceRequest { Command = "first" });
        var second = await client.SendAsync(new ServiceRequest { Command = "second" });

        Assert.True(first.Success);
        Assert.True(second.Success);
        await serverTask.WaitAsync(TimeSpan.FromSeconds(5));
        Assert.Equal(2, connectionCount);
    }

    [Fact]
    public async Task SendBatchAsync_ReusesOneLocalPipeConnection()
    {
        var pipeName = $"PptMcpTest-{Guid.NewGuid():N}";
        var connectionCount = 0;
        var requestCount = 0;
        var target = new TestRpcTarget(request =>
        {
            Interlocked.Increment(ref requestCount);
            return Task.FromResult(new ServiceResponse { Success = true, Result = request.Command });
        });
        using var server = CreateServer(pipeName);
        var serverTask = ServeOnceAsync(server, target, () => Interlocked.Increment(ref connectionCount));
        using var client = new ServiceClient(pipeName, requestTimeout: TimeSpan.FromSeconds(5));

        var first = await client.SendBatchAsync(new ServiceRequest { Command = "first" });
        var second = await client.SendBatchAsync(new ServiceRequest { Command = "second" });
        var third = await client.SendBatchAsync(new ServiceRequest { Command = "third" });

        Assert.True(first.Success);
        Assert.True(second.Success);
        Assert.True(third.Success);
        Assert.Equal(1, connectionCount);
        Assert.Equal(3, requestCount);

        client.Dispose();
        await serverTask.WaitAsync(TimeSpan.FromSeconds(5));
    }

    [Fact]
    public async Task SendBatchAsync_TransportFailureDoesNotReconnectOrReplay()
    {
        var pipeName = $"PptMcpTest-{Guid.NewGuid():N}";
        var connectionCount = 0;
        var receivedRequest = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        var target = new TestRpcTarget(async _ =>
        {
            receivedRequest.TrySetResult();
            await Task.Delay(Timeout.InfiniteTimeSpan);
            return new ServiceResponse { Success = true };
        });
        using var server = CreateServer(pipeName);
        var serverTask = ServeOnceAsync(server, target, () => Interlocked.Increment(ref connectionCount));
        using var client = new ServiceClient(pipeName, requestTimeout: TimeSpan.FromSeconds(10));

        var inFlight = client.SendBatchAsync(new ServiceRequest { Command = "ambiguous" });
        await receivedRequest.Task.WaitAsync(TimeSpan.FromSeconds(5));
        server.Dispose();

        await Assert.ThrowsAsync<ServiceTransportException>(() => inFlight);
        Assert.Contains("outcome is unknown", (await Assert.ThrowsAsync<ServiceTransportException>(
            () => client.SendBatchAsync(new ServiceRequest { Command = "must-not-replay" }))).Message);

        Assert.Equal(1, connectionCount);
        await serverTask.WaitAsync(TimeSpan.FromSeconds(5));
    }

    [Fact]
    public async Task SendBatchAsync_PreCancelledSecondRequestIsNotSent()
    {
        var pipeName = $"PptMcpTest-{Guid.NewGuid():N}";
        var connectionCount = 0;
        var requestCount = 0;
        var target = new TestRpcTarget(request =>
        {
            Interlocked.Increment(ref requestCount);
            return Task.FromResult(new ServiceResponse { Success = true, Result = request.Command });
        });
        using var server = CreateServer(pipeName);
        var serverTask = ServeOnceAsync(server, target, () => Interlocked.Increment(ref connectionCount));
        using var client = new ServiceClient(pipeName, requestTimeout: TimeSpan.FromSeconds(5));
        using var cancellation = new CancellationTokenSource();

        Assert.True((await client.SendBatchAsync(new ServiceRequest { Command = "first" })).Success);
        cancellation.Cancel();

        await Assert.ThrowsAnyAsync<OperationCanceledException>(() =>
            client.SendBatchAsync(new ServiceRequest { Command = "cancelled-second" }, cancellation.Token));

        Assert.Equal(1, requestCount);
        Assert.Equal(1, connectionCount);
        await serverTask.WaitAsync(TimeSpan.FromSeconds(5));
    }

    [Fact]
    public async Task SendBatchAsync_CancellationPropagatesAndClosesConnection()
    {
        var pipeName = $"PptMcpTest-{Guid.NewGuid():N}";
        var receivedRequest = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        var target = new TestRpcTarget(async _ =>
        {
            receivedRequest.TrySetResult();
            await Task.Delay(Timeout.InfiniteTimeSpan);
            return new ServiceResponse { Success = true };
        });
        using var server = CreateServer(pipeName);
        var serverTask = ServeOnceAsync(server, target, static () => { });
        using var client = new ServiceClient(pipeName, requestTimeout: TimeSpan.FromSeconds(10));
        using var cancellation = new CancellationTokenSource();

        var inFlight = client.SendBatchAsync(
            new ServiceRequest { Command = "cancelled" },
            cancellation.Token);
        await receivedRequest.Task.WaitAsync(TimeSpan.FromSeconds(5));
        cancellation.Cancel();

        var cancellationError = await Assert.ThrowsAnyAsync<OperationCanceledException>(() => inFlight);
        Assert.Contains("outcome is unknown", cancellationError.Message);
        await serverTask.WaitAsync(TimeSpan.FromSeconds(5));
    }

    [Fact]
    public async Task SendBatchAsync_CancellationDuringConnectDoesNotSendRequest()
    {
        var pipeName = $"PptMcpTest-{Guid.NewGuid():N}";
        var requestCount = 0;
        using var client = new ServiceClient(
            pipeName,
            connectTimeout: TimeSpan.FromSeconds(5),
            requestTimeout: TimeSpan.FromSeconds(5));
        using var cancellation = new CancellationTokenSource(TimeSpan.FromMilliseconds(100));

        await Assert.ThrowsAnyAsync<OperationCanceledException>(() =>
            client.SendBatchAsync(new ServiceRequest { Command = "cancelled-during-connect" }, cancellation.Token));

        var target = new TestRpcTarget(request =>
        {
            Interlocked.Increment(ref requestCount);
            return Task.FromResult(new ServiceResponse { Success = true, Result = request.Command });
        });
        using var server = CreateServer(pipeName);
        var serverTask = ServeOnceAsync(server, target, static () => { });
        var response = await client.SendBatchAsync(new ServiceRequest { Command = "after-connect" });

        Assert.True(response.Success);
        Assert.Equal(1, requestCount);
        client.Dispose();
        await serverTask.WaitAsync(TimeSpan.FromSeconds(5));
    }

    private static NamedPipeServerStream CreateServer(string pipeName) =>
        new(pipeName, PipeDirection.InOut, 1, PipeTransmissionMode.Byte, PipeOptions.Asynchronous);

    private static async Task ServeOnceAsync(
        NamedPipeServerStream server,
        IPptDaemonRpc target,
        Action onConnected)
    {
        await server.WaitForConnectionAsync();
        onConnected();
        using var rpc = JsonRpc.Attach(server, target);
        await rpc.Completion.WaitAsync(TimeSpan.FromSeconds(10));
    }

    private static async Task ServeConnectionsAsync(
        string pipeName,
        IPptDaemonRpc target,
        int count,
        Action onConnected)
    {
        for (var i = 0; i < count; i++)
        {
            using var server = CreateServer(pipeName);
            await server.WaitForConnectionAsync();
            onConnected();
            using var rpc = JsonRpc.Attach(server, target);
            await rpc.Completion.WaitAsync(TimeSpan.FromSeconds(10));
        }
    }

    private sealed class TestRpcTarget(Func<ServiceRequest, Task<ServiceResponse>> processCommand) : IPptDaemonRpc
    {
        public Task<ServiceResponse> ProcessCommandAsync(ServiceRequest request) => processCommand(request);
    }
}
