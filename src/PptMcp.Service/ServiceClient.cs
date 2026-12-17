using System.IO.Pipes;
using PptMcp.Service.Rpc;
using StreamJsonRpc;

namespace PptMcp.Service;

/// <summary>
/// Client for communicating with the PptMcp CLI daemon via named pipe + StreamJsonRpc.
/// Single commands use one pipe connection per call; batch commands reuse one connection.
/// </summary>
public sealed class ServiceClient : IDisposable
{
    private readonly string _pipeName;
    private readonly Func<ServiceRequest, Task<ServiceResponse>>? _local;
    private readonly TimeSpan _connectTimeout;
    private readonly TimeSpan _requestTimeout;
    private NamedPipeClientStream? _batchPipe;
    private IPptDaemonRpc? _batchProxy;
    private IDisposable? _batchRpc;
    private ServiceTransportException? _batchFailure;
    private bool _disposed;

    public static readonly TimeSpan DefaultConnectTimeout = TimeSpan.FromSeconds(5);
    internal ServiceClient(Func<ServiceRequest, Task<ServiceResponse>> local) : this(string.Empty) => _local = local;
    public static readonly TimeSpan DefaultRequestTimeout = TimeSpan.FromHours(2); // Long enough that any --timeout value wins before the pipe does

    public ServiceClient(string pipeName, TimeSpan? connectTimeout = null, TimeSpan? requestTimeout = null)
    {
        _pipeName = pipeName;
        _connectTimeout = connectTimeout ?? DefaultConnectTimeout;
        _requestTimeout = requestTimeout ?? DefaultRequestTimeout;
    }

    /// <summary>
    /// Sends a request to the service and waits for response via StreamJsonRpc.
    /// </summary>
    public async Task<ServiceResponse> SendAsync(ServiceRequest request, CancellationToken cancellationToken = default)
    {
        ObjectDisposedException.ThrowIf(_disposed, this);
        if (_local is not null)
            return await _local(request);

        using var pipe = ServiceSecurity.CreateClient(_pipeName);
        using var timeoutCts = CancellationTokenSource.CreateLinkedTokenSource(cancellationToken);
        timeoutCts.CancelAfter(_requestTimeout);

        try
        {
            await pipe.ConnectAsync((int)_connectTimeout.TotalMilliseconds, timeoutCts.Token);

            // Use StreamJsonRpc typed proxy for the RPC call
            var proxy = JsonRpc.Attach<IPptDaemonRpc>(pipe);
            try
            {
                return await InvokeRpcAsync(proxy, request, timeoutCts.Token);
            }
            finally
            {
                // Dispose the underlying JsonRpc to clean up the connection
                ((IDisposable)proxy).Dispose();
            }
        }
        catch (TimeoutException)
        {
            return new ServiceResponse { Success = false, ErrorMessage = "Service connection timed out" };
        }
        catch (OperationCanceledException) when (timeoutCts.IsCancellationRequested && !cancellationToken.IsCancellationRequested)
        {
            return new ServiceResponse { Success = false, ErrorMessage = "Service request timed out" };
        }
        catch (ConnectionLostException)
        {
            return new ServiceResponse { Success = false, ErrorMessage = "Connection to service lost. Is it running?" };
        }
        catch (IOException ex) when (ex.Message.Contains("pipe"))
        {
            return new ServiceResponse { Success = false, ErrorMessage = "Cannot connect to service. Is it running?" };
        }
    }

    /// <summary>
    /// Sends a batch request over a connection reused by subsequent batch requests.
    /// Transport failures invalidate the connection and are surfaced without retrying
    /// because the command may already have executed.
    /// </summary>
    public async Task<ServiceResponse> SendBatchAsync(ServiceRequest request, CancellationToken cancellationToken = default)
    {
        ObjectDisposedException.ThrowIf(_disposed, this);
        if (_local is not null)
            return await _local(request);
        if (_batchFailure is not null)
        {
            throw _batchFailure;
        }

        using var timeoutCts = CancellationTokenSource.CreateLinkedTokenSource(cancellationToken);
        timeoutCts.CancelAfter(_requestTimeout);
        bool requestStarted = false;

        try
        {
            cancellationToken.ThrowIfCancellationRequested();

            if (_batchProxy is null)
            {
                var pipe = ServiceSecurity.CreateClient(_pipeName);
                try
                {
                    await pipe.ConnectAsync((int)_connectTimeout.TotalMilliseconds, timeoutCts.Token);
                    cancellationToken.ThrowIfCancellationRequested();
                    _batchProxy = JsonRpc.Attach<IPptDaemonRpc>(pipe);
                    _batchRpc = (IDisposable)_batchProxy;
                    _batchPipe = pipe;
                }
                catch
                {
                    pipe.Dispose();
                    throw;
                }
            }

            return await InvokeRpcAsync(
                _batchProxy,
                request,
                timeoutCts.Token,
                () => requestStarted = true);
        }
        catch (OperationCanceledException ex) when (cancellationToken.IsCancellationRequested)
        {
            CloseBatchConnection();
            if (requestStarted)
            {
                throw new OperationCanceledException(
                    "Cancelled while awaiting the service response; the command outcome is unknown and it was not retried.",
                    ex,
                    cancellationToken);
            }
            throw;
        }
        catch (TimeoutException ex)
        {
            throw FailBatch(TransportFailureMessage("Service connection timed out", requestStarted), ex);
        }
        catch (OperationCanceledException ex)
        {
            throw FailBatch(TransportFailureMessage("Service request timed out", requestStarted), ex);
        }
        catch (ConnectionLostException ex)
        {
            throw FailBatch(TransportFailureMessage("Connection to service lost. Is it running?", requestStarted), ex);
        }
        catch (IOException ex)
        {
            var detail = requestStarted
                ? "Connection to service lost."
                : "Cannot connect to service.";
            throw FailBatch(TransportFailureMessage(detail, requestStarted), ex);
        }
        catch (RemoteInvocationException ex)
        {
            throw FailBatch(TransportFailureMessage($"Service invocation failed: {ex.Message}", requestStarted), ex);
        }
    }

    private static Task<ServiceResponse> InvokeRpcAsync(
        IPptDaemonRpc proxy,
        ServiceRequest request,
        CancellationToken cancellationToken,
        Action? onRequestStarting = null)
    {
        cancellationToken.ThrowIfCancellationRequested();
        onRequestStarting?.Invoke();
        return proxy.ProcessCommandAsync(request).WaitAsync(cancellationToken);
    }

    private static string TransportFailureMessage(string detail, bool requestStarted) =>
        requestStarted
            ? $"The command outcome is unknown; no retry was attempted. {detail}"
            : $"The request was not sent. {detail}";

    private ServiceTransportException FailBatch(string message, Exception innerException)
    {
        _batchFailure = new ServiceTransportException(message, innerException);
        CloseBatchConnection();
        return _batchFailure;
    }

    private void CloseBatchConnection()
    {
        var rpc = _batchRpc;
        var pipe = _batchPipe;
        _batchRpc = null;
        _batchPipe = null;
        _batchProxy = null;
        try
        {
            rpc?.Dispose();
        }
        finally
        {
            pipe?.Dispose();
        }
    }

    /// <summary>
    /// Pings the service to check if it's alive.
    /// </summary>
    public async Task<bool> PingAsync(CancellationToken cancellationToken = default)
    {
        try
        {
            var response = await SendAsync(new ServiceRequest { Command = "service.ping" }, cancellationToken);
            return response.Success;
        }
        catch (Exception)
        {
            // Any other communication failure — service is not reachable
            return false;
        }
    }

    public void Dispose()
    {
        if (_disposed) return;
        _disposed = true;
        CloseBatchConnection();
    }
}

/// <summary>
/// Indicates that a batch RPC transport failed and the current command's outcome may be unknown.
/// </summary>
public sealed class ServiceTransportException : Exception
{
    public ServiceTransportException(string message, Exception innerException)
        : base(message, innerException)
    {
    }
}

