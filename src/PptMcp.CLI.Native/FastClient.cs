using System.Globalization;
using System.IO.Pipes;
using System.Text;
using System.Text.Json;

namespace FastCli;

internal static class FastClient
{
    internal sealed record Reply(int ExitCode, string Output, string Error);

    [System.Diagnostics.CodeAnalysis.SuppressMessage("ErrorHandling", "EXL002",
        Justification = "Only connection and read-only negotiation failures select managed fallback. Dispatch failures propagate to the CLI.")]
    internal static async Task<Reply?> TryRunAsync(NamedPipeClientStream pipe, string[] args, TextReader input)
    {
        if (!FastRoute.Eligible(args))
            return null;
        try
        {
            await pipe.ConnectAsync(75).ConfigureAwait(false);
        }
        catch (Exception ex) when (ex is TimeoutException or IOException)
        {
            return null;
        }
        using var stream = new BufferedStream(pipe);
        try
        {
            using var probe = new CancellationTokenSource(TimeSpan.FromSeconds(2));
            using var response = await ExchangeAsync(stream, 1, [], "", probe.Token).ConfigureAwait(false);
            if (!response.RootElement.TryGetProperty("result", out var fingerprint)
                || fingerprint.ValueKind != JsonValueKind.Array || fingerprint.GetArrayLength() != 1
                || fingerprint[0].GetString() != FastRoute.Fingerprint())
                return null;
        }
        catch (Exception ex) when (ex is IOException or TimeoutException or OperationCanceledException or JsonException)
        {
            return null;
        }

        // The probe cannot perform work. Once input is consumed or a command sent, never fall back or replay it.
        var stdin = FastRoute.PrepareInput(args) ? await input.ReadToEndAsync().ConfigureAwait(false) : "";
        // Each service operation has its own deadline. A single batch can legitimately exceed it.
        using var reply = await ExchangeAsync(stream, 2, args, stdin, CancellationToken.None).ConfigureAwait(false);
        if (!reply.RootElement.TryGetProperty("result", out var result) || result.ValueKind != JsonValueKind.Array
            || result.GetArrayLength() != 3 || !int.TryParse(result[0].GetString(), CultureInfo.InvariantCulture, out var exit))
        {
            var reason = reply.RootElement.TryGetProperty("error", out var error) && error.TryGetProperty("message", out var message)
                ? message.GetString() : "Invalid response from the daemon.";
            throw new IOException($"{reason} The command outcome is unknown.");
        }
        return new Reply(exit, result[1].GetString()!, result[2].GetString()!);
    }

    // StreamJsonRpc uses Content-Length framing. The NativeAOT client only needs one positional method.
    private static async Task<JsonDocument> ExchangeAsync(Stream stream, int id, string[] args, string input, CancellationToken token)
    {
        using var body = new MemoryStream();
        using (var writer = new Utf8JsonWriter(body))
        {
            writer.WriteStartObject();
            writer.WriteString("jsonrpc", "2.0");
            writer.WriteNumber("id", id);
            writer.WriteString("method", "fastCli.v1");
            writer.WriteStartArray("params");
            writer.WriteStartArray();
            foreach (var arg in args)
                writer.WriteStringValue(arg);
            writer.WriteEndArray();
            writer.WriteStringValue(input);
            writer.WriteEndArray();
            writer.WriteEndObject();
        }
        if (body.Length > 63 * 1024 * 1024)
            throw new IOException("Batch exceeds the fast pipe limit; use the managed CLI with a smaller batch.");
        var header = Encoding.ASCII.GetBytes(FormattableString.Invariant($"Content-Length: {body.Length}\r\n\r\n"));
        await stream.WriteAsync(header, token).ConfigureAwait(false);
        await stream.WriteAsync(body.GetBuffer().AsMemory(0, (int)body.Length), token).ConfigureAwait(false);
        await stream.FlushAsync(token).ConfigureAwait(false);

        var buffer = new byte[4096];
        var count = 0;
        while (count < 4 || !buffer.AsSpan(count - 4, 4).SequenceEqual("\r\n\r\n"u8))
        {
            if (count == buffer.Length)
                throw new IOException("The daemon returned an oversized RPC header.");
            await stream.ReadExactlyAsync(buffer.AsMemory(count++, 1), token).ConfigureAwait(false);
        }
        var length = 0;
        foreach (var line in Encoding.ASCII.GetString(buffer, 0, count).Split("\r\n"))
        {
            if (line.StartsWith("Content-Length:", StringComparison.OrdinalIgnoreCase))
                int.TryParse(line.AsSpan(15), CultureInfo.InvariantCulture, out length);
        }
        if (length is <= 0 or > 256 * 1024 * 1024)
            throw new IOException("Invalid RPC response size.");
        var payload = new byte[length];
        await stream.ReadExactlyAsync(payload, token).ConfigureAwait(false);
        var response = JsonDocument.Parse(payload);
        if (response.RootElement.TryGetProperty("id", out var responseId) && responseId.TryGetInt32(out var actual) && actual == id)
            return response;
        response.Dispose();
        throw new IOException("Unexpected RPC response ID.");
    }
}
