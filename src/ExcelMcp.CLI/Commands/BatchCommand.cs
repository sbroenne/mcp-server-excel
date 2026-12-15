using System.ComponentModel;
using System.Diagnostics;
using System.Text.Json;
using System.Text.Json.Serialization;
using Sbroenne.ExcelMcp.CLI.Infrastructure;
using Sbroenne.ExcelMcp.CLI.Telemetry;
using Sbroenne.ExcelMcp.Core.Utilities;
using Sbroenne.ExcelMcp.Generated;
using Sbroenne.ExcelMcp.Service;
using Spectre.Console.Cli;

namespace Sbroenne.ExcelMcp.CLI.Commands;

/// <summary>
/// Executes multiple CLI commands in a single process launch.
/// Reads commands from a JSON file (array) or stdin (NDJSON), sends each
/// to the daemon sequentially, and outputs NDJSON results (one per line).
///
/// Session auto-capture: if a session.open/create/attach succeeds and no --session
/// was provided, the returned sessionId becomes the default for subsequent commands.
/// </summary>
internal sealed class BatchCommand : AsyncCommand<BatchCommand.Settings>
{
    internal sealed class Settings : CommandSettings
    {
        [CommandOption("-i|--input <FILE>")]
        [Description("JSON array or NDJSON (one command per line), from a file or stdin. Use '-' or omit --input for stdin.")]
        public string? InputFile { get; init; }

        [CommandOption("-s|--session <SESSION>")]
        [Description("Default session ID. Overridden by per-command sessionId. Captured from session.open/create/attach if not set.")]
        public string? SessionId { get; init; }

        [CommandOption("--stop-on-error")]
        [Description("Stop execution on first error (default: continue all commands).")]
        public bool StopOnError { get; init; }

        [CommandOption("--stream")]
        [Description("Process stdin incrementally: one JSON command per line, one flushed result per command. Waits for more commands until EOF. Cannot be combined with an input file.")]
        public bool Stream { get; init; }
    }

    [System.Diagnostics.CodeAnalysis.SuppressMessage("ErrorHandling", "EXL002",
        Justification = "CLI batch boundary writes explicit failed NDJSON items or input errors and exits nonzero; communication/validation exceptions are surfaced with their original messages, not converted into successful operations.")]
    public override async Task<int> ExecuteAsync(CommandContext context, Settings settings, CancellationToken cancellationToken)
    {
        if (settings.Stream)
        {
            return await ExecuteStreamingAsync(settings, cancellationToken);
        }

        List<BatchEntry> commands;
        try
        {
            commands = await ReadCommandsAsync(settings.InputFile, cancellationToken);
        }
        catch (Exception ex)
        {
            CliCommandRuntime.Current.Error.WriteLine(BatchHelp.InputHint);
            return CliErrorOutput.WriteException(ex);
        }

        if (commands.Count == 0)
        {
            WriteError($"No commands provided. {BatchHelp.InputHint}");
            return 1;
        }

        for (int i = 0; i < commands.Count; i++)
        {
            if (string.IsNullOrWhiteSpace(commands[i].Command))
            {
                WriteError($"Command at index {i} is missing the 'command' field. {BatchHelp.InputHint}");
                return 1;
            }
        }

        var validationErrors = new Dictionary<int, (Exception Cause, long DurationMs)>();
        var validationDurations = new long[commands.Count];
        for (int i = 0; i < commands.Count; i++)
        {
            var validationStopwatch = Stopwatch.StartNew();
            try
            {
                ValidateEntry(commands[i]);
            }
            catch (Exception ex) when (ex is ArgumentException or JsonException or IOException or UnauthorizedAccessException)
            {
                validationStopwatch.Stop();
                validationErrors[i] = (ex, validationStopwatch.ElapsedMilliseconds);
                CliTelemetry.TrackLocalFailure(commands[i].Command, validationStopwatch.ElapsedMilliseconds, "InvalidInput");
            }
            validationDurations[i] = validationStopwatch.ElapsedMilliseconds;
        }

        if (validationErrors.Count == commands.Count ||
            (settings.StopOnError && validationErrors.ContainsKey(0)))
        {
            foreach (var validationError in validationErrors.OrderBy(error => error.Key))
            {
                WriteValidationError(validationError.Key, commands[validationError.Key],
                    validationError.Value.Cause, validationError.Value.DurationMs);
                if (settings.StopOnError) break;
            }
            return 1;
        }

        using var client = await CliCommandRuntime.Current.ClientFactory.ConnectAsync(cancellationToken);
        string? activeSession = settings.SessionId;
        bool hasErrors = false;

        for (int i = 0; i < commands.Count; i++)
        {
            var cmd = commands[i];
            if (validationErrors.TryGetValue(i, out var validationError))
            {
                WriteValidationError(i, cmd, validationError.Cause, validationError.DurationMs);
                hasErrors = true;
                if (settings.StopOnError) break;
                continue;
            }

            var outcome = await ExecuteEntryAsync(client, cmd, i, commands.Count, activeSession,
                validationDurations[i], cancellationToken);
            activeSession = outcome.ActiveSession;
            if (!outcome.Succeeded)
            {
                hasErrors = true;
                if (settings.StopOnError || cancellationToken.IsCancellationRequested || outcome.MayStillBeRunning) break;
            }
        }

        return hasErrors ? 1 : 0;
    }

    [System.Diagnostics.CodeAnalysis.SuppressMessage("ErrorHandling", "EXL002",
        Justification = "Streaming batch converts malformed input into an indexed InvalidInput result and continues according to the requested stop policy.")]
    private static async Task<int> ExecuteStreamingAsync(Settings settings, CancellationToken cancellationToken)
    {
        if (!string.IsNullOrEmpty(settings.InputFile) && settings.InputFile != "-")
        {
            WriteError("--stream reads NDJSON from stdin; omit --input or use --input -.");
            return 1;
        }

        ICliRequestClient? client = null;
        string? activeSession = settings.SessionId;
        int index = 0;
        bool hasErrors = false;
        try
        {
            while (await ReadStreamingLineAsync(CliCommandRuntime.Current.Input, cancellationToken) is { } line)
            {
                if (string.IsNullOrWhiteSpace(line)) continue;

                BatchEntry entry;
                var validationStopwatch = Stopwatch.StartNew();
                try
                {
                    entry = JsonSerializer.Deserialize<BatchEntry>(line, BatchJsonOptions)
                        ?? throw new ArgumentException("Every batch line must be a command object, not null.");
                    if (string.IsNullOrWhiteSpace(entry.Command))
                    {
                        throw new ArgumentException("Each line must be a JSON object with a nonempty 'command' field.");
                    }
                    ValidateEntry(entry);
                }
                catch (Exception ex) when (ex is ArgumentException or JsonException or IOException or UnauthorizedAccessException)
                {
                    validationStopwatch.Stop();
                    entry = TryReadEntry(line);
                    CliTelemetry.TrackLocalFailure(
                        string.IsNullOrWhiteSpace(entry.Command) ? "batch" : entry.Command,
                        validationStopwatch.ElapsedMilliseconds,
                        "InvalidInput");
                    WriteValidationError(index, entry, ex, validationStopwatch.ElapsedMilliseconds);
                    await CliCommandRuntime.Current.Output.FlushAsync(CancellationToken.None);
                    index++;
                    hasErrors = true;
                    if (settings.StopOnError) break;
                    continue;
                }

                validationStopwatch.Stop();
                client ??= await TryConnectAsync(entry, index, validationStopwatch.ElapsedMilliseconds, cancellationToken);
                if (client == null)
                {
                    index++;
                    hasErrors = true;
                    if (settings.StopOnError) break;
                    continue;
                }

                var outcome = await ExecuteEntryAsync(client, entry, index, null, activeSession,
                    validationStopwatch.ElapsedMilliseconds, cancellationToken);
                activeSession = outcome.ActiveSession;
                index++;
                if (!outcome.Succeeded)
                {
                    hasErrors = true;
                    if (settings.StopOnError || cancellationToken.IsCancellationRequested || outcome.MayStillBeRunning) break;
                }
            }
        }
        finally
        {
            client?.Dispose();
        }

        if (index == 0)
        {
            WriteError($"No commands provided. {BatchHelp.InputHint}");
            return 1;
        }
        return hasErrors ? 1 : 0;
    }

    private static BatchEntry TryReadEntry(string line)
    {
        try
        {
            var entry = JsonSerializer.Deserialize<BatchEntry>(line, BatchJsonOptions);
            return entry == null || string.IsNullOrEmpty(entry.Command) ? new BatchEntry() : entry;
        }
        catch (JsonException)
        {
            return new BatchEntry();
        }
    }

    private static Task<string?> ReadStreamingLineAsync(TextReader input, CancellationToken cancellationToken)
    {
        // Console.In performs its asynchronous reads synchronously, so its cancellation token
        // cannot interrupt an idle redirected stdin. Keep the blocking read off the command path
        // and let cancellation dispose the connected client without waiting for another line/EOF.
        return Task.Run(input.ReadLine, CancellationToken.None).WaitAsync(cancellationToken);
    }

    private static void ValidateEntry(BatchEntry entry)
    {
        var argsJson = entry.Args.HasValue && entry.Args.Value.ValueKind != JsonValueKind.Undefined
            ? entry.Args.Value.GetRawText()
            : null;
        ServiceRegistry.ValidateCommandArguments(entry.Command, argsJson);
    }

    [System.Diagnostics.CodeAnalysis.SuppressMessage("ErrorHandling", "EXL002",
        Justification = "The streaming connection boundary writes a structured failed result for this index, leaves the client unset for a later retry, and still propagates cancellation.")]
    private static async Task<ICliRequestClient?> TryConnectAsync(
        BatchEntry entry, int index, long validationDurationMs, CancellationToken cancellationToken)
    {
        var timer = Stopwatch.StartNew();
        try
        {
            return await CliCommandRuntime.Current.ClientFactory.ConnectAsync(cancellationToken);
        }
        catch (OperationCanceledException) when (cancellationToken.IsCancellationRequested)
        {
            throw;
        }
        catch (Exception ex)
        {
            timer.Stop();
            CliTelemetry.TrackLocalFailure(
                entry.Command,
                timer.ElapsedMilliseconds,
                OperationFailureClassifier.Classify(ex) ?? "ServiceUnavailable");
            CliResultOutput.Write(new ServiceResponse
            {
                Command = entry.Command,
                Success = false,
                ErrorMessage = $"Communication error: {ex.Message}",
                ErrorCategory = OperationFailureClassifier.Classify(ex),
                ExceptionType = ex.GetType().Name,
                HResult = OperationFailureClassifier.GetComHResult(ex),
                InnerError = ex.InnerException?.Message
            }, entry.Command, timer.ElapsedMilliseconds + validationDurationMs, index);
            await CliCommandRuntime.Current.Output.FlushAsync(CancellationToken.None);
            return null;
        }
    }

    [System.Diagnostics.CodeAnalysis.SuppressMessage("ErrorHandling", "EXL002",
        Justification = "The batch transport boundary preserves communication diagnostics and unknown completion state in a structured failed result while propagating cancellation.")]
    private static async Task<(bool Succeeded, string? ActiveSession, bool MayStillBeRunning)> ExecuteEntryAsync(
        ICliRequestClient client,
        BatchEntry cmd,
        int index,
        int? total,
        string? activeSession,
        long validationDurationMs,
        CancellationToken cancellationToken)
    {
        var itemTimer = Stopwatch.StartNew();
        var sessionId = cmd.SessionId ?? activeSession;
        var request = new ServiceRequest
        {
            Command = cmd.Command,
            SessionId = sessionId,
            Args = cmd.Args.HasValue && cmd.Args.Value.ValueKind != JsonValueKind.Undefined
                ? cmd.Args.Value.GetRawText()
                : null,
            Source = "cli-batch"
        };

        var label = total.HasValue ? $"Batch {index + 1}/{total.Value}" : $"Batch stream {index + 1}";
        CliCommandRuntime.Current.Error.WriteLine($"{label}: {cmd.Command} started.");
        await CliCommandRuntime.Current.Error.FlushAsync(CancellationToken.None);

        ServiceResponse response;
        try
        {
            response = await CliTelemetry.TrackCommandAsync(
                request, () => client.SendAsync(request, cancellationToken));
        }
        catch (OperationCanceledException) when (cancellationToken.IsCancellationRequested)
        {
            throw;
        }
        catch (Exception ex)
        {
            response = new ServiceResponse
            {
                Command = cmd.Command,
                Success = false,
                ErrorMessage = $"Communication error: {ex.Message}",
                ErrorCategory = OperationFailureClassifier.Classify(ex),
                ExceptionType = ex.GetType().Name,
                HResult = OperationFailureClassifier.GetComHResult(ex),
                InnerError = ex.InnerException?.Message,
                PartialState = JsonSerializer.Serialize(new
                {
                    outcome = "unknown",
                    message = "Command completion could not be confirmed after a communication failure. Excel work may still be running."
                }, ServiceProtocol.JsonOptions)
            };
        }

        var outcome = CliResultOutput.Read(response, cmd.Command);
        if (outcome.Success && activeSession == null &&
            (cmd.Command.Equals("session.open", StringComparison.OrdinalIgnoreCase) ||
             cmd.Command.Equals("session.attach", StringComparison.OrdinalIgnoreCase) ||
             cmd.Command.Equals("session.create", StringComparison.OrdinalIgnoreCase)))
        {
            activeSession = outcome.Data?["sessionId"]?.GetValue<string>();
        }
        if (outcome.Success && cmd.Command.Equals("session.close", StringComparison.OrdinalIgnoreCase) &&
            string.Equals(sessionId, activeSession, StringComparison.OrdinalIgnoreCase))
        {
            activeSession = null;
        }

        CliResultOutput.Write(outcome, cmd.Command, itemTimer.ElapsedMilliseconds + validationDurationMs, index);
        await CliCommandRuntime.Current.Output.FlushAsync(CancellationToken.None);
        CliCommandRuntime.Current.Error.WriteLine(
            $"{label}: {cmd.Command} {(outcome.Success ? "completed" : "failed")}.");

        return (outcome.Success, activeSession, outcome.MayStillBeRunning);
    }

    private static string ExplainValidationError(string command, string error)
    {
        var parts = command.Split('.', 2);
        if (parts.Length == 2 &&
            _CliCategoryMetadata.ActionParametersByCommand.TryGetValue(parts[0], out var actions) &&
            actions.ContainsKey(parts[1]))
        {
            return $"{error} See 'excelcli {parts[0]} {parts[1]} --help' for batch argument names.";
        }

        var words = command.Split([' ', '\t', '\r', '\n'], StringSplitOptions.RemoveEmptyEntries);
        if (words.Length == 2 &&
            _CliCategoryMetadata.ActionParametersByCommand.TryGetValue(words[0], out var validActions))
        {
            var action = validActions.Keys.FirstOrDefault(candidate =>
                string.Equals(candidate, words[1], StringComparison.OrdinalIgnoreCase));
            if (action != null)
            {
                var group = _CliCategoryMetadata.Categories.Single(category =>
                    string.Equals(category.CliCommandName, words[0], StringComparison.OrdinalIgnoreCase));
                return $"{error} Use '{group.CliCommandName}.{action}' for the command field. {BatchHelp.InputHint}";
            }
        }

        return $"{error} Batch commands use 'group.action', for example 'diag.ping'. {BatchHelp.InputHint}";
    }

    private static void WriteValidationError(int index, BatchEntry entry, Exception error, long durationMs)
    {
        CliResultOutput.Write(new ServiceResponse
        {
            Command = entry.Command,
            Success = false,
            ErrorCategory = "InvalidInput",
            ErrorMessage = ExplainValidationError(entry.Command, error.Message),
            ExceptionType = error.GetType().Name,
            HResult = OperationFailureClassifier.GetComHResult(error),
            InnerError = error.InnerException?.Message
        }, entry.Command, durationMs: durationMs, index: index);
    }

    private static async Task<List<BatchEntry>> ReadCommandsAsync(string? inputFile, CancellationToken cancellationToken)
    {
        string content;
        if (string.IsNullOrEmpty(inputFile) || inputFile == "-")
        {
            content = await CliCommandRuntime.Current.Input.ReadToEndAsync(cancellationToken);
        }
        else
        {
            var fullPath = Path.GetFullPath(inputFile);
            if (!File.Exists(fullPath)) throw new FileNotFoundException($"Input file not found: {fullPath}");
            content = await File.ReadAllTextAsync(fullPath, cancellationToken);
        }

        content = content.Trim();
        if (string.IsNullOrEmpty(content)) return [];

        if (content.StartsWith('['))
        {
            var entries = JsonSerializer.Deserialize<List<BatchEntry>>(content, BatchJsonOptions)
                ?? throw new ArgumentException("Batch input must contain command objects.");
            if (entries.Any(entry => entry is null))
                throw new ArgumentException("Every batch item must be a command object, not null.");
            return entries;
        }

        var commands = new List<BatchEntry>();
        foreach (var line in content.Split('\n', StringSplitOptions.RemoveEmptyEntries))
        {
            var trimmed = line.Trim();
            if (string.IsNullOrEmpty(trimmed)) continue;
            var entry = JsonSerializer.Deserialize<BatchEntry>(trimmed, BatchJsonOptions);
            commands.Add(entry ?? throw new ArgumentException("Every batch line must be a command object, not null."));
        }
        return commands;
    }

    private static void WriteError(string message) => CliErrorOutput.WriteError(message, "InvalidInput");

    private static readonly JsonSerializerOptions BatchJsonOptions = new()
    {
        PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
        PropertyNameCaseInsensitive = false,
        DefaultIgnoreCondition = JsonIgnoreCondition.WhenWritingNull,
        UnmappedMemberHandling = JsonUnmappedMemberHandling.Disallow
    };

    private sealed class BatchEntry
    {
        [JsonPropertyName("command")]
        public string Command { get; init; } = string.Empty;

        [JsonPropertyName("sessionId")]
        public string? SessionId { get; init; }

        [JsonPropertyName("args")]
        public JsonElement? Args { get; init; }
    }
}
