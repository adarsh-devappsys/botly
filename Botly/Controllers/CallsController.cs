using Microsoft.AspNetCore.Mvc;
using System.Collections.Concurrent;
using System.Text;
using System.Text.Json;

namespace Botly.Controllers
{
    [ApiController]
    [Route("api/calls")]
    public class CallsController : ControllerBase
    {
        private readonly JoinMeetingService _joinService;

        // Track meeting context per callId for transcript retrieval
        private static readonly ConcurrentDictionary<string, CallContext> _callContexts = new();
        private static readonly ConcurrentDictionary<string, bool> _transcriptionStarted = new();

        // Real-time transcript buffer per callId
        private static readonly ConcurrentDictionary<string, List<TranscriptEntry>> _transcriptBuffers = new();
        private static readonly object _bufferLock = new();

        public record CallContext(string OrganizerId, string MeetingJoinUrl);
        private record TranscriptEntry(string Speaker, string Text, DateTime Timestamp);

        public CallsController(JoinMeetingService joinService)
        {
            _joinService = joinService;
        }

        public static void RegisterCall(string callId, string organizerId, string meetingJoinUrl)
        {
            _callContexts[callId] = new CallContext(organizerId, meetingJoinUrl);
            _transcriptBuffers[callId] = new List<TranscriptEntry>();
            Console.WriteLine($"Registered call {callId} with organizer {organizerId}");
        }

        [HttpPost]
        public async Task<IActionResult> Post()
        {
            using var reader = new StreamReader(Request.Body);
            var rawBody = await reader.ReadToEndAsync();

            // Log all incoming notifications for debugging
            Console.WriteLine($"--- Notification received ({rawBody.Length} bytes) ---");

            try
            {
                var body = JsonDocument.Parse(rawBody).RootElement;

                if (!body.TryGetProperty("value", out var valueArray) || valueArray.ValueKind != JsonValueKind.Array)
                {
                    Console.WriteLine($"No 'value' array in notification. Body: {Truncate(rawBody, 500)}");
                    return Ok();
                }

                foreach (var item in valueArray.EnumerateArray())
                {
                    var changeType = item.TryGetProperty("changeType", out var ct) ? ct.GetString() : "unknown";

                    // Extract callId from resource path
                    var callId = "";
                    var resourcePath = "";
                    if (item.TryGetProperty("resource", out var resource))
                    {
                        resourcePath = resource.GetString() ?? "";
                        // Resource paths: /communications/calls/{callId} or app/calls/{callId}/...
                        var parts = resourcePath.Split('/');
                        for (int i = 0; i < parts.Length - 1; i++)
                        {
                            if (parts[i] == "calls" && i + 1 < parts.Length)
                            {
                                callId = parts[i + 1];
                                break;
                            }
                        }
                    }

                    Console.WriteLine($"Notification: resource={resourcePath}, changeType={changeType}");

                    if (!item.TryGetProperty("resourceData", out var resourceData))
                    {
                        Console.WriteLine("  No resourceData, skipping.");
                        continue;
                    }

                    if (resourceData.ValueKind != JsonValueKind.Object)
                    {
                        Console.WriteLine($"  resourceData is {resourceData.ValueKind}, skipping.");
                        continue;
                    }

                    var state = resourceData.TryGetProperty("state", out var s) ? s.GetString() : "";
                    var odataType = resourceData.TryGetProperty("@odata.type", out var odt) ? odt.GetString() : "";
                    Console.WriteLine($"  callId={callId}, state={state}, @odata.type={odataType}");

                    // Capture real-time transcript content from notifications
                    if (odataType != null && odataType.Contains("transcript", StringComparison.OrdinalIgnoreCase))
                    {
                        HandleTranscriptNotification(callId, resourceData);
                        continue;
                    }

                    // Also check for transcript content in any notification
                    if (resourceData.TryGetProperty("transcriptEventContent", out var transcriptEvent))
                    {
                        HandleTranscriptEvent(callId, transcriptEvent);
                    }

                    // Extract organizer info from notification if not already registered
                    if (!string.IsNullOrEmpty(callId) && !_callContexts.ContainsKey(callId) &&
                        resourceData.TryGetProperty("meetingInfo", out var meetingInfo) &&
                        meetingInfo.TryGetProperty("organizer", out var organizer) &&
                        organizer.TryGetProperty("user", out var user))
                    {
                        var orgId = user.TryGetProperty("id", out var id) ? id.GetString() ?? "" : "";
                        if (!string.IsNullOrEmpty(orgId))
                        {
                            _callContexts.TryAdd(callId, new CallContext(orgId, ""));
                        }
                    }

                    // Call established — auto-recording was enabled before joining
                    if (state == "established" && !string.IsNullOrEmpty(callId))
                    {
                        Console.WriteLine($"Call {callId} established. Auto-recording should be active.");
                    }

                    // Call terminated — save buffered transcript
                    if (state == "terminated" && !string.IsNullOrEmpty(callId))
                    {
                        _transcriptionStarted.TryRemove(callId, out _);
                        Console.WriteLine($"Call {callId} terminated. Saving transcript...");

                        SaveBufferedTranscript(callId);

                        // Also try fetching via Graph API as fallback
                        var ctx = _callContexts.TryRemove(callId, out var c) ? c : null;
                        var orgId = ctx?.OrganizerId ?? "";
                        var joinUrl = ctx?.MeetingJoinUrl ?? "";

                        if (!string.IsNullOrEmpty(orgId) && !string.IsNullOrEmpty(joinUrl))
                        {
                            _ = Task.Run(async () =>
                            {
                                try { await _joinService.FetchAndSaveTranscriptAsync(callId, orgId, joinUrl); }
                                catch (Exception ex) { Console.WriteLine($"Transcript fetch error: {ex.Message}"); }
                            });
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error processing call notification: {ex.Message}");
                Console.WriteLine($"Raw body: {Truncate(rawBody, 1000)}");
            }

            return Ok();
        }

        private void HandleTranscriptNotification(string callId, JsonElement resourceData)
        {
            Console.WriteLine($"  TRANSCRIPT notification for call {callId}");
            Console.WriteLine($"  Content: {Truncate(resourceData.ToString(), 500)}");

            // Try to extract transcript text from various possible formats
            var speaker = "";
            var text = "";

            if (resourceData.TryGetProperty("speakerName", out var sn))
                speaker = sn.GetString() ?? "";
            if (resourceData.TryGetProperty("text", out var t))
                text = t.GetString() ?? "";
            if (resourceData.TryGetProperty("content", out var content))
                text = content.GetString() ?? text;

            if (!string.IsNullOrEmpty(text))
                AddTranscriptEntry(callId, speaker, text);
        }

        private void HandleTranscriptEvent(string callId, JsonElement transcriptEvent)
        {
            Console.WriteLine($"  TranscriptEvent for call {callId}: {Truncate(transcriptEvent.ToString(), 500)}");

            var speaker = "";
            var text = "";

            if (transcriptEvent.TryGetProperty("speakerName", out var sn))
                speaker = sn.GetString() ?? "";
            if (transcriptEvent.TryGetProperty("text", out var t))
                text = t.GetString() ?? "";

            if (!string.IsNullOrEmpty(text))
                AddTranscriptEntry(callId, speaker, text);
        }

        private static void AddTranscriptEntry(string callId, string speaker, string text)
        {
            var buffer = _transcriptBuffers.GetOrAdd(callId, _ => new List<TranscriptEntry>());
            lock (_bufferLock)
            {
                buffer.Add(new TranscriptEntry(speaker, text, DateTime.UtcNow));
            }
            Console.WriteLine($"  Transcript [{speaker}]: {text}");
        }

        private static void SaveBufferedTranscript(string callId)
        {
            if (!_transcriptBuffers.TryRemove(callId, out var buffer) || buffer.Count == 0)
            {
                Console.WriteLine($"No buffered transcript entries for call {callId}.");
                return;
            }

            var transcriptsDir = Path.Combine(Directory.GetCurrentDirectory(), "transcripts");
            Directory.CreateDirectory(transcriptsDir);

            var sb = new StringBuilder();
            var currentSpeaker = "";
            foreach (var entry in buffer)
            {
                if (entry.Speaker != currentSpeaker)
                {
                    currentSpeaker = entry.Speaker;
                    sb.AppendLine();
                    sb.AppendLine($"[{(string.IsNullOrEmpty(currentSpeaker) ? "Unknown" : currentSpeaker)}]");
                }
                sb.AppendLine(entry.Text);
            }

            var filePath = Path.Combine(transcriptsDir, $"{callId}.txt");
            System.IO.File.WriteAllText(filePath, sb.ToString().Trim());
            Console.WriteLine($"Buffered transcript saved to: {filePath} ({buffer.Count} entries)");
        }

        private static string Truncate(string s, int maxLength) =>
            s.Length <= maxLength ? s : s[..maxLength] + "...";

        [HttpGet]
        public IActionResult Get() => Ok("Botly calls endpoint running");
    }
}
