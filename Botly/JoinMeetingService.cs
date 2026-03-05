using System.Net.Http.Headers;
using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;
using System.Web;

public class JoinMeetingService
{
    private readonly IConfiguration _config;
    private readonly IHttpClientFactory _httpFactory;

    public JoinMeetingService(IConfiguration config, IHttpClientFactory httpFactory)
    {
        _config = config;
        _httpFactory = httpFactory;
    }

    public async Task<string> GetAccessTokenAsync(string tenantId)
    {
        var clientId = _config["MicrosoftAppId"]
            ?? throw new Exception("MicrosoftAppId missing");
        var clientSecret = _config["MicrosoftAppPassword"]
            ?? throw new Exception("MicrosoftAppPassword missing");

        var http = _httpFactory.CreateClient();
        var url = $"https://login.microsoftonline.com/{tenantId}/oauth2/v2.0/token";
        var body = new FormUrlEncodedContent(new[]
        {
            new KeyValuePair<string, string>("grant_type", "client_credentials"),
            new KeyValuePair<string, string>("client_id", clientId),
            new KeyValuePair<string, string>("client_secret", clientSecret),
            new KeyValuePair<string, string>("scope", "https://graph.microsoft.com/.default")
        });

        var response = await http.PostAsync(url, body);
        var json = await response.Content.ReadAsStringAsync();

        if (!response.IsSuccessStatusCode)
            throw new Exception($"Token error: {json}");

        var doc = JsonDocument.Parse(json);
        return doc.RootElement.GetProperty("access_token").GetString()
            ?? throw new Exception("No access_token in response");
    }

    public async Task JoinMeetingAsync(string meetingJoinUrl, string tenantId)
    {
        // Clean up the URL
        var urlEnd = meetingJoinUrl.IndexOf('\n');
        if (urlEnd > 0) meetingJoinUrl = meetingJoinUrl[..urlEnd].Trim();

        // If short URL (teams.microsoft.com/meet/...), resolve to full meetup-join URL
        if (meetingJoinUrl.Contains("/meet/") && !meetingJoinUrl.Contains("meetup-join"))
        {
            Console.WriteLine("Short URL detected, resolving...");
            meetingJoinUrl = await ResolveShortMeetingUrlAsync(meetingJoinUrl);
        }

        Console.WriteLine($"Using tenant: {tenantId}");
        Console.WriteLine($"Resolved meeting URL: {meetingJoinUrl}");

        // Parse the full URL to extract threadId, organizer Oid, and Tid
        var meetingContext = ParseMeetingUrl(meetingJoinUrl);
        Console.WriteLine($"Parsed threadId: {meetingContext.ThreadId}");
        Console.WriteLine($"Parsed organizerId: {meetingContext.OrganizerId}");
        Console.WriteLine($"Parsed meetingTenantId: {meetingContext.TenantId}");

        // For single-tenant app, always use our own tenant for token
        var token = await GetAccessTokenAsync(tenantId);
        var http = _httpFactory.CreateClient();

        // Enable auto-recording on the meeting (generates transcript automatically)
        await EnableAutoRecordingAsync(http, token, meetingContext.OrganizerId, meetingJoinUrl);

        var jsonObj = new Dictionary<string, object>
        {
            ["@odata.type"] = "#microsoft.graph.call",
            ["callbackUri"] = $"{_config["BotBaseUrl"]}/api/calls",
            ["requestedModalities"] = new[] { "audio" },
            ["tenantId"] = tenantId,
            ["mediaConfig"] = new Dictionary<string, object>
            {
                ["@odata.type"] = "#microsoft.graph.serviceHostedMediaConfig"
            },
            ["chatInfo"] = new Dictionary<string, object>
            {
                ["@odata.type"] = "#microsoft.graph.chatInfo",
                ["threadId"] = meetingContext.ThreadId,
                ["messageId"] = "0"
            },
            ["meetingInfo"] = new Dictionary<string, object>
            {
                ["@odata.type"] = "#microsoft.graph.organizerMeetingInfo",
                ["organizer"] = new Dictionary<string, object>
                {
                    ["@odata.type"] = "#microsoft.graph.identitySet",
                    ["user"] = new Dictionary<string, object>
                    {
                        ["@odata.type"] = "#microsoft.graph.identity",
                        ["id"] = meetingContext.OrganizerId,
                        ["tenantId"] = tenantId
                    }
                },
                ["allowConversationWithoutHost"] = true
            }
        };

        var json = JsonSerializer.Serialize(jsonObj);
        Console.WriteLine($"Sending payload: {json}");

        var request = new HttpRequestMessage(HttpMethod.Post,
            "https://graph.microsoft.com/v1.0/communications/calls");
        request.Headers.Authorization = new AuthenticationHeaderValue("Bearer", token);
        request.Content = new StringContent(json, Encoding.UTF8, "application/json");

        var response = await http.SendAsync(request);
        var result = await response.Content.ReadAsStringAsync();
        Console.WriteLine($"Join response: {response.StatusCode} — {result}");

        // Register call context so CallsController can fetch transcript later
        if (response.IsSuccessStatusCode)
        {
            var responseDoc = JsonDocument.Parse(result);
            var callId = responseDoc.RootElement.GetProperty("id").GetString() ?? "";
            if (!string.IsNullOrEmpty(callId))
            {
                Botly.Controllers.CallsController.RegisterCall(
                    callId, meetingContext.OrganizerId, meetingJoinUrl);
            }
        }
    }

    private async Task EnableAutoRecordingAsync(HttpClient http, string token, string organizerId, string meetingJoinUrl)
    {
        try
        {
            // Find the meeting
            var findRequest = new HttpRequestMessage(HttpMethod.Get,
                $"https://graph.microsoft.com/v1.0/users/{organizerId}/onlineMeetings?$filter=JoinWebUrl eq '{meetingJoinUrl}'");
            findRequest.Headers.Authorization = new AuthenticationHeaderValue("Bearer", token);

            var findResponse = await http.SendAsync(findRequest);
            var findResult = await findResponse.Content.ReadAsStringAsync();

            if (!findResponse.IsSuccessStatusCode)
            {
                Console.WriteLine($"Find meeting for auto-record: {findResponse.StatusCode}");
                return;
            }

            var findDoc = JsonDocument.Parse(findResult);
            var meetings = findDoc.RootElement.GetProperty("value");
            if (meetings.GetArrayLength() == 0)
            {
                Console.WriteLine("Meeting not found for auto-record setup.");
                return;
            }

            var meetingId = meetings[0].GetProperty("id").GetString();
            Console.WriteLine($"Found meeting {meetingId}, enabling auto-record...");

            // PATCH the meeting to enable auto-recording (generates transcript)
            var patchBody = JsonSerializer.Serialize(new { recordAutomatically = true });
            var patchRequest = new HttpRequestMessage(HttpMethod.Patch,
                $"https://graph.microsoft.com/v1.0/users/{organizerId}/onlineMeetings/{meetingId}");
            patchRequest.Headers.Authorization = new AuthenticationHeaderValue("Bearer", token);
            patchRequest.Content = new StringContent(patchBody, Encoding.UTF8, "application/json");

            var patchResponse = await http.SendAsync(patchRequest);
            var patchResult = await patchResponse.Content.ReadAsStringAsync();
            Console.WriteLine($"Enable auto-record: {patchResponse.StatusCode}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Auto-record setup error: {ex.Message}");
        }
    }

    public async Task FetchAndSaveTranscriptAsync(string callId, string organizerId, string meetingJoinUrl)
    {
        var tenantId = _config["MicrosoftAppTenantId"] ?? "";
        var http = _httpFactory.CreateClient();

        // Find the online meeting by organizer and join URL
        var token = await GetAccessTokenAsync(tenantId);
        var findRequest = new HttpRequestMessage(HttpMethod.Get,
            $"https://graph.microsoft.com/v1.0/users/{organizerId}/onlineMeetings?$filter=JoinWebUrl eq '{meetingJoinUrl}'");
        findRequest.Headers.Authorization = new AuthenticationHeaderValue("Bearer", token);

        var findResponse = await http.SendAsync(findRequest);
        var findResult = await findResponse.Content.ReadAsStringAsync();
        Console.WriteLine($"Find meeting: {findResponse.StatusCode}");

        if (!findResponse.IsSuccessStatusCode || string.IsNullOrWhiteSpace(findResult))
            return;

        var findDoc = JsonDocument.Parse(findResult);
        var meetings = findDoc.RootElement.GetProperty("value");
        if (meetings.GetArrayLength() == 0)
        {
            Console.WriteLine("No online meeting found for this join URL.");
            return;
        }

        var meetingId = meetings[0].GetProperty("id").GetString();
        Console.WriteLine($"Found meeting ID: {meetingId}");

        // Retry polling for transcripts — they take time to be processed after meeting ends
        var retryDelays = new[] { 15, 30, 60, 60, 120 }; // seconds between retries
        for (int attempt = 0; attempt < retryDelays.Length; attempt++)
        {
            Console.WriteLine($"Waiting {retryDelays[attempt]}s for transcript processing (attempt {attempt + 1}/{retryDelays.Length})...");
            await Task.Delay(retryDelays[attempt] * 1000);

            // Refresh token for long waits
            token = await GetAccessTokenAsync(tenantId);

            var listRequest = new HttpRequestMessage(HttpMethod.Get,
                $"https://graph.microsoft.com/v1.0/users/{organizerId}/onlineMeetings/{meetingId}/transcripts");
            listRequest.Headers.Authorization = new AuthenticationHeaderValue("Bearer", token);

            var listResponse = await http.SendAsync(listRequest);
            var listResult = await listResponse.Content.ReadAsStringAsync();
            Console.WriteLine($"List transcripts (attempt {attempt + 1}): {listResponse.StatusCode}");

            if (!listResponse.IsSuccessStatusCode)
                continue;

            var listDoc = JsonDocument.Parse(listResult);
            var transcripts = listDoc.RootElement.GetProperty("value");

            if (transcripts.GetArrayLength() == 0)
            {
                Console.WriteLine("No transcripts yet, will retry...");
                continue;
            }

            // Found transcripts — download them
            Console.WriteLine($"Found {transcripts.GetArrayLength()} transcript(s)!");

            var transcriptsDir = Path.Combine(Directory.GetCurrentDirectory(), "transcripts");
            Directory.CreateDirectory(transcriptsDir);

            var allText = new StringBuilder();

            foreach (var transcript in transcripts.EnumerateArray())
            {
                var transcriptId = transcript.GetProperty("id").GetString();
                Console.WriteLine($"Fetching transcript: {transcriptId}");

                var contentRequest = new HttpRequestMessage(HttpMethod.Get,
                    $"https://graph.microsoft.com/v1.0/users/{organizerId}/onlineMeetings/{meetingId}/transcripts/{transcriptId}/content");
                contentRequest.Headers.Authorization = new AuthenticationHeaderValue("Bearer", token);
                contentRequest.Headers.Accept.Add(new MediaTypeWithQualityHeaderValue("text/vtt"));

                var contentResponse = await http.SendAsync(contentRequest);
                var vttContent = await contentResponse.Content.ReadAsStringAsync();
                Console.WriteLine($"Transcript content: {contentResponse.StatusCode} (length: {vttContent.Length})");

                if (contentResponse.IsSuccessStatusCode)
                {
                    var parsed = ParseVttToText(vttContent);
                    allText.AppendLine(parsed);
                }
            }

            if (allText.Length > 0)
            {
                var filePath = Path.Combine(transcriptsDir, $"{callId}.txt");
                await File.WriteAllTextAsync(filePath, allText.ToString());
                Console.WriteLine($"Transcript saved to: {filePath}");
            }
            else
            {
                Console.WriteLine("Transcript entries found but no content was retrieved.");
            }
            return; // Done — either saved or no content
        }

        Console.WriteLine("Transcript not available after all retries.");
    }

    private static string ParseVttToText(string vttContent)
    {
        var sb = new StringBuilder();
        var lines = vttContent.Split('\n');
        var currentSpeaker = "";

        foreach (var rawLine in lines)
        {
            var line = rawLine.Trim();

            // Skip VTT header, empty lines, sequence numbers, and timestamp lines
            if (string.IsNullOrEmpty(line) || line == "WEBVTT" ||
                line.StartsWith("NOTE") || Regex.IsMatch(line, @"^\d+$") ||
                Regex.IsMatch(line, @"^\d{2}:\d{2}"))
                continue;

            // Extract speaker from <v SpeakerName>text</v> format
            var speakerMatch = Regex.Match(line, @"<v\s+([^>]+)>(.+?)(?:</v>)?$");
            if (speakerMatch.Success)
            {
                var speaker = speakerMatch.Groups[1].Value;
                var text = speakerMatch.Groups[2].Value;

                if (speaker != currentSpeaker)
                {
                    currentSpeaker = speaker;
                    sb.AppendLine();
                    sb.AppendLine($"[{speaker}]");
                }
                sb.AppendLine(text);
            }
            else if (!string.IsNullOrWhiteSpace(line))
            {
                sb.AppendLine(line);
            }
        }

        return sb.ToString().Trim();
    }

    private record MeetingContext(string ThreadId, string OrganizerId, string TenantId);

    private MeetingContext ParseMeetingUrl(string joinUrl)
    {
        var fallbackTenant = _config["MicrosoftAppTenantId"] ?? "";
        var threadId = "";
        var organizerId = "";
        var meetingTenantId = fallbackTenant;

        try
        {
            var uri = new Uri(joinUrl);

            // Extract threadId from URL path: /l/meetup-join/19%3ameeting_xxx%40thread.v2/...
            var segments = uri.AbsolutePath.Split('/');
            for (int i = 0; i < segments.Length; i++)
            {
                var decoded = Uri.UnescapeDataString(segments[i]);
                if (decoded.StartsWith("19:") && decoded.Contains("thread.v2"))
                {
                    threadId = decoded;
                    break;
                }
            }

            // Extract Tid and Oid from context query parameter
            var query = HttpUtility.ParseQueryString(uri.Query);
            var contextParam = query["context"];
            if (contextParam != null)
            {
                var contextJson = JsonDocument.Parse(contextParam);
                if (contextJson.RootElement.TryGetProperty("Tid", out var tid))
                    meetingTenantId = tid.GetString() ?? fallbackTenant;
                if (contextJson.RootElement.TryGetProperty("Oid", out var oid))
                    organizerId = oid.GetString() ?? "";
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error parsing meeting URL: {ex.Message}");
        }

        return new MeetingContext(threadId, organizerId, meetingTenantId);
    }

    private async Task<string> ResolveShortMeetingUrlAsync(string shortUrl)
    {
        try
        {
            var http = _httpFactory.CreateClient("noredirect");

            var request = new HttpRequestMessage(HttpMethod.Get, shortUrl);
            var response = await http.SendAsync(request, HttpCompletionOption.ResponseHeadersRead);
            var location = response.Headers.Location?.ToString();
            Console.WriteLine($"Redirect 1: {location}");

            if (location != null && location.Contains("meetup-join"))
                return location;

            if (location != null)
            {
                var request2 = new HttpRequestMessage(HttpMethod.Get, location);
                var response2 = await http.SendAsync(request2, HttpCompletionOption.ResponseHeadersRead);
                var location2 = response2.Headers.Location?.ToString();
                Console.WriteLine($"Redirect 2: {location2}");
                if (location2 != null && location2.Contains("meetup-join"))
                    return location2;
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Could not resolve short URL: {ex.Message}");
        }
        return shortUrl;
    }
}
