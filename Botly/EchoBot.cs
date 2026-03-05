using Microsoft.Bot.Builder;
using Microsoft.Bot.Schema;

public class EchoBot : ActivityHandler
{
    private readonly JoinMeetingService _joinService;
    private readonly IConfiguration _config;

    public EchoBot(JoinMeetingService joinService, IConfiguration config)
    {
        _joinService = joinService;
        _config = config;
    }

    public override async Task OnTurnAsync(
        ITurnContext turnContext,
        CancellationToken cancellationToken = default)
    {
        Console.WriteLine($"Activity Type: {turnContext.Activity.Type}");
        await base.OnTurnAsync(turnContext, cancellationToken);
    }
    
    protected override async Task OnMessageActivityAsync(
    ITurnContext<IMessageActivity> turnContext,
    CancellationToken cancellationToken)
{
    var text = turnContext.Activity.Text?.Trim();
    Console.WriteLine($"Received message: {text}");

    // Single-tenant app: always use our own tenant for Graph API calls
    var tenantId = _config["MicrosoftAppTenantId"] ?? "";
    Console.WriteLine($"Using tenant: {tenantId}");

    bool isMeetingLink = text != null && (
        text.StartsWith("https://teams.microsoft.com/l/meetup-join") ||
        text.StartsWith("https://teams.microsoft.com/meet/")
    );

    if (isMeetingLink)
    {
        await turnContext.SendActivityAsync(
            "Got it! Joining the meeting now...\n\n" +
            "I'll be capturing the audio from this meeting and will share the " +
            "**Minutes of Meeting (MoM)** here once the meeting ends. Thanks for having me!",
            cancellationToken: cancellationToken);
        await _joinService.JoinMeetingAsync(text, tenantId);
    }
    else
    {
        await turnContext.SendActivityAsync("Send me a Teams meeting link to join.", 
            cancellationToken: cancellationToken);
    }
}



    protected override async Task OnEventActivityAsync(
        ITurnContext<IEventActivity> turnContext,
        CancellationToken cancellationToken)
    {
        Console.WriteLine($"Event: {turnContext.Activity.Name}");
        await base.OnEventActivityAsync(turnContext, cancellationToken);
    }
}