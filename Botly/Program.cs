using Microsoft.Bot.Builder;
using Microsoft.Bot.Builder.Integration.AspNet.Core;
using Microsoft.Bot.Connector.Authentication;

var builder = WebApplication.CreateBuilder(args);
builder.Services.AddHttpClient("noredirect")
    .ConfigurePrimaryHttpMessageHandler(() => new HttpClientHandler 
    { 
        AllowAutoRedirect = false 
    });
builder.Services.AddControllers().AddNewtonsoftJson();
builder.Services.AddHttpClient();
builder.Services.AddSingleton<BotFrameworkAuthentication, ConfigurationBotFrameworkAuthentication>();
builder.Services.AddSingleton<IBotFrameworkHttpAdapter, AdapterWithErrorHandler>();
builder.Services.AddSingleton<JoinMeetingService>();
builder.Services.AddTransient<IBot, EchoBot>();

var app = builder.Build();
app.MapControllers();

var appId = builder.Configuration["MicrosoftAppId"];
var appPassword = builder.Configuration["MicrosoftAppPassword"];
Console.WriteLine($"AppId: '{appId}'");
Console.WriteLine($"Password length: {appPassword?.Length ?? 0}");

app.Run();