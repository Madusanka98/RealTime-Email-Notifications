using changenotifications.Models;
using Microsoft.AspNetCore.Mvc;
using Microsoft.Graph;
using Microsoft.Graph.Models;
using Azure.Identity;
using Newtonsoft.Json;
using System.Text;
using System.Text.Json;

namespace changenotifications.Controllers
{
    [Route("api/[controller]")]
    [ApiController]
    public class NotificationsController : ControllerBase
    {
        private readonly MyConfig config;
        private static readonly Dictionary<string, Subscription> Subscriptions = new();
        private static Timer subscriptionTimer = null;
        private const string BaseDir = @"C:\EmailAttachments";

        public NotificationsController(MyConfig config)
        {
            this.config = config;
            Directory.CreateDirectory(BaseDir);
        }

        [HttpGet("subscribe-inbox")]
        public async Task<ActionResult<string>> SubscribeInbox()
        {
            try
            {
                string userId = "ef12a73a-089c-48cd-9198-f508f3f981a5"; // Replace with your user ID
                var graphClient = GetGraphClient();

                var subscription = new Subscription
                {
                    ChangeType = "created",
                    NotificationUrl = $"{config.Ngrok?.TrimEnd('/')}/api/notifications",
                    Resource = $"/users/{userId}/mailFolders('Inbox')/messages",
                    ExpirationDateTime = DateTime.UtcNow.AddMinutes(5),
                    ClientState = "SecretClientState"
                };

                var newSubscription = await graphClient.Subscriptions.PostAsync(subscription);
                Subscriptions[newSubscription.Id] = newSubscription;

                if (subscriptionTimer == null)
                    subscriptionTimer = new Timer(CheckSubscriptions, null, 5000, 15000);

                return $"Subscribed to {userId}'s inbox. Id: {newSubscription.Id}, Expiration: {newSubscription.ExpirationDateTime}";
            }
            catch (Exception ex)
            {
                return BadRequest($"Error: {ex.Message}");
            }
        }

        [HttpPost]
        public async Task<ActionResult<string>> Post([FromQuery] string validationToken = null)
        {
            if (!string.IsNullOrEmpty(validationToken))
            {
                Console.WriteLine($"Received Token: '{validationToken}'");
                return Ok(validationToken);
            }

            string content;
            using (var reader = new StreamReader(Request.Body))
                content = await reader.ReadToEndAsync();

            var notifications = JsonConvert.DeserializeObject<Notifications>(content);

            if (notifications?.Items == null || notifications.Items.Count() == 0)
                return Ok();

            var graphClient = GetGraphClient();

            foreach (var notification in notifications.Items)
            {
                try
                {
                    if (!string.IsNullOrEmpty(notification.ClientState) &&
                        notification.ClientState != "SecretClientState") continue;

                    var userId = ExtractUserId(notification.Resource);
                    var messageId = notification.ResourceData?.Id;
                    if (string.IsNullOrWhiteSpace(userId) || string.IsNullOrWhiteSpace(messageId)) continue;

                    var message = await graphClient.Users[userId].Messages[messageId].GetAsync(req =>
                    {
                        req.QueryParameters.Select = new[]
                        {
                            "id","subject","bodyPreview","from","toRecipients","ccRecipients",
                            "receivedDateTime","sentDateTime","body","hasAttachments","conversationId"
                        };
                    });

                    if (message == null) continue;

                    // Prepare folders
                    var dayFolder = Path.Combine(BaseDir, DateTime.UtcNow.ToString("yyyyMMdd"));
                    var msgFolder = Path.Combine(dayFolder, SanitizeFileName(message.Id ?? Guid.NewGuid().ToString()));
                    Directory.CreateDirectory(dayFolder);
                    Directory.CreateDirectory(msgFolder);

                    // Download attachments
                    var downloadedAttachments = new List<string>();
                    if (message.HasAttachments == true)
                    {
                        var attachments = await graphClient.Users[userId].Messages[messageId].Attachments.GetAsync();
                        if (attachments?.Value != null)
                        {
                            foreach (var att in attachments.Value)
                            {
                                if (att is FileAttachment fileAtt && fileAtt.ContentBytes != null)
                                {
                                    var savePath = Path.Combine(msgFolder, SanitizeFileName(fileAtt.Name));
                                    await System.IO.File.WriteAllBytesAsync(savePath, fileAtt.ContentBytes);
                                    downloadedAttachments.Add(fileAtt.Name);
                                }
                            }
                        }
                    }

                    // Create human-readable JSON log
                    var logEntry = new
                    {
                        ReceivedAtUtc = DateTime.UtcNow.ToString("o"),
                        Subject = message.Subject,
                        From = message.From?.EmailAddress?.Address,
                        To = message.ToRecipients?.Select(r => r.EmailAddress?.Address).ToList(),
                        Cc = message.CcRecipients?.Select(r => r.EmailAddress?.Address).ToList(),
                        ReceivedDateTime = message.ReceivedDateTime,
                        SentDateTime = message.SentDateTime,
                        BodyPreview = message.BodyPreview,
                        Attachments = downloadedAttachments
                    };

                    var logFile = Path.Combine(BaseDir, "logs", $"EmailLog_{DateTime.UtcNow:yyyyMMdd}.txt");
                    Directory.CreateDirectory(Path.GetDirectoryName(logFile));

                    string json = System.Text.Json.JsonSerializer.Serialize(logEntry, new JsonSerializerOptions { WriteIndented = true });
                    await System.IO.File.AppendAllTextAsync(logFile,
                        "========================================\n" +
                        $"📧 Email Logged: {DateTime.Now}\n" +
                        json + "\n========================================\n\n", Encoding.UTF8);

                    Console.WriteLine($"✅ Email logged and attachments saved for {message.Subject}");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error processing notification: {ex}");
                }
            }

            return Ok();
        }

        private GraphServiceClient GetGraphClient()
        {
            var credential = new ClientSecretCredential(config.TenantId, config.AppId, config.AppSecret);
            return new GraphServiceClient(credential, new[] { "https://graph.microsoft.com/.default" });
        }

        private void CheckSubscriptions(object _)
        {
            foreach (var kv in Subscriptions.ToArray())
            {
                var sub = kv.Value;
                if (sub.ExpirationDateTime < DateTime.UtcNow.AddMinutes(2))
                    RenewSubscription(sub);
            }
        }

        private async void RenewSubscription(Subscription subscription)
        {
            try
            {
                var graph = GetGraphClient();
                var update = new Subscription { ExpirationDateTime = DateTime.UtcNow.AddMinutes(5) };
                await graph.Subscriptions[subscription.Id].PatchAsync(update);
                subscription.ExpirationDateTime = update.ExpirationDateTime;
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error renewing subscription {subscription.Id}: {ex.Message}");
            }
        }

        private static string ExtractUserId(string resource)
        {
            if (string.IsNullOrWhiteSpace(resource)) return null;
            var parts = resource.Split('/', StringSplitOptions.RemoveEmptyEntries);
            for (int i = 0; i < parts.Length - 1; i++)
                if (parts[i].Equals("users", StringComparison.OrdinalIgnoreCase))
                    return parts[i + 1];
            return null;
        }

        private static string SanitizeFileName(string name)
        {
            var invalid = Path.GetInvalidFileNameChars();
            var sb = new StringBuilder(name.Length);
            foreach (var ch in name) sb.Append(invalid.Contains(ch) ? '_' : ch);
            return sb.ToString().TrimEnd('.', ' ');
        }
    }
}
