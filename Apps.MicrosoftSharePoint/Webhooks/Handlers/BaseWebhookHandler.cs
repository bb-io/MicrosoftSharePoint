using Apps.MicrosoftSharePoint.Api;
using Apps.MicrosoftSharePoint.Dtos;
using Apps.MicrosoftSharePoint.Extensions;
using Blackbird.Applications.Sdk.Common;
using Blackbird.Applications.Sdk.Common.Authentication;
using Blackbird.Applications.Sdk.Common.Exceptions;
using Blackbird.Applications.Sdk.Common.Invocation;
using Blackbird.Applications.Sdk.Common.Webhooks;
using Microsoft.AspNetCore.WebUtilities;
using RestSharp;

namespace Apps.MicrosoftSharePoint.Webhooks.Handlers;

public abstract class BaseWebhookHandler : BaseInvocable, IWebhookEventHandler, IAsyncRenewableWebhookEventHandler
{
    private string BridgeWebhooksUrl = "";
    
    private readonly string _subscriptionEvent;
    
    private string Resource => GetResource();

    protected BaseWebhookHandler(InvocationContext invocationContext, string subscriptionEvent)
        : base(invocationContext)
    {
        _subscriptionEvent = subscriptionEvent;
        BridgeWebhooksUrl = InvocationContext.UriInfo.BridgeServiceUrl.ToString().TrimEnd('/') + $"/webhooks/{ApplicationConstants.AppName}";
    }

    protected abstract string GetResource();
    
    public async Task SubscribeAsync(IEnumerable<AuthenticationCredentialsProvider> authenticationCredentialsProviders,
        Dictionary<string, string> values)
    {
        try
        {
            await SubscribeCoreAsync(authenticationCredentialsProviders, values);
        }
        catch (Exception ex)
        {
            InvocationContext.Logger?.LogError(
                $"[SharePoint webhook] Subscribe failed: {ex.GetType().Name}: {ex.Message}. " +
                $"notificationUrl={BridgeWebhooksUrl}, resource={Resource}", []);
            throw;
        }
    }

    private async Task SubscribeCoreAsync(IEnumerable<AuthenticationCredentialsProvider> authenticationCredentialsProviders,
        Dictionary<string, string> values)
    {
        var sharePointClient = new SharePointClient();
        var targetSubscription = await GetTargetSubscription(authenticationCredentialsProviders, sharePointClient);
        var bridgeService = new BridgeService(InvocationContext.UriInfo.BridgeServiceUrl.ToString().TrimEnd('/'));
        string subscriptionId;

        InvocationContext.Logger?.LogInformation(
            $"[SharePoint webhook] Subscribe: notificationUrl={BridgeWebhooksUrl}, resource={Resource}, " +
            $"changeType={_subscriptionEvent}, existing subscription={targetSubscription?.Id ?? "none"}", []);

        if (targetSubscription is null)
        {
            var createSubscriptionRequest = new SharePointRequest("/subscriptions", Method.Post,
                authenticationCredentialsProviders);
            createSubscriptionRequest.AddJsonBody(new
            {
                ChangeType = _subscriptionEvent,
                NotificationUrl = BridgeWebhooksUrl,
                Resource = Resource,
                ExpirationDateTime = (DateTime.Now + TimeSpan.FromMinutes(40000)).ToString("O"),
                ClientState = ApplicationConstants.SharePointClientState
            });
            
            var response = await sharePointClient.ExecuteWithHandling(createSubscriptionRequest);
            var subscription = response.Content.DeserializeObject<SubscriptionDto>();
            subscriptionId = subscription.Id;
            InvocationContext.Logger?.LogInformation(
                $"[SharePoint webhook] Subscribe: created subscription '{subscriptionId}' " +
                $"(resource={subscription.Resource}, notificationUrl={subscription.NotificationUrl})", []);

            var deltaRequest = new SharePointRequest($"{Resource}/delta", Method.Get,
                authenticationCredentialsProviders);
            response = await sharePointClient.ExecuteWithHandling(deltaRequest);
            var result = response.Content.DeserializeObject<ListWrapper<object>>();

            while (result.ODataNextLink != null)
            {
                var endpoint = result.ODataNextLink?.Split("v1.0")[1];
                deltaRequest = new SharePointRequest(endpoint, Method.Get, authenticationCredentialsProviders);
                response = await sharePointClient.ExecuteWithHandling(deltaRequest);
                result = response.Content.DeserializeObject<ListWrapper<object>>();
            }
            
            var deltaToken = QueryHelpers.ParseQuery(result.ODataDeltaLink!.Split("?")[1])["token"];
            await bridgeService.StoreValue(subscriptionId, deltaToken);
        }
        else
            subscriptionId = targetSubscription.Id;
        
        await bridgeService.Subscribe(values["payloadUrl"], subscriptionId, _subscriptionEvent);
    }

    public async Task UnsubscribeAsync(IEnumerable<AuthenticationCredentialsProvider> authenticationCredentialsProviders,
        Dictionary<string, string> values)
    {
        var sharePointClient = new SharePointClient();
        var targetSubscription = await GetTargetSubscription(authenticationCredentialsProviders, sharePointClient);
        if (targetSubscription is null)
        {
            InvocationContext.Logger?.LogWarning(
                $"[SharePoint webhook] Unsubscribe: subscription not found for the current connection. " +
                $"notificationUrl={BridgeWebhooksUrl}, resource={Resource}. Nothing to unsubscribe.", []);
            return;
        }

        var subscriptionId = targetSubscription.Id;

        var bridgeService = new BridgeService(InvocationContext.UriInfo.BridgeServiceUrl.ToString().TrimEnd('/'));
        var webhooksLeft = await bridgeService.Unsubscribe(values["payloadUrl"], subscriptionId, _subscriptionEvent);

        if (webhooksLeft == 0)
        {
            await bridgeService.DeleteValue(subscriptionId);
            var deleteSubscriptionRequest = new SharePointRequest($"/subscriptions/{subscriptionId}",
                Method.Delete, authenticationCredentialsProviders);
            await sharePointClient.ExecuteWithHandling(deleteSubscriptionRequest);
        }
    }

    [Period(39995)]
    public async Task RenewSubscription(IEnumerable<AuthenticationCredentialsProvider> authenticationCredentialsProviders,
        Dictionary<string, string> values)
    {
        var sharePointClient = new SharePointClient();
        var targetSubscription = await GetTargetSubscription(authenticationCredentialsProviders, sharePointClient);
        if (targetSubscription is null)
        {
            var message = $"[SharePoint webhook] Renew: subscription not found for the current connection. " +
                          $"notificationUrl={BridgeWebhooksUrl}, resource={Resource}.";
            InvocationContext.Logger?.LogError(message, []);
            throw new PluginApplicationException(
                "Could not find the SharePoint subscription to renew. " +
                "Try to reconnect the SharePoint connection and republish the bird.");
        }

        var updateSubscriptionRequest = new SharePointRequest($"/subscriptions/{targetSubscription.Id}", 
            Method.Patch, authenticationCredentialsProviders);
        updateSubscriptionRequest.AddJsonBody(new
        {
            ExpirationDateTime = (DateTime.Now + TimeSpan.FromMinutes(40000)).ToString("O")
        });
        await sharePointClient.ExecuteWithHandling(updateSubscriptionRequest);
    }

    private async Task<SubscriptionDto?> GetTargetSubscription(
        IEnumerable<AuthenticationCredentialsProvider> authenticationCredentialsProviders,
        SharePointClient sharePointClient)
    {
        var subscriptionsRequest = new SharePointRequest("/subscriptions", Method.Get,
            authenticationCredentialsProviders);
        var response = await sharePointClient.ExecuteWithHandling(subscriptionsRequest);
        var subscriptions = response.Content.DeserializeObject<SubscriptionWrapper>().Value.ToList();
        InvocationContext.Logger?.LogInformation(
            $"[SharePoint webhook] Graph returned {subscriptions.Count} subscription(s) for the current connection.", []);
        var targetSubscription = subscriptions.FirstOrDefault(s => s.Resource == Resource 
                                                                   && s.ChangeType == _subscriptionEvent
                                                                   && s.NotificationUrl == BridgeWebhooksUrl);
        return targetSubscription;
    }
}