using System.Net;
using Apps.MicrosoftSharePoint.Api;
using Apps.MicrosoftSharePoint.Dtos;
using Apps.MicrosoftSharePoint.Extensions;
using Apps.MicrosoftSharePoint.Helper;
using Apps.MicrosoftSharePoint.Models.Entities;
using Apps.MicrosoftSharePoint.Models.Identifiers;
using Apps.MicrosoftSharePoint.Models.Requests;
using Apps.MicrosoftSharePoint.Models.Responses;
using Apps.MicrosoftSharePoint.Webhooks.Handlers;
using Apps.MicrosoftSharePoint.Webhooks.Inputs;
using Apps.MicrosoftSharePoint.Webhooks.Payload;
using Blackbird.Applications.Sdk.Common;
using Blackbird.Applications.Sdk.Common.Authentication;
using Blackbird.Applications.Sdk.Common.Exceptions;
using Blackbird.Applications.Sdk.Common.Invocation;
using Blackbird.Applications.Sdk.Common.Webhooks;
using Blackbird.Applications.SDK.Blueprints;
using Microsoft.AspNetCore.WebUtilities;
using RestSharp;

namespace Apps.MicrosoftSharePoint.Webhooks.Lists;

[WebhookList]
public class DriveWebhookList(InvocationContext invocationContext) : BaseInvocable(invocationContext)
{
    private static readonly object LockObject = new();

    private readonly IEnumerable<AuthenticationCredentialsProvider> creds =
        invocationContext.AuthenticationCredentialsProviders;

    [BlueprintEventDefinition(BlueprintEvent.FilesCreatedOrUpdated)]
    [Webhook("On files updated or created", typeof(DriveWebhookHandler),
        Description = "This webhook is triggered when files are updated or created.")]
    public async Task<WebhookResponse<ListFilesResponse>> OnFilesUpdatedOrCreated(
        WebhookRequest request,
        [WebhookParameter] FolderIdentifier folder,
        [WebhookParameter] ContentTypeInput contentType,
        [WebhookParameter] SubfolderRequest subfolderInput)
    {
        try
        {
            InvocationContext.Logger?.LogInformation(
                $"[SharePoint webhook] OnFilesUpdatedOrCreated started. FolderId: {folder.FolderId ?? "null"}, " +
                $"ContentType: {contentType.ContentType ?? "any"}", []);

            return await HandleFilesUpdatedOrCreated(request, folder, contentType, subfolderInput);
        }
        catch (Exception ex)
        {
            InvocationContext.Logger?.LogError(
                $"[SharePoint webhook] OnFilesUpdatedOrCreated failed: {ex.GetType().Name}: {ex.Message}", []);
            throw;
        }
    }

    private async Task<WebhookResponse<ListFilesResponse>> HandleFilesUpdatedOrCreated(
        WebhookRequest request,
        [WebhookParameter] FolderIdentifier folder, 
        [WebhookParameter] ContentTypeInput contentType,
        [WebhookParameter] SubfolderRequest subfolderInput)
    {
        subfolderInput.ApplyDefaultValues();

        var payload = DeserializePayload(request);
        var location = ItemIdParser.Parse(folder.FolderId);
        DriveEntity defaultDrive = await DriveHelper.GetDefaultDrive(creds, new SharePointBetaClient(creds));

        var allowedParentIds = await GetAllowedParentIds(location, defaultDrive);

        InvocationContext.Logger?.LogInformation(
            $"[SharePoint webhook] OnFilesUpdatedOrCreated payload: subscriptionId={payload.Subscription?.Id ?? "null"}, " +
            $"resource={payload.Subscription?.Resource ?? "null"}, hasDeltaToken={!string.IsNullOrEmpty(payload.DeltaToken)}", []);

        var changedFiles = await GetChangedItems<FileMetadataDto>(payload.DeltaToken, location);

        var files = changedFiles.Items
            .Where(item => item.MimeType != null)
            .Where(item => contentType.ContentType == null || item.MimeType == contentType.ContentType)
            .Where(item => subfolderInput.IncludeSubfolders == true ||
                          (item.ParentReference?.Id != null && allowedParentIds.Contains(item.ParentReference.Id)))
            .ToList();

        InvocationContext.Logger?.LogInformation(
            $"[SharePoint webhook] OnFilesUpdatedOrCreated: delta returned {changedFiles.Items.Count} item(s), " +
            $"{files.Count} matched the filters.", []);

        if (files.Count == 0)
            return new WebhookResponse<ListFilesResponse>
            {
                HttpResponseMessage = new HttpResponseMessage(HttpStatusCode.OK),
                ReceivedWebhookRequestType = WebhookRequestType.Preflight
            };

        foreach (var file in files)
        {
            var currentDriveId = location.DriveId ?? defaultDrive!.Id;
            file.FileId = ItemIdParser.Format(currentDriveId, file.FileId, defaultDrive!.Id); 
            if (file.ParentReference != null && !string.IsNullOrEmpty(file.ParentReference.Id))
                file.ParentReference.Id = ItemIdParser.Format(currentDriveId, file.ParentReference.Id, defaultDrive!.Id);
        }

        await StoreDeltaToken(payload.DeltaToken, changedFiles.NewDeltaToken, location, payload.Subscription?.Id);
        return new WebhookResponse<ListFilesResponse>
        {
            HttpResponseMessage = new HttpResponseMessage(HttpStatusCode.OK),
            Result = new ListFilesResponse(files)
        };
    }

    [Webhook("On folders updated or created", typeof(DriveWebhookHandler),
        Description = "This webhook is triggered when folders are updated or created.")]
    public async Task<WebhookResponse<ListFoldersResponse>> OnFoldersUpdatedOrCreated(
        WebhookRequest request,
        [WebhookParameter] FolderIdentifier folder,
        [WebhookParameter] SubfolderRequest subfolderInput)
    {
        try
        {
            InvocationContext.Logger?.LogInformation(
                $"[SharePoint webhook] OnFoldersUpdatedOrCreated started. FolderId: {folder.FolderId ?? "null"}", []);

            return await HandleFoldersUpdatedOrCreated(request, folder, subfolderInput);
        }
        catch (Exception ex)
        {
            InvocationContext.Logger?.LogError(
                $"[SharePoint webhook] OnFoldersUpdatedOrCreated failed: {ex.GetType().Name}: {ex.Message}", []);
            throw;
        }
    }

    private async Task<WebhookResponse<ListFoldersResponse>> HandleFoldersUpdatedOrCreated(
        WebhookRequest request,
        [WebhookParameter] FolderIdentifier folder,
        [WebhookParameter] SubfolderRequest subfolderInput)
    {
        subfolderInput.ApplyDefaultValues();

        var payload = DeserializePayload(request);
        var location = ItemIdParser.Parse(folder.FolderId);
        DriveEntity defaultDrive = await DriveHelper.GetDefaultDrive(creds, new SharePointBetaClient(creds));

        var allowedParentIds = await GetAllowedParentIds(location, defaultDrive);

        InvocationContext.Logger?.LogInformation(
            $"[SharePoint webhook] OnFoldersUpdatedOrCreated payload: subscriptionId={payload.Subscription?.Id ?? "null"}, " +
            $"resource={payload.Subscription?.Resource ?? "null"}, hasDeltaToken={!string.IsNullOrEmpty(payload.DeltaToken)}", []);

        var changedFolders = await GetChangedItems<FolderMetadataDto>(payload.DeltaToken, location);

        var folders = changedFolders.Items
            .Where(item => item.ChildCount != null && item.ParentReference?.Id != null)
            .Where(item => subfolderInput.IncludeSubfolders == true || allowedParentIds.Contains(item.ParentReference!.Id!))
            .ToList();

        InvocationContext.Logger?.LogInformation(
            $"[SharePoint webhook] OnFoldersUpdatedOrCreated: delta returned {changedFolders.Items.Count} item(s), " +
            $"{folders.Count} matched the filters.", []);

        if (folders.Count == 0)
            return new WebhookResponse<ListFoldersResponse>
            {
                HttpResponseMessage = new HttpResponseMessage(HttpStatusCode.OK),
                ReceivedWebhookRequestType = WebhookRequestType.Preflight
            };

        foreach (var changedfolder in folders)
        {
            var currentDriveId = location.DriveId ?? defaultDrive!.Id;
            changedfolder.Id = ItemIdParser.Format(currentDriveId, changedfolder.Id, defaultDrive!.Id);
            if (changedfolder.ParentReference != null && !string.IsNullOrEmpty(changedfolder.ParentReference.Id))
                changedfolder.ParentReference.Id = ItemIdParser.Format(currentDriveId, changedfolder.ParentReference.Id, defaultDrive!.Id);
        }

        await StoreDeltaToken(payload.DeltaToken, changedFolders.NewDeltaToken, location, payload.Subscription?.Id);
        return new WebhookResponse<ListFoldersResponse>
        {
            HttpResponseMessage = new HttpResponseMessage(HttpStatusCode.OK),
            Result = new ListFoldersResponse(folders)
        };
    }

    private async Task<List<string>> GetAllowedParentIds(ItemLocationDto location, DriveEntity defaultDrive)
    {
        var allowedParentIds = new List<string>();
        if (!string.Equals(location.ItemId, "root", StringComparison.OrdinalIgnoreCase))
            allowedParentIds.Add(location.ItemId);
        else
        {
            var rootFolder = await GetRootFolder(location);
            if (rootFolder?.Id != null)
                allowedParentIds.Add(rootFolder.Id);

            if (location.IsDefaultDrive)
            {
                if (defaultDrive?.Id != null)
                    allowedParentIds.Add(defaultDrive.Id);
            }
            else
                allowedParentIds.Add(location.DriveId!);
        }
        return allowedParentIds;
    }

    private async Task<FolderMetadataDto> GetRootFolder(ItemLocationDto location)
    {
        var client = new SharePointBetaClient(creds);
        string endpoint;

        if (location.IsDefaultDrive)
            endpoint = "/drive/root";
        else
            endpoint = $"/drives/{location.DriveId}/root";

        var request = new SharePointRequest(endpoint, Method.Get, creds);
        return await client.ExecuteWithHandling<FolderMetadataDto>(request);
    }

    private async Task<(List<T> Items, string NewDeltaToken)> GetChangedItems<T>(string deltaToken, ItemLocationDto location)
    {
        var client = new SharePointBetaClient(creds);
        var items = new List<T>();

        string baseEndpoint;
        if (location.IsDefaultDrive)
            baseEndpoint = "/drive/root";
        else
            baseEndpoint = $"/drives/{location.DriveId}/root";

        var request = new SharePointRequest($"{baseEndpoint}/delta?token={deltaToken}", Method.Get, creds);

        var result = await client.ExecuteWithHandling<ListWrapper<T>>(request);

        if (result?.Value != null)
            items.AddRange(result.Value);

        while (!string.IsNullOrEmpty(result?.ODataNextLink))
        {
            var nextLink = result.ODataNextLink;

            request = Uri.IsWellFormedUriString(nextLink, UriKind.Absolute)
                ? new SharePointRequest(new Uri(nextLink).ToString(), Method.Get, creds)
                : new SharePointRequest(nextLink, Method.Get, creds);

            result = await client.ExecuteWithHandling<ListWrapper<T>>(request);

            if (result?.Value != null)
                items.AddRange(result.Value);
        }

        string newDeltaToken = string.Empty;
        if (!string.IsNullOrEmpty(result?.ODataDeltaLink))
            newDeltaToken = QueryHelpers.ParseQuery(result.ODataDeltaLink.Split("?")[1])["token"];

        return (items, newDeltaToken);
    }

    private static EventPayload DeserializePayload(WebhookRequest request)
        => request.Body.ToString().DeserializeObject<EventPayload>();

    private async Task StoreDeltaToken(string oldDeltaToken, string newDeltaToken, ItemLocationDto location,
        string? payloadSubscriptionId)
    {
        string bridgeWebhooksUrl = InvocationContext.UriInfo.BridgeServiceUrl.ToString().TrimEnd('/') + $"/webhooks/{ApplicationConstants.AppName}";

        var siteId = InvocationContext.AuthenticationCredentialsProviders.First(p => p.KeyName == "SiteId").Value;

        string resource;
        if (location.IsDefaultDrive)
            resource = $"/sites/{siteId}/drive/root";
        else
            resource = $"/sites/{siteId}/drives/{location.DriveId}/root";

        string subscriptionId;
        if (!string.IsNullOrEmpty(payloadSubscriptionId))
        {
            // The bridge sends the id of the subscription that triggered this event. Using it directly avoids
            // listing /subscriptions, which only returns subscriptions created by the current app and user.
            subscriptionId = payloadSubscriptionId;
            InvocationContext.Logger?.LogInformation(
                $"[SharePoint webhook] StoreDeltaToken: using subscription id from payload '{subscriptionId}'. " +
                $"Expected notificationUrl: {bridgeWebhooksUrl}, resource: {resource}", []);
        }
        else
        {
            var sharePointClient = new SharePointClient();
            var subscriptionsRequest = new SharePointRequest("/subscriptions", Method.Get, creds);
            var response = await sharePointClient.ExecuteWithHandling(subscriptionsRequest);
            var subscriptions = response.Content.DeserializeObject<SubscriptionWrapper>().Value.ToList();

            var targetSubscription = subscriptions.FirstOrDefault(s =>
                string.Equals(s.Resource, resource, StringComparison.OrdinalIgnoreCase)
                && string.Equals(s.NotificationUrl, bridgeWebhooksUrl, StringComparison.OrdinalIgnoreCase));

            if (targetSubscription == null)
            {
                var found = string.Join("; ", subscriptions.Select(s =>
                    $"id={s.Id}, resource={s.Resource}, notificationUrl={s.NotificationUrl}"));
                var message =
                    $"[SharePoint webhook] StoreDeltaToken: subscription not found. " +
                    $"Expected notificationUrl: {bridgeWebhooksUrl}, resource: {resource}. " +
                    $"Graph returned {subscriptions.Count} subscription(s) for the current connection: [{found}]. " +
                    "The payload contained no subscription id.";
                InvocationContext.Logger?.LogError(message, []);
                throw new PluginApplicationException(
                    "Could not find the SharePoint subscription for this event. " +
                    "Try to reconnect the SharePoint connection and republish the bird.");
            }

            subscriptionId = targetSubscription.Id;
            InvocationContext.Logger?.LogInformation(
                $"[SharePoint webhook] StoreDeltaToken: found subscription '{subscriptionId}' by resource. " +
                $"notificationUrl: {bridgeWebhooksUrl}, resource: {resource}", []);
        }

        var bridgeService = new BridgeService(InvocationContext.UriInfo.BridgeServiceUrl.ToString().TrimEnd('/'));

        lock (LockObject)
        {
            var storedDeltaToken = bridgeService.RetrieveValue(subscriptionId).Result.Trim('"');
            if (storedDeltaToken == oldDeltaToken)
                bridgeService.StoreValue(subscriptionId, newDeltaToken).Wait();
            else
                InvocationContext.Logger?.LogWarning(
                    $"[SharePoint webhook] StoreDeltaToken: stored delta token for subscription '{subscriptionId}' " +
                    "differs from the one in the event, new token was not stored.", []);
        }
    }
}