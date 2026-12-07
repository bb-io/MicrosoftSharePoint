using Blackbird.Applications.Sdk.Common;

namespace Apps.MicrosoftSharePoint.Models.Requests;

public class SharingUrlRequest
{
    [Display("Sharing URL", Description = "A SharePoint or OneDrive sharing link to a file.")]
    public string SharingUrl { get; set; } = string.Empty;
}
