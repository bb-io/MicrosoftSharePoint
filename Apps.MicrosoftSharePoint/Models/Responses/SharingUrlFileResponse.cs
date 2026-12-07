using Blackbird.Applications.Sdk.Common;

namespace Apps.MicrosoftSharePoint.Models.Responses;

public class SharingUrlFileResponse
{
    [Display("File ID")]
    public string FileId { get; set; } = string.Empty;

    [Display("File name")]
    public string FileName { get; set; } = string.Empty;

    [Display("Parent folder ID")]
    public string? ParentFolderId { get; set; }

    [Display("Parent folder path")]
    public string? ParentFolderPath { get; set; }

    [Display("Drive ID")]
    public string DriveId { get; set; } = string.Empty;

    [Display("Web URL")]
    public string? WebUrl { get; set; }
}
