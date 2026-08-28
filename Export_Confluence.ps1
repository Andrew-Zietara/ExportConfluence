<#
.SYNOPSIS
    Export a Confluence page tree or space homepage tree as offline HTML.

.DESCRIPTION
    Uses JIRA_USER and JIRA_TOKEN environment variables for Atlassian Basic authentication.
    Exports a root page and descendants, downloads attachments, generates navigation,
    rewrites links to pages included in the export, and optionally creates a ZIP archive.
#>

[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string]$BaseUrl,

    [Parameter(Mandatory = $false)]
    [string]$RootPageId,

    [Parameter(Mandatory = $false)]
    [string]$SpaceKey,

    [Parameter(Mandatory = $false)]
    [string]$OutputPath = ".\ConfluenceExport",

    [Parameter(Mandatory = $false)]
    [switch]$CreateZip,

    [Parameter(Mandatory = $false)]
    [switch]$SkipAttachments,

    [Parameter(Mandatory = $false)]
    [switch]$KeepExistingOutput,

    [Parameter(Mandatory = $false)]
    [int]$PageLimit = 100,

    [Parameter(Mandatory = $false)]
    [int]$RequestDelayMilliseconds = 100
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

$script:BaseUrl = $BaseUrl.Trim().TrimEnd("/")
$script:Headers = $null
$script:OutputFullPath = $null
$script:PageMap = @{}
$script:PageList = @()
$script:SiteTitle = "Confluence Export"
$script:ResolvedRootPageId = $null

function Write-Info {
    param([Parameter(Mandatory = $true)][string]$Message)
    Write-Host "[INFO] $Message" -ForegroundColor Cyan
}

function Write-WarnMessage {
    param([Parameter(Mandatory = $true)][string]$Message)
    Write-Host "[WARN] $Message" -ForegroundColor Yellow
}

function Write-Fail {
    param([Parameter(Mandatory = $true)][string]$Message)
    Write-Host "[ERROR] $Message" -ForegroundColor Red
}

function Test-IsBlank {
    param([AllowNull()][object]$Value)
    if ($null -eq $Value) { return $true }
    return ($Value.ToString().Trim().Length -eq 0)
}

function Test-ObjectProperty {
    param(
        [AllowNull()][object]$Object,
        [Parameter(Mandatory = $true)][string]$Name
    )
    if ($null -eq $Object) { return $false }
    return ($null -ne $Object.PSObject.Properties[$Name])
}

function Get-ObjectPropertyValue {
    param(
        [AllowNull()][object]$Object,
        [Parameter(Mandatory = $true)][string]$Name,
        [AllowNull()][object]$Default = $null
    )
    if (-not (Test-ObjectProperty -Object $Object -Name $Name)) { return $Default }
    return $Object.PSObject.Properties[$Name].Value
}

function New-DirectoryIfMissing {
    param([Parameter(Mandatory = $true)][string]$Path)
    if (-not (Test-Path -LiteralPath $Path)) {
        New-Item -ItemType Directory -Path $Path -Force | Out-Null
    }
}

function Resolve-OutputPath {
    param([Parameter(Mandatory = $true)][string]$Path)
    if ([System.IO.Path]::IsPathRooted($Path)) {
        return [System.IO.Path]::GetFullPath($Path)
    }
    return [System.IO.Path]::GetFullPath((Join-Path (Get-Location).Path $Path))
}

function ConvertTo-HtmlEncodedText {
    param([AllowNull()][object]$Value)
    if ($null -eq $Value) { return "" }
    return [System.Net.WebUtility]::HtmlEncode($Value.ToString())
}

function ConvertTo-HtmlAttribute {
    param([AllowNull()][object]$Value)
    if ($null -eq $Value) { return "" }
    return [System.Net.WebUtility]::HtmlEncode($Value.ToString())
}

function ConvertTo-UriPart {
    param([AllowNull()][string]$Value)
    if (Test-IsBlank $Value) { return "" }
    return [System.Uri]::EscapeDataString($Value)
}

function ConvertTo-SafeFileName {
    param(
        [AllowNull()][string]$Name,
        [string]$Fallback = "untitled"
    )

    if (Test-IsBlank $Name) { $Name = $Fallback }
    $safe = $Name.Trim()

    foreach ($character in [System.IO.Path]::GetInvalidFileNameChars()) {
        $safe = $safe.Replace($character.ToString(), "-")
    }

    foreach ($character in @("#", "%", "&", "{", "}", '$', "!", "@", "+", "=")) {
        $safe = $safe.Replace($character, "-")
    }

    $safe = $safe -replace "\s+", " "
    $safe = $safe.Trim(". ")
    while ($safe.Contains("--")) { $safe = $safe.Replace("--", "-") }
    if ($safe.Length -gt 90) { $safe = $safe.Substring(0, 90).Trim() }
    if (Test-IsBlank $safe) { $safe = $Fallback }
    return $safe
}

function Get-RelativePath {
    param(
        [Parameter(Mandatory = $true)][string]$FromDirectory,
        [Parameter(Mandatory = $true)][string]$ToPath
    )

    $fromFullPath = [System.IO.Path]::GetFullPath($FromDirectory)
    $toFullPath = [System.IO.Path]::GetFullPath($ToPath)
    $separator = [System.IO.Path]::DirectorySeparatorChar.ToString()
    if (-not $fromFullPath.EndsWith($separator)) { $fromFullPath += $separator }

    $fromUri = [System.Uri]::new($fromFullPath)
    $toUri = [System.Uri]::new($toFullPath)
    $relativePath = [System.Uri]::UnescapeDataString($fromUri.MakeRelativeUri($toUri).ToString())
    return $relativePath.Replace("\", "/")
}

function New-HtmlLink {
    param(
        [Parameter(Mandatory = $true)][string]$Href,
        [Parameter(Mandatory = $true)][string]$Text,
        [string]$CssClass = ""
    )

    $lt = [char]60
    $gt = [char]62
    $safeHref = ConvertTo-HtmlAttribute $Href
    $opening = $lt + 'a href="' + $safeHref + '"'
    if (-not (Test-IsBlank $CssClass)) {
        $opening += ' class="' + (ConvertTo-HtmlAttribute $CssClass) + '"'
    }
    return $opening + $gt + $Text + $lt + '/a' + $gt
}

function Assert-AuthEnvironment {
    $user = $env:JIRA_USER
    $token = $env:JIRA_TOKEN
    if ($null -eq $user -or $user.Trim().Length -eq 0) {
        throw "Environment variable JIRA_USER is not set."
    }
    if ($null -eq $token -or $token.Trim().Length -eq 0) {
        throw "Environment variable JIRA_TOKEN is not set."
    }
    return @{ User = $user; Token = $token }
}

function New-ConfluenceHeaders {
    param(
        [Parameter(Mandatory = $true)][string]$User,
        [Parameter(Mandatory = $true)][string]$Token
    )

    $pair = "{0}:{1}" -f $User, $Token
    $bytes = [System.Text.Encoding]::UTF8.GetBytes($pair)
    $encoded = [System.Convert]::ToBase64String($bytes)
    return @{
        "Authorization" = "Basic $encoded"
        "Accept" = "application/json"
        "User-Agent" = "Confluence-Html-Exporter-PowerShell"
    }
}

function Get-ConfluenceUri {
    param([Parameter(Mandatory = $true)][string]$PathOrUrl)
    if ($PathOrUrl -match "^https?://") { return $PathOrUrl }
    if (-not $PathOrUrl.StartsWith("/")) { $PathOrUrl = "/" + $PathOrUrl }
    return "$($script:BaseUrl)$PathOrUrl"
}

function Invoke-ConfluenceApi {
    param([Parameter(Mandatory = $true)][string]$PathOrUrl)
    $uri = Get-ConfluenceUri $PathOrUrl
    if ($RequestDelayMilliseconds -gt 0) {
        Start-Sleep -Milliseconds $RequestDelayMilliseconds
    }
    try {
        return Invoke-RestMethod -Uri $uri -Method Get -Headers $script:Headers
    }
    catch {
        $statusCode = $null
        if ($null -ne $_.Exception.Response -and $null -ne $_.Exception.Response.StatusCode) {
            $statusCode = [int]$_.Exception.Response.StatusCode
        }
        if ($null -ne $statusCode) {
            throw "Confluence API request failed with HTTP $statusCode. URI: $uri. Error: $($_.Exception.Message)"
        }
        throw "Confluence API request failed. URI: $uri. Error: $($_.Exception.Message)"
    }
}

function Invoke-ConfluenceDownload {
    param(
        [Parameter(Mandatory = $true)][string]$PathOrUrl,
        [Parameter(Mandatory = $true)][string]$OutFile
    )

    $uri = Get-ConfluenceUri $PathOrUrl
    if ($RequestDelayMilliseconds -gt 0) {
        Start-Sleep -Milliseconds $RequestDelayMilliseconds
    }
    try {
        Invoke-WebRequest -Uri $uri -Headers $script:Headers -OutFile $OutFile | Out-Null
        return $true
    }
    catch {
        Write-WarnMessage "Failed to download attachment. URI: $uri. Error: $($_.Exception.Message)"
        return $false
    }
}

function Get-ConfluencePage {
    param([Parameter(Mandatory = $true)][string]$PageId)
    $encodedPageId = ConvertTo-UriPart $PageId
    $expand = "body.export_view,body.view,body.storage,version,history,space"
    $path = "/rest/api/content/${encodedPageId}?expand=${expand}"
    return Invoke-ConfluenceApi $path
}

function Get-ConfluenceSpace {
    param([Parameter(Mandatory = $true)][string]$Key)
    $encodedKey = ConvertTo-UriPart $Key
    return Invoke-ConfluenceApi "/rest/api/space/${encodedKey}?expand=homepage"
}

function Get-ConfluenceChildPages {
    param([Parameter(Mandatory = $true)][string]$PageId)

    $allChildren = @()
    $start = 0
    while ($true) {
        $encodedPageId = ConvertTo-UriPart $PageId
        $path = "/rest/api/content/${encodedPageId}/child/page?limit=${PageLimit}&start=${start}&expand=version,space"
        $result = Invoke-ConfluenceApi $path
        $resultsValue = Get-ObjectPropertyValue -Object $result -Name "results" -Default @()
        $batch = @($resultsValue)
        if ($batch.Count -eq 1 -and $null -eq $batch[0]) { $batch = @() }
        $allChildren += $batch
        if ($batch.Count -lt $PageLimit) { break }
        $start += $PageLimit
    }
    Write-Output -NoEnumerate $allChildren
}

function Get-ConfluenceAttachments {
    param([Parameter(Mandatory = $true)][string]$PageId)

    $allAttachments = @()
    $start = 0
    while ($true) {
        $encodedPageId = ConvertTo-UriPart $PageId
        $path = "/rest/api/content/${encodedPageId}/child/attachment?limit=${PageLimit}&start=${start}&expand=version,container"
        $result = Invoke-ConfluenceApi $path
        $resultsValue = Get-ObjectPropertyValue -Object $result -Name "results" -Default @()
        $batch = @($resultsValue)
        if ($batch.Count -eq 1 -and $null -eq $batch[0]) { $batch = @() }
        $allAttachments += $batch
        if ($batch.Count -lt $PageLimit) { break }
        $start += $PageLimit
    }
    Write-Output -NoEnumerate $allAttachments
}

function Add-PageToMap {
    param(
        [Parameter(Mandatory = $true)][object]$Page,
        [Parameter(Mandatory = $true)][string]$FolderPath,
        [AllowEmptyString()][string]$ParentPageId
    )

    $pageId = $Page.id.ToString()
    $links = Get-ObjectPropertyValue -Object $Page -Name "_links"
    $webUi = Get-ObjectPropertyValue -Object $links -Name "webui" -Default ""
    $tinyUi = Get-ObjectPropertyValue -Object $links -Name "tinyui" -Default ""

    $pageInfo = [PSCustomObject]@{
        Id = $pageId
        Title = $Page.title.ToString()
        FolderPath = $FolderPath
        IndexFile = (Join-Path $FolderPath "index.html")
        ParentPageId = $ParentPageId
        WebUi = $webUi.ToString()
        TinyUi = $tinyUi.ToString()
        Page = $Page
        Children = @()
    }

    $script:PageMap[$pageId] = $pageInfo
    $script:PageList += $pageInfo

    if (-not (Test-IsBlank $ParentPageId) -and $script:PageMap.ContainsKey($ParentPageId)) {
        $script:PageMap[$ParentPageId].Children += $pageInfo
    }
    return $pageInfo
}

function Discover-PageTree {
    param(
        [Parameter(Mandatory = $true)][object]$Page,
        [Parameter(Mandatory = $true)][string]$FolderPath,
        [AllowEmptyString()][string]$ParentPageId
    )

    $pageId = $Page.id.ToString()
    if ($script:PageMap.ContainsKey($pageId)) {
        Write-WarnMessage "Skipping already discovered page: $($Page.title) [$pageId]"
        return
    }

    New-DirectoryIfMissing $FolderPath
    $pageInfo = Add-PageToMap -Page $Page -FolderPath $FolderPath -ParentPageId $ParentPageId
    Write-Info "Discovered page: $($pageInfo.Title) [$($pageInfo.Id)]"

    $children = @(Get-ConfluenceChildPages $pageId)
    if ($children.Count -eq 1 -and $children[0] -is [System.Array]) { $children = @($children[0]) }

    foreach ($child in $children) {
        if ($null -eq $child) { continue }
        $fullChild = Get-ConfluencePage $child.id.ToString()
        $safeName = ConvertTo-SafeFileName -Name $fullChild.title -Fallback "page-$($fullChild.id)"
        $childFolder = Join-Path $FolderPath $safeName
        if (Test-Path -LiteralPath $childFolder) {
            $childFolder = Join-Path $FolderPath "$safeName-$($fullChild.id)"
        }
        Discover-PageTree -Page $fullChild -FolderPath $childFolder -ParentPageId $pageId
    }
}

function Get-ConfluencePageIdFromHref {
    param([Parameter(Mandatory = $true)][string]$Href)

    $decoded = [System.Net.WebUtility]::HtmlDecode($Href)
    foreach ($pattern in @(
        "/pages/([0-9]+)(?:/|$|\?|#)",
        "[?&]pageId=([0-9]+)",
        "/rest/api/content/([0-9]+)(?:/|$|\?|#)",
        "[?&]contentId=([0-9]+)"
    )) {
        $match = [System.Text.RegularExpressions.Regex]::Match(
            $decoded,
            $pattern,
            [System.Text.RegularExpressions.RegexOptions]::IgnoreCase
        )
        if ($match.Success) { return $match.Groups[1].Value }
    }
    return $null
}

function Get-LinkFragment {
    param([Parameter(Mandatory = $true)][string]$Href)
    $position = $Href.IndexOf("#")
    if ($position -lt 0) { return "" }
    return $Href.Substring($position)
}

function Remove-QueryAndFragment {
    param([Parameter(Mandatory = $true)][string]$Href)
    $answer = $Href
    $fragmentPosition = $answer.IndexOf("#")
    if ($fragmentPosition -ge 0) { $answer = $answer.Substring(0, $fragmentPosition) }
    $queryPosition = $answer.IndexOf("?")
    if ($queryPosition -ge 0) { $answer = $answer.Substring(0, $queryPosition) }
    return $answer.TrimEnd("/")
}

function Rewrite-ConfluencePageLinks {
    param(
        [Parameter(Mandatory = $true)][string]$Html,
        [Parameter(Mandatory = $true)][object]$CurrentPageInfo
    )

    $pattern = '(?i)href\s*=\s*(["''])(?<url>.*?)\1'
    return [System.Text.RegularExpressions.Regex]::Replace(
        $Html,
        $pattern,
        {
            param($match)
            $originalHref = $match.Groups["url"].Value
            $decodedHref = [System.Net.WebUtility]::HtmlDecode($originalHref)
            if ($decodedHref.StartsWith("#")) { return $match.Value }

            $targetPageId = Get-ConfluencePageIdFromHref $decodedHref
            if (-not (Test-IsBlank $targetPageId) -and $script:PageMap.ContainsKey($targetPageId)) {
                $target = $script:PageMap[$targetPageId]
                $relative = Get-RelativePath -FromDirectory $CurrentPageInfo.FolderPath -ToPath $target.IndexFile
                return 'href="' + $relative + (Get-LinkFragment $decodedHref) + '"'
            }

            $normalisedHref = Remove-QueryAndFragment $decodedHref
            foreach ($target in $script:PageList) {
                $candidates = @()
                if (-not (Test-IsBlank $target.WebUi)) {
                    $candidates += $target.WebUi
                    $candidates += "$($script:BaseUrl)$($target.WebUi)"
                }
                if (-not (Test-IsBlank $target.TinyUi)) {
                    $candidates += $target.TinyUi
                    $candidates += "$($script:BaseUrl)$($target.TinyUi)"
                }
                foreach ($candidate in $candidates) {
                    if ($normalisedHref -eq (Remove-QueryAndFragment $candidate)) {
                        $relative = Get-RelativePath -FromDirectory $CurrentPageInfo.FolderPath -ToPath $target.IndexFile
                        return 'href="' + $relative + (Get-LinkFragment $decodedHref) + '"'
                    }
                }
            }
            return $match.Value
        }
    )
}

function Download-PageAttachments {
    param(
        [Parameter(Mandatory = $true)][object]$Page,
        [Parameter(Mandatory = $true)][object]$PageInfo
    )

    $downloaded = @()
    if ($SkipAttachments) { Write-Output -NoEnumerate $downloaded; return }

    $attachments = @(Get-ConfluenceAttachments $Page.id.ToString())
    if ($attachments.Count -eq 1 -and $attachments[0] -is [System.Array]) {
        $attachments = @($attachments[0])
    }
    if ($attachments.Count -eq 0) { Write-Output -NoEnumerate $downloaded; return }

    $attachmentRoot = Join-Path $script:OutputFullPath "_attachments"
    $pageAttachmentFolder = Join-Path $attachmentRoot $Page.id.ToString()
    New-DirectoryIfMissing $attachmentRoot
    New-DirectoryIfMissing $pageAttachmentFolder

    foreach ($attachment in $attachments) {
        if ($null -eq $attachment) { continue }
        $attachmentTitle = $attachment.title.ToString()
        $safeName = ConvertTo-SafeFileName -Name $attachmentTitle -Fallback "attachment-$($attachment.id)"
        $localPath = Join-Path $pageAttachmentFolder $safeName
        $counter = 2
        while (Test-Path -LiteralPath $localPath) {
            $stem = [System.IO.Path]::GetFileNameWithoutExtension($safeName)
            $extension = [System.IO.Path]::GetExtension($safeName)
            $localPath = Join-Path $pageAttachmentFolder "$stem-$counter$extension"
            $counter++
        }

        $links = Get-ObjectPropertyValue -Object $attachment -Name "_links"
        $downloadLink = Get-ObjectPropertyValue -Object $links -Name "download" -Default ""
        if (Test-IsBlank $downloadLink) {
            $downloadLink = Get-ObjectPropertyValue -Object $attachment -Name "downloadLink" -Default ""
        }
        if (Test-IsBlank $downloadLink) {
            Write-WarnMessage "No download link found for '$attachmentTitle' on '$($Page.title)'."
            continue
        }

        Write-Info "Downloading attachment: $attachmentTitle"
        $succeeded = Invoke-ConfluenceDownload -PathOrUrl $downloadLink.ToString() -OutFile $localPath
        if (-not $succeeded) { continue }

        $downloaded += [PSCustomObject]@{
            Id = $attachment.id.ToString()
            PageId = $Page.id.ToString()
            Title = $attachmentTitle
            DownloadLink = $downloadLink.ToString()
            LocalPath = $localPath
            FileSizeBytes = (Get-Item -LiteralPath $localPath).Length
        }
    }
    Write-Output -NoEnumerate $downloaded
}

function Rewrite-AttachmentLinks {
    param(
        [Parameter(Mandatory = $true)][string]$Html,
        [Parameter(Mandatory = $true)][object]$CurrentPageInfo,
        [Parameter(Mandatory = $false)]
        [AllowEmptyCollection()]
        [object[]]$DownloadedAttachments = @()
    )

    $attachments = @($DownloadedAttachments)
    if ($attachments.Count -eq 0) { return $Html }

    # Build several lookup keys for every downloaded attachment. Confluence may
    # render the same attachment as /download/attachments, /download/thumbnails,
    # an absolute URL, a URL-encoded filename, or a URL containing query values.
    $attachmentLookup = @{}

    foreach ($attachment in $attachments) {
        if ($null -eq $attachment) { continue }

        $relativePath = Get-RelativePath `
            -FromDirectory $CurrentPageInfo.FolderPath `
            -ToPath $attachment.LocalPath

        $title = $attachment.Title.ToString()
        $downloadLink = $attachment.DownloadLink.ToString()
        $absoluteDownloadLink = "$($script:BaseUrl)$downloadLink"

        $keys = @(
            $title,
            [System.Uri]::EscapeDataString($title),
            $downloadLink,
            $absoluteDownloadLink
        )

        foreach ($key in $keys) {
            if (-not (Test-IsBlank $key)) {
                $attachmentLookup[$key.ToLowerInvariant()] = $relativePath
            }
        }
    }

    # Rewrite src and href attributes. Matching by decoded filename is important
    # because body.export_view often uses thumbnail URLs that differ from the
    # attachment API's _links.download value.
    $attributePattern = '(?i)(?<name>src|href)\s*=\s*(?<quote>["''])(?<url>.*?)(\k<quote>)'

    $updated = [System.Text.RegularExpressions.Regex]::Replace(
        $Html,
        $attributePattern,
        {
            param($match)

            $attributeName = $match.Groups['name'].Value
            $originalUrl = $match.Groups['url'].Value
            $decodedUrl = [System.Net.WebUtility]::HtmlDecode($originalUrl)

            try {
                $decodedUrl = [System.Uri]::UnescapeDataString($decodedUrl)
            }
            catch {
                # Keep the HTML-decoded value if percent decoding is invalid.
            }

            $urlWithoutFragment = $decodedUrl.Split('#')[0]
            $urlWithoutQuery = $urlWithoutFragment.Split('?')[0]
            $normalisedUrl = $urlWithoutQuery.Replace('\', '/')
            $fileName = [System.IO.Path]::GetFileName($normalisedUrl)

            $candidateKeys = @(
                $originalUrl,
                $decodedUrl,
                $urlWithoutQuery,
                $fileName
            )

            foreach ($candidate in $candidateKeys) {
                if (Test-IsBlank $candidate) { continue }

                $lookupKey = $candidate.ToLowerInvariant()
                if ($attachmentLookup.ContainsKey($lookupKey)) {
                    $replacement = $attachmentLookup[$lookupKey]
                    return $attributeName + '="' + (ConvertTo-HtmlAttribute $replacement) + '"'
                }
            }

            # Final filename comparison handles URLs such as:
            # /wiki/download/thumbnails/{pageId}/image.png?version=1&...
            if (-not (Test-IsBlank $fileName)) {
                foreach ($attachment in $attachments) {
                    if ($null -eq $attachment) { continue }

                    if ($fileName.Equals(
                        $attachment.Title.ToString(),
                        [System.StringComparison]::OrdinalIgnoreCase
                    )) {
                        $replacement = Get-RelativePath `
                            -FromDirectory $CurrentPageInfo.FolderPath `
                            -ToPath $attachment.LocalPath

                        return $attributeName + '="' + (ConvertTo-HtmlAttribute $replacement) + '"'
                    }
                }
            }

            return $match.Value
        }
    )

    return $updated
}

function Add-DrawioFallbackImage {
    param(
        [Parameter(Mandatory = $true)][string]$Html,
        [Parameter(Mandatory = $true)][object]$CurrentPageInfo,
        [Parameter(Mandatory = $false)]
        [AllowEmptyCollection()]
        [object[]]$DownloadedAttachments = @()
    )

    $attachments = @($DownloadedAttachments)
    if ($attachments.Count -eq 0) { return $Html }

    # Prefer draw.io's rendered PNG attachment. The .drawio file is the editable
    # XML source and cannot be displayed directly by a normal browser.
    $drawioPng = $attachments |
        Where-Object {
            $null -ne $_ -and
            $_.Title.ToString().EndsWith(
                '.drawio.png',
                [System.StringComparison]::OrdinalIgnoreCase
            )
        } |
        Select-Object -First 1

    if ($null -eq $drawioPng) { return $Html }

    $relativePath = Get-RelativePath `
        -FromDirectory $CurrentPageInfo.FolderPath `
        -ToPath $drawioPng.LocalPath

    # Do not add a duplicate if Rewrite-AttachmentLinks already repaired an img.
    if ($Html.IndexOf($relativePath, [System.StringComparison]::OrdinalIgnoreCase) -ge 0) {
        return $Html
    }

    $safeSource = ConvertTo-HtmlAttribute $relativePath
    $safeAlt = ConvertTo-HtmlAttribute $drawioPng.Title

    $fallback = @"
<figure class="drawio-fallback">
    <img src="$safeSource" alt="$safeAlt">
</figure>
"@

    # Replace an unresolved draw.io app placeholder when one is present.
    $drawioPlaceholderPattern = '(?is)<div[^>]+data-macro-name=["'']drawio["''][^>]*>.*?</div>'
    if ([System.Text.RegularExpressions.Regex]::IsMatch($Html, $drawioPlaceholderPattern)) {
        return [System.Text.RegularExpressions.Regex]::Replace(
            $Html,
            $drawioPlaceholderPattern,
            [System.Text.RegularExpressions.MatchEvaluator]{ param($m) $fallback },
            1
        )
    }

    # export_view can contain a broken draw.io img whose URL cannot be correlated.
    # In that case append the known rendered PNG so the diagram is still visible.
    if (
        $Html.IndexOf('drawio', [System.StringComparison]::OrdinalIgnoreCase) -ge 0 -or
        $Html.IndexOf('diagramly', [System.StringComparison]::OrdinalIgnoreCase) -ge 0
    ) {
        return $Html + $fallback
    }

    return $Html
}

function Get-PageBodyHtml {
    param([Parameter(Mandatory = $true)][object]$Page)

    $body = Get-ObjectPropertyValue -Object $Page -Name "body"

    # export_view is intended for exported/portable presentation. Some draw.io
    # versions emit an embedded PNG here, while body.view only emits an app
    # placeholder that requires Confluence JavaScript.
    $exportView = Get-ObjectPropertyValue -Object $body -Name "export_view"
    $exportViewValue = Get-ObjectPropertyValue -Object $exportView -Name "value"
    if ($null -ne $exportViewValue -and $exportViewValue.ToString().Trim().Length -gt 0) {
        return $exportViewValue.ToString()
    }

    $view = Get-ObjectPropertyValue -Object $body -Name "view"
    $viewValue = Get-ObjectPropertyValue -Object $view -Name "value"
    if ($null -ne $viewValue) { return $viewValue.ToString() }

    $storage = Get-ObjectPropertyValue -Object $body -Name "storage"
    $storageValue = Get-ObjectPropertyValue -Object $storage -Name "value"
    if ($null -ne $storageValue) { return $storageValue.ToString() }

    return "<p><em>No page body was returned by Confluence.</em></p>"
}

function Get-Stylesheet {
    return @'
<style>
:root { --background:#fff; --text:#172b4d; --muted:#6b778c; --border:#dfe1e6; --link:#0052cc; --header:#0747a6; --panel:#fafbfc; --code:#f4f5f7; }
* { box-sizing:border-box; }
body { margin:0; font-family:"Segoe UI",Arial,sans-serif; color:var(--text); background:var(--background); line-height:1.55; }
header { background:var(--header); color:#fff; padding:16px 28px; }
header a { color:#fff; font-size:18px; font-weight:600; text-decoration:none; }
main { max-width:1180px; margin:0 auto; padding:28px; }
h1 { margin-top:0; font-size:32px; line-height:1.2; }
a { color:var(--link); }
table { border-collapse:collapse; width:100%; margin:16px 0; }
th,td { border:1px solid var(--border); padding:8px 10px; vertical-align:top; }
th { background:var(--code); }
img { max-width:100%; height:auto; }
pre,code { background:var(--code); border-radius:4px; }
pre { padding:12px; overflow-x:auto; }
blockquote { border-left:4px solid var(--border); padding-left:14px; color:var(--muted); }
.metadata,.child-pages,.attachments,.page-hierarchy { margin:20px 0; padding:16px; border:1px solid var(--border); border-radius:6px; background:var(--panel); }
.metadata,.breadcrumbs,.footer { color:var(--muted); font-size:14px; }
.breadcrumbs { margin-bottom:18px; }
.page-hierarchy li { margin:5px 0; }
.drawio-fallback { margin:20px 0; }
.drawio-fallback img { max-width:100%; height:auto; border:1px solid var(--border); }
.footer { margin-top:42px; padding-top:18px; border-top:1px solid var(--border); }
</style>
'@
}

function Get-BreadcrumbHtml {
    param([Parameter(Mandatory = $true)][object]$PageInfo)

    $parts = @()
    $current = $PageInfo
    while ($null -ne $current) {
        $relative = Get-RelativePath -FromDirectory $PageInfo.FolderPath -ToPath $current.IndexFile
        $parts = @(New-HtmlLink -Href $relative -Text (ConvertTo-HtmlEncodedText $current.Title)) + $parts
        if (Test-IsBlank $current.ParentPageId) { $current = $null }
        elseif ($script:PageMap.ContainsKey($current.ParentPageId)) { $current = $script:PageMap[$current.ParentPageId] }
        else { $current = $null }
    }
    return '<nav class="breadcrumbs">' + ($parts -join " / ") + '</nav>'
}

function Get-ChildPagesHtml {
    param([Parameter(Mandatory = $true)][object]$PageInfo)

    $children = @($PageInfo.Children)
    if ($children.Count -eq 0) { return "" }
    $items = foreach ($child in $children) {
        $relative = Get-RelativePath -FromDirectory $PageInfo.FolderPath -ToPath $child.IndexFile
        '<li>' + (New-HtmlLink -Href $relative -Text (ConvertTo-HtmlEncodedText $child.Title)) + '</li>'
    }
    return '<section class="child-pages"><h2>Child pages</h2><ul>' + ($items -join "`n") + '</ul></section>'
}

function Get-AttachmentsHtml {
    param(
        [Parameter(Mandatory = $true)][object]$PageInfo,
        [Parameter(Mandatory = $false)]
        [AllowEmptyCollection()]
        [object[]]$DownloadedAttachments = @()
    )

    $attachments = @($DownloadedAttachments)
    if ($attachments.Count -eq 0) { return "" }
    $items = foreach ($attachment in $attachments) {
        $relative = Get-RelativePath -FromDirectory $PageInfo.FolderPath -ToPath $attachment.LocalPath
        $link = New-HtmlLink -Href $relative -Text (ConvertTo-HtmlEncodedText $attachment.Title)
        $size = [System.Math]::Round(($attachment.FileSizeBytes / 1024), 1)
        "<li>$link <span>($size KB)</span></li>"
    }
    return '<section class="attachments"><h2>Attachments</h2><ul>' + ($items -join "`n") + '</ul></section>'
}

function Export-PageHtml {
    param([Parameter(Mandatory = $true)][object]$PageInfo)

    $page = $PageInfo.Page
    $downloaded = @(Download-PageAttachments -Page $page -PageInfo $PageInfo)
    if ($downloaded.Count -eq 1 -and $downloaded[0] -is [System.Array]) { $downloaded = @($downloaded[0]) }

    $bodyHtml = Get-PageBodyHtml $page
    $bodyHtml = Rewrite-ConfluencePageLinks -Html $bodyHtml -CurrentPageInfo $PageInfo
    $bodyHtml = Rewrite-AttachmentLinks -Html $bodyHtml -CurrentPageInfo $PageInfo -DownloadedAttachments $downloaded
    $bodyHtml = Add-DrawioFallbackImage -Html $bodyHtml -CurrentPageInfo $PageInfo -DownloadedAttachments $downloaded

    $title = ConvertTo-HtmlEncodedText $PageInfo.Title
    $siteTitle = ConvertTo-HtmlEncodedText $script:SiteTitle
    $links = Get-ObjectPropertyValue -Object $page -Name "_links"
    $webUi = Get-ObjectPropertyValue -Object $links -Name "webui" -Default ""
    $sourceHtml = ""
    if (-not (Test-IsBlank $webUi)) {
        $sourceLink = New-HtmlLink -Href "$($script:BaseUrl)$webUi" -Text "View original Confluence page"
        $sourceHtml = "<div><strong>Source:</strong> $sourceLink</div>"
    }

    $version = Get-ObjectPropertyValue -Object $page -Name "version"
    $updatedWhen = Get-ObjectPropertyValue -Object $version -Name "when" -Default ""
    $updatedByObject = Get-ObjectPropertyValue -Object $version -Name "by"
    $updatedBy = Get-ObjectPropertyValue -Object $updatedByObject -Name "displayName" -Default ""

    $metadata = @"
<section class="metadata">
<div><strong>Page ID:</strong> $(ConvertTo-HtmlEncodedText $PageInfo.Id)</div>
<div><strong>Last updated:</strong> $(ConvertTo-HtmlEncodedText $updatedWhen)</div>
<div><strong>Last updated by:</strong> $(ConvertTo-HtmlEncodedText $updatedBy)</div>
$sourceHtml
</section>
"@

    $homeRelative = Get-RelativePath -FromDirectory $PageInfo.FolderPath -ToPath (Join-Path $script:OutputFullPath "index.html")
    $homeLink = New-HtmlLink -Href $homeRelative -Text $siteTitle
    $html = @"
<!doctype html>
<html lang="en">
<head><meta charset="utf-8"><title>$title - $siteTitle</title><meta name="viewport" content="width=device-width, initial-scale=1">$(Get-Stylesheet)</head>
<body>
<header>$homeLink</header>
<main>
$(Get-BreadcrumbHtml $PageInfo)
<h1>$title</h1>
$metadata
<article>$bodyHtml</article>
$(Get-ChildPagesHtml $PageInfo)
$(Get-AttachmentsHtml -PageInfo $PageInfo -DownloadedAttachments $downloaded)
<footer class="footer">Exported from Confluence on $(Get-Date -Format "yyyy-MM-dd HH:mm:ss").</footer>
</main>
</body>
</html>
"@
    New-DirectoryIfMissing $PageInfo.FolderPath
    $html | Set-Content -LiteralPath $PageInfo.IndexFile -Encoding UTF8
}

function Get-TreeHtml {
    param(
        [Parameter(Mandatory = $true)][object]$PageInfo,
        [Parameter(Mandatory = $true)][string]$FromDirectory
    )

    $relative = Get-RelativePath -FromDirectory $FromDirectory -ToPath $PageInfo.IndexFile
    $link = New-HtmlLink -Href $relative -Text (ConvertTo-HtmlEncodedText $PageInfo.Title)
    $children = @($PageInfo.Children)
    $childHtml = ""
    if ($children.Count -gt 0) {
        $childItems = foreach ($child in $children) { Get-TreeHtml -PageInfo $child -FromDirectory $FromDirectory }
        $childHtml = '<ul>' + ($childItems -join "`n") + '</ul>'
    }
    return "<li>$link$childHtml</li>"
}

function Write-RootIndex {
    param([Parameter(Mandatory = $true)][object]$RootPageInfo)

    $title = ConvertTo-HtmlEncodedText $script:SiteTitle
    $tree = Get-TreeHtml -PageInfo $RootPageInfo -FromDirectory $script:OutputFullPath
    $rootRelative = Get-RelativePath -FromDirectory $script:OutputFullPath -ToPath $RootPageInfo.IndexFile
    $rootLink = New-HtmlLink -Href $rootRelative -Text "Open root page"
    $homeLink = New-HtmlLink -Href "index.html" -Text $title
    $html = @"
<!doctype html>
<html lang="en">
<head><meta charset="utf-8"><title>$title</title><meta name="viewport" content="width=device-width, initial-scale=1">$(Get-Stylesheet)</head>
<body>
<header>$homeLink</header>
<main><h1>$title</h1><p>$rootLink</p><section class="page-hierarchy"><h2>Exported page hierarchy</h2><ul>$tree</ul></section></main>
</body>
</html>
"@
    $html | Set-Content -LiteralPath (Join-Path $script:OutputFullPath "index.html") -Encoding UTF8
}

function Write-Manifest {
    $pages = foreach ($pageInfo in $script:PageList) {
        [PSCustomObject]@{
            id = $pageInfo.Id
            title = $pageInfo.Title
            parentPageId = $pageInfo.ParentPageId
            file = (Get-RelativePath -FromDirectory $script:OutputFullPath -ToPath $pageInfo.IndexFile)
            sourcePath = $pageInfo.WebUi
        }
    }
    [PSCustomObject]@{
        generatedAt = (Get-Date).ToString("o")
        baseUrl = $script:BaseUrl
        rootPageId = $script:ResolvedRootPageId
        spaceKey = $SpaceKey
        pageCount = @($script:PageList).Count
        pages = @($pages)
    } | ConvertTo-Json -Depth 20 | Set-Content -LiteralPath (Join-Path $script:OutputFullPath "export-manifest.json") -Encoding UTF8
}

function New-ExportZip {
    $zipPath = "$($script:OutputFullPath).zip"
    if (Test-Path -LiteralPath $zipPath) { Remove-Item -LiteralPath $zipPath -Force }
    Compress-Archive -Path (Join-Path $script:OutputFullPath "*") -DestinationPath $zipPath -Force
    Write-Info "Created ZIP file: $zipPath"
}

try {
    if ((Test-IsBlank $RootPageId) -and (Test-IsBlank $SpaceKey)) {
        throw "You must provide either -RootPageId or -SpaceKey."
    }
    if ((-not (Test-IsBlank $RootPageId)) -and (-not (Test-IsBlank $SpaceKey))) {
        throw "Provide either -RootPageId or -SpaceKey, not both."
    }

    $script:OutputFullPath = Resolve-OutputPath $OutputPath
    Write-Info "Current location: $((Get-Location).Path)"
    Write-Info "Output folder: $($script:OutputFullPath)"

    $authentication = Assert-AuthEnvironment
    $script:Headers = New-ConfluenceHeaders -User $authentication.User -Token $authentication.Token

    if ((Test-Path -LiteralPath $script:OutputFullPath) -and (-not $KeepExistingOutput)) {
        Write-Info "Removing existing output folder: $($script:OutputFullPath)"
        Remove-Item -LiteralPath $script:OutputFullPath -Recurse -Force
    }
    New-DirectoryIfMissing $script:OutputFullPath

    if (-not (Test-IsBlank $RootPageId)) {
        $script:ResolvedRootPageId = $RootPageId
        Write-Info "Loading root page: $RootPageId"
        $rootPage = Get-ConfluencePage $RootPageId
        $script:SiteTitle = $rootPage.title.ToString()
    }
    else {
        Write-Info "Loading space: $SpaceKey"
        $space = Get-ConfluenceSpace $SpaceKey
        $homepage = Get-ObjectPropertyValue -Object $space -Name "homepage"
        $homepageId = Get-ObjectPropertyValue -Object $homepage -Name "id"
        if (Test-IsBlank $homepageId) { throw "Space '$SpaceKey' did not return a homepage ID." }
        $script:ResolvedRootPageId = $homepageId.ToString()
        Write-Info "Resolved space homepage ID: $($script:ResolvedRootPageId)"
        $rootPage = Get-ConfluencePage $script:ResolvedRootPageId
        $spaceName = Get-ObjectPropertyValue -Object $space -Name "name" -Default $SpaceKey
        $script:SiteTitle = "$spaceName Export"
    }

    $rootFolderName = ConvertTo-SafeFileName -Name $rootPage.title -Fallback "root-$($rootPage.id)"
    $rootFolder = Join-Path $script:OutputFullPath $rootFolderName
    Write-Info "Discovering page hierarchy..."
    Discover-PageTree -Page $rootPage -FolderPath $rootFolder -ParentPageId ""

    Write-Info "Exporting HTML pages..."
    foreach ($pageInfo in @($script:PageList)) {
        Write-Info "Exporting: $($pageInfo.Title)"
        Export-PageHtml $pageInfo
    }

    $rootPageInfo = $script:PageMap[$rootPage.id.ToString()]
    Write-Info "Writing export home page..."
    Write-RootIndex $rootPageInfo
    Write-Info "Writing export manifest..."
    Write-Manifest
    if ($CreateZip) { New-ExportZip }

    Write-Host ""
    Write-Host "Export complete." -ForegroundColor Green
    Write-Host "Output folder: $($script:OutputFullPath)" -ForegroundColor Green
    Write-Host "Pages exported: $(@($script:PageList).Count)" -ForegroundColor Green
    if ($CreateZip) { Write-Host "ZIP file: $($script:OutputFullPath).zip" -ForegroundColor Green }
}
catch {
    Write-Fail $_.Exception.Message
    if (-not (Test-IsBlank $_.ScriptStackTrace)) {
        Write-Host ""
        Write-Host "Script stack trace:" -ForegroundColor Yellow
        Write-Host $_.ScriptStackTrace -ForegroundColor Yellow
    }
    if ($null -ne $_.InvocationInfo -and -not (Test-IsBlank $_.InvocationInfo.PositionMessage)) {
        Write-Host ""
        Write-Host "Error location:" -ForegroundColor Yellow
        Write-Host $_.InvocationInfo.PositionMessage -ForegroundColor Yellow
    }
    exit 1
}
