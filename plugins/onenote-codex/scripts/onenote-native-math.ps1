$ErrorActionPreference = "Stop"
$OutputEncoding = [System.Text.UTF8Encoding]::new($false)
[Console]::InputEncoding = [System.Text.UTF8Encoding]::new($false)
[Console]::OutputEncoding = [System.Text.UTF8Encoding]::new($false)
$MaxNormalFormulaFallbackOverhead = 512
$MaxNormalFormulaFallbackBreaks = 1

function Invoke-OneNoteRetry {
  param([scriptblock]$Action)
  for ($attempt = 1; $attempt -le 12; $attempt++) {
    try {
      return & $Action
    } catch {
      $isBusy = $_.Exception.HResult -in @(-2147418111, -2147023170) -or $_.Exception.Message -match 'RPC_E_CALL_REJECTED|Call was rejected by callee|remote procedure call failed|0x800706BE'
      if (-not $isBusy -or $attempt -eq 12) { throw }
      Start-Sleep -Milliseconds (150 * $attempt)
    }
  }
}

$payloadText = [Console]::In.ReadToEnd()
$payload = $payloadText | ConvertFrom-Json

function Get-ClientPageGuid {
  param([string]$ClientUrl)
  if (-not $ClientUrl) { return $null }
  $decoded = [Uri]::UnescapeDataString($ClientUrl)
  $match = [regex]::Match($decoded, '(?:^|[?&])page-id=([0-9a-f-]{36})(?:&|$)', 'IgnoreCase')
  if (-not $match.Success) {
    throw "The OneNote client URL does not contain a page-id GUID."
  }
  return $match.Groups[1].Value.ToLowerInvariant()
}

function Get-ClientPageName {
  param([string]$ClientUrl)
  if (-not $ClientUrl) { return $null }
  $fragmentIndex = $ClientUrl.IndexOf("#", [StringComparison]::Ordinal)
  if ($fragmentIndex -lt 0) { throw "The OneNote client URL does not contain a page fragment." }
  $fragment = $ClientUrl.Substring($fragmentIndex + 1)
  $separatorIndex = $fragment.IndexOf("&", [StringComparison]::Ordinal)
  if ($separatorIndex -ge 0) { $fragment = $fragment.Substring(0, $separatorIndex) }
  return [Uri]::UnescapeDataString($fragment)
}

function Get-PageLevel {
  param([System.Xml.XmlElement]$Page)
  if ($Page.HasAttribute("pageLevel")) {
    return [int]$Page.GetAttribute("pageLevel")
  }
  return 1
}

function Set-OneNoteSubpage {
  param(
    $Application,
    [string]$SectionId,
    [string]$TargetPageId,
    [string]$ParentClientUrl
  )
  if (-not $ParentClientUrl) {
    return [pscustomobject]@{ applied = $false }
  }

  $parentGuid = Get-ClientPageGuid $ParentClientUrl
  $parentName = Get-ClientPageName $ParentClientUrl
  $hierarchy = ""
  $Application.GetHierarchy($SectionId, 4, [ref]$hierarchy, 2)
  [xml]$hierarchyDoc = $hierarchy
  $pages = @($hierarchyDoc.SelectNodes('//*[local-name()="Page"]'))
  $target = $pages | Where-Object { [string]$_.ID -eq $TargetPageId } | Select-Object -First 1
  $parent = $pages | Where-Object { ([string]$_.ID).ToLowerInvariant().Contains($parentGuid) } | Select-Object -First 1
  if (-not $parent) {
    $parentMatches = @($pages | Where-Object { [string]$_.name -eq $parentName })
    if ($parentMatches.Count -gt 1) {
      throw "More than one local OneNote page matches the requested parent title."
    }
    if ($parentMatches.Count -eq 1) { $parent = $parentMatches[0] }
  }
  if (-not $target) { throw "The newly written page was not found in the local OneNote hierarchy." }
  if (-not $parent) { throw "The requested parent page was not found in the local OneNote hierarchy." }
  if ([string]$target.ID -eq [string]$parent.ID) { throw "A OneNote page cannot be its own parent." }
  if ($target.ParentNode -ne $parent.ParentNode) { throw "The target and parent pages are not in the same OneNote section." }

  $parentLevel = Get-PageLevel $parent
  $targetLevel = $parentLevel + 1
  $section = $parent.ParentNode
  $siblings = @($section.SelectNodes('./*[local-name()="Page"]'))
  $parentIndex = [Array]::IndexOf($siblings, $parent)
  if ($parentIndex -lt 0) { throw "The parent page order could not be determined." }

  $insertAfter = $parent
  for ($index = $parentIndex + 1; $index -lt $siblings.Count; $index++) {
    $candidate = $siblings[$index]
    if ([string]$candidate.ID -eq [string]$target.ID) { continue }
    if ((Get-PageLevel $candidate) -le $parentLevel) { break }
    $insertAfter = $candidate
  }

  $target.SetAttribute("pageLevel", [string]$targetLevel)
  [void]$section.RemoveChild($target)
  [void]$section.InsertAfter($target, $insertAfter)
  $hierarchyUpdated = $false
  for ($attempt = 1; $attempt -le 4; $attempt++) {
    try {
      $Application.UpdateHierarchy($section.OuterXml, 2)
      $hierarchyUpdated = $true
      break
    } catch {
      $isRpcFailure = $_.Exception.HResult -eq -2147023170 -or $_.Exception.Message -match 'remote procedure call failed|0x800706BE'
      if (-not $isRpcFailure -or $attempt -eq 4) { throw }
      Start-Sleep -Milliseconds (500 * $attempt)
      $Application = New-Object -ComObject OneNote.Application
    }
  }
  if (-not $hierarchyUpdated) { throw "OneNote did not accept the subpage hierarchy update." }
  Invoke-OneNoteRetry { $Application.SyncHierarchy($SectionId) }

  $verifiedHierarchy = ""
  $Application.GetHierarchy($SectionId, 4, [ref]$verifiedHierarchy, 2)
  [xml]$verifiedDoc = $verifiedHierarchy
  $verifiedPages = @($verifiedDoc.SelectNodes('//*[local-name()="Page"]'))
  $verifiedTarget = $verifiedPages | Where-Object { [string]$_.ID -eq $TargetPageId } | Select-Object -First 1
  $verifiedParent = $verifiedPages | Where-Object {
    ([string]$_.ID).ToLowerInvariant().Contains($parentGuid) -or [string]$_.name -eq $parentName
  } | Select-Object -First 1
  $verifiedTargetIndex = [Array]::IndexOf($verifiedPages, $verifiedTarget)
  $verifiedParentIndex = [Array]::IndexOf($verifiedPages, $verifiedParent)
  if (-not $verifiedTarget -or -not $verifiedParent -or
      (Get-PageLevel $verifiedTarget) -ne $targetLevel -or
      $verifiedTargetIndex -le $verifiedParentIndex) {
    throw "OneNote did not preserve the requested subpage hierarchy."
  }
  return [pscustomobject]@{
    applied = $true
    parentLocalPageId = [string]$verifiedParent.ID
    pageLevel = $targetLevel
  }
}

function Get-MathTextLayout {
  param([string]$Content)
  $mathPattern = '<!--\[if mathML\]>[\s\S]*?<!\[endif\]-->'
  $withoutMath = [regex]::Replace($Content, $mathPattern, '', 'IgnoreCase')
  $fallbackBreaks = [regex]::Matches($withoutMath, '<br\s*/?>', 'IgnoreCase').Count
  $withoutTags = [regex]::Replace($withoutMath, '<[^>]+>', '')
  $decodedOutside = [System.Net.WebUtility]::HtmlDecode($withoutTags)
  $withoutInvisible = $decodedOutside.Replace([string][char]0x200B, '').Replace([string][char]0xFEFF, '').Replace([string][char]0xFFFC, '')
  $formulaOnly = $withoutInvisible.Replace([string][char]0x00A0, '').Trim().Length -eq 0
  return [pscustomobject]@{
    hasMath = [regex]::IsMatch($Content, $mathPattern, 'IgnoreCase')
    formulaOnly = $formulaOnly
    anchored = $decodedOutside.Contains([char]0x00A0)
    fallbackBreaks = $fallbackBreaks
  }
}

function Compact-StandaloneMathContent {
  param([string]$Content)
  $layout = Get-MathTextLayout $Content
  if ($layout.hasMath -and $layout.formulaOnly) {
    $mathPattern = '<!--\[if mathML\]>[\s\S]*?<!\[endif\]-->'
    $compactedMath = @()
    foreach ($match in [regex]::Matches($Content, $mathPattern, 'IgnoreCase')) {
      $compactedMath += [regex]::Replace([string]$match.Value, '>\s+<', '><')
    }
    # OneNote can expand even a single NBSP anchor into dozens of visible line
    # breaks. A native equation is already a complete text-node payload, so the
    # compact representation must contain the math object and nothing else.
    return ($compactedMath -join '')
  }
  return $Content
}

function Get-ClientPageSnapshot {
  param($Application, [string]$ClientUrl, [string]$PageTitle)
  $sectionUrl = $ClientUrl.Substring('onenote:'.Length)
  $fragmentIndex = $sectionUrl.IndexOf('#', [StringComparison]::Ordinal)
  if ($fragmentIndex -ge 0) { $sectionUrl = $sectionUrl.Substring(0, $fragmentIndex) }
  $sectionId = ''
  Invoke-OneNoteRetry { $Application.OpenHierarchy($sectionUrl, '', [ref]$sectionId, 0) }
  Invoke-OneNoteRetry { $Application.SyncHierarchy($sectionId) }
  $targetName = if ($PageTitle) { $PageTitle } else { Get-ClientPageName $ClientUrl }
  $hierarchy = ''
  Invoke-OneNoteRetry { $Application.GetHierarchy($sectionId, 4, [ref]$hierarchy, 2) }
  [xml]$hierarchyDoc = $hierarchy
  $matches = @($hierarchyDoc.SelectNodes('//*[local-name()="Page"]') | Where-Object {
    [string]$_.name -eq $targetName
  })
  if ($matches.Count -ne 1) {
    throw "Expected exactly one local OneNote page named '$targetName' in the approved section."
  }
  $pageId = [string]$matches[0].ID
  $pageXml = ''
  Invoke-OneNoteRetry { $Application.GetPageContent($pageId, [ref]$pageXml, 0, 2) }
  return [pscustomobject]@{ sectionId = $sectionId; pageId = $pageId; pageXml = $pageXml }
}

function Get-MathLayoutSummary {
  param([string]$PageXml)
  [xml]$pageDoc = $PageXml
  $namespace = New-Object System.Xml.XmlNamespaceManager($pageDoc.NameTable)
  $namespace.AddNamespace('one', 'http://schemas.microsoft.com/office/onenote/2013/onenote')
  $mathCount = 0
  $formulaOnly = 0
  $anchored = 0
  $compactable = 0
  $maxFallbackOverhead = 0
  $maxFallbackBreaks = 0
  $totalFallbackBreaks = 0
  foreach ($textNode in @($pageDoc.SelectNodes('//one:T', $namespace))) {
    $content = [string]$textNode.InnerText
    $layout = Get-MathTextLayout $content
    if (-not $layout.hasMath) { continue }
    $mathCount++
    if ($layout.formulaOnly) {
      $formulaOnly++
      if ($layout.anchored) { $anchored++ }
      $maxFallbackBreaks = [Math]::Max($maxFallbackBreaks, $layout.fallbackBreaks)
      $totalFallbackBreaks += $layout.fallbackBreaks
      $summaryMathMatch = [regex]::Match($content, '<!--\[if mathML\]>[\s\S]*?<!\[endif\]-->', 'IgnoreCase')
      if ($summaryMathMatch.Success) {
        $fallbackOverhead = $content.Length - $summaryMathMatch.Value.Length
        $maxFallbackOverhead = [Math]::Max($maxFallbackOverhead, $fallbackOverhead)
        if ($fallbackOverhead -gt $MaxNormalFormulaFallbackOverhead -or
            $layout.fallbackBreaks -gt $MaxNormalFormulaFallbackBreaks) { $compactable++ }
      }
    }
  }
  return [pscustomobject]@{
    mathTextNodes = $mathCount
    nativeMathObjects = [regex]::Matches($PageXml, '<!--\[if mathML\]>[\s\S]*?<!\[endif\]-->', 'IgnoreCase').Count
    nativeMathMarkers = [regex]::Matches($PageXml, 'data-codex-native-math', 'IgnoreCase').Count
    formulaOnlyMathTextNodes = $formulaOnly
    anchoredFormulaOnlyMathTextNodes = $anchored
    maxFormulaFallbackOverhead = $maxFallbackOverhead
    maxFormulaFallbackBreaks = $maxFallbackBreaks
    totalFormulaFallbackBreaks = $totalFallbackBreaks
    compactableFormulaOnlyMathTextNodes = $compactable
  }
}

function Get-FormulaOnlyMathRecords {
  param([xml]$PageDoc, $Namespace)
  $records = @()
  $sha256 = [Security.Cryptography.SHA256]::Create()
  foreach ($textNode in @($PageDoc.SelectNodes('//one:T', $Namespace))) {
    $content = [string]$textNode.InnerText
    $layout = Get-MathTextLayout $content
    if (-not $layout.hasMath -or -not $layout.formulaOnly) { continue }
    $mathMatch = [regex]::Match($content, '<!--\[if mathML\]>[\s\S]*?<!\[endif\]-->', 'IgnoreCase')
    if (-not $mathMatch.Success) { continue }
    $hashBytes = [Text.Encoding]::UTF8.GetBytes([string]$mathMatch.Value)
    $hash = ([BitConverter]::ToString($sha256.ComputeHash($hashBytes))).Replace('-', '')
    $oe = $textNode.ParentNode
    while ($oe -and $oe.LocalName -ne 'OE') { $oe = $oe.ParentNode }
    if (-not $oe) { continue }
    $records += [pscustomobject]@{
      hash = $hash
      textNode = $textNode
      oe = $oe
      overhead = $content.Length - $mathMatch.Value.Length
      fallbackBreaks = $layout.fallbackBreaks
      needsCompaction = (($content.Length - $mathMatch.Value.Length) -gt $MaxNormalFormulaFallbackOverhead -or
        $layout.fallbackBreaks -gt $MaxNormalFormulaFallbackBreaks)
      compacted = Compact-StandaloneMathContent $content
    }
  }
  return $records
}

function Save-OneNotePageDocument {
  param($Application, [xml]$PageDoc, [string]$SectionId, [switch]$SkipSync)
  $expected = [DateTime]::Parse(
    [string]$PageDoc.Page.lastModifiedTime,
    [Globalization.CultureInfo]::InvariantCulture,
    [Globalization.DateTimeStyles]::RoundtripKind
  )
  Invoke-OneNoteRetry { $Application.UpdatePageContent($PageDoc.OuterXml, $expected, 2, $false) }
  if (-not $SkipSync) {
    Invoke-OneNoteRetry { $Application.SyncHierarchy($SectionId) }
  }
}

function Test-OneNoteOeAdjacent {
  param($Left, $Right)
  if (-not $Left -or -not $Right -or $Left.ParentNode -ne $Right.ParentNode) { return $false }
  return $Left.NextSibling -eq $Right -or $Left.PreviousSibling -eq $Right
}

if ($payload.mode -eq 'inspectXml') {
  Get-MathLayoutSummary ([string]$payload.pageXml) | ConvertTo-Json -Compress
  exit 0
}

if ($payload.mode -eq 'compactString') {
  [pscustomobject]@{
    content = Compact-StandaloneMathContent ([string]$payload.content)
  } | ConvertTo-Json -Compress
  exit 0
}

if ($payload.mode -eq 'planCompactXml') {
  [xml]$pageDoc = [string]$payload.pageXml
  $namespace = New-Object System.Xml.XmlNamespaceManager($pageDoc.NameTable)
  $namespace.AddNamespace('one', 'http://schemas.microsoft.com/office/onenote/2013/onenote')
  $before = Get-MathLayoutSummary $pageDoc.OuterXml
  $records = @(Get-FormulaOnlyMathRecords $pageDoc $namespace)
  $requestedLimit = [Math]::Max(1, [int]$payload.limit)
  $safe = $before.compactableFormulaOnlyMathTextNodes -eq 0 -or $requestedLimit -ge $records.Count
  # A OneNote full-page update can add fallback lines to formula siblings that
  # were previously clean. Compaction therefore has to be atomic: when any
  # standalone formula needs repair, rewrite every standalone formula in the
  # same transaction, even when the caller supplied a smaller advisory limit.
  $selected = if ($before.compactableFormulaOnlyMathTextNodes -gt 0 -and $safe) { @($records) } else { @() }
  [pscustomobject]@{
    requestedLimit = $requestedLimit
    requiredLimit = $records.Count
    safe = $safe
    selected = $selected.Count
    formulaOnlyMathTextNodes = $before.formulaOnlyMathTextNodes
    compactableFormulaOnlyMathTextNodes = $before.compactableFormulaOnlyMathTextNodes
  } | ConvertTo-Json -Compress
  exit 0
}

try {
  $app = New-Object -ComObject OneNote.Application
} catch {
  throw "OneNote desktop is required to create native editable equations: $($_.Exception.Message)"
}

if ($payload.mode -eq "probe") {
  [pscustomobject]@{ available = $true } | ConvertTo-Json -Compress
  exit 0
}

if ($payload.mode -notin @('apply', 'inspectLayout', 'compactLayout', 'getPageXml')) {
  throw "Unsupported native OneNote helper mode: $($payload.mode)"
}

$clientUrl = [string]$payload.oneNoteClientUrl
if (-not $clientUrl.StartsWith("onenote:https://", [StringComparison]::OrdinalIgnoreCase)) {
  throw "A Microsoft OneNote client URL for an approved page is required."
}

if ($payload.mode -eq 'inspectLayout') {
  $snapshot = Get-ClientPageSnapshot $app $clientUrl ([string]$payload.pageTitle)
  $summary = Get-MathLayoutSummary $snapshot.pageXml
  [pscustomobject]@{
    localPageId = $snapshot.pageId
    sectionId = $snapshot.sectionId
    layout = $summary
  } | ConvertTo-Json -Compress
  exit 0
}

if ($payload.mode -eq 'getPageXml') {
  $snapshot = Get-ClientPageSnapshot $app $clientUrl ([string]$payload.pageTitle)
  [pscustomobject]@{
    localPageId = $snapshot.pageId
    sectionId = $snapshot.sectionId
    pageXml = $snapshot.pageXml
  } | ConvertTo-Json -Compress
  exit 0
}

if ($payload.mode -eq 'compactLayout') {
  $snapshot = Get-ClientPageSnapshot $app $clientUrl ([string]$payload.pageTitle)
  $before = Get-MathLayoutSummary $snapshot.pageXml
  [xml]$pageDoc = $snapshot.pageXml
  $namespace = New-Object System.Xml.XmlNamespaceManager($pageDoc.NameTable)
  $namespace.AddNamespace('one', 'http://schemas.microsoft.com/office/onenote/2013/onenote')
  $records = @(Get-FormulaOnlyMathRecords $pageDoc $namespace)
  # Normalize every standalone formula in the same transaction. Updating only
  # the currently bloated nodes lets OneNote add another fallback line to a
  # previously clean sibling, causing the defect to migrate between nodes.
  $limit = [Math]::Max(1, [int]$payload.limit)
  if ($before.compactableFormulaOnlyMathTextNodes -gt 0 -and $limit -lt $records.Count) {
    throw "Atomic equation compaction requires a limit of at least $($records.Count); received $limit. No page update was attempted."
  }
  $selected = if ($before.compactableFormulaOnlyMathTextNodes -gt 0) { @($records) } else { @() }
  foreach ($record in $selected) {
    $record.textNode.RemoveAll()
    [void]$record.textNode.AppendChild($pageDoc.CreateCDataSection($record.compacted))
  }
  $attempted = $selected.Count
  if ($attempted -gt 0) {
    # Update the page exactly once. Every full-page OneNote COM update can add a
    # fallback line to all native equations, so micro-batching compounds the
    # spacing defect it is trying to repair.
    Save-OneNotePageDocument $app $pageDoc $snapshot.sectionId -SkipSync
  }

  # Let OneNote enqueue the local transaction, then synchronize only once. Re-syncing
  # between micro-batches can pull an older cloud revision over freshly compacted math.
  Start-Sleep -Seconds 2
  Invoke-OneNoteRetry { $app.SyncHierarchy($snapshot.sectionId) }
  $verifyXml = ''
  Invoke-OneNoteRetry { $app.GetPageContent($snapshot.pageId, [ref]$verifyXml, 0, 2) }
  $after = Get-MathLayoutSummary $verifyXml
  $actualChanged = $before.compactableFormulaOnlyMathTextNodes - $after.compactableFormulaOnlyMathTextNodes
  [pscustomobject]@{
    applied = ($attempted -gt 0)
    changed = $actualChanged
    attempted = $attempted
    bulkUpdates = $(if ($attempted -gt 0) { 1 } else { 0 })
    localPageId = $snapshot.pageId
    sectionId = $snapshot.sectionId
    before = $before
    after = $after
  } | ConvertTo-Json -Compress -Depth 4
  exit 0
}
$sectionUrl = $clientUrl.Substring("onenote:".Length)
$fragmentIndex = $sectionUrl.IndexOf("#", [StringComparison]::Ordinal)
if ($fragmentIndex -ge 0) {
  $sectionUrl = $sectionUrl.Substring(0, $fragmentIndex)
}

$parts = @($payload.nativeMathParts)
$parentClientUrl = [string]$payload.parentOneNoteClientUrl
$directivePrefix = "__ONENOTE_PARENT_CLIENT_URL_B64__:"
if (-not $parentClientUrl) {
  foreach ($part in $parts) {
    $altText = [string]$part.altText
    if ($altText.StartsWith($directivePrefix, [StringComparison]::Ordinal)) {
      $encoded = $altText.Substring($directivePrefix.Length)
      $parentClientUrl = [Text.Encoding]::UTF8.GetString([Convert]::FromBase64String($encoded))
      break
    }
  }
}
if ($parts.Count -eq 0 -and -not $parentClientUrl) {
  [pscustomobject]@{ applied = $false; replacements = 0 } | ConvertTo-Json -Compress
  exit 0
}

$sectionId = ""
$app.OpenHierarchy($sectionUrl, "", [ref]$sectionId, 0)
$syncTimeoutSeconds = [Math]::Min(360, [Math]::Max(180, 60 + (2 * $parts.Count)))
$deadline = (Get-Date).AddSeconds($syncTimeoutSeconds)
$targetPageId = $null
$targetXml = $null
$targetPageGuid = Get-ClientPageGuid $clientUrl

do {
  Invoke-OneNoteRetry { $app.SyncHierarchy($sectionId) }
  Start-Sleep -Milliseconds 750
  $hierarchy = ""
  $app.GetHierarchy($sectionId, 4, [ref]$hierarchy, 2)
  [xml]$hierarchyDoc = $hierarchy
  $matches = @()
  foreach ($page in $hierarchyDoc.SelectNodes('//*[local-name()="Page"]')) {
    $pageXml = ""
    try {
      $app.GetPageContent([string]$page.ID, [ref]$pageXml, 0, 2)
    } catch {
      continue
    }
    $isTarget = $false
    if ($parts.Count -gt 0) {
      $isTarget = $true
      foreach ($part in $parts) {
        if (-not $pageXml.Contains([string]$part.marker)) {
          $isTarget = $false
          break
        }
      }
    } elseif (([string]$page.ID).ToLowerInvariant().Contains($targetPageGuid)) {
      $isTarget = $true
    }
    if ($isTarget) {
      $matches += [pscustomobject]@{ PageId = [string]$page.ID; Xml = $pageXml }
    }
  }
  if ($matches.Count -gt 1) {
    throw "Native formula markers matched more than one page in the approved section."
  }
  if ($matches.Count -eq 1) {
    $targetPageId = $matches[0].PageId
    $targetXml = $matches[0].Xml
    break
  }
} while ((Get-Date) -lt $deadline)

if (-not $targetPageId) {
  throw "The newly written formula markers did not synchronize to OneNote desktop within $syncTimeoutSeconds seconds."
}

$replacements = 0
if ($parts.Count -gt 0) {
  [xml]$pageDoc = $targetXml
  $namespace = New-Object System.Xml.XmlNamespaceManager($pageDoc.NameTable)
  $namespace.AddNamespace("one", "http://schemas.microsoft.com/office/onenote/2013/onenote")
  $textNodes = @($pageDoc.SelectNodes("//one:T", $namespace))

  foreach ($part in $parts) {
    $marker = [string]$part.marker
    $occurrences = 0
    foreach ($textNode in $textNodes) {
      $content = [string]$textNode.InnerText
      $occurrences += [regex]::Matches($content, [regex]::Escape($marker)).Count
    }
    if ($occurrences -ne 1) {
      throw "Native formula marker must occur exactly once in OneNote XML: $marker"
    }
  }

  foreach ($textNode in $textNodes) {
    $content = [string]$textNode.InnerText
    $updated = $content
    foreach ($part in $parts) {
      $marker = [string]$part.marker
      if ($updated.Contains($marker)) {
        $native = "<!--[if mathML]>$([string]$part.mathml)<![endif]-->"
        $updated = $updated.Replace($marker, $native)
        $replacements++
      }
    }
    if ($updated -ne $content) {
      $updated = Compact-StandaloneMathContent $updated
      $textNode.RemoveAll()
      [void]$textNode.AppendChild($pageDoc.CreateCDataSection($updated))
    }
  }

  $expected = [DateTime]::Parse(
    [string]$pageDoc.Page.lastModifiedTime,
    [Globalization.CultureInfo]::InvariantCulture,
    [Globalization.DateTimeStyles]::RoundtripKind
  )
  Invoke-OneNoteRetry { $app.UpdatePageContent($pageDoc.OuterXml, $expected, 2, $false) }
  Invoke-OneNoteRetry { $app.SyncHierarchy($sectionId) }

  $verifyXml = ""
  $app.GetPageContent($targetPageId, [ref]$verifyXml, 0, 2)
  foreach ($part in $parts) {
    if ($verifyXml.Contains([string]$part.marker)) {
      throw "OneNote retained a native formula marker after the conversion."
    }
  }
}

$hierarchyResult = Set-OneNoteSubpage $app $sectionId $targetPageId $parentClientUrl

[pscustomobject]@{
  applied = ($parts.Count -gt 0)
  replacements = $replacements
  localPageId = $targetPageId
  sectionId = $sectionId
  hierarchy = $hierarchyResult
} | ConvertTo-Json -Compress
