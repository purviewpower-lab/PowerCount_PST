[CmdletBinding()]
param (
    [Parameter(Mandatory = $true)]
    [string]$FolderPath
)

function AnalyzeFolder($folder, $pstPath, $seenFolders) {
    $results = @()
    $folderKey = "$pstPath|$($folder.FolderPath)"
    if ($seenFolders.Contains($folderKey)) {
        return $results
    }
    $seenFolders.Add($folderKey)
    $count = 0
    try {
        $count = $folder.Items.Count
    } catch {
        Write-Warning "Could not access items in folder: $($folder.FolderPath)"
    }
    if ($count -gt 0) {
        $results += [PSCustomObject]@{
            pstPath    = $pstPath
            FolderName = $folder.FolderPath
            ItemCount  = $count
        }
        }
        foreach ($subfolder in $folder.Folders) {
            $subResults = AnalyzeFolder $subfolder $pstPath $seenFolders
            if ($subResults -is [System.Collections.IEnumerable]) {
            $results += $subResults
        }
    }

    return $results
}

function CountElements($strPSTPath) {
    $objOutlook = New-Object -com Outlook.Application
    $objNameSpace = $objOutlook.GetNamespace("MAPI")

    try {
        $objNameSpace.AddStore($strPSTPath)
    } catch {
        Write-Error "Could not load PST: $strPSTPath"
        return @()
    }

    try {
        $PST = $objNameSpace.Stores | Where-Object { $_.FilePath -eq $strPSTPath }
        $root = $PSt.GetRootFolder()
        $seenFolders = New-Object System.Collections.Generic.HashSet[string]
        $folderResults = AnalyzeFolder $root $strPSTPath $seenFolders
        $objNameSpace.RemoveStore($root)
        $objOutlook.Quit() | Out-Null
        [System.Runtime.InteropServices.Marshal]::ReleaseComObject($objOutlook) | Out-Null
        return $folderResults
    } catch {
        Write-Error "Could not access root folder in: $strPSTPath"
        return @()
    }
}
$allResults =@()
$pstFiles = Get-ChildItem -Path $FolderPath -Filter *.pst -Recurse
foreach ($file in $pstFiles) {
    $folderBreakdown = CountElements $file.FullName
    if ($folderBreakdown -and $folderBreakdown.Count -gt 0) {
        $allresults += $folderBreakdown
        }
    }
    $allresults | Sort-Object PSTPath, FolderName | Format-Table PSTPath, FolderName, ItemCount -AutoSize