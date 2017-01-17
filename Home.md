param(
    [string]$directory = $(throw "Parameter missing: directory"),
    [string]$searchkey = $(throw "Parameter missing: searchkey"),
    [boolean]$convert2csv = $false,
    [string]$csvSaveDirectory = ""
)

Function Remove-File($fileName) {
    if(Test-Path -path $fileName) { 
        Remove-Item -path $fileName 
    }
}

if ($csvSaveDirectory -eq "") {
    $csvSaveDirectory = $directory + "\csv"
    if(!(Test-Path -path $csvSaveDirectory)) {
        md $csvSaveDirectory
    }
}

$csvFilePaths = @()
if ($convert2csv) {
    Get-ChildItem $directory -Filter *.xlsx | 
    Foreach-Object {
        $csvFilePath = ($csvSaveDirectory + "\" + ($_.Name).Replace($_.Extension,".csv"))
        $csvFilePaths += $csvFilePath
        Remove-File $csvFilePath
    
        $Excel = New-Object -ComObject Excel.Application
        $Excel.Visible = $false 
        $workbook = $Excel.Workbooks.Open($_.FullName)
        $workbook.SaveAs($csvFilePath, 6)
        $workbook.Saved = $true
        $workbook.Close()
        [System.Runtime.Interopservices.Marshal]::ReleaseComObject($workbook) | Out-Null
        $Excel.Quit()
        [System.Runtime.Interopservices.Marshal]::ReleaseComObject($Excel) | Out-Null
        [System.GC]::Collect()
        [System.GC]::WaitForPendingFinalizers()   
    }
} 
else {
    Get-ChildItem $csvSaveDirectory -Filter *.csv |
    ForEach-Object {
        $csvFilePaths += $_.FullName
    }
}

$csvFilePaths |
ForEach-Object {
    $spreadsheetDataObject = Import-Csv -Path $_
    $spreadsheetDataObject
}
