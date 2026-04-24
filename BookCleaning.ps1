Clear-Host
Set-Location C:\
# ================== EDIT THESE VARIABLES ==================
$path= 'C:\Users\Danny\Desktop\Books\!!Book Library'
#$path= 'C:\Users\Danny\Documents\BookTest'
$downloads = "C:\Users\Danny\Downloads"

#$path = $basePath + "\Livros\Brandon Sanderson\PDF"
$ans= ""
$oldString="_"
$newString=" "
$prefix = ""           #Prefix to Add
$NumCharRemove = 1     ## Menu Item #3



$folderFileListExport = "C:\Users\Danny\Documents\!Book Library"

# ================== UNCOMMONLY TOUCHED VARIABLES ==================

# ================== DON'T TOUCH THESE VARIABLES ===================
$basePath = $PSScriptRoot


if (-not (Test-Path $path)) { Write-Host "Path does not exist: $path" -ForegroundColor Black -BackgroundColor Red; exit }
Set-Location -Path $path

# =========================== FUNCTIONS ============================

function RemoveFileTags {
    # Different categories of removable strings
    $authorTags = @(
        "Thefirstdefier","Blaise Corvin","Brandon Sanderson","PathofPen","X-Rhoden-X","Always RollsAOne","Erick Thiemke","Jakob H Greif",
        "Alexey Kovtunov","Chugong","Ivan Kal","Samson Chui","Pegaz","AT Valentine","K Georgiades"
    )

    $sourceTags = @(
        ".com","OceanofPDF","Readrobe"
    )

    $priorityTags = @(
        # Add anything else here
        " aka "
    )

    $miscTags = @(
        # Add anything else here
        "A LitRPG series"
    )

    # Combine all tags into one list
    $allTags = $priorityTags + $authorTags + $sourceTags + $miscTags | Where-Object { $_ -and $_.Trim() -ne "" } | Sort-Object -Unique

    Write-Host "----BEFORE----"
    Get-ChildItem -File | Select-Object -Expand Name

    Get-ChildItem -File | ForEach-Object {
        try {
            $new = $_.Name

            foreach ($tag in $allTags) {
                try {
                    $new = $new -replace [regex]::Escape($tag), ""
                }
                catch {
                    Write-Warning "Failed to process tag '$tag' on file '$($_.Name)'"
                }
            }

            # Optional cleanup: remove extra spaces created by stripping
            $new = $new -replace '\s{2,}', ' '
            $new = $new.Trim()

            if ($new -ne $_.Name -and $new -ne "") {

                if (Test-Path $newName) {
                    Write-Warning "Skipping '$($_.Name)' → '$newName' already exists"
                    return
                }

                Rename-Item $_.FullName $new -ErrorAction Stop
            }
        }
        catch {
            Write-Warning "Failed to rename file '$($_.Name)': $_"
        }
    }

    Write-Host "----AFTER----"
    Get-ChildItem -File | Select-Object -Expand Name
}





function exportFilenames {
    $csvPath = Join-Path $downloads "BookFileList.csv"

    Write-Host "Exported file list to: $csvPath" -ForegroundColor Green
     
}


function replaceUnderscores {
    write-host '----BEFORE Rename----'
    Get-ChildItem -Name

    (Get-ChildItem -File) | Rename-Item -NewName { 
        $_.Name -replace "_"," "
    }
    
    write-host '----AFTER Rename----'
    Get-ChildItem -Name
}


function replaceNumbers {
    $map = @{
        "One"=1; "Two"=2; "Three"=3; "Four"=4; "Five"=5
        "Six"=6; "Seven"=7; "Eight"=8; "Nine"=9; "Ten"=10
        "Eleven"=11; "Twelve"=12; "Thirteen"=13; "Fourteen"=14; "Fifteen"=15
        "Sixteen"=16; "Seventeen"=17; "Eighteen"=18; "Nineteen"=19; "Twenty"=20
    }

    Write-Host "----BEFORE----"
    Get-ChildItem -File | Select-Object -Expand Name

    Get-ChildItem -File | ForEach-Object {
        $new = $_.Name
        foreach ($key in $map.Keys) {
            $pattern = "\b$key\b"
            $new = $new -replace $pattern, $map[$key]
        }

        if ($new -ne $_.Name) {
            Rename-Item $_.FullName $new
        }
    }

    Write-Host "----AFTER----"
    Get-ChildItem -File | Select-Object -Expand Name
}


function punctuationCleaning {

    Write-Host "---- BEFORE ----"
    Get-ChildItem -File | Select-Object -Expand Name

    Get-ChildItem -File | ForEach-Object {
        $base = $_.BaseName
        $ext  = $_.Extension

        # remove trailing dash (and any spaces around it)
        $base = $base -replace '\s*-\s*$', ''

        # collapse multiple spaces -> single
        $base = $base -replace '\s{2,}', ' '

        # trim spaces
        $base = $base.Trim()

        # capitalize first letter if something remains
        if ($base.Length -gt 0) {
            $base = $base.Substring(0,1).ToUpper() + $base.Substring(1)
        }

        $newName = "$base$ext"

        if ($newName -ne $_.Name) {
            Rename-Item $_.FullName $newName
        }
    }

    Write-Host "---- AFTER ----"
    Get-ChildItem -File | Select-Object -Expand Name
}


function convertToWord {

    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    $files = Get-ChildItem -File

    foreach ($file in $files) {

        $input  = $file.FullName
        $output = [System.IO.Path]::ChangeExtension($file.FullName, ".docx")

        $doc = $word.Documents.Open($input)
        $doc.SaveAs([ref]$output, [ref]16)   # 16 = wdFormatDocumentDefault
        $doc.Close()
        Write-Host "Converted: $($file.Name)"
    }

    $word.Quit()
}

function convertToPDF {

    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    $files = Get-ChildItem -File

    foreach ($file in $files) {

        $input = $file.FullName
        $output = [System.IO.Path]::ChangeExtension($file.FullName, ".pdf")

        $doc = $word.Documents.Open($input)
        $doc.SaveAs([ref]$output, [ref]17)   # 17 = wdFormatPDF
        $doc.Close()
        Write-Host "Converted: $($file.Name)"
    }

    $word.Quit()
}

function convertToEPub {

    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    $files = Get-ChildItem -File

    foreach ($file in $files) {

        $input = $file.FullName
        $output = [System.IO.Path]::ChangeExtension($file.FullName, ".epub")

        $doc = $word.Documents.Open($input)
        $doc.SaveAs([ref]$output, [ref]13)   # 13 = wdFormatEPub
        $doc.Close()
        Write-Host "Converted: $($file.Name)"
    }

    $word.Quit()
}


function bookNumberCleanup {

    Get-ChildItem *.pdf | ForEach-Object {
        $newName = $_.Name

        # Priority 1: "Book X"
        if ($newName -match '(?i)(Book\s+)(\d+)') {
            $formatted = "{0:D2}" -f [int]$matches[2]
            $newName = $newName -replace '(?i)(Book\s+)(\d+)', "`$1$formatted"
        }
        # Fallback: last number before .pdf
        elseif ($newName -match '(\d+)(?=\s*(?:-.*)?\.pdf$)') {
            $formatted = "{0:D2}" -f [int]$matches[1]
            $newName = $newName -replace '(\d+)(?=\s*(?:-.*)?\.pdf$)', $formatted
        }

        if ($newName -ne $_.Name) {
            Rename-Item $_.FullName $newName
        }
    }

}


# =========================== SWITCH MENU ============================
Write-Host "Choose an option:"
Write-Host "1. Full Fileclean"

Write-Host "2. Export Filenames"
Write-Host "3. Convert to PDF"
Write-Host "4. Convert to ePUB"
Write-Host "5. Convert to Word"
Write-Host "6. Replace Underscores"
Write-Host "7. Remove Filetags (remove Authors, Source, various others, etc.)"
Write-Host "8. Replace Numbers"
Write-Host "9. File Cleaning"
Write-Host "10. Book Number Double-Digits"



$choice = Read-Host "Enter number"

switch ($choice) {
     "1" {
            punctuationCleaning
            replaceUnderscores
            RemoveFileTags
            replaceNumbers
            punctuationCleaning

    } "2" { 
            exportFilenames
    } "3" { 
            convertToPDF
    } "4" { 
            convertToEPub
    } "5" { 
            convertToWord
    } "6" { 
            replaceUnderscores
    } "7" { 
            RemoveFileTags            
    } "8" { 
            replaceNumbers
    } "9" { 
            punctuationCleaning
    } "10" {
            
            #bookNumberCleanup
    }

    default { Write-Host "Invalid choice." }
}
