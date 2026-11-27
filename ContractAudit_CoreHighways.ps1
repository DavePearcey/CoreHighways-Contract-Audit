# 1. Set your starting root folder path here
$RootPath = "C:\Users\DavidPearcey\Core Highways\HR - Depots"

# Initialize counters and lists
$TotalEmployees = 0
$SignedContractsCount = 0
$ExcludedCount = 0
$MissingContracts = @()
$EmployeeFolders = @()

# 2. Get top-level folders, ignoring "!archived" (case-insensitive)
$TopFolders = Get-ChildItem -Path $RootPath -Directory | Where-Object { $_.Name -ne "!archived" }

foreach ($Folder in $TopFolders) {
    if ($Folder.Name -in @("A - Barrier", "A - Core Highways Group")) {
        # Employees are directly inside these folders
        $EmployeeFolders += Get-ChildItem -Path $Folder.FullName -Directory
    }
    elseif ($Folder.Name -eq "A - Core Highways Traffic Management") {
        # Depots are inside here, and employees are inside each depot
        $Depots = Get-ChildItem -Path $Folder.FullName -Directory
        foreach ($Depot in $Depots) {
            $EmployeeFolders += Get-ChildItem -Path $Depot.FullName -Directory
        }
    }
    else {
        # Optional safety net: alerts you if a new/unexpected top-level folder appears
        Write-Warning "Skipped unrecognized top-level folder: $($Folder.Name)"
    }
}

# 3. Process every collected Employee folder
foreach ($Employee in $EmployeeFolders) {
    # Skip "!HR" folders and folders containing "contractor" or "consultant" (case-insensitive)
    if ($Employee.Name -eq "!HR" -or $Employee.Name -match "contractor|consultant|agency") {
        $ExcludedCount++
        continue
    }

    $TotalEmployees++

    # Look for any folder containing "contract" or "casual" (case-insensitive)
    $ContractFolders = Get-ChildItem -Path $Employee.FullName -Directory |
                       Where-Object { $_.Name -match "contract|casual" }

    if ($ContractFolders.Count -gt 0) {
        $FoundSignedForEmployee = $false

        foreach ($ContractFolder in $ContractFolders) {
            # Look for ANY folder OR file (PDF, JPG, DOCX, etc.) containing "signed" inside the contract folder
            $SignedItems = Get-ChildItem -Path $ContractFolder.FullName -Recurse |
                           Where-Object { $_.Name -match "signed" }

            if ($SignedItems.Count -gt 0) {
                $FoundSignedForEmployee = $true
                break
            }
        }

        if ($FoundSignedForEmployee) {
            $SignedContractsCount++
        } else {
            # Record Depot/Parent and Employee Name as a structured object
            $MissingContracts += [PSCustomObject]@{
                Depot    = $Employee.Parent.Name
                Employee = $Employee.Name
                Status   = "No Signed File Found"
            }
        }
    } else {
        # Record Depot/Parent and Employee Name when no contract/casual folder exists
        $MissingContracts += [PSCustomObject]@{
            Depot    = $Employee.Parent.Name
            Employee = $Employee.Name
            Status   = "No Contract/Casual Folder"
        }
    }
}

# 4. Output the final summary
Write-Host "==============================================" -ForegroundColor Cyan
Write-Host "               CONTRACT SUMMARY               " -ForegroundColor Cyan
Write-Host "==============================================" -ForegroundColor Cyan
Write-Host "Total Employees Found                  : $TotalEmployees"
Write-Host "Signed Contracts Record                : $SignedContractsCount" -ForegroundColor Green
Write-Host "Missing/Unsigned                       : $($TotalEmployees - $SignedContractsCount)" -ForegroundColor Yellow
Write-Host "Skipped (Contractor/Consultant/Agency) : $ExcludedCount" -ForegroundColor DarkGray
Write-Host "==============================================" -ForegroundColor Cyan

# 5. Output the list of missing contracts grouped by Depot/Parent folder
if ($MissingContracts.Count -gt 0) {
    $SortedMissing = $MissingContracts | Sort-Object Depot, Employee

    Write-Host "`nEMPLOYEES MISSING SIGNED CONTRACTS:" -ForegroundColor Yellow
    $SortedMissing | Format-Table -Property Depot, Employee, Status -AutoSize

    # Copy as tab-delimited CSV so pasting directly into Excel splits into columns cleanly
    $SortedMissing | ConvertTo-Csv -Delimiter "`t" -NoTypeInformation | Set-Clipboard
    Write-Host "Copied missing contracts table to clipboard! Ready to paste (Ctrl+V) into Excel." -ForegroundColor Green
}
