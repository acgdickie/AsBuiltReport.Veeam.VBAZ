function Get-AbrVbazProtectionSection {
    <#
    .SYNOPSIS
        Used by As Built Report to render the Protection section for Veeam Backup for Microsoft Azure.
    .DESCRIPTION
        Orchestrates the policies, protected items and templates sub-sections using PScribo.
    .NOTES
        Version:        0.1.0
        Author:         AsBuiltReport Community
        Github:         AsBuiltReport
    .LINK
        https://github.com/AsBuiltReport/AsBuiltReport.Veeam.VBAZ
    #>
    [CmdletBinding()]
    param ()

    if ($InfoLevel.Protection.PSObject.Properties.Value -eq 0) {
        return
    }

    $LocalizedData = $reportTranslate.GetAbrVbazProtectionSection

    Section -Style Heading2 $LocalizedData.Heading {
        Paragraph $LocalizedData.Paragraph
        BlankLine

        $PolicySets = [ordered]@{
            'VM Policies' = $script:AbrVbazInventory.VmPolicies
            'SLA VM Policies' = $script:AbrVbazInventory.SlaVmPolicies
            'File Share Policies' = $script:AbrVbazInventory.FileSharePolicies
            'SQL Policies' = $script:AbrVbazInventory.SqlPolicies
            'Cosmos DB Policies' = $script:AbrVbazInventory.CosmosDbPolicies
            'VNet Policy' = $script:AbrVbazInventory.VnetPolicy
        }

        $PolicySummary = foreach ($Key in $PolicySets.Keys) {
            [pscustomobject][ordered]@{ Name = $Key; Total = @($PolicySets[$Key]).Count }
        }
                $TableName1406 = 'Protection Policy Summary'
        $Rows1406 = @($PolicySummary)
        $Rows1406 = @($Rows1406 | Where-Object {
            $MeaningfulValues1406 = @($_.PSObject.Properties | Where-Object {
                $_.Name -notlike '*__Style' -and (Test-AbrVbazDisplayValue -Value $_.Value)
            })
            $MeaningfulValues1406.Count -gt 0
        })
        if (-not $Rows1406) {
            Paragraph "No $TableName1406 data was returned by the appliance."
        } else {
            $List1406 = $false
            if ($List1406 -and $Rows1406.Count -gt 1) {
                $MergedRow1406 = [ordered]@{}
                foreach ($Row1406 in $Rows1406) {
                    foreach ($Property1406 in $Row1406.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                        if ((Test-AbrVbazDisplayValue -Value $Property1406.Value) -and -not $MergedRow1406.Contains($Property1406.Name)) {
                            $MergedRow1406[$Property1406.Name] = $Property1406.Value
                            $StyleProperty1406 = $Row1406.PSObject.Properties["$($Property1406.Name)__Style"]
                            if ($StyleProperty1406) {
                                $MergedRow1406["$($Property1406.Name)__Style"] = $StyleProperty1406.Value
                            }
                        }
                    }
                }
                $Rows1406 = @([pscustomobject]$MergedRow1406)
            }

            $MaxTableRows1406 = 0
            if ($Options.PSObject.Properties['MaxTableRows'] -and $Options.MaxTableRows) {
                $MaxTableRows1406 = [int]$Options.MaxTableRows
            }
            if ($MaxTableRows1406 -gt 0 -and $Rows1406.Count -gt $MaxTableRows1406) {
                Paragraph "$TableName1406 contains $($Rows1406.Count) records. Showing the first $MaxTableRows1406 records returned by the appliance. Increase Options.MaxTableRows or set it to 0 for the full table."
                $Rows1406 = @($Rows1406 | Select-Object -First $MaxTableRows1406)
            }

            $TableChunkSize1406 = 0
            if ($Options.PSObject.Properties['TableChunkSize'] -and $Options.TableChunkSize) {
                $TableChunkSize1406 = [int]$Options.TableChunkSize
            }

            $TableParams1406 = @{
                Name = $TableName1406
                List = [bool]$List1406
            }
            $ColumnNames1406 = [ordered]@{}
            foreach ($Row1406 in $Rows1406) {
                foreach ($Property1406 in $Row1406.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                    if (-not $ColumnNames1406.Contains($Property1406.Name)) {
                        $ColumnNames1406[$Property1406.Name] = $true
                    }
                }
            }
            $Columns1406 = @($ColumnNames1406.Keys)
            $Columns1406 = @($Columns1406 | Where-Object {
                $ColumnName1406 = $_
                @($Rows1406 | Where-Object { Test-AbrVbazDisplayValue -Value $_.$ColumnName1406 }).Count -gt 0
            })

            if ($Columns1406.Count -lt 2) {
                foreach ($Row1406 in $Rows1406) {
                    if (-not $Row1406.PSObject.Properties['Value']) {
                        $Row1406 | Add-Member -NotePropertyName 'Value' -NotePropertyValue '--' -Force
                    }
                }
                $Columns1406 = @($Columns1406 + 'Value')
            }
            $TableParams1406['Columns'] = [string[]]$Columns1406
            if ($List1406) {
                $TableParams1406['ColumnWidths'] = 40, 60
            } else {
                $ColumnCount1406 = @($Columns1406).Count
                if ($ColumnCount1406 -ge 1) {
                    $Base1406 = [math]::Floor(100 / $ColumnCount1406)
                    $Widths1406 = @(for ($i1406 = 0; $i1406 -lt $ColumnCount1406; $i1406++) { $Base1406 })
                    $Remainder1406 = 100 - ($Base1406 * $ColumnCount1406)
                    for ($i1406 = 0; $i1406 -lt $Remainder1406; $i1406++) { $Widths1406[$i1406] += 1 }
                    $TableParams1406['ColumnWidths'] = [int[]]$Widths1406
                }
            }
            if ($Report.ShowTableCaptions) {
                $TableParams1406['Caption'] = "- $TableName1406"
            }

            if (-not $List1406 -and $TableChunkSize1406 -gt 0 -and $Rows1406.Count -gt $TableChunkSize1406) {
                Paragraph "$TableName1406 contains $($Rows1406.Count) records. Rendering the table in chunks of $TableChunkSize1406 rows."
                for ($Start1406 = 0; $Start1406 -lt $Rows1406.Count; $Start1406 += $TableChunkSize1406) {
                    $End1406 = [Math]::Min($Start1406 + $TableChunkSize1406 - 1, $Rows1406.Count - 1)
                    $ChunkRows1406 = @($Rows1406[$Start1406..$End1406])
                    $ChunkParams1406 = $TableParams1406.Clone()
                    $ChunkName1406 = "$TableName1406 (Rows $($Start1406 + 1)-$($End1406 + 1) of $($Rows1406.Count))"
                    $ChunkParams1406['Name'] = $ChunkName1406
                    if ($Report.ShowTableCaptions) {
                        $ChunkParams1406['Caption'] = "- $ChunkName1406"
                    }
                    $ChunkRows1406 | Table @ChunkParams1406
                }
            } else {
                $Rows1406 | Table @TableParams1406
            }
        }
        $PolicyChart = New-AbrVbazCountChart -Title 'Protection Policies by Workload' -CountObjects $PolicySummary
        if ($PolicyChart) {
            Image -Text 'Protection Policy Chart' -Align Center -Percent 100 -Base64 $PolicyChart
        }

        Get-AbrVbazPolicy
        Get-AbrVbazProtectedItem
        Get-AbrVbazTemplate
    }
}
