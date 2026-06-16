function Get-AbrVbazInfrastructureSection {
    <#
    .SYNOPSIS
        Used by As Built Report to render the Cloud Infrastructure section for Veeam Backup for Microsoft Azure.
    .DESCRIPTION
        Orchestrates the accounts, subscriptions, repositories, workers and discovery sub-sections using PScribo.
    .NOTES
        Version:        0.1.0
        Author:         AsBuiltReport Community
        Github:         AsBuiltReport
    .LINK
        https://github.com/AsBuiltReport/AsBuiltReport.Veeam.VBAZ
    #>
    [CmdletBinding()]
    param ()

    if ($InfoLevel.Infrastructure.PSObject.Properties.Value -eq 0) {
        return
    }

    $LocalizedData = $reportTranslate.GetAbrVbazInfrastructureSection

    Section -Style Heading2 $LocalizedData.Heading {
        Paragraph $LocalizedData.Paragraph
        BlankLine

        $Summary = @(
            [pscustomobject][ordered]@{ Name = 'Azure Service Accounts'; Total = @($script:AbrVbazInventory.AzureServiceAccounts).Count }
            [pscustomobject][ordered]@{ Name = 'Standard Accounts'; Total = @($script:AbrVbazInventory.StandardAccounts).Count }
            [pscustomobject][ordered]@{ Name = 'Tenants'; Total = @($script:AbrVbazInventory.Tenants).Count }
            [pscustomobject][ordered]@{ Name = 'Subscriptions'; Total = @($script:AbrVbazInventory.Subscriptions).Count }
            [pscustomobject][ordered]@{ Name = 'Resource Groups'; Total = @(@($script:AbrVbazInventory.ResourceGroups)).Count }
            [pscustomobject][ordered]@{ Name = 'Repositories'; Total = @($script:AbrVbazInventory.Repositories).Count }
            [pscustomobject][ordered]@{ Name = 'Workers'; Total = @($script:AbrVbazInventory.Workers).Count }
        )
                $TableName1596 = 'Cloud Infrastructure Summary'
        $Rows1596 = @($Summary)
        $Rows1596 = @($Rows1596 | Where-Object {
            $MeaningfulValues1596 = @($_.PSObject.Properties | Where-Object {
                $_.Name -notlike '*__Style' -and (Test-AbrVbazDisplayValue -Value $_.Value)
            })
            $MeaningfulValues1596.Count -gt 0
        })
        if (-not $Rows1596) {
            Paragraph "No $TableName1596 data was returned by the appliance."
        } else {
            $List1596 = $false
            if ($List1596 -and $Rows1596.Count -gt 1) {
                $MergedRow1596 = [ordered]@{}
                foreach ($Row1596 in $Rows1596) {
                    foreach ($Property1596 in $Row1596.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                        if ((Test-AbrVbazDisplayValue -Value $Property1596.Value) -and -not $MergedRow1596.Contains($Property1596.Name)) {
                            $MergedRow1596[$Property1596.Name] = $Property1596.Value
                            $StyleProperty1596 = $Row1596.PSObject.Properties["$($Property1596.Name)__Style"]
                            if ($StyleProperty1596) {
                                $MergedRow1596["$($Property1596.Name)__Style"] = $StyleProperty1596.Value
                            }
                        }
                    }
                }
                $Rows1596 = @([pscustomobject]$MergedRow1596)
            }

            $MaxTableRows1596 = 0
            if ($Options.PSObject.Properties['MaxTableRows'] -and $Options.MaxTableRows) {
                $MaxTableRows1596 = [int]$Options.MaxTableRows
            }
            if ($MaxTableRows1596 -gt 0 -and $Rows1596.Count -gt $MaxTableRows1596) {
                Paragraph "$TableName1596 contains $($Rows1596.Count) records. Showing the first $MaxTableRows1596 records returned by the appliance. Increase Options.MaxTableRows or set it to 0 for the full table."
                $Rows1596 = @($Rows1596 | Select-Object -First $MaxTableRows1596)
            }

            $TableChunkSize1596 = 0
            if ($Options.PSObject.Properties['TableChunkSize'] -and $Options.TableChunkSize) {
                $TableChunkSize1596 = [int]$Options.TableChunkSize
            }

            $TableParams1596 = @{
                Name = $TableName1596
                List = [bool]$List1596
            }
            $ColumnNames1596 = [ordered]@{}
            foreach ($Row1596 in $Rows1596) {
                foreach ($Property1596 in $Row1596.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                    if (-not $ColumnNames1596.Contains($Property1596.Name)) {
                        $ColumnNames1596[$Property1596.Name] = $true
                    }
                }
            }
            $Columns1596 = @($ColumnNames1596.Keys)
            $Columns1596 = @($Columns1596 | Where-Object {
                $ColumnName1596 = $_
                @($Rows1596 | Where-Object { Test-AbrVbazDisplayValue -Value $_.$ColumnName1596 }).Count -gt 0
            })

            if ($Columns1596.Count -lt 2) {
                foreach ($Row1596 in $Rows1596) {
                    if (-not $Row1596.PSObject.Properties['Value']) {
                        $Row1596 | Add-Member -NotePropertyName 'Value' -NotePropertyValue '--' -Force
                    }
                }
                $Columns1596 = @($Columns1596 + 'Value')
            }
            $TableParams1596['Columns'] = [string[]]$Columns1596
            if ($List1596) {
                $TableParams1596['ColumnWidths'] = 40, 60
            } else {
                $ColumnCount1596 = @($Columns1596).Count
                if ($ColumnCount1596 -ge 1) {
                    $Base1596 = [math]::Floor(100 / $ColumnCount1596)
                    $Widths1596 = @(for ($i1596 = 0; $i1596 -lt $ColumnCount1596; $i1596++) { $Base1596 })
                    $Remainder1596 = 100 - ($Base1596 * $ColumnCount1596)
                    for ($i1596 = 0; $i1596 -lt $Remainder1596; $i1596++) { $Widths1596[$i1596] += 1 }
                    $TableParams1596['ColumnWidths'] = [int[]]$Widths1596
                }
            }
            if ($Report.ShowTableCaptions) {
                $TableParams1596['Caption'] = "- $TableName1596"
            }

            if (-not $List1596 -and $TableChunkSize1596 -gt 0 -and $Rows1596.Count -gt $TableChunkSize1596) {
                Paragraph "$TableName1596 contains $($Rows1596.Count) records. Rendering the table in chunks of $TableChunkSize1596 rows."
                for ($Start1596 = 0; $Start1596 -lt $Rows1596.Count; $Start1596 += $TableChunkSize1596) {
                    $End1596 = [Math]::Min($Start1596 + $TableChunkSize1596 - 1, $Rows1596.Count - 1)
                    $ChunkRows1596 = @($Rows1596[$Start1596..$End1596])
                    $ChunkParams1596 = $TableParams1596.Clone()
                    $ChunkName1596 = "$TableName1596 (Rows $($Start1596 + 1)-$($End1596 + 1) of $($Rows1596.Count))"
                    $ChunkParams1596['Name'] = $ChunkName1596
                    if ($Report.ShowTableCaptions) {
                        $ChunkParams1596['Caption'] = "- $ChunkName1596"
                    }
                    $ChunkRows1596 | Table @ChunkParams1596
                }
            } else {
                $Rows1596 | Table @TableParams1596
            }
        }
        $Chart = New-AbrVbazCountChart -Title 'Cloud Infrastructure Objects' -CountObjects $Summary
        if ($Chart) {
            Image -Text 'Cloud Infrastructure Chart' -Align Center -Percent 100 -Base64 $Chart
        }

        Get-AbrVbazTenant
        Get-AbrVbazSubscription
        Get-AbrVbazAzureAccount
        Get-AbrVbazStandardAccount
        Get-AbrVbazResourceGroup
        Get-AbrVbazRepository
        Get-AbrVbazWorker
        Get-AbrVbazDiscovery
    }
}
