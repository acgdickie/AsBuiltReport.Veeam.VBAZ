function Get-AbrVbazDiscovery {
    <#
    .SYNOPSIS
        Used by As Built Report to render the Azure Discovery Inventory sub-section for Veeam Backup for Microsoft Azure.
    .DESCRIPTION
        Documents the counts of Azure resources discovered by the VBAZ appliance using PScribo.
    .NOTES
        Version:        0.1.0
        Author:         AsBuiltReport Community
        Github:         AsBuiltReport
    .LINK
        https://github.com/AsBuiltReport/AsBuiltReport.Veeam.VBAZ
    #>
    [CmdletBinding()]
    param ()

    if ($InfoLevel.Infrastructure.Discovery -lt 3) {
        return
    }

    $LocalizedData = $reportTranslate.GetAbrVbazDiscovery

    Section -Style Heading3 $LocalizedData.Heading {
        $Discovery = @(
            [pscustomobject][ordered]@{ Name = 'Virtual Machines'; Total = @($script:AbrVbazInventory.VirtualMachines).Count }
            [pscustomobject][ordered]@{ Name = 'Databases'; Total = @($script:AbrVbazInventory.Databases).Count }
            [pscustomobject][ordered]@{ Name = 'File Shares'; Total = @($script:AbrVbazInventory.FileShares).Count }
            [pscustomobject][ordered]@{ Name = 'Cosmos DB Accounts'; Total = @($script:AbrVbazInventory.CosmosDbAccounts).Count }
            [pscustomobject][ordered]@{ Name = 'Storage Accounts'; Total = @($script:AbrVbazInventory.StorageAccounts).Count }
            [pscustomobject][ordered]@{ Name = 'Virtual Networks'; Total = @($script:AbrVbazInventory.VirtualNetworks).Count }
            [pscustomobject][ordered]@{ Name = 'Network Security Groups'; Total = @($script:AbrVbazInventory.NetworkSecurityGroups).Count }
            [pscustomobject][ordered]@{ Name = 'Key Vaults'; Total = @($script:AbrVbazInventory.KeyVaults).Count }
            [pscustomobject][ordered]@{ Name = 'SQL Servers'; Total = @($script:AbrVbazInventory.SqlServers).Count }
            [pscustomobject][ordered]@{ Name = 'SQL Elastic Pools'; Total = @($script:AbrVbazInventory.SqlElasticPools).Count }
            [pscustomobject][ordered]@{ Name = 'Availability Sets'; Total = @($script:AbrVbazInventory.AvailabilitySets).Count }
            [pscustomobject][ordered]@{ Name = 'Availability Zones'; Total = @($script:AbrVbazInventory.AvailabilityZones).Count }
            [pscustomobject][ordered]@{ Name = 'Resource Tags'; Total = @($script:AbrVbazInventory.Tags).Count }
        )
                $TableName2131 = 'Discovery Inventory Counts'
        $Rows2131 = @($Discovery)
        $Rows2131 = @($Rows2131 | Where-Object {
            $MeaningfulValues2131 = @($_.PSObject.Properties | Where-Object {
                $_.Name -notlike '*__Style' -and (Test-AbrVbazDisplayValue -Value $_.Value)
            })
            $MeaningfulValues2131.Count -gt 0
        })
        if (-not $Rows2131) {
            Paragraph "No $TableName2131 data was returned by the appliance."
        } else {
            $List2131 = $false
            if ($List2131 -and $Rows2131.Count -gt 1) {
                $MergedRow2131 = [ordered]@{}
                foreach ($Row2131 in $Rows2131) {
                    foreach ($Property2131 in $Row2131.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                        if ((Test-AbrVbazDisplayValue -Value $Property2131.Value) -and -not $MergedRow2131.Contains($Property2131.Name)) {
                            $MergedRow2131[$Property2131.Name] = $Property2131.Value
                            $StyleProperty2131 = $Row2131.PSObject.Properties["$($Property2131.Name)__Style"]
                            if ($StyleProperty2131) {
                                $MergedRow2131["$($Property2131.Name)__Style"] = $StyleProperty2131.Value
                            }
                        }
                    }
                }
                $Rows2131 = @([pscustomobject]$MergedRow2131)
            }

            $MaxTableRows2131 = 0
            if ($Options.PSObject.Properties['MaxTableRows'] -and $Options.MaxTableRows) {
                $MaxTableRows2131 = [int]$Options.MaxTableRows
            }
            if ($MaxTableRows2131 -gt 0 -and $Rows2131.Count -gt $MaxTableRows2131) {
                Paragraph "$TableName2131 contains $($Rows2131.Count) records. Showing the first $MaxTableRows2131 records returned by the appliance. Increase Options.MaxTableRows or set it to 0 for the full table."
                $Rows2131 = @($Rows2131 | Select-Object -First $MaxTableRows2131)
            }

            $TableChunkSize2131 = 0
            if ($Options.PSObject.Properties['TableChunkSize'] -and $Options.TableChunkSize) {
                $TableChunkSize2131 = [int]$Options.TableChunkSize
            }

            $TableParams2131 = @{
                Name = $TableName2131
                List = [bool]$List2131
            }
            $ColumnNames2131 = [ordered]@{}
            foreach ($Row2131 in $Rows2131) {
                foreach ($Property2131 in $Row2131.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                    if (-not $ColumnNames2131.Contains($Property2131.Name)) {
                        $ColumnNames2131[$Property2131.Name] = $true
                    }
                }
            }
            $Columns2131 = @($ColumnNames2131.Keys)
            $Columns2131 = @($Columns2131 | Where-Object {
                $ColumnName2131 = $_
                @($Rows2131 | Where-Object { Test-AbrVbazDisplayValue -Value $_.$ColumnName2131 }).Count -gt 0
            })

            if ($Columns2131.Count -lt 2) {
                foreach ($Row2131 in $Rows2131) {
                    if (-not $Row2131.PSObject.Properties['Value']) {
                        $Row2131 | Add-Member -NotePropertyName 'Value' -NotePropertyValue '--' -Force
                    }
                }
                $Columns2131 = @($Columns2131 + 'Value')
            }
            $TableParams2131['Columns'] = [string[]]$Columns2131
            if ($List2131) {
                $TableParams2131['ColumnWidths'] = 40, 60
            } else {
                $ColumnCount2131 = @($Columns2131).Count
                if ($ColumnCount2131 -ge 1) {
                    $Base2131 = [math]::Floor(100 / $ColumnCount2131)
                    $Widths2131 = @(for ($i2131 = 0; $i2131 -lt $ColumnCount2131; $i2131++) { $Base2131 })
                    $Remainder2131 = 100 - ($Base2131 * $ColumnCount2131)
                    for ($i2131 = 0; $i2131 -lt $Remainder2131; $i2131++) { $Widths2131[$i2131] += 1 }
                    $TableParams2131['ColumnWidths'] = [int[]]$Widths2131
                }
            }
            if ($Report.ShowTableCaptions) {
                $TableParams2131['Caption'] = "- $TableName2131"
            }

            if (-not $List2131 -and $TableChunkSize2131 -gt 0 -and $Rows2131.Count -gt $TableChunkSize2131) {
                Paragraph "$TableName2131 contains $($Rows2131.Count) records. Rendering the table in chunks of $TableChunkSize2131 rows."
                for ($Start2131 = 0; $Start2131 -lt $Rows2131.Count; $Start2131 += $TableChunkSize2131) {
                    $End2131 = [Math]::Min($Start2131 + $TableChunkSize2131 - 1, $Rows2131.Count - 1)
                    $ChunkRows2131 = @($Rows2131[$Start2131..$End2131])
                    $ChunkParams2131 = $TableParams2131.Clone()
                    $ChunkName2131 = "$TableName2131 (Rows $($Start2131 + 1)-$($End2131 + 1) of $($Rows2131.Count))"
                    $ChunkParams2131['Name'] = $ChunkName2131
                    if ($Report.ShowTableCaptions) {
                        $ChunkParams2131['Caption'] = "- $ChunkName2131"
                    }
                    $ChunkRows2131 | Table @ChunkParams2131
                }
            } else {
                $Rows2131 | Table @TableParams2131
            }
        }
    }
}
