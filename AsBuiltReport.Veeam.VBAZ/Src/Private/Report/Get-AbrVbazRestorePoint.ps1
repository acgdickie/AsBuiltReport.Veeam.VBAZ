function Get-AbrVbazRestorePoint {
    <#
    .SYNOPSIS
        Used by As Built Report to render the Restore Points sub-section for Veeam Backup for Microsoft Azure.
    .DESCRIPTION
        Documents the restore point inventory by workload and, when operational detail is enabled, the per-restore-point detail using PScribo.
    .NOTES
        Version:        0.1.0
        Author:         AsBuiltReport Community
        Github:         AsBuiltReport
    .LINK
        https://github.com/AsBuiltReport/AsBuiltReport.Veeam.VBAZ
    #>
    [CmdletBinding()]
    param ()

    if ($InfoLevel.Operations.RestorePoints -lt 1) {
        return
    }

    $LocalizedData = $reportTranslate.GetAbrVbazRestorePoint

    Section -Style Heading3 $LocalizedData.Heading {
        $RestoreSummary = @(
            [pscustomobject][ordered]@{ Name = 'Virtual Machine Restore Points'; Total = @($script:AbrVbazInventory.VmRestorePoints).Count }
            [pscustomobject][ordered]@{ Name = 'SQL Restore Points'; Total = @($script:AbrVbazInventory.SqlRestorePoints).Count }
            [pscustomobject][ordered]@{ Name = 'File Share Restore Points'; Total = @($script:AbrVbazInventory.FileShareRestorePoints).Count }
            [pscustomobject][ordered]@{ Name = 'Cosmos DB Repository Restore Points'; Total = @($script:AbrVbazInventory.CosmosRepositoryRestorePoints).Count }
            [pscustomobject][ordered]@{ Name = 'Cosmos DB Continuous Restore Points'; Total = @($script:AbrVbazInventory.CosmosContinuousRestorePoints).Count }
            [pscustomobject][ordered]@{ Name = 'VNet Restore Points'; Total = @($script:AbrVbazInventory.VnetRestorePoints).Count }
        )
        Section -Style NOTOCHeading4 'Restore Point Overview' {
            $Chart = New-AbrVbazCountChart -Title 'Restore Points by Workload' -CountObjects $RestoreSummary
            if ($Chart) {
                Image -Text 'Restore Point Chart' -Align Center -Percent 100 -Base64 $Chart
            }
        }
                $TableName1877 = 'Restore Point Summary'
        $Rows1877 = @($RestoreSummary)
        $Rows1877 = @($Rows1877 | Where-Object {
            $MeaningfulValues1877 = @($_.PSObject.Properties | Where-Object {
                $_.Name -notlike '*__Style' -and (Test-AbrVbazDisplayValue -Value $_.Value)
            })
            $MeaningfulValues1877.Count -gt 0
        })
        if (-not $Rows1877) {
            Paragraph "No $TableName1877 data was returned by the appliance."
        } else {
            $List1877 = $false
            if ($List1877 -and $Rows1877.Count -gt 1) {
                $MergedRow1877 = [ordered]@{}
                foreach ($Row1877 in $Rows1877) {
                    foreach ($Property1877 in $Row1877.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                        if ((Test-AbrVbazDisplayValue -Value $Property1877.Value) -and -not $MergedRow1877.Contains($Property1877.Name)) {
                            $MergedRow1877[$Property1877.Name] = $Property1877.Value
                            $StyleProperty1877 = $Row1877.PSObject.Properties["$($Property1877.Name)__Style"]
                            if ($StyleProperty1877) {
                                $MergedRow1877["$($Property1877.Name)__Style"] = $StyleProperty1877.Value
                            }
                        }
                    }
                }
                $Rows1877 = @([pscustomobject]$MergedRow1877)
            }

            $MaxTableRows1877 = 0
            if ($Options.PSObject.Properties['MaxTableRows'] -and $Options.MaxTableRows) {
                $MaxTableRows1877 = [int]$Options.MaxTableRows
            }
            if ($MaxTableRows1877 -gt 0 -and $Rows1877.Count -gt $MaxTableRows1877) {
                Paragraph "$TableName1877 contains $($Rows1877.Count) records. Showing the first $MaxTableRows1877 records returned by the appliance. Increase Options.MaxTableRows or set it to 0 for the full table."
                $Rows1877 = @($Rows1877 | Select-Object -First $MaxTableRows1877)
            }

            $TableChunkSize1877 = 0
            if ($Options.PSObject.Properties['TableChunkSize'] -and $Options.TableChunkSize) {
                $TableChunkSize1877 = [int]$Options.TableChunkSize
            }

            $TableParams1877 = @{
                Name = $TableName1877
                List = [bool]$List1877
            }
            $ColumnNames1877 = [ordered]@{}
            foreach ($Row1877 in $Rows1877) {
                foreach ($Property1877 in $Row1877.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                    if (-not $ColumnNames1877.Contains($Property1877.Name)) {
                        $ColumnNames1877[$Property1877.Name] = $true
                    }
                }
            }
            $Columns1877 = @($ColumnNames1877.Keys)
            $Columns1877 = @($Columns1877 | Where-Object {
                $ColumnName1877 = $_
                @($Rows1877 | Where-Object { Test-AbrVbazDisplayValue -Value $_.$ColumnName1877 }).Count -gt 0
            })

            if ($Columns1877.Count -lt 2) {
                foreach ($Row1877 in $Rows1877) {
                    if (-not $Row1877.PSObject.Properties['Value']) {
                        $Row1877 | Add-Member -NotePropertyName 'Value' -NotePropertyValue '--' -Force
                    }
                }
                $Columns1877 = @($Columns1877 + 'Value')
            }
            $TableParams1877['Columns'] = [string[]]$Columns1877
            if ($List1877) {
                $TableParams1877['ColumnWidths'] = 40, 60
            } else {
                $ColumnCount1877 = @($Columns1877).Count
                if ($ColumnCount1877 -ge 1) {
                    $Base1877 = [math]::Floor(100 / $ColumnCount1877)
                    $Widths1877 = @(for ($i1877 = 0; $i1877 -lt $ColumnCount1877; $i1877++) { $Base1877 })
                    $Remainder1877 = 100 - ($Base1877 * $ColumnCount1877)
                    for ($i1877 = 0; $i1877 -lt $Remainder1877; $i1877++) { $Widths1877[$i1877] += 1 }
                    $TableParams1877['ColumnWidths'] = [int[]]$Widths1877
                }
            }
            if ($Report.ShowTableCaptions) {
                $TableParams1877['Caption'] = "- $TableName1877"
            }

            if (-not $List1877 -and $TableChunkSize1877 -gt 0 -and $Rows1877.Count -gt $TableChunkSize1877) {
                Paragraph "$TableName1877 contains $($Rows1877.Count) records. Rendering the table in chunks of $TableChunkSize1877 rows."
                for ($Start1877 = 0; $Start1877 -lt $Rows1877.Count; $Start1877 += $TableChunkSize1877) {
                    $End1877 = [Math]::Min($Start1877 + $TableChunkSize1877 - 1, $Rows1877.Count - 1)
                    $ChunkRows1877 = @($Rows1877[$Start1877..$End1877])
                    $ChunkParams1877 = $TableParams1877.Clone()
                    $ChunkName1877 = "$TableName1877 (Rows $($Start1877 + 1)-$($End1877 + 1) of $($Rows1877.Count))"
                    $ChunkParams1877['Name'] = $ChunkName1877
                    if ($Report.ShowTableCaptions) {
                        $ChunkParams1877['Caption'] = "- $ChunkName1877"
                    }
                    $ChunkRows1877 | Table @ChunkParams1877
                }
            } else {
                $Rows1877 | Table @TableParams1877
            }
        }

        if ($InfoLevel.Operations.RestorePoints -ge 2) {
            if (@($script:AbrVbazInventory.VmRestorePoints).Count -gt 0) {
                                $TableName2102 = 'VM Restore Points by Policy'
                $Rows2102 = @(((& {
    $Rows = foreach ($Item in @($script:AbrVbazInventory.VmRestorePoints)) {
        $GroupValue = $null
        foreach ($PropertyName in @('policyName', 'jobName', 'vmName', 'name')) {
            $GroupValue = Get-AbrVbazPropertyValue -InputObject $Item -Name $PropertyName
            if ($GroupValue) { break }
        }
        if (-not $GroupValue) { $GroupValue = Resolve-AbrVbazOperationalGroup -InputObject $Item }
        if (-not $GroupValue) { $GroupValue = 'Not exposed by API' }
        [pscustomobject][ordered]@{ Group = ConvertTo-AbrVbazDisplayValue -InputObject $GroupValue }
    }
    @($Rows | Group-Object -Property Group | Sort-Object -Property Name | ForEach-Object {
        $Output = [ordered]@{}
        $Output['Policy'] = $_.Name
        $Output['Total'] = $_.Count
        [pscustomobject]$Output
    })
})))
                $Rows2102 = @($Rows2102 | Where-Object {
                    $MeaningfulValues2102 = @($_.PSObject.Properties | Where-Object {
                        $_.Name -notlike '*__Style' -and (Test-AbrVbazDisplayValue -Value $_.Value)
                    })
                    $MeaningfulValues2102.Count -gt 0
                })
                if (-not $Rows2102) {
                    Paragraph "No $TableName2102 data was returned by the appliance."
                } else {
                    $List2102 = $false
                    if ($List2102 -and $Rows2102.Count -gt 1) {
                        $MergedRow2102 = [ordered]@{}
                        foreach ($Row2102 in $Rows2102) {
                            foreach ($Property2102 in $Row2102.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                                if ((Test-AbrVbazDisplayValue -Value $Property2102.Value) -and -not $MergedRow2102.Contains($Property2102.Name)) {
                                    $MergedRow2102[$Property2102.Name] = $Property2102.Value
                                    $StyleProperty2102 = $Row2102.PSObject.Properties["$($Property2102.Name)__Style"]
                                    if ($StyleProperty2102) {
                                        $MergedRow2102["$($Property2102.Name)__Style"] = $StyleProperty2102.Value
                                    }
                                }
                            }
                        }
                        $Rows2102 = @([pscustomobject]$MergedRow2102)
                    }

                    $MaxTableRows2102 = 0
                    if ($Options.PSObject.Properties['MaxTableRows'] -and $Options.MaxTableRows) {
                        $MaxTableRows2102 = [int]$Options.MaxTableRows
                    }
                    if ($MaxTableRows2102 -gt 0 -and $Rows2102.Count -gt $MaxTableRows2102) {
                        Paragraph "$TableName2102 contains $($Rows2102.Count) records. Showing the first $MaxTableRows2102 records returned by the appliance. Increase Options.MaxTableRows or set it to 0 for the full table."
                        $Rows2102 = @($Rows2102 | Select-Object -First $MaxTableRows2102)
                    }

                    $TableChunkSize2102 = 0
                    if ($Options.PSObject.Properties['TableChunkSize'] -and $Options.TableChunkSize) {
                        $TableChunkSize2102 = [int]$Options.TableChunkSize
                    }

                    $TableParams2102 = @{
                        Name = $TableName2102
                        List = [bool]$List2102
                    }
                    $ColumnNames2102 = [ordered]@{}
                    foreach ($Row2102 in $Rows2102) {
                        foreach ($Property2102 in $Row2102.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                            if (-not $ColumnNames2102.Contains($Property2102.Name)) {
                                $ColumnNames2102[$Property2102.Name] = $true
                            }
                        }
                    }
                    $Columns2102 = @($ColumnNames2102.Keys)
                    $Columns2102 = @($Columns2102 | Where-Object {
                        $ColumnName2102 = $_
                        @($Rows2102 | Where-Object { Test-AbrVbazDisplayValue -Value $_.$ColumnName2102 }).Count -gt 0
                    })

                    if ($Columns2102.Count -lt 2) {
                        foreach ($Row2102 in $Rows2102) {
                            if (-not $Row2102.PSObject.Properties['Value']) {
                                $Row2102 | Add-Member -NotePropertyName 'Value' -NotePropertyValue '--' -Force
                            }
                        }
                        $Columns2102 = @($Columns2102 + 'Value')
                    }
                    $TableParams2102['Columns'] = [string[]]$Columns2102
                    if ($List2102) {
                        $TableParams2102['ColumnWidths'] = 40, 60
                    } else {
                        $ColumnCount2102 = @($Columns2102).Count
                        if ($ColumnCount2102 -ge 1) {
                            $Base2102 = [math]::Floor(100 / $ColumnCount2102)
                            $Widths2102 = @(for ($i2102 = 0; $i2102 -lt $ColumnCount2102; $i2102++) { $Base2102 })
                            $Remainder2102 = 100 - ($Base2102 * $ColumnCount2102)
                            for ($i2102 = 0; $i2102 -lt $Remainder2102; $i2102++) { $Widths2102[$i2102] += 1 }
                            $TableParams2102['ColumnWidths'] = [int[]]$Widths2102
                        }
                    }
                    if ($Report.ShowTableCaptions) {
                        $TableParams2102['Caption'] = "- $TableName2102"
                    }

                    if (-not $List2102 -and $TableChunkSize2102 -gt 0 -and $Rows2102.Count -gt $TableChunkSize2102) {
                        Paragraph "$TableName2102 contains $($Rows2102.Count) records. Rendering the table in chunks of $TableChunkSize2102 rows."
                        for ($Start2102 = 0; $Start2102 -lt $Rows2102.Count; $Start2102 += $TableChunkSize2102) {
                            $End2102 = [Math]::Min($Start2102 + $TableChunkSize2102 - 1, $Rows2102.Count - 1)
                            $ChunkRows2102 = @($Rows2102[$Start2102..$End2102])
                            $ChunkParams2102 = $TableParams2102.Clone()
                            $ChunkName2102 = "$TableName2102 (Rows $($Start2102 + 1)-$($End2102 + 1) of $($Rows2102.Count))"
                            $ChunkParams2102['Name'] = $ChunkName2102
                            if ($Report.ShowTableCaptions) {
                                $ChunkParams2102['Caption'] = "- $ChunkName2102"
                            }
                            $ChunkRows2102 | Table @ChunkParams2102
                        }
                    } else {
                        $Rows2102 | Table @TableParams2102
                    }
                }
            }
            if (@($script:AbrVbazInventory.SqlRestorePoints).Count -gt 0) {
                                $TableName2423 = 'SQL Restore Points by Policy'
                $Rows2423 = @(((& {
    $Rows = foreach ($Item in @($script:AbrVbazInventory.SqlRestorePoints)) {
        $GroupValue = $null
        foreach ($PropertyName in @('policyName', 'jobName', 'databaseName', 'serverName', 'name')) {
            $GroupValue = Get-AbrVbazPropertyValue -InputObject $Item -Name $PropertyName
            if ($GroupValue) { break }
        }
        if (-not $GroupValue) { $GroupValue = Resolve-AbrVbazOperationalGroup -InputObject $Item }
        if (-not $GroupValue) { $GroupValue = 'Not exposed by API' }
        [pscustomobject][ordered]@{ Group = ConvertTo-AbrVbazDisplayValue -InputObject $GroupValue }
    }
    @($Rows | Group-Object -Property Group | Sort-Object -Property Name | ForEach-Object {
        $Output = [ordered]@{}
        $Output['Policy'] = $_.Name
        $Output['Total'] = $_.Count
        [pscustomobject]$Output
    })
})))
                $Rows2423 = @($Rows2423 | Where-Object {
                    $MeaningfulValues2423 = @($_.PSObject.Properties | Where-Object {
                        $_.Name -notlike '*__Style' -and (Test-AbrVbazDisplayValue -Value $_.Value)
                    })
                    $MeaningfulValues2423.Count -gt 0
                })
                if (-not $Rows2423) {
                    Paragraph "No $TableName2423 data was returned by the appliance."
                } else {
                    $List2423 = $false
                    if ($List2423 -and $Rows2423.Count -gt 1) {
                        $MergedRow2423 = [ordered]@{}
                        foreach ($Row2423 in $Rows2423) {
                            foreach ($Property2423 in $Row2423.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                                if ((Test-AbrVbazDisplayValue -Value $Property2423.Value) -and -not $MergedRow2423.Contains($Property2423.Name)) {
                                    $MergedRow2423[$Property2423.Name] = $Property2423.Value
                                    $StyleProperty2423 = $Row2423.PSObject.Properties["$($Property2423.Name)__Style"]
                                    if ($StyleProperty2423) {
                                        $MergedRow2423["$($Property2423.Name)__Style"] = $StyleProperty2423.Value
                                    }
                                }
                            }
                        }
                        $Rows2423 = @([pscustomobject]$MergedRow2423)
                    }

                    $MaxTableRows2423 = 0
                    if ($Options.PSObject.Properties['MaxTableRows'] -and $Options.MaxTableRows) {
                        $MaxTableRows2423 = [int]$Options.MaxTableRows
                    }
                    if ($MaxTableRows2423 -gt 0 -and $Rows2423.Count -gt $MaxTableRows2423) {
                        Paragraph "$TableName2423 contains $($Rows2423.Count) records. Showing the first $MaxTableRows2423 records returned by the appliance. Increase Options.MaxTableRows or set it to 0 for the full table."
                        $Rows2423 = @($Rows2423 | Select-Object -First $MaxTableRows2423)
                    }

                    $TableChunkSize2423 = 0
                    if ($Options.PSObject.Properties['TableChunkSize'] -and $Options.TableChunkSize) {
                        $TableChunkSize2423 = [int]$Options.TableChunkSize
                    }

                    $TableParams2423 = @{
                        Name = $TableName2423
                        List = [bool]$List2423
                    }
                    $ColumnNames2423 = [ordered]@{}
                    foreach ($Row2423 in $Rows2423) {
                        foreach ($Property2423 in $Row2423.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                            if (-not $ColumnNames2423.Contains($Property2423.Name)) {
                                $ColumnNames2423[$Property2423.Name] = $true
                            }
                        }
                    }
                    $Columns2423 = @($ColumnNames2423.Keys)
                    $Columns2423 = @($Columns2423 | Where-Object {
                        $ColumnName2423 = $_
                        @($Rows2423 | Where-Object { Test-AbrVbazDisplayValue -Value $_.$ColumnName2423 }).Count -gt 0
                    })

                    if ($Columns2423.Count -lt 2) {
                        foreach ($Row2423 in $Rows2423) {
                            if (-not $Row2423.PSObject.Properties['Value']) {
                                $Row2423 | Add-Member -NotePropertyName 'Value' -NotePropertyValue '--' -Force
                            }
                        }
                        $Columns2423 = @($Columns2423 + 'Value')
                    }
                    $TableParams2423['Columns'] = [string[]]$Columns2423
                    if ($List2423) {
                        $TableParams2423['ColumnWidths'] = 40, 60
                    } else {
                        $ColumnCount2423 = @($Columns2423).Count
                        if ($ColumnCount2423 -ge 1) {
                            $Base2423 = [math]::Floor(100 / $ColumnCount2423)
                            $Widths2423 = @(for ($i2423 = 0; $i2423 -lt $ColumnCount2423; $i2423++) { $Base2423 })
                            $Remainder2423 = 100 - ($Base2423 * $ColumnCount2423)
                            for ($i2423 = 0; $i2423 -lt $Remainder2423; $i2423++) { $Widths2423[$i2423] += 1 }
                            $TableParams2423['ColumnWidths'] = [int[]]$Widths2423
                        }
                    }
                    if ($Report.ShowTableCaptions) {
                        $TableParams2423['Caption'] = "- $TableName2423"
                    }

                    if (-not $List2423 -and $TableChunkSize2423 -gt 0 -and $Rows2423.Count -gt $TableChunkSize2423) {
                        Paragraph "$TableName2423 contains $($Rows2423.Count) records. Rendering the table in chunks of $TableChunkSize2423 rows."
                        for ($Start2423 = 0; $Start2423 -lt $Rows2423.Count; $Start2423 += $TableChunkSize2423) {
                            $End2423 = [Math]::Min($Start2423 + $TableChunkSize2423 - 1, $Rows2423.Count - 1)
                            $ChunkRows2423 = @($Rows2423[$Start2423..$End2423])
                            $ChunkParams2423 = $TableParams2423.Clone()
                            $ChunkName2423 = "$TableName2423 (Rows $($Start2423 + 1)-$($End2423 + 1) of $($Rows2423.Count))"
                            $ChunkParams2423['Name'] = $ChunkName2423
                            if ($Report.ShowTableCaptions) {
                                $ChunkParams2423['Caption'] = "- $ChunkName2423"
                            }
                            $ChunkRows2423 | Table @ChunkParams2423
                        }
                    } else {
                        $Rows2423 | Table @TableParams2423
                    }
                }
            }
            if (@($script:AbrVbazInventory.FileShareRestorePoints).Count -gt 0) {
                                $TableName2772 = 'File Share Restore Points by Policy'
                $Rows2772 = @(((& {
    $Rows = foreach ($Item in @($script:AbrVbazInventory.FileShareRestorePoints)) {
        $GroupValue = $null
        foreach ($PropertyName in @('policyName', 'jobName', 'fileShareName', 'name')) {
            $GroupValue = Get-AbrVbazPropertyValue -InputObject $Item -Name $PropertyName
            if ($GroupValue) { break }
        }
        if (-not $GroupValue) { $GroupValue = Resolve-AbrVbazOperationalGroup -InputObject $Item }
        if (-not $GroupValue) { $GroupValue = 'Not exposed by API' }
        [pscustomobject][ordered]@{ Group = ConvertTo-AbrVbazDisplayValue -InputObject $GroupValue }
    }
    @($Rows | Group-Object -Property Group | Sort-Object -Property Name | ForEach-Object {
        $Output = [ordered]@{}
        $Output['Policy'] = $_.Name
        $Output['Total'] = $_.Count
        [pscustomobject]$Output
    })
})))
                $Rows2772 = @($Rows2772 | Where-Object {
                    $MeaningfulValues2772 = @($_.PSObject.Properties | Where-Object {
                        $_.Name -notlike '*__Style' -and (Test-AbrVbazDisplayValue -Value $_.Value)
                    })
                    $MeaningfulValues2772.Count -gt 0
                })
                if (-not $Rows2772) {
                    Paragraph "No $TableName2772 data was returned by the appliance."
                } else {
                    $List2772 = $false
                    if ($List2772 -and $Rows2772.Count -gt 1) {
                        $MergedRow2772 = [ordered]@{}
                        foreach ($Row2772 in $Rows2772) {
                            foreach ($Property2772 in $Row2772.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                                if ((Test-AbrVbazDisplayValue -Value $Property2772.Value) -and -not $MergedRow2772.Contains($Property2772.Name)) {
                                    $MergedRow2772[$Property2772.Name] = $Property2772.Value
                                    $StyleProperty2772 = $Row2772.PSObject.Properties["$($Property2772.Name)__Style"]
                                    if ($StyleProperty2772) {
                                        $MergedRow2772["$($Property2772.Name)__Style"] = $StyleProperty2772.Value
                                    }
                                }
                            }
                        }
                        $Rows2772 = @([pscustomobject]$MergedRow2772)
                    }

                    $MaxTableRows2772 = 0
                    if ($Options.PSObject.Properties['MaxTableRows'] -and $Options.MaxTableRows) {
                        $MaxTableRows2772 = [int]$Options.MaxTableRows
                    }
                    if ($MaxTableRows2772 -gt 0 -and $Rows2772.Count -gt $MaxTableRows2772) {
                        Paragraph "$TableName2772 contains $($Rows2772.Count) records. Showing the first $MaxTableRows2772 records returned by the appliance. Increase Options.MaxTableRows or set it to 0 for the full table."
                        $Rows2772 = @($Rows2772 | Select-Object -First $MaxTableRows2772)
                    }

                    $TableChunkSize2772 = 0
                    if ($Options.PSObject.Properties['TableChunkSize'] -and $Options.TableChunkSize) {
                        $TableChunkSize2772 = [int]$Options.TableChunkSize
                    }

                    $TableParams2772 = @{
                        Name = $TableName2772
                        List = [bool]$List2772
                    }
                    $ColumnNames2772 = [ordered]@{}
                    foreach ($Row2772 in $Rows2772) {
                        foreach ($Property2772 in $Row2772.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                            if (-not $ColumnNames2772.Contains($Property2772.Name)) {
                                $ColumnNames2772[$Property2772.Name] = $true
                            }
                        }
                    }
                    $Columns2772 = @($ColumnNames2772.Keys)
                    $Columns2772 = @($Columns2772 | Where-Object {
                        $ColumnName2772 = $_
                        @($Rows2772 | Where-Object { Test-AbrVbazDisplayValue -Value $_.$ColumnName2772 }).Count -gt 0
                    })

                    if ($Columns2772.Count -lt 2) {
                        foreach ($Row2772 in $Rows2772) {
                            if (-not $Row2772.PSObject.Properties['Value']) {
                                $Row2772 | Add-Member -NotePropertyName 'Value' -NotePropertyValue '--' -Force
                            }
                        }
                        $Columns2772 = @($Columns2772 + 'Value')
                    }
                    $TableParams2772['Columns'] = [string[]]$Columns2772
                    if ($List2772) {
                        $TableParams2772['ColumnWidths'] = 40, 60
                    } else {
                        $ColumnCount2772 = @($Columns2772).Count
                        if ($ColumnCount2772 -ge 1) {
                            $Base2772 = [math]::Floor(100 / $ColumnCount2772)
                            $Widths2772 = @(for ($i2772 = 0; $i2772 -lt $ColumnCount2772; $i2772++) { $Base2772 })
                            $Remainder2772 = 100 - ($Base2772 * $ColumnCount2772)
                            for ($i2772 = 0; $i2772 -lt $Remainder2772; $i2772++) { $Widths2772[$i2772] += 1 }
                            $TableParams2772['ColumnWidths'] = [int[]]$Widths2772
                        }
                    }
                    if ($Report.ShowTableCaptions) {
                        $TableParams2772['Caption'] = "- $TableName2772"
                    }

                    if (-not $List2772 -and $TableChunkSize2772 -gt 0 -and $Rows2772.Count -gt $TableChunkSize2772) {
                        Paragraph "$TableName2772 contains $($Rows2772.Count) records. Rendering the table in chunks of $TableChunkSize2772 rows."
                        for ($Start2772 = 0; $Start2772 -lt $Rows2772.Count; $Start2772 += $TableChunkSize2772) {
                            $End2772 = [Math]::Min($Start2772 + $TableChunkSize2772 - 1, $Rows2772.Count - 1)
                            $ChunkRows2772 = @($Rows2772[$Start2772..$End2772])
                            $ChunkParams2772 = $TableParams2772.Clone()
                            $ChunkName2772 = "$TableName2772 (Rows $($Start2772 + 1)-$($End2772 + 1) of $($Rows2772.Count))"
                            $ChunkParams2772['Name'] = $ChunkName2772
                            if ($Report.ShowTableCaptions) {
                                $ChunkParams2772['Caption'] = "- $ChunkName2772"
                            }
                            $ChunkRows2772 | Table @ChunkParams2772
                        }
                    } else {
                        $Rows2772 | Table @TableParams2772
                    }
                }
            }
            if (@($script:AbrVbazInventory.VnetRestorePoints).Count -gt 0) {
                                $TableName3116 = 'VNet Restore Points by Policy'
                $Rows3116 = @(((& {
    $Rows = foreach ($Item in @($script:AbrVbazInventory.VnetRestorePoints)) {
        $GroupValue = $null
        foreach ($PropertyName in @('policyName', 'jobName', 'virtualNetworkName', 'name')) {
            $GroupValue = Get-AbrVbazPropertyValue -InputObject $Item -Name $PropertyName
            if ($GroupValue) { break }
        }
        if (-not $GroupValue) { $GroupValue = Resolve-AbrVbazOperationalGroup -InputObject $Item }
        if (-not $GroupValue) { $GroupValue = 'Not exposed by API' }
        [pscustomobject][ordered]@{ Group = ConvertTo-AbrVbazDisplayValue -InputObject $GroupValue }
    }
    @($Rows | Group-Object -Property Group | Sort-Object -Property Name | ForEach-Object {
        $Output = [ordered]@{}
        $Output['Policy'] = $_.Name
        $Output['Total'] = $_.Count
        [pscustomobject]$Output
    })
})))
                $Rows3116 = @($Rows3116 | Where-Object {
                    $MeaningfulValues3116 = @($_.PSObject.Properties | Where-Object {
                        $_.Name -notlike '*__Style' -and (Test-AbrVbazDisplayValue -Value $_.Value)
                    })
                    $MeaningfulValues3116.Count -gt 0
                })
                if (-not $Rows3116) {
                    Paragraph "No $TableName3116 data was returned by the appliance."
                } else {
                    $List3116 = $false
                    if ($List3116 -and $Rows3116.Count -gt 1) {
                        $MergedRow3116 = [ordered]@{}
                        foreach ($Row3116 in $Rows3116) {
                            foreach ($Property3116 in $Row3116.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                                if ((Test-AbrVbazDisplayValue -Value $Property3116.Value) -and -not $MergedRow3116.Contains($Property3116.Name)) {
                                    $MergedRow3116[$Property3116.Name] = $Property3116.Value
                                    $StyleProperty3116 = $Row3116.PSObject.Properties["$($Property3116.Name)__Style"]
                                    if ($StyleProperty3116) {
                                        $MergedRow3116["$($Property3116.Name)__Style"] = $StyleProperty3116.Value
                                    }
                                }
                            }
                        }
                        $Rows3116 = @([pscustomobject]$MergedRow3116)
                    }

                    $MaxTableRows3116 = 0
                    if ($Options.PSObject.Properties['MaxTableRows'] -and $Options.MaxTableRows) {
                        $MaxTableRows3116 = [int]$Options.MaxTableRows
                    }
                    if ($MaxTableRows3116 -gt 0 -and $Rows3116.Count -gt $MaxTableRows3116) {
                        Paragraph "$TableName3116 contains $($Rows3116.Count) records. Showing the first $MaxTableRows3116 records returned by the appliance. Increase Options.MaxTableRows or set it to 0 for the full table."
                        $Rows3116 = @($Rows3116 | Select-Object -First $MaxTableRows3116)
                    }

                    $TableChunkSize3116 = 0
                    if ($Options.PSObject.Properties['TableChunkSize'] -and $Options.TableChunkSize) {
                        $TableChunkSize3116 = [int]$Options.TableChunkSize
                    }

                    $TableParams3116 = @{
                        Name = $TableName3116
                        List = [bool]$List3116
                    }
                    $ColumnNames3116 = [ordered]@{}
                    foreach ($Row3116 in $Rows3116) {
                        foreach ($Property3116 in $Row3116.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                            if (-not $ColumnNames3116.Contains($Property3116.Name)) {
                                $ColumnNames3116[$Property3116.Name] = $true
                            }
                        }
                    }
                    $Columns3116 = @($ColumnNames3116.Keys)
                    $Columns3116 = @($Columns3116 | Where-Object {
                        $ColumnName3116 = $_
                        @($Rows3116 | Where-Object { Test-AbrVbazDisplayValue -Value $_.$ColumnName3116 }).Count -gt 0
                    })

                    if ($Columns3116.Count -lt 2) {
                        foreach ($Row3116 in $Rows3116) {
                            if (-not $Row3116.PSObject.Properties['Value']) {
                                $Row3116 | Add-Member -NotePropertyName 'Value' -NotePropertyValue '--' -Force
                            }
                        }
                        $Columns3116 = @($Columns3116 + 'Value')
                    }
                    $TableParams3116['Columns'] = [string[]]$Columns3116
                    if ($List3116) {
                        $TableParams3116['ColumnWidths'] = 40, 60
                    } else {
                        $ColumnCount3116 = @($Columns3116).Count
                        if ($ColumnCount3116 -ge 1) {
                            $Base3116 = [math]::Floor(100 / $ColumnCount3116)
                            $Widths3116 = @(for ($i3116 = 0; $i3116 -lt $ColumnCount3116; $i3116++) { $Base3116 })
                            $Remainder3116 = 100 - ($Base3116 * $ColumnCount3116)
                            for ($i3116 = 0; $i3116 -lt $Remainder3116; $i3116++) { $Widths3116[$i3116] += 1 }
                            $TableParams3116['ColumnWidths'] = [int[]]$Widths3116
                        }
                    }
                    if ($Report.ShowTableCaptions) {
                        $TableParams3116['Caption'] = "- $TableName3116"
                    }

                    if (-not $List3116 -and $TableChunkSize3116 -gt 0 -and $Rows3116.Count -gt $TableChunkSize3116) {
                        Paragraph "$TableName3116 contains $($Rows3116.Count) records. Rendering the table in chunks of $TableChunkSize3116 rows."
                        for ($Start3116 = 0; $Start3116 -lt $Rows3116.Count; $Start3116 += $TableChunkSize3116) {
                            $End3116 = [Math]::Min($Start3116 + $TableChunkSize3116 - 1, $Rows3116.Count - 1)
                            $ChunkRows3116 = @($Rows3116[$Start3116..$End3116])
                            $ChunkParams3116 = $TableParams3116.Clone()
                            $ChunkName3116 = "$TableName3116 (Rows $($Start3116 + 1)-$($End3116 + 1) of $($Rows3116.Count))"
                            $ChunkParams3116['Name'] = $ChunkName3116
                            if ($Report.ShowTableCaptions) {
                                $ChunkParams3116['Caption'] = "- $ChunkName3116"
                            }
                            $ChunkRows3116 | Table @ChunkParams3116
                        }
                    } else {
                        $Rows3116 | Table @TableParams3116
                    }
                }
            }
        }

        # Per-restore-point detail is rendered only when OperationsDetailMode is explicitly set to
        # 'Full'. By default the grouped summaries above are the right altitude for an as built report.
        if ((Get-AbrVbazOperationsDetailMode) -eq 'Full') {
            Section -Style Heading4 $LocalizedData.RestorePointDetails {
                if (@($script:AbrVbazInventory.VmRestorePoints).Count -gt 0) {
                    Section -Style NOTOCHeading5 'Virtual Machine Restore Points' {
                                                $TableName3895 = 'Virtual Machine Restore Points'
                        $Rows3895 = @((@($script:AbrVbazInventory.VmRestorePoints) | ForEach-Object { (& {
    param ($InputObject, [string] $WorkloadType)
    $null = $InputObject
    $Output = [ordered]@{}
    $AddValue = {
        param([string] $Label, [string[]] $Names, [string] $Type)
        $Value = Get-AbrVbazPropertyValue -InputObject $InputObject -Name $Names
        if (-not (Test-AbrVbazDisplayValue -Value $Value)) { return }
        if ($Type -eq 'DateTime') { $Output["$Label ($(Get-AbrVbazDateTimeZoneLabel -Name $Names[0] -Value $Value))"] = ConvertTo-AbrVbazDateTimeDisplayValue -InputObject $Value }
        elseif ($Type -eq 'Size') { $Output[$Label] = ConvertTo-AbrVbazByteSize -Value $Value }
        else { $Output[$Label] = ConvertTo-AbrVbazDisplayValue -InputObject $Value }
    }
    switch ($WorkloadType) {
        'VirtualMachine' { & $AddValue 'Virtual Machine' @('vmName', 'name') 'Default' }
        'SQL' { & $AddValue 'Database' @('databaseName', 'name') 'Default'; & $AddValue 'SQL Server' @('sqlServerName', 'serverName', 'sqlServer') 'Default' }
        'FileShare' { & $AddValue 'File Share' @('fileShareName', 'name') 'Default' }
        'CosmosDb' { & $AddValue 'Cosmos DB Account' @('accountName', 'cosmosDbAccountName', 'name') 'Default' }
        'VNet' { & $AddValue 'Virtual Network' @('virtualNetworkName', 'vnetName', 'name') 'Default' }
    }
    & $AddValue 'Policy' @('policyName', 'jobName') 'Default'
    & $AddValue 'Point In Time' @('pointInTime', 'creationTime', 'creationDate') 'DateTime'
    & $AddValue 'Repository' @('repositoryName', 'backupRepositoryName') 'Default'
    & $AddValue 'Backup Destination' @('backupDestination') 'Default'
    & $AddValue 'Region' @('regionName', 'region') 'Default'
    & $AddValue 'State' @('state', 'status') 'Default'
    & $AddValue 'Type' @('type') 'Default'
    & $AddValue 'GFS Flags' @('gfsFlags') 'Default'
    & $AddValue 'Size' @('backupSizeBytes', 'sizeInBytes', 'size') 'Size'
    [pscustomobject]$Output
} $_ VirtualMachine) }))
                        $Rows3895 = @($Rows3895 | Where-Object {
                            $MeaningfulValues3895 = @($_.PSObject.Properties | Where-Object {
                                $_.Name -notlike '*__Style' -and (Test-AbrVbazDisplayValue -Value $_.Value)
                            })
                            $MeaningfulValues3895.Count -gt 0
                        })
                        if (-not $Rows3895) {
                            Paragraph "No $TableName3895 data was returned by the appliance."
                        } else {
                            $List3895 = $false
                            if ($List3895 -and $Rows3895.Count -gt 1) {
                                $MergedRow3895 = [ordered]@{}
                                foreach ($Row3895 in $Rows3895) {
                                    foreach ($Property3895 in $Row3895.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                                        if ((Test-AbrVbazDisplayValue -Value $Property3895.Value) -and -not $MergedRow3895.Contains($Property3895.Name)) {
                                            $MergedRow3895[$Property3895.Name] = $Property3895.Value
                                            $StyleProperty3895 = $Row3895.PSObject.Properties["$($Property3895.Name)__Style"]
                                            if ($StyleProperty3895) {
                                                $MergedRow3895["$($Property3895.Name)__Style"] = $StyleProperty3895.Value
                                            }
                                        }
                                    }
                                }
                                $Rows3895 = @([pscustomobject]$MergedRow3895)
                            }

                            $MaxTableRows3895 = 0
                            if ($Options.PSObject.Properties['MaxTableRows'] -and $Options.MaxTableRows) {
                                $MaxTableRows3895 = [int]$Options.MaxTableRows
                            }
                            if ($MaxTableRows3895 -gt 0 -and $Rows3895.Count -gt $MaxTableRows3895) {
                                Paragraph "$TableName3895 contains $($Rows3895.Count) records. Showing the first $MaxTableRows3895 records returned by the appliance. Increase Options.MaxTableRows or set it to 0 for the full table."
                                $Rows3895 = @($Rows3895 | Select-Object -First $MaxTableRows3895)
                            }

                            $TableChunkSize3895 = 0
                            if ($Options.PSObject.Properties['TableChunkSize'] -and $Options.TableChunkSize) {
                                $TableChunkSize3895 = [int]$Options.TableChunkSize
                            }

                            $TableParams3895 = @{
                                Name = $TableName3895
                                List = [bool]$List3895
                            }
                            $ColumnNames3895 = [ordered]@{}
                            foreach ($Row3895 in $Rows3895) {
                                foreach ($Property3895 in $Row3895.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                                    if (-not $ColumnNames3895.Contains($Property3895.Name)) {
                                        $ColumnNames3895[$Property3895.Name] = $true
                                    }
                                }
                            }
                            $Columns3895 = @($ColumnNames3895.Keys)
                            $Columns3895 = @($Columns3895 | Where-Object {
                                $ColumnName3895 = $_
                                @($Rows3895 | Where-Object { Test-AbrVbazDisplayValue -Value $_.$ColumnName3895 }).Count -gt 0
                            })

                            if ($Columns3895.Count -lt 2) {
                                foreach ($Row3895 in $Rows3895) {
                                    if (-not $Row3895.PSObject.Properties['Value']) {
                                        $Row3895 | Add-Member -NotePropertyName 'Value' -NotePropertyValue '--' -Force
                                    }
                                }
                                $Columns3895 = @($Columns3895 + 'Value')
                            }
                            $TableParams3895['Columns'] = [string[]]$Columns3895
                            if ($List3895) {
                                $TableParams3895['ColumnWidths'] = 40, 60
                            } else {
                                $ColumnCount3895 = @($Columns3895).Count
                                if ($ColumnCount3895 -ge 1) {
                                    $Base3895 = [math]::Floor(100 / $ColumnCount3895)
                                    $Widths3895 = @(for ($i3895 = 0; $i3895 -lt $ColumnCount3895; $i3895++) { $Base3895 })
                                    $Remainder3895 = 100 - ($Base3895 * $ColumnCount3895)
                                    for ($i3895 = 0; $i3895 -lt $Remainder3895; $i3895++) { $Widths3895[$i3895] += 1 }
                                    $TableParams3895['ColumnWidths'] = [int[]]$Widths3895
                                }
                            }
                            if ($Report.ShowTableCaptions) {
                                $TableParams3895['Caption'] = "- $TableName3895"
                            }

                            if (-not $List3895 -and $TableChunkSize3895 -gt 0 -and $Rows3895.Count -gt $TableChunkSize3895) {
                                Paragraph "$TableName3895 contains $($Rows3895.Count) records. Rendering the table in chunks of $TableChunkSize3895 rows."
                                for ($Start3895 = 0; $Start3895 -lt $Rows3895.Count; $Start3895 += $TableChunkSize3895) {
                                    $End3895 = [Math]::Min($Start3895 + $TableChunkSize3895 - 1, $Rows3895.Count - 1)
                                    $ChunkRows3895 = @($Rows3895[$Start3895..$End3895])
                                    $ChunkParams3895 = $TableParams3895.Clone()
                                    $ChunkName3895 = "$TableName3895 (Rows $($Start3895 + 1)-$($End3895 + 1) of $($Rows3895.Count))"
                                    $ChunkParams3895['Name'] = $ChunkName3895
                                    if ($Report.ShowTableCaptions) {
                                        $ChunkParams3895['Caption'] = "- $ChunkName3895"
                                    }
                                    $ChunkRows3895 | Table @ChunkParams3895
                                }
                            } else {
                                $Rows3895 | Table @TableParams3895
                            }
                        }
                    }
                }
                if (@($script:AbrVbazInventory.SqlRestorePoints).Count -gt 0) {
                    Section -Style NOTOCHeading5 'SQL Restore Points' {
                                                $TableName4333 = 'SQL Restore Points'
                        $Rows4333 = @((@($script:AbrVbazInventory.SqlRestorePoints) | ForEach-Object { (& {
    param ($InputObject, [string] $WorkloadType)
    $null = $InputObject
    $Output = [ordered]@{}
    $AddValue = {
        param([string] $Label, [string[]] $Names, [string] $Type)
        $Value = Get-AbrVbazPropertyValue -InputObject $InputObject -Name $Names
        if (-not (Test-AbrVbazDisplayValue -Value $Value)) { return }
        if ($Type -eq 'DateTime') { $Output["$Label ($(Get-AbrVbazDateTimeZoneLabel -Name $Names[0] -Value $Value))"] = ConvertTo-AbrVbazDateTimeDisplayValue -InputObject $Value }
        elseif ($Type -eq 'Size') { $Output[$Label] = ConvertTo-AbrVbazByteSize -Value $Value }
        else { $Output[$Label] = ConvertTo-AbrVbazDisplayValue -InputObject $Value }
    }
    switch ($WorkloadType) {
        'VirtualMachine' { & $AddValue 'Virtual Machine' @('vmName', 'name') 'Default' }
        'SQL' { & $AddValue 'Database' @('databaseName', 'name') 'Default'; & $AddValue 'SQL Server' @('sqlServerName', 'serverName', 'sqlServer') 'Default' }
        'FileShare' { & $AddValue 'File Share' @('fileShareName', 'name') 'Default' }
        'CosmosDb' { & $AddValue 'Cosmos DB Account' @('accountName', 'cosmosDbAccountName', 'name') 'Default' }
        'VNet' { & $AddValue 'Virtual Network' @('virtualNetworkName', 'vnetName', 'name') 'Default' }
    }
    & $AddValue 'Policy' @('policyName', 'jobName') 'Default'
    & $AddValue 'Point In Time' @('pointInTime', 'creationTime', 'creationDate') 'DateTime'
    & $AddValue 'Repository' @('repositoryName', 'backupRepositoryName') 'Default'
    & $AddValue 'Backup Destination' @('backupDestination') 'Default'
    & $AddValue 'Region' @('regionName', 'region') 'Default'
    & $AddValue 'State' @('state', 'status') 'Default'
    & $AddValue 'Type' @('type') 'Default'
    & $AddValue 'GFS Flags' @('gfsFlags') 'Default'
    & $AddValue 'Size' @('backupSizeBytes', 'sizeInBytes', 'size') 'Size'
    [pscustomobject]$Output
} $_ SQL) }))
                        $Rows4333 = @($Rows4333 | Where-Object {
                            $MeaningfulValues4333 = @($_.PSObject.Properties | Where-Object {
                                $_.Name -notlike '*__Style' -and (Test-AbrVbazDisplayValue -Value $_.Value)
                            })
                            $MeaningfulValues4333.Count -gt 0
                        })
                        if (-not $Rows4333) {
                            Paragraph "No $TableName4333 data was returned by the appliance."
                        } else {
                            $List4333 = $false
                            if ($List4333 -and $Rows4333.Count -gt 1) {
                                $MergedRow4333 = [ordered]@{}
                                foreach ($Row4333 in $Rows4333) {
                                    foreach ($Property4333 in $Row4333.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                                        if ((Test-AbrVbazDisplayValue -Value $Property4333.Value) -and -not $MergedRow4333.Contains($Property4333.Name)) {
                                            $MergedRow4333[$Property4333.Name] = $Property4333.Value
                                            $StyleProperty4333 = $Row4333.PSObject.Properties["$($Property4333.Name)__Style"]
                                            if ($StyleProperty4333) {
                                                $MergedRow4333["$($Property4333.Name)__Style"] = $StyleProperty4333.Value
                                            }
                                        }
                                    }
                                }
                                $Rows4333 = @([pscustomobject]$MergedRow4333)
                            }

                            $MaxTableRows4333 = 0
                            if ($Options.PSObject.Properties['MaxTableRows'] -and $Options.MaxTableRows) {
                                $MaxTableRows4333 = [int]$Options.MaxTableRows
                            }
                            if ($MaxTableRows4333 -gt 0 -and $Rows4333.Count -gt $MaxTableRows4333) {
                                Paragraph "$TableName4333 contains $($Rows4333.Count) records. Showing the first $MaxTableRows4333 records returned by the appliance. Increase Options.MaxTableRows or set it to 0 for the full table."
                                $Rows4333 = @($Rows4333 | Select-Object -First $MaxTableRows4333)
                            }

                            $TableChunkSize4333 = 0
                            if ($Options.PSObject.Properties['TableChunkSize'] -and $Options.TableChunkSize) {
                                $TableChunkSize4333 = [int]$Options.TableChunkSize
                            }

                            $TableParams4333 = @{
                                Name = $TableName4333
                                List = [bool]$List4333
                            }
                            $ColumnNames4333 = [ordered]@{}
                            foreach ($Row4333 in $Rows4333) {
                                foreach ($Property4333 in $Row4333.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                                    if (-not $ColumnNames4333.Contains($Property4333.Name)) {
                                        $ColumnNames4333[$Property4333.Name] = $true
                                    }
                                }
                            }
                            $Columns4333 = @($ColumnNames4333.Keys)
                            $Columns4333 = @($Columns4333 | Where-Object {
                                $ColumnName4333 = $_
                                @($Rows4333 | Where-Object { Test-AbrVbazDisplayValue -Value $_.$ColumnName4333 }).Count -gt 0
                            })

                            if ($Columns4333.Count -lt 2) {
                                foreach ($Row4333 in $Rows4333) {
                                    if (-not $Row4333.PSObject.Properties['Value']) {
                                        $Row4333 | Add-Member -NotePropertyName 'Value' -NotePropertyValue '--' -Force
                                    }
                                }
                                $Columns4333 = @($Columns4333 + 'Value')
                            }
                            $TableParams4333['Columns'] = [string[]]$Columns4333
                            if ($List4333) {
                                $TableParams4333['ColumnWidths'] = 40, 60
                            } else {
                                $ColumnCount4333 = @($Columns4333).Count
                                if ($ColumnCount4333 -ge 1) {
                                    $Base4333 = [math]::Floor(100 / $ColumnCount4333)
                                    $Widths4333 = @(for ($i4333 = 0; $i4333 -lt $ColumnCount4333; $i4333++) { $Base4333 })
                                    $Remainder4333 = 100 - ($Base4333 * $ColumnCount4333)
                                    for ($i4333 = 0; $i4333 -lt $Remainder4333; $i4333++) { $Widths4333[$i4333] += 1 }
                                    $TableParams4333['ColumnWidths'] = [int[]]$Widths4333
                                }
                            }
                            if ($Report.ShowTableCaptions) {
                                $TableParams4333['Caption'] = "- $TableName4333"
                            }

                            if (-not $List4333 -and $TableChunkSize4333 -gt 0 -and $Rows4333.Count -gt $TableChunkSize4333) {
                                Paragraph "$TableName4333 contains $($Rows4333.Count) records. Rendering the table in chunks of $TableChunkSize4333 rows."
                                for ($Start4333 = 0; $Start4333 -lt $Rows4333.Count; $Start4333 += $TableChunkSize4333) {
                                    $End4333 = [Math]::Min($Start4333 + $TableChunkSize4333 - 1, $Rows4333.Count - 1)
                                    $ChunkRows4333 = @($Rows4333[$Start4333..$End4333])
                                    $ChunkParams4333 = $TableParams4333.Clone()
                                    $ChunkName4333 = "$TableName4333 (Rows $($Start4333 + 1)-$($End4333 + 1) of $($Rows4333.Count))"
                                    $ChunkParams4333['Name'] = $ChunkName4333
                                    if ($Report.ShowTableCaptions) {
                                        $ChunkParams4333['Caption'] = "- $ChunkName4333"
                                    }
                                    $ChunkRows4333 | Table @ChunkParams4333
                                }
                            } else {
                                $Rows4333 | Table @TableParams4333
                            }
                        }
                    }
                }
                if (@($script:AbrVbazInventory.FileShareRestorePoints).Count -gt 0) {
                    Section -Style NOTOCHeading5 'File Share Restore Points' {
                                                $TableName4762 = 'File Share Restore Points'
                        $Rows4762 = @((@($script:AbrVbazInventory.FileShareRestorePoints) | ForEach-Object { (& {
    param ($InputObject, [string] $WorkloadType)
    $null = $InputObject
    $Output = [ordered]@{}
    $AddValue = {
        param([string] $Label, [string[]] $Names, [string] $Type)
        $Value = Get-AbrVbazPropertyValue -InputObject $InputObject -Name $Names
        if (-not (Test-AbrVbazDisplayValue -Value $Value)) { return }
        if ($Type -eq 'DateTime') { $Output["$Label ($(Get-AbrVbazDateTimeZoneLabel -Name $Names[0] -Value $Value))"] = ConvertTo-AbrVbazDateTimeDisplayValue -InputObject $Value }
        elseif ($Type -eq 'Size') { $Output[$Label] = ConvertTo-AbrVbazByteSize -Value $Value }
        else { $Output[$Label] = ConvertTo-AbrVbazDisplayValue -InputObject $Value }
    }
    switch ($WorkloadType) {
        'VirtualMachine' { & $AddValue 'Virtual Machine' @('vmName', 'name') 'Default' }
        'SQL' { & $AddValue 'Database' @('databaseName', 'name') 'Default'; & $AddValue 'SQL Server' @('sqlServerName', 'serverName', 'sqlServer') 'Default' }
        'FileShare' { & $AddValue 'File Share' @('fileShareName', 'name') 'Default' }
        'CosmosDb' { & $AddValue 'Cosmos DB Account' @('accountName', 'cosmosDbAccountName', 'name') 'Default' }
        'VNet' { & $AddValue 'Virtual Network' @('virtualNetworkName', 'vnetName', 'name') 'Default' }
    }
    & $AddValue 'Policy' @('policyName', 'jobName') 'Default'
    & $AddValue 'Point In Time' @('pointInTime', 'creationTime', 'creationDate') 'DateTime'
    & $AddValue 'Repository' @('repositoryName', 'backupRepositoryName') 'Default'
    & $AddValue 'Backup Destination' @('backupDestination') 'Default'
    & $AddValue 'Region' @('regionName', 'region') 'Default'
    & $AddValue 'State' @('state', 'status') 'Default'
    & $AddValue 'Type' @('type') 'Default'
    & $AddValue 'GFS Flags' @('gfsFlags') 'Default'
    & $AddValue 'Size' @('backupSizeBytes', 'sizeInBytes', 'size') 'Size'
    [pscustomobject]$Output
} $_ FileShare) }))
                        $Rows4762 = @($Rows4762 | Where-Object {
                            $MeaningfulValues4762 = @($_.PSObject.Properties | Where-Object {
                                $_.Name -notlike '*__Style' -and (Test-AbrVbazDisplayValue -Value $_.Value)
                            })
                            $MeaningfulValues4762.Count -gt 0
                        })
                        if (-not $Rows4762) {
                            Paragraph "No $TableName4762 data was returned by the appliance."
                        } else {
                            $List4762 = $false
                            if ($List4762 -and $Rows4762.Count -gt 1) {
                                $MergedRow4762 = [ordered]@{}
                                foreach ($Row4762 in $Rows4762) {
                                    foreach ($Property4762 in $Row4762.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                                        if ((Test-AbrVbazDisplayValue -Value $Property4762.Value) -and -not $MergedRow4762.Contains($Property4762.Name)) {
                                            $MergedRow4762[$Property4762.Name] = $Property4762.Value
                                            $StyleProperty4762 = $Row4762.PSObject.Properties["$($Property4762.Name)__Style"]
                                            if ($StyleProperty4762) {
                                                $MergedRow4762["$($Property4762.Name)__Style"] = $StyleProperty4762.Value
                                            }
                                        }
                                    }
                                }
                                $Rows4762 = @([pscustomobject]$MergedRow4762)
                            }

                            $MaxTableRows4762 = 0
                            if ($Options.PSObject.Properties['MaxTableRows'] -and $Options.MaxTableRows) {
                                $MaxTableRows4762 = [int]$Options.MaxTableRows
                            }
                            if ($MaxTableRows4762 -gt 0 -and $Rows4762.Count -gt $MaxTableRows4762) {
                                Paragraph "$TableName4762 contains $($Rows4762.Count) records. Showing the first $MaxTableRows4762 records returned by the appliance. Increase Options.MaxTableRows or set it to 0 for the full table."
                                $Rows4762 = @($Rows4762 | Select-Object -First $MaxTableRows4762)
                            }

                            $TableChunkSize4762 = 0
                            if ($Options.PSObject.Properties['TableChunkSize'] -and $Options.TableChunkSize) {
                                $TableChunkSize4762 = [int]$Options.TableChunkSize
                            }

                            $TableParams4762 = @{
                                Name = $TableName4762
                                List = [bool]$List4762
                            }
                            $ColumnNames4762 = [ordered]@{}
                            foreach ($Row4762 in $Rows4762) {
                                foreach ($Property4762 in $Row4762.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                                    if (-not $ColumnNames4762.Contains($Property4762.Name)) {
                                        $ColumnNames4762[$Property4762.Name] = $true
                                    }
                                }
                            }
                            $Columns4762 = @($ColumnNames4762.Keys)
                            $Columns4762 = @($Columns4762 | Where-Object {
                                $ColumnName4762 = $_
                                @($Rows4762 | Where-Object { Test-AbrVbazDisplayValue -Value $_.$ColumnName4762 }).Count -gt 0
                            })

                            if ($Columns4762.Count -lt 2) {
                                foreach ($Row4762 in $Rows4762) {
                                    if (-not $Row4762.PSObject.Properties['Value']) {
                                        $Row4762 | Add-Member -NotePropertyName 'Value' -NotePropertyValue '--' -Force
                                    }
                                }
                                $Columns4762 = @($Columns4762 + 'Value')
                            }
                            $TableParams4762['Columns'] = [string[]]$Columns4762
                            if ($List4762) {
                                $TableParams4762['ColumnWidths'] = 40, 60
                            } else {
                                $ColumnCount4762 = @($Columns4762).Count
                                if ($ColumnCount4762 -ge 1) {
                                    $Base4762 = [math]::Floor(100 / $ColumnCount4762)
                                    $Widths4762 = @(for ($i4762 = 0; $i4762 -lt $ColumnCount4762; $i4762++) { $Base4762 })
                                    $Remainder4762 = 100 - ($Base4762 * $ColumnCount4762)
                                    for ($i4762 = 0; $i4762 -lt $Remainder4762; $i4762++) { $Widths4762[$i4762] += 1 }
                                    $TableParams4762['ColumnWidths'] = [int[]]$Widths4762
                                }
                            }
                            if ($Report.ShowTableCaptions) {
                                $TableParams4762['Caption'] = "- $TableName4762"
                            }

                            if (-not $List4762 -and $TableChunkSize4762 -gt 0 -and $Rows4762.Count -gt $TableChunkSize4762) {
                                Paragraph "$TableName4762 contains $($Rows4762.Count) records. Rendering the table in chunks of $TableChunkSize4762 rows."
                                for ($Start4762 = 0; $Start4762 -lt $Rows4762.Count; $Start4762 += $TableChunkSize4762) {
                                    $End4762 = [Math]::Min($Start4762 + $TableChunkSize4762 - 1, $Rows4762.Count - 1)
                                    $ChunkRows4762 = @($Rows4762[$Start4762..$End4762])
                                    $ChunkParams4762 = $TableParams4762.Clone()
                                    $ChunkName4762 = "$TableName4762 (Rows $($Start4762 + 1)-$($End4762 + 1) of $($Rows4762.Count))"
                                    $ChunkParams4762['Name'] = $ChunkName4762
                                    if ($Report.ShowTableCaptions) {
                                        $ChunkParams4762['Caption'] = "- $ChunkName4762"
                                    }
                                    $ChunkRows4762 | Table @ChunkParams4762
                                }
                            } else {
                                $Rows4762 | Table @TableParams4762
                            }
                        }
                    }
                }
                $CosmosRestorePoints = @($script:AbrVbazInventory.CosmosRepositoryRestorePoints + $script:AbrVbazInventory.CosmosContinuousRestorePoints)
                if ($CosmosRestorePoints.Count -gt 0) {
                    Section -Style NOTOCHeading5 'Cosmos DB Restore Points' {
                                                $TableName5333 = 'Cosmos DB Restore Points'
                        $Rows5333 = @(($CosmosRestorePoints | ForEach-Object { (& {
    param ($InputObject, [string] $WorkloadType)
    $null = $InputObject
    $Output = [ordered]@{}
    $AddValue = {
        param([string] $Label, [string[]] $Names, [string] $Type)
        $Value = Get-AbrVbazPropertyValue -InputObject $InputObject -Name $Names
        if (-not (Test-AbrVbazDisplayValue -Value $Value)) { return }
        if ($Type -eq 'DateTime') { $Output["$Label ($(Get-AbrVbazDateTimeZoneLabel -Name $Names[0] -Value $Value))"] = ConvertTo-AbrVbazDateTimeDisplayValue -InputObject $Value }
        elseif ($Type -eq 'Size') { $Output[$Label] = ConvertTo-AbrVbazByteSize -Value $Value }
        else { $Output[$Label] = ConvertTo-AbrVbazDisplayValue -InputObject $Value }
    }
    switch ($WorkloadType) {
        'VirtualMachine' { & $AddValue 'Virtual Machine' @('vmName', 'name') 'Default' }
        'SQL' { & $AddValue 'Database' @('databaseName', 'name') 'Default'; & $AddValue 'SQL Server' @('sqlServerName', 'serverName', 'sqlServer') 'Default' }
        'FileShare' { & $AddValue 'File Share' @('fileShareName', 'name') 'Default' }
        'CosmosDb' { & $AddValue 'Cosmos DB Account' @('accountName', 'cosmosDbAccountName', 'name') 'Default' }
        'VNet' { & $AddValue 'Virtual Network' @('virtualNetworkName', 'vnetName', 'name') 'Default' }
    }
    & $AddValue 'Policy' @('policyName', 'jobName') 'Default'
    & $AddValue 'Point In Time' @('pointInTime', 'creationTime', 'creationDate') 'DateTime'
    & $AddValue 'Repository' @('repositoryName', 'backupRepositoryName') 'Default'
    & $AddValue 'Backup Destination' @('backupDestination') 'Default'
    & $AddValue 'Region' @('regionName', 'region') 'Default'
    & $AddValue 'State' @('state', 'status') 'Default'
    & $AddValue 'Type' @('type') 'Default'
    & $AddValue 'GFS Flags' @('gfsFlags') 'Default'
    & $AddValue 'Size' @('backupSizeBytes', 'sizeInBytes', 'size') 'Size'
    [pscustomobject]$Output
} $_ CosmosDb) }))
                        $Rows5333 = @($Rows5333 | Where-Object {
                            $MeaningfulValues5333 = @($_.PSObject.Properties | Where-Object {
                                $_.Name -notlike '*__Style' -and (Test-AbrVbazDisplayValue -Value $_.Value)
                            })
                            $MeaningfulValues5333.Count -gt 0
                        })
                        if (-not $Rows5333) {
                            Paragraph "No $TableName5333 data was returned by the appliance."
                        } else {
                            $List5333 = $false
                            if ($List5333 -and $Rows5333.Count -gt 1) {
                                $MergedRow5333 = [ordered]@{}
                                foreach ($Row5333 in $Rows5333) {
                                    foreach ($Property5333 in $Row5333.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                                        if ((Test-AbrVbazDisplayValue -Value $Property5333.Value) -and -not $MergedRow5333.Contains($Property5333.Name)) {
                                            $MergedRow5333[$Property5333.Name] = $Property5333.Value
                                            $StyleProperty5333 = $Row5333.PSObject.Properties["$($Property5333.Name)__Style"]
                                            if ($StyleProperty5333) {
                                                $MergedRow5333["$($Property5333.Name)__Style"] = $StyleProperty5333.Value
                                            }
                                        }
                                    }
                                }
                                $Rows5333 = @([pscustomobject]$MergedRow5333)
                            }

                            $MaxTableRows5333 = 0
                            if ($Options.PSObject.Properties['MaxTableRows'] -and $Options.MaxTableRows) {
                                $MaxTableRows5333 = [int]$Options.MaxTableRows
                            }
                            if ($MaxTableRows5333 -gt 0 -and $Rows5333.Count -gt $MaxTableRows5333) {
                                Paragraph "$TableName5333 contains $($Rows5333.Count) records. Showing the first $MaxTableRows5333 records returned by the appliance. Increase Options.MaxTableRows or set it to 0 for the full table."
                                $Rows5333 = @($Rows5333 | Select-Object -First $MaxTableRows5333)
                            }

                            $TableChunkSize5333 = 0
                            if ($Options.PSObject.Properties['TableChunkSize'] -and $Options.TableChunkSize) {
                                $TableChunkSize5333 = [int]$Options.TableChunkSize
                            }

                            $TableParams5333 = @{
                                Name = $TableName5333
                                List = [bool]$List5333
                            }
                            $ColumnNames5333 = [ordered]@{}
                            foreach ($Row5333 in $Rows5333) {
                                foreach ($Property5333 in $Row5333.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                                    if (-not $ColumnNames5333.Contains($Property5333.Name)) {
                                        $ColumnNames5333[$Property5333.Name] = $true
                                    }
                                }
                            }
                            $Columns5333 = @($ColumnNames5333.Keys)
                            $Columns5333 = @($Columns5333 | Where-Object {
                                $ColumnName5333 = $_
                                @($Rows5333 | Where-Object { Test-AbrVbazDisplayValue -Value $_.$ColumnName5333 }).Count -gt 0
                            })

                            if ($Columns5333.Count -lt 2) {
                                foreach ($Row5333 in $Rows5333) {
                                    if (-not $Row5333.PSObject.Properties['Value']) {
                                        $Row5333 | Add-Member -NotePropertyName 'Value' -NotePropertyValue '--' -Force
                                    }
                                }
                                $Columns5333 = @($Columns5333 + 'Value')
                            }
                            $TableParams5333['Columns'] = [string[]]$Columns5333
                            if ($List5333) {
                                $TableParams5333['ColumnWidths'] = 40, 60
                            } else {
                                $ColumnCount5333 = @($Columns5333).Count
                                if ($ColumnCount5333 -ge 1) {
                                    $Base5333 = [math]::Floor(100 / $ColumnCount5333)
                                    $Widths5333 = @(for ($i5333 = 0; $i5333 -lt $ColumnCount5333; $i5333++) { $Base5333 })
                                    $Remainder5333 = 100 - ($Base5333 * $ColumnCount5333)
                                    for ($i5333 = 0; $i5333 -lt $Remainder5333; $i5333++) { $Widths5333[$i5333] += 1 }
                                    $TableParams5333['ColumnWidths'] = [int[]]$Widths5333
                                }
                            }
                            if ($Report.ShowTableCaptions) {
                                $TableParams5333['Caption'] = "- $TableName5333"
                            }

                            if (-not $List5333 -and $TableChunkSize5333 -gt 0 -and $Rows5333.Count -gt $TableChunkSize5333) {
                                Paragraph "$TableName5333 contains $($Rows5333.Count) records. Rendering the table in chunks of $TableChunkSize5333 rows."
                                for ($Start5333 = 0; $Start5333 -lt $Rows5333.Count; $Start5333 += $TableChunkSize5333) {
                                    $End5333 = [Math]::Min($Start5333 + $TableChunkSize5333 - 1, $Rows5333.Count - 1)
                                    $ChunkRows5333 = @($Rows5333[$Start5333..$End5333])
                                    $ChunkParams5333 = $TableParams5333.Clone()
                                    $ChunkName5333 = "$TableName5333 (Rows $($Start5333 + 1)-$($End5333 + 1) of $($Rows5333.Count))"
                                    $ChunkParams5333['Name'] = $ChunkName5333
                                    if ($Report.ShowTableCaptions) {
                                        $ChunkParams5333['Caption'] = "- $ChunkName5333"
                                    }
                                    $ChunkRows5333 | Table @ChunkParams5333
                                }
                            } else {
                                $Rows5333 | Table @TableParams5333
                            }
                        }
                    }
                }
                if (@($script:AbrVbazInventory.VnetRestorePoints).Count -gt 0) {
                    Section -Style NOTOCHeading5 'VNet Restore Points' {
                                                $TableName5738 = 'VNet Restore Points'
                        $Rows5738 = @((@($script:AbrVbazInventory.VnetRestorePoints) | ForEach-Object { (& {
    param ($InputObject, [string] $WorkloadType)
    $null = $InputObject
    $Output = [ordered]@{}
    $AddValue = {
        param([string] $Label, [string[]] $Names, [string] $Type)
        $Value = Get-AbrVbazPropertyValue -InputObject $InputObject -Name $Names
        if (-not (Test-AbrVbazDisplayValue -Value $Value)) { return }
        if ($Type -eq 'DateTime') { $Output["$Label ($(Get-AbrVbazDateTimeZoneLabel -Name $Names[0] -Value $Value))"] = ConvertTo-AbrVbazDateTimeDisplayValue -InputObject $Value }
        elseif ($Type -eq 'Size') { $Output[$Label] = ConvertTo-AbrVbazByteSize -Value $Value }
        else { $Output[$Label] = ConvertTo-AbrVbazDisplayValue -InputObject $Value }
    }
    switch ($WorkloadType) {
        'VirtualMachine' { & $AddValue 'Virtual Machine' @('vmName', 'name') 'Default' }
        'SQL' { & $AddValue 'Database' @('databaseName', 'name') 'Default'; & $AddValue 'SQL Server' @('sqlServerName', 'serverName', 'sqlServer') 'Default' }
        'FileShare' { & $AddValue 'File Share' @('fileShareName', 'name') 'Default' }
        'CosmosDb' { & $AddValue 'Cosmos DB Account' @('accountName', 'cosmosDbAccountName', 'name') 'Default' }
        'VNet' { & $AddValue 'Virtual Network' @('virtualNetworkName', 'vnetName', 'name') 'Default' }
    }
    & $AddValue 'Policy' @('policyName', 'jobName') 'Default'
    & $AddValue 'Point In Time' @('pointInTime', 'creationTime', 'creationDate') 'DateTime'
    & $AddValue 'Repository' @('repositoryName', 'backupRepositoryName') 'Default'
    & $AddValue 'Backup Destination' @('backupDestination') 'Default'
    & $AddValue 'Region' @('regionName', 'region') 'Default'
    & $AddValue 'State' @('state', 'status') 'Default'
    & $AddValue 'Type' @('type') 'Default'
    & $AddValue 'GFS Flags' @('gfsFlags') 'Default'
    & $AddValue 'Size' @('backupSizeBytes', 'sizeInBytes', 'size') 'Size'
    [pscustomobject]$Output
} $_ VNet) }))
                        $Rows5738 = @($Rows5738 | Where-Object {
                            $MeaningfulValues5738 = @($_.PSObject.Properties | Where-Object {
                                $_.Name -notlike '*__Style' -and (Test-AbrVbazDisplayValue -Value $_.Value)
                            })
                            $MeaningfulValues5738.Count -gt 0
                        })
                        if (-not $Rows5738) {
                            Paragraph "No $TableName5738 data was returned by the appliance."
                        } else {
                            $List5738 = $false
                            if ($List5738 -and $Rows5738.Count -gt 1) {
                                $MergedRow5738 = [ordered]@{}
                                foreach ($Row5738 in $Rows5738) {
                                    foreach ($Property5738 in $Row5738.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                                        if ((Test-AbrVbazDisplayValue -Value $Property5738.Value) -and -not $MergedRow5738.Contains($Property5738.Name)) {
                                            $MergedRow5738[$Property5738.Name] = $Property5738.Value
                                            $StyleProperty5738 = $Row5738.PSObject.Properties["$($Property5738.Name)__Style"]
                                            if ($StyleProperty5738) {
                                                $MergedRow5738["$($Property5738.Name)__Style"] = $StyleProperty5738.Value
                                            }
                                        }
                                    }
                                }
                                $Rows5738 = @([pscustomobject]$MergedRow5738)
                            }

                            $MaxTableRows5738 = 0
                            if ($Options.PSObject.Properties['MaxTableRows'] -and $Options.MaxTableRows) {
                                $MaxTableRows5738 = [int]$Options.MaxTableRows
                            }
                            if ($MaxTableRows5738 -gt 0 -and $Rows5738.Count -gt $MaxTableRows5738) {
                                Paragraph "$TableName5738 contains $($Rows5738.Count) records. Showing the first $MaxTableRows5738 records returned by the appliance. Increase Options.MaxTableRows or set it to 0 for the full table."
                                $Rows5738 = @($Rows5738 | Select-Object -First $MaxTableRows5738)
                            }

                            $TableChunkSize5738 = 0
                            if ($Options.PSObject.Properties['TableChunkSize'] -and $Options.TableChunkSize) {
                                $TableChunkSize5738 = [int]$Options.TableChunkSize
                            }

                            $TableParams5738 = @{
                                Name = $TableName5738
                                List = [bool]$List5738
                            }
                            $ColumnNames5738 = [ordered]@{}
                            foreach ($Row5738 in $Rows5738) {
                                foreach ($Property5738 in $Row5738.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                                    if (-not $ColumnNames5738.Contains($Property5738.Name)) {
                                        $ColumnNames5738[$Property5738.Name] = $true
                                    }
                                }
                            }
                            $Columns5738 = @($ColumnNames5738.Keys)
                            $Columns5738 = @($Columns5738 | Where-Object {
                                $ColumnName5738 = $_
                                @($Rows5738 | Where-Object { Test-AbrVbazDisplayValue -Value $_.$ColumnName5738 }).Count -gt 0
                            })

                            if ($Columns5738.Count -lt 2) {
                                foreach ($Row5738 in $Rows5738) {
                                    if (-not $Row5738.PSObject.Properties['Value']) {
                                        $Row5738 | Add-Member -NotePropertyName 'Value' -NotePropertyValue '--' -Force
                                    }
                                }
                                $Columns5738 = @($Columns5738 + 'Value')
                            }
                            $TableParams5738['Columns'] = [string[]]$Columns5738
                            if ($List5738) {
                                $TableParams5738['ColumnWidths'] = 40, 60
                            } else {
                                $ColumnCount5738 = @($Columns5738).Count
                                if ($ColumnCount5738 -ge 1) {
                                    $Base5738 = [math]::Floor(100 / $ColumnCount5738)
                                    $Widths5738 = @(for ($i5738 = 0; $i5738 -lt $ColumnCount5738; $i5738++) { $Base5738 })
                                    $Remainder5738 = 100 - ($Base5738 * $ColumnCount5738)
                                    for ($i5738 = 0; $i5738 -lt $Remainder5738; $i5738++) { $Widths5738[$i5738] += 1 }
                                    $TableParams5738['ColumnWidths'] = [int[]]$Widths5738
                                }
                            }
                            if ($Report.ShowTableCaptions) {
                                $TableParams5738['Caption'] = "- $TableName5738"
                            }

                            if (-not $List5738 -and $TableChunkSize5738 -gt 0 -and $Rows5738.Count -gt $TableChunkSize5738) {
                                Paragraph "$TableName5738 contains $($Rows5738.Count) records. Rendering the table in chunks of $TableChunkSize5738 rows."
                                for ($Start5738 = 0; $Start5738 -lt $Rows5738.Count; $Start5738 += $TableChunkSize5738) {
                                    $End5738 = [Math]::Min($Start5738 + $TableChunkSize5738 - 1, $Rows5738.Count - 1)
                                    $ChunkRows5738 = @($Rows5738[$Start5738..$End5738])
                                    $ChunkParams5738 = $TableParams5738.Clone()
                                    $ChunkName5738 = "$TableName5738 (Rows $($Start5738 + 1)-$($End5738 + 1) of $($Rows5738.Count))"
                                    $ChunkParams5738['Name'] = $ChunkName5738
                                    if ($Report.ShowTableCaptions) {
                                        $ChunkParams5738['Caption'] = "- $ChunkName5738"
                                    }
                                    $ChunkRows5738 | Table @ChunkParams5738
                                }
                            } else {
                                $Rows5738 | Table @TableParams5738
                            }
                        }
                    }
                }
            }
        }
    }
}
