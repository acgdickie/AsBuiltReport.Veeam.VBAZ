function Get-AbrVbazProtectedItem {
    <#
    .SYNOPSIS
        Used by As Built Report to render the Protected Items sub-section for Veeam Backup for Microsoft Azure.
    .DESCRIPTION
        Documents the protected workloads (VMs, SQL databases, file shares, Cosmos DB and virtual networks) using PScribo.
    .NOTES
        Version:        0.1.0
        Author:         AsBuiltReport Community
        Github:         AsBuiltReport
    .LINK
        https://github.com/AsBuiltReport/AsBuiltReport.Veeam.VBAZ
    #>
    [CmdletBinding()]
    param ()

    if ($InfoLevel.Protection.ProtectedItems -lt 1) {
        return
    }

    $LocalizedData = $reportTranslate.GetAbrVbazProtectedItem

    Section -Style Heading3 $LocalizedData.Heading {
        $ProtectedSummary = @(
            [pscustomobject][ordered]@{ Name = 'Virtual Machines'; Total = @($script:AbrVbazInventory.ProtectedVirtualMachines).Count }
            [pscustomobject][ordered]@{ Name = 'SQL Databases'; Total = @($script:AbrVbazInventory.ProtectedDatabases).Count }
            [pscustomobject][ordered]@{ Name = 'File Shares'; Total = @($script:AbrVbazInventory.ProtectedFileShares).Count }
            [pscustomobject][ordered]@{ Name = 'Cosmos DB Accounts'; Total = @($script:AbrVbazInventory.ProtectedCosmosDbAccounts).Count }
            [pscustomobject][ordered]@{ Name = 'Virtual Networks'; Total = @($script:AbrVbazInventory.ProtectedVnet).Count }
        )
                $TableName1354 = 'Protected Workload Summary'
        $Rows1354 = @($ProtectedSummary)
        $Rows1354 = @($Rows1354 | Where-Object {
            $MeaningfulValues1354 = @($_.PSObject.Properties | Where-Object {
                $_.Name -notlike '*__Style' -and (Test-AbrVbazDisplayValue -Value $_.Value)
            })
            $MeaningfulValues1354.Count -gt 0
        })
        if (-not $Rows1354) {
            Paragraph "No $TableName1354 data was returned by the appliance."
        } else {
            $List1354 = $false
            if ($List1354 -and $Rows1354.Count -gt 1) {
                $MergedRow1354 = [ordered]@{}
                foreach ($Row1354 in $Rows1354) {
                    foreach ($Property1354 in $Row1354.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                        if ((Test-AbrVbazDisplayValue -Value $Property1354.Value) -and -not $MergedRow1354.Contains($Property1354.Name)) {
                            $MergedRow1354[$Property1354.Name] = $Property1354.Value
                            $StyleProperty1354 = $Row1354.PSObject.Properties["$($Property1354.Name)__Style"]
                            if ($StyleProperty1354) {
                                $MergedRow1354["$($Property1354.Name)__Style"] = $StyleProperty1354.Value
                            }
                        }
                    }
                }
                $Rows1354 = @([pscustomobject]$MergedRow1354)
            }

            $MaxTableRows1354 = 0
            if ($Options.PSObject.Properties['MaxTableRows'] -and $Options.MaxTableRows) {
                $MaxTableRows1354 = [int]$Options.MaxTableRows
            }
            if ($MaxTableRows1354 -gt 0 -and $Rows1354.Count -gt $MaxTableRows1354) {
                Paragraph "$TableName1354 contains $($Rows1354.Count) records. Showing the first $MaxTableRows1354 records returned by the appliance. Increase Options.MaxTableRows or set it to 0 for the full table."
                $Rows1354 = @($Rows1354 | Select-Object -First $MaxTableRows1354)
            }

            $TableChunkSize1354 = 0
            if ($Options.PSObject.Properties['TableChunkSize'] -and $Options.TableChunkSize) {
                $TableChunkSize1354 = [int]$Options.TableChunkSize
            }

            $TableParams1354 = @{
                Name = $TableName1354
                List = [bool]$List1354
            }
            $ColumnNames1354 = [ordered]@{}
            foreach ($Row1354 in $Rows1354) {
                foreach ($Property1354 in $Row1354.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                    if (-not $ColumnNames1354.Contains($Property1354.Name)) {
                        $ColumnNames1354[$Property1354.Name] = $true
                    }
                }
            }
            $Columns1354 = @($ColumnNames1354.Keys)
            $Columns1354 = @($Columns1354 | Where-Object {
                $ColumnName1354 = $_
                @($Rows1354 | Where-Object { Test-AbrVbazDisplayValue -Value $_.$ColumnName1354 }).Count -gt 0
            })

            if ($Columns1354.Count -lt 2) {
                foreach ($Row1354 in $Rows1354) {
                    if (-not $Row1354.PSObject.Properties['Value']) {
                        $Row1354 | Add-Member -NotePropertyName 'Value' -NotePropertyValue '--' -Force
                    }
                }
                $Columns1354 = @($Columns1354 + 'Value')
            }
            $TableParams1354['Columns'] = [string[]]$Columns1354
            if ($List1354) {
                $TableParams1354['ColumnWidths'] = 40, 60
            } else {
                $ColumnCount1354 = @($Columns1354).Count
                if ($ColumnCount1354 -ge 1) {
                    $Base1354 = [math]::Floor(100 / $ColumnCount1354)
                    $Widths1354 = @(for ($i1354 = 0; $i1354 -lt $ColumnCount1354; $i1354++) { $Base1354 })
                    $Remainder1354 = 100 - ($Base1354 * $ColumnCount1354)
                    for ($i1354 = 0; $i1354 -lt $Remainder1354; $i1354++) { $Widths1354[$i1354] += 1 }
                    $TableParams1354['ColumnWidths'] = [int[]]$Widths1354
                }
            }
            if ($Report.ShowTableCaptions) {
                $TableParams1354['Caption'] = "- $TableName1354"
            }

            if (-not $List1354 -and $TableChunkSize1354 -gt 0 -and $Rows1354.Count -gt $TableChunkSize1354) {
                Paragraph "$TableName1354 contains $($Rows1354.Count) records. Rendering the table in chunks of $TableChunkSize1354 rows."
                for ($Start1354 = 0; $Start1354 -lt $Rows1354.Count; $Start1354 += $TableChunkSize1354) {
                    $End1354 = [Math]::Min($Start1354 + $TableChunkSize1354 - 1, $Rows1354.Count - 1)
                    $ChunkRows1354 = @($Rows1354[$Start1354..$End1354])
                    $ChunkParams1354 = $TableParams1354.Clone()
                    $ChunkName1354 = "$TableName1354 (Rows $($Start1354 + 1)-$($End1354 + 1) of $($Rows1354.Count))"
                    $ChunkParams1354['Name'] = $ChunkName1354
                    if ($Report.ShowTableCaptions) {
                        $ChunkParams1354['Caption'] = "- $ChunkName1354"
                    }
                    $ChunkRows1354 | Table @ChunkParams1354
                }
            } else {
                $Rows1354 | Table @TableParams1354
            }
        }
        $Chart = New-AbrVbazCountChart -Title 'Protected Workloads' -CountObjects $ProtectedSummary
        if ($Chart) {
            Image -Text 'Protected Workload Chart' -Align Center -Percent 100 -Base64 $Chart
        }
        if ($InfoLevel.Protection.ProtectedItems -ge 2) {
                        $TableName1732 = 'Protected Virtual Machines'
            $Rows1732 = @((@($script:AbrVbazInventory.ProtectedVirtualMachines) | ForEach-Object { (& {
    param ($InputObject)

    $Output = [ordered]@{}
    foreach ($PropertyName in @('name', 'osType', 'regionName', 'subscription', 'resourceGroup', 'vmSize', 'totalSizeInGB', 'lastBackup')) {
        $Value = Get-AbrVbazPropertyValue -InputObject $InputObject -Name $PropertyName
        if (Test-AbrVbazDisplayValue -Value $Value) {
            $Output[(Format-AbrVbazTablePropertyLabel -PropertyName $PropertyName -Value $Value)] = ConvertTo-AbrVbazTableValue -PropertyName $PropertyName -Value $Value
        }
    }

    if ($Output.Count -lt 3 -and $InputObject) {
        $SkippedFallbackProperties = @('links', '_links', 'embedded', '_embedded', 'href', 'rel')
        foreach ($Property in $InputObject.PSObject.Properties | Where-Object { $_.Name -notin $SkippedFallbackProperties } | Select-Object -First 16) {
            $Label = Format-AbrVbazPropertyLabel -Name $Property.Name
            if (-not $Output.Contains($Label) -and (Test-AbrVbazDisplayValue -Value $Property.Value)) {
                $Output[(Format-AbrVbazTablePropertyLabel -PropertyName $Property.Name -Value $Property.Value)] = ConvertTo-AbrVbazTableValue -PropertyName $Property.Name -Value $Property.Value
            }
        }
    }

    [pscustomobject]$Output
} $_) }))
            $Rows1732 = @($Rows1732 | Where-Object {
                $MeaningfulValues1732 = @($_.PSObject.Properties | Where-Object {
                    $_.Name -notlike '*__Style' -and (Test-AbrVbazDisplayValue -Value $_.Value)
                })
                $MeaningfulValues1732.Count -gt 0
            })
            if (-not $Rows1732) {
                Paragraph "No $TableName1732 data was returned by the appliance."
            } else {
                $List1732 = $false
                if ($List1732 -and $Rows1732.Count -gt 1) {
                    $MergedRow1732 = [ordered]@{}
                    foreach ($Row1732 in $Rows1732) {
                        foreach ($Property1732 in $Row1732.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                            if ((Test-AbrVbazDisplayValue -Value $Property1732.Value) -and -not $MergedRow1732.Contains($Property1732.Name)) {
                                $MergedRow1732[$Property1732.Name] = $Property1732.Value
                                $StyleProperty1732 = $Row1732.PSObject.Properties["$($Property1732.Name)__Style"]
                                if ($StyleProperty1732) {
                                    $MergedRow1732["$($Property1732.Name)__Style"] = $StyleProperty1732.Value
                                }
                            }
                        }
                    }
                    $Rows1732 = @([pscustomobject]$MergedRow1732)
                }

                $MaxTableRows1732 = 0
                if ($Options.PSObject.Properties['MaxTableRows'] -and $Options.MaxTableRows) {
                    $MaxTableRows1732 = [int]$Options.MaxTableRows
                }
                if ($MaxTableRows1732 -gt 0 -and $Rows1732.Count -gt $MaxTableRows1732) {
                    Paragraph "$TableName1732 contains $($Rows1732.Count) records. Showing the first $MaxTableRows1732 records returned by the appliance. Increase Options.MaxTableRows or set it to 0 for the full table."
                    $Rows1732 = @($Rows1732 | Select-Object -First $MaxTableRows1732)
                }

                $TableChunkSize1732 = 0
                if ($Options.PSObject.Properties['TableChunkSize'] -and $Options.TableChunkSize) {
                    $TableChunkSize1732 = [int]$Options.TableChunkSize
                }

                $TableParams1732 = @{
                    Name = $TableName1732
                    List = [bool]$List1732
                }
                $ColumnNames1732 = [ordered]@{}
                foreach ($Row1732 in $Rows1732) {
                    foreach ($Property1732 in $Row1732.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                        if (-not $ColumnNames1732.Contains($Property1732.Name)) {
                            $ColumnNames1732[$Property1732.Name] = $true
                        }
                    }
                }
                $Columns1732 = @($ColumnNames1732.Keys)
                $Columns1732 = @($Columns1732 | Where-Object {
                    $ColumnName1732 = $_
                    @($Rows1732 | Where-Object { Test-AbrVbazDisplayValue -Value $_.$ColumnName1732 }).Count -gt 0
                })

                if ($Columns1732.Count -lt 2) {
                    foreach ($Row1732 in $Rows1732) {
                        if (-not $Row1732.PSObject.Properties['Value']) {
                            $Row1732 | Add-Member -NotePropertyName 'Value' -NotePropertyValue '--' -Force
                        }
                    }
                    $Columns1732 = @($Columns1732 + 'Value')
                }
                $TableParams1732['Columns'] = [string[]]$Columns1732
                if ($List1732) {
                    $TableParams1732['ColumnWidths'] = 40, 60
                } else {
                    $ColumnCount1732 = @($Columns1732).Count
                    if ($ColumnCount1732 -ge 1) {
                        $Base1732 = [math]::Floor(100 / $ColumnCount1732)
                        $Widths1732 = @(for ($i1732 = 0; $i1732 -lt $ColumnCount1732; $i1732++) { $Base1732 })
                        $Remainder1732 = 100 - ($Base1732 * $ColumnCount1732)
                        for ($i1732 = 0; $i1732 -lt $Remainder1732; $i1732++) { $Widths1732[$i1732] += 1 }
                        $TableParams1732['ColumnWidths'] = [int[]]$Widths1732
                    }
                }
                if ($Report.ShowTableCaptions) {
                    $TableParams1732['Caption'] = "- $TableName1732"
                }

                if (-not $List1732 -and $TableChunkSize1732 -gt 0 -and $Rows1732.Count -gt $TableChunkSize1732) {
                    Paragraph "$TableName1732 contains $($Rows1732.Count) records. Rendering the table in chunks of $TableChunkSize1732 rows."
                    for ($Start1732 = 0; $Start1732 -lt $Rows1732.Count; $Start1732 += $TableChunkSize1732) {
                        $End1732 = [Math]::Min($Start1732 + $TableChunkSize1732 - 1, $Rows1732.Count - 1)
                        $ChunkRows1732 = @($Rows1732[$Start1732..$End1732])
                        $ChunkParams1732 = $TableParams1732.Clone()
                        $ChunkName1732 = "$TableName1732 (Rows $($Start1732 + 1)-$($End1732 + 1) of $($Rows1732.Count))"
                        $ChunkParams1732['Name'] = $ChunkName1732
                        if ($Report.ShowTableCaptions) {
                            $ChunkParams1732['Caption'] = "- $ChunkName1732"
                        }
                        $ChunkRows1732 | Table @ChunkParams1732
                    }
                } else {
                    $Rows1732 | Table @TableParams1732
                }
            }
                        $TableName2059 = 'Protected SQL Databases'
            $Rows2059 = @((@($script:AbrVbazInventory.ProtectedDatabases) | ForEach-Object { (& {
    param ($InputObject)

    $Output = [ordered]@{}
    foreach ($PropertyName in @('name', 'sqlServer', 'region', 'subscription', 'resourceGroup', 'sizeInMb', 'lastBackup')) {
        $Value = Get-AbrVbazPropertyValue -InputObject $InputObject -Name $PropertyName
        if (Test-AbrVbazDisplayValue -Value $Value) {
            $Output[(Format-AbrVbazTablePropertyLabel -PropertyName $PropertyName -Value $Value)] = ConvertTo-AbrVbazTableValue -PropertyName $PropertyName -Value $Value
        }
    }

    if ($Output.Count -lt 3 -and $InputObject) {
        $SkippedFallbackProperties = @('links', '_links', 'embedded', '_embedded', 'href', 'rel')
        foreach ($Property in $InputObject.PSObject.Properties | Where-Object { $_.Name -notin $SkippedFallbackProperties } | Select-Object -First 16) {
            $Label = Format-AbrVbazPropertyLabel -Name $Property.Name
            if (-not $Output.Contains($Label) -and (Test-AbrVbazDisplayValue -Value $Property.Value)) {
                $Output[(Format-AbrVbazTablePropertyLabel -PropertyName $Property.Name -Value $Property.Value)] = ConvertTo-AbrVbazTableValue -PropertyName $Property.Name -Value $Property.Value
            }
        }
    }

    [pscustomobject]$Output
} $_) }))
            $Rows2059 = @($Rows2059 | Where-Object {
                $MeaningfulValues2059 = @($_.PSObject.Properties | Where-Object {
                    $_.Name -notlike '*__Style' -and (Test-AbrVbazDisplayValue -Value $_.Value)
                })
                $MeaningfulValues2059.Count -gt 0
            })
            if (-not $Rows2059) {
                Paragraph "No $TableName2059 data was returned by the appliance."
            } else {
                $List2059 = $false
                if ($List2059 -and $Rows2059.Count -gt 1) {
                    $MergedRow2059 = [ordered]@{}
                    foreach ($Row2059 in $Rows2059) {
                        foreach ($Property2059 in $Row2059.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                            if ((Test-AbrVbazDisplayValue -Value $Property2059.Value) -and -not $MergedRow2059.Contains($Property2059.Name)) {
                                $MergedRow2059[$Property2059.Name] = $Property2059.Value
                                $StyleProperty2059 = $Row2059.PSObject.Properties["$($Property2059.Name)__Style"]
                                if ($StyleProperty2059) {
                                    $MergedRow2059["$($Property2059.Name)__Style"] = $StyleProperty2059.Value
                                }
                            }
                        }
                    }
                    $Rows2059 = @([pscustomobject]$MergedRow2059)
                }

                $MaxTableRows2059 = 0
                if ($Options.PSObject.Properties['MaxTableRows'] -and $Options.MaxTableRows) {
                    $MaxTableRows2059 = [int]$Options.MaxTableRows
                }
                if ($MaxTableRows2059 -gt 0 -and $Rows2059.Count -gt $MaxTableRows2059) {
                    Paragraph "$TableName2059 contains $($Rows2059.Count) records. Showing the first $MaxTableRows2059 records returned by the appliance. Increase Options.MaxTableRows or set it to 0 for the full table."
                    $Rows2059 = @($Rows2059 | Select-Object -First $MaxTableRows2059)
                }

                $TableChunkSize2059 = 0
                if ($Options.PSObject.Properties['TableChunkSize'] -and $Options.TableChunkSize) {
                    $TableChunkSize2059 = [int]$Options.TableChunkSize
                }

                $TableParams2059 = @{
                    Name = $TableName2059
                    List = [bool]$List2059
                }
                $ColumnNames2059 = [ordered]@{}
                foreach ($Row2059 in $Rows2059) {
                    foreach ($Property2059 in $Row2059.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                        if (-not $ColumnNames2059.Contains($Property2059.Name)) {
                            $ColumnNames2059[$Property2059.Name] = $true
                        }
                    }
                }
                $Columns2059 = @($ColumnNames2059.Keys)
                $Columns2059 = @($Columns2059 | Where-Object {
                    $ColumnName2059 = $_
                    @($Rows2059 | Where-Object { Test-AbrVbazDisplayValue -Value $_.$ColumnName2059 }).Count -gt 0
                })

                if ($Columns2059.Count -lt 2) {
                    foreach ($Row2059 in $Rows2059) {
                        if (-not $Row2059.PSObject.Properties['Value']) {
                            $Row2059 | Add-Member -NotePropertyName 'Value' -NotePropertyValue '--' -Force
                        }
                    }
                    $Columns2059 = @($Columns2059 + 'Value')
                }
                $TableParams2059['Columns'] = [string[]]$Columns2059
                if ($List2059) {
                    $TableParams2059['ColumnWidths'] = 40, 60
                } else {
                    $ColumnCount2059 = @($Columns2059).Count
                    if ($ColumnCount2059 -ge 1) {
                        $Base2059 = [math]::Floor(100 / $ColumnCount2059)
                        $Widths2059 = @(for ($i2059 = 0; $i2059 -lt $ColumnCount2059; $i2059++) { $Base2059 })
                        $Remainder2059 = 100 - ($Base2059 * $ColumnCount2059)
                        for ($i2059 = 0; $i2059 -lt $Remainder2059; $i2059++) { $Widths2059[$i2059] += 1 }
                        $TableParams2059['ColumnWidths'] = [int[]]$Widths2059
                    }
                }
                if ($Report.ShowTableCaptions) {
                    $TableParams2059['Caption'] = "- $TableName2059"
                }

                if (-not $List2059 -and $TableChunkSize2059 -gt 0 -and $Rows2059.Count -gt $TableChunkSize2059) {
                    Paragraph "$TableName2059 contains $($Rows2059.Count) records. Rendering the table in chunks of $TableChunkSize2059 rows."
                    for ($Start2059 = 0; $Start2059 -lt $Rows2059.Count; $Start2059 += $TableChunkSize2059) {
                        $End2059 = [Math]::Min($Start2059 + $TableChunkSize2059 - 1, $Rows2059.Count - 1)
                        $ChunkRows2059 = @($Rows2059[$Start2059..$End2059])
                        $ChunkParams2059 = $TableParams2059.Clone()
                        $ChunkName2059 = "$TableName2059 (Rows $($Start2059 + 1)-$($End2059 + 1) of $($Rows2059.Count))"
                        $ChunkParams2059['Name'] = $ChunkName2059
                        if ($Report.ShowTableCaptions) {
                            $ChunkParams2059['Caption'] = "- $ChunkName2059"
                        }
                        $ChunkRows2059 | Table @ChunkParams2059
                    }
                } else {
                    $Rows2059 | Table @TableParams2059
                }
            }
                        $TableName2361 = 'Protected File Shares'
            $Rows2361 = @((@($script:AbrVbazInventory.ProtectedFileShares) | ForEach-Object { (& {
    param ($InputObject)

    $Output = [ordered]@{}
    foreach ($PropertyName in @('name', 'storageAccount', 'region', 'subscription', 'resourceGroup', 'lastBackup')) {
        $Value = Get-AbrVbazPropertyValue -InputObject $InputObject -Name $PropertyName
        if (Test-AbrVbazDisplayValue -Value $Value) {
            $Output[(Format-AbrVbazTablePropertyLabel -PropertyName $PropertyName -Value $Value)] = ConvertTo-AbrVbazTableValue -PropertyName $PropertyName -Value $Value
        }
    }

    if ($Output.Count -lt 3 -and $InputObject) {
        $SkippedFallbackProperties = @('links', '_links', 'embedded', '_embedded', 'href', 'rel')
        foreach ($Property in $InputObject.PSObject.Properties | Where-Object { $_.Name -notin $SkippedFallbackProperties } | Select-Object -First 16) {
            $Label = Format-AbrVbazPropertyLabel -Name $Property.Name
            if (-not $Output.Contains($Label) -and (Test-AbrVbazDisplayValue -Value $Property.Value)) {
                $Output[(Format-AbrVbazTablePropertyLabel -PropertyName $Property.Name -Value $Property.Value)] = ConvertTo-AbrVbazTableValue -PropertyName $Property.Name -Value $Property.Value
            }
        }
    }

    [pscustomobject]$Output
} $_) }))
            $Rows2361 = @($Rows2361 | Where-Object {
                $MeaningfulValues2361 = @($_.PSObject.Properties | Where-Object {
                    $_.Name -notlike '*__Style' -and (Test-AbrVbazDisplayValue -Value $_.Value)
                })
                $MeaningfulValues2361.Count -gt 0
            })
            if (-not $Rows2361) {
                Paragraph "No $TableName2361 data was returned by the appliance."
            } else {
                $List2361 = $false
                if ($List2361 -and $Rows2361.Count -gt 1) {
                    $MergedRow2361 = [ordered]@{}
                    foreach ($Row2361 in $Rows2361) {
                        foreach ($Property2361 in $Row2361.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                            if ((Test-AbrVbazDisplayValue -Value $Property2361.Value) -and -not $MergedRow2361.Contains($Property2361.Name)) {
                                $MergedRow2361[$Property2361.Name] = $Property2361.Value
                                $StyleProperty2361 = $Row2361.PSObject.Properties["$($Property2361.Name)__Style"]
                                if ($StyleProperty2361) {
                                    $MergedRow2361["$($Property2361.Name)__Style"] = $StyleProperty2361.Value
                                }
                            }
                        }
                    }
                    $Rows2361 = @([pscustomobject]$MergedRow2361)
                }

                $MaxTableRows2361 = 0
                if ($Options.PSObject.Properties['MaxTableRows'] -and $Options.MaxTableRows) {
                    $MaxTableRows2361 = [int]$Options.MaxTableRows
                }
                if ($MaxTableRows2361 -gt 0 -and $Rows2361.Count -gt $MaxTableRows2361) {
                    Paragraph "$TableName2361 contains $($Rows2361.Count) records. Showing the first $MaxTableRows2361 records returned by the appliance. Increase Options.MaxTableRows or set it to 0 for the full table."
                    $Rows2361 = @($Rows2361 | Select-Object -First $MaxTableRows2361)
                }

                $TableChunkSize2361 = 0
                if ($Options.PSObject.Properties['TableChunkSize'] -and $Options.TableChunkSize) {
                    $TableChunkSize2361 = [int]$Options.TableChunkSize
                }

                $TableParams2361 = @{
                    Name = $TableName2361
                    List = [bool]$List2361
                }
                $ColumnNames2361 = [ordered]@{}
                foreach ($Row2361 in $Rows2361) {
                    foreach ($Property2361 in $Row2361.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                        if (-not $ColumnNames2361.Contains($Property2361.Name)) {
                            $ColumnNames2361[$Property2361.Name] = $true
                        }
                    }
                }
                $Columns2361 = @($ColumnNames2361.Keys)
                $Columns2361 = @($Columns2361 | Where-Object {
                    $ColumnName2361 = $_
                    @($Rows2361 | Where-Object { Test-AbrVbazDisplayValue -Value $_.$ColumnName2361 }).Count -gt 0
                })

                if ($Columns2361.Count -lt 2) {
                    foreach ($Row2361 in $Rows2361) {
                        if (-not $Row2361.PSObject.Properties['Value']) {
                            $Row2361 | Add-Member -NotePropertyName 'Value' -NotePropertyValue '--' -Force
                        }
                    }
                    $Columns2361 = @($Columns2361 + 'Value')
                }
                $TableParams2361['Columns'] = [string[]]$Columns2361
                if ($List2361) {
                    $TableParams2361['ColumnWidths'] = 40, 60
                } else {
                    $ColumnCount2361 = @($Columns2361).Count
                    if ($ColumnCount2361 -ge 1) {
                        $Base2361 = [math]::Floor(100 / $ColumnCount2361)
                        $Widths2361 = @(for ($i2361 = 0; $i2361 -lt $ColumnCount2361; $i2361++) { $Base2361 })
                        $Remainder2361 = 100 - ($Base2361 * $ColumnCount2361)
                        for ($i2361 = 0; $i2361 -lt $Remainder2361; $i2361++) { $Widths2361[$i2361] += 1 }
                        $TableParams2361['ColumnWidths'] = [int[]]$Widths2361
                    }
                }
                if ($Report.ShowTableCaptions) {
                    $TableParams2361['Caption'] = "- $TableName2361"
                }

                if (-not $List2361 -and $TableChunkSize2361 -gt 0 -and $Rows2361.Count -gt $TableChunkSize2361) {
                    Paragraph "$TableName2361 contains $($Rows2361.Count) records. Rendering the table in chunks of $TableChunkSize2361 rows."
                    for ($Start2361 = 0; $Start2361 -lt $Rows2361.Count; $Start2361 += $TableChunkSize2361) {
                        $End2361 = [Math]::Min($Start2361 + $TableChunkSize2361 - 1, $Rows2361.Count - 1)
                        $ChunkRows2361 = @($Rows2361[$Start2361..$End2361])
                        $ChunkParams2361 = $TableParams2361.Clone()
                        $ChunkName2361 = "$TableName2361 (Rows $($Start2361 + 1)-$($End2361 + 1) of $($Rows2361.Count))"
                        $ChunkParams2361['Name'] = $ChunkName2361
                        if ($Report.ShowTableCaptions) {
                            $ChunkParams2361['Caption'] = "- $ChunkName2361"
                        }
                        $ChunkRows2361 | Table @ChunkParams2361
                    }
                } else {
                    $Rows2361 | Table @TableParams2361
                }
            }
            if (@($script:AbrVbazInventory.ProtectedCosmosDbAccounts).Count -gt 0) {
                                $TableName2744 = 'Protected Cosmos DB Accounts'
                $Rows2744 = @((@($script:AbrVbazInventory.ProtectedCosmosDbAccounts) | ForEach-Object { (& {
    param ($InputObject)

    $Output = [ordered]@{}
    foreach ($PropertyName in @('name', 'region', 'subscription', 'resourceGroup', 'lastBackup')) {
        $Value = Get-AbrVbazPropertyValue -InputObject $InputObject -Name $PropertyName
        if (Test-AbrVbazDisplayValue -Value $Value) {
            $Output[(Format-AbrVbazTablePropertyLabel -PropertyName $PropertyName -Value $Value)] = ConvertTo-AbrVbazTableValue -PropertyName $PropertyName -Value $Value
        }
    }

    if ($Output.Count -lt 3 -and $InputObject) {
        $SkippedFallbackProperties = @('links', '_links', 'embedded', '_embedded', 'href', 'rel')
        foreach ($Property in $InputObject.PSObject.Properties | Where-Object { $_.Name -notin $SkippedFallbackProperties } | Select-Object -First 16) {
            $Label = Format-AbrVbazPropertyLabel -Name $Property.Name
            if (-not $Output.Contains($Label) -and (Test-AbrVbazDisplayValue -Value $Property.Value)) {
                $Output[(Format-AbrVbazTablePropertyLabel -PropertyName $Property.Name -Value $Property.Value)] = ConvertTo-AbrVbazTableValue -PropertyName $Property.Name -Value $Property.Value
            }
        }
    }

    [pscustomobject]$Output
} $_) }))
                $Rows2744 = @($Rows2744 | Where-Object {
                    $MeaningfulValues2744 = @($_.PSObject.Properties | Where-Object {
                        $_.Name -notlike '*__Style' -and (Test-AbrVbazDisplayValue -Value $_.Value)
                    })
                    $MeaningfulValues2744.Count -gt 0
                })
                if (-not $Rows2744) {
                    Paragraph "No $TableName2744 data was returned by the appliance."
                } else {
                    $List2744 = $false
                    if ($List2744 -and $Rows2744.Count -gt 1) {
                        $MergedRow2744 = [ordered]@{}
                        foreach ($Row2744 in $Rows2744) {
                            foreach ($Property2744 in $Row2744.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                                if ((Test-AbrVbazDisplayValue -Value $Property2744.Value) -and -not $MergedRow2744.Contains($Property2744.Name)) {
                                    $MergedRow2744[$Property2744.Name] = $Property2744.Value
                                    $StyleProperty2744 = $Row2744.PSObject.Properties["$($Property2744.Name)__Style"]
                                    if ($StyleProperty2744) {
                                        $MergedRow2744["$($Property2744.Name)__Style"] = $StyleProperty2744.Value
                                    }
                                }
                            }
                        }
                        $Rows2744 = @([pscustomobject]$MergedRow2744)
                    }

                    $MaxTableRows2744 = 0
                    if ($Options.PSObject.Properties['MaxTableRows'] -and $Options.MaxTableRows) {
                        $MaxTableRows2744 = [int]$Options.MaxTableRows
                    }
                    if ($MaxTableRows2744 -gt 0 -and $Rows2744.Count -gt $MaxTableRows2744) {
                        Paragraph "$TableName2744 contains $($Rows2744.Count) records. Showing the first $MaxTableRows2744 records returned by the appliance. Increase Options.MaxTableRows or set it to 0 for the full table."
                        $Rows2744 = @($Rows2744 | Select-Object -First $MaxTableRows2744)
                    }

                    $TableChunkSize2744 = 0
                    if ($Options.PSObject.Properties['TableChunkSize'] -and $Options.TableChunkSize) {
                        $TableChunkSize2744 = [int]$Options.TableChunkSize
                    }

                    $TableParams2744 = @{
                        Name = $TableName2744
                        List = [bool]$List2744
                    }
                    $ColumnNames2744 = [ordered]@{}
                    foreach ($Row2744 in $Rows2744) {
                        foreach ($Property2744 in $Row2744.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                            if (-not $ColumnNames2744.Contains($Property2744.Name)) {
                                $ColumnNames2744[$Property2744.Name] = $true
                            }
                        }
                    }
                    $Columns2744 = @($ColumnNames2744.Keys)
                    $Columns2744 = @($Columns2744 | Where-Object {
                        $ColumnName2744 = $_
                        @($Rows2744 | Where-Object { Test-AbrVbazDisplayValue -Value $_.$ColumnName2744 }).Count -gt 0
                    })

                    if ($Columns2744.Count -lt 2) {
                        foreach ($Row2744 in $Rows2744) {
                            if (-not $Row2744.PSObject.Properties['Value']) {
                                $Row2744 | Add-Member -NotePropertyName 'Value' -NotePropertyValue '--' -Force
                            }
                        }
                        $Columns2744 = @($Columns2744 + 'Value')
                    }
                    $TableParams2744['Columns'] = [string[]]$Columns2744
                    if ($List2744) {
                        $TableParams2744['ColumnWidths'] = 40, 60
                    } else {
                        $ColumnCount2744 = @($Columns2744).Count
                        if ($ColumnCount2744 -ge 1) {
                            $Base2744 = [math]::Floor(100 / $ColumnCount2744)
                            $Widths2744 = @(for ($i2744 = 0; $i2744 -lt $ColumnCount2744; $i2744++) { $Base2744 })
                            $Remainder2744 = 100 - ($Base2744 * $ColumnCount2744)
                            for ($i2744 = 0; $i2744 -lt $Remainder2744; $i2744++) { $Widths2744[$i2744] += 1 }
                            $TableParams2744['ColumnWidths'] = [int[]]$Widths2744
                        }
                    }
                    if ($Report.ShowTableCaptions) {
                        $TableParams2744['Caption'] = "- $TableName2744"
                    }

                    if (-not $List2744 -and $TableChunkSize2744 -gt 0 -and $Rows2744.Count -gt $TableChunkSize2744) {
                        Paragraph "$TableName2744 contains $($Rows2744.Count) records. Rendering the table in chunks of $TableChunkSize2744 rows."
                        for ($Start2744 = 0; $Start2744 -lt $Rows2744.Count; $Start2744 += $TableChunkSize2744) {
                            $End2744 = [Math]::Min($Start2744 + $TableChunkSize2744 - 1, $Rows2744.Count - 1)
                            $ChunkRows2744 = @($Rows2744[$Start2744..$End2744])
                            $ChunkParams2744 = $TableParams2744.Clone()
                            $ChunkName2744 = "$TableName2744 (Rows $($Start2744 + 1)-$($End2744 + 1) of $($Rows2744.Count))"
                            $ChunkParams2744['Name'] = $ChunkName2744
                            if ($Report.ShowTableCaptions) {
                                $ChunkParams2744['Caption'] = "- $ChunkName2744"
                            }
                            $ChunkRows2744 | Table @ChunkParams2744
                        }
                    } else {
                        $Rows2744 | Table @TableParams2744
                    }
                }
            }
            if (@($script:AbrVbazInventory.ProtectedVnet).Count -gt 0) {
                                $TableName3124 = 'Protected Virtual Networks'
                $Rows3124 = @((@($script:AbrVbazInventory.ProtectedVnet) | ForEach-Object {
                                    $LastBackup = Get-AbrVbazPropertyValue -InputObject $_ -Name @('lastBackup', 'lastBackupTime')
                                    $Row = [ordered]@{
                                        Name = ConvertTo-AbrVbazDisplayValue -InputObject (Get-AbrVbazPropertyValue -InputObject $_ -Name @('name', 'virtualNetworkName'))
                                        Subscription = ConvertTo-AbrVbazDisplayValue -InputObject (Resolve-AbrVbazSubscriptionName -SubscriptionId ([string](Get-AbrVbazPropertyValue -InputObject $_ -Name @('subscriptionName', 'subscriptionId'))))
                                        Region = ConvertTo-AbrVbazDisplayValue -InputObject (Get-AbrVbazPropertyValue -InputObject $_ -Name @('regionName', 'region'))
                                    }
                                    $Row["Last Backup Time ($(Get-AbrVbazDateTimeZoneLabel -Name 'lastBackup' -Value $LastBackup))"] = ConvertTo-AbrVbazDateTimeDisplayValue -InputObject $LastBackup
                                    [pscustomobject]$Row
                                }))
                $Rows3124 = @($Rows3124 | Where-Object {
                    $MeaningfulValues3124 = @($_.PSObject.Properties | Where-Object {
                        $_.Name -notlike '*__Style' -and (Test-AbrVbazDisplayValue -Value $_.Value)
                    })
                    $MeaningfulValues3124.Count -gt 0
                })
                if (-not $Rows3124) {
                    Paragraph "No $TableName3124 data was returned by the appliance."
                } else {
                    $List3124 = $false
                    if ($List3124 -and $Rows3124.Count -gt 1) {
                        $MergedRow3124 = [ordered]@{}
                        foreach ($Row3124 in $Rows3124) {
                            foreach ($Property3124 in $Row3124.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                                if ((Test-AbrVbazDisplayValue -Value $Property3124.Value) -and -not $MergedRow3124.Contains($Property3124.Name)) {
                                    $MergedRow3124[$Property3124.Name] = $Property3124.Value
                                    $StyleProperty3124 = $Row3124.PSObject.Properties["$($Property3124.Name)__Style"]
                                    if ($StyleProperty3124) {
                                        $MergedRow3124["$($Property3124.Name)__Style"] = $StyleProperty3124.Value
                                    }
                                }
                            }
                        }
                        $Rows3124 = @([pscustomobject]$MergedRow3124)
                    }

                    $MaxTableRows3124 = 0
                    if ($Options.PSObject.Properties['MaxTableRows'] -and $Options.MaxTableRows) {
                        $MaxTableRows3124 = [int]$Options.MaxTableRows
                    }
                    if ($MaxTableRows3124 -gt 0 -and $Rows3124.Count -gt $MaxTableRows3124) {
                        Paragraph "$TableName3124 contains $($Rows3124.Count) records. Showing the first $MaxTableRows3124 records returned by the appliance. Increase Options.MaxTableRows or set it to 0 for the full table."
                        $Rows3124 = @($Rows3124 | Select-Object -First $MaxTableRows3124)
                    }

                    $TableChunkSize3124 = 0
                    if ($Options.PSObject.Properties['TableChunkSize'] -and $Options.TableChunkSize) {
                        $TableChunkSize3124 = [int]$Options.TableChunkSize
                    }

                    $TableParams3124 = @{
                        Name = $TableName3124
                        List = [bool]$List3124
                    }
                    $ColumnNames3124 = [ordered]@{}
                    foreach ($Row3124 in $Rows3124) {
                        foreach ($Property3124 in $Row3124.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                            if (-not $ColumnNames3124.Contains($Property3124.Name)) {
                                $ColumnNames3124[$Property3124.Name] = $true
                            }
                        }
                    }
                    $Columns3124 = @($ColumnNames3124.Keys)
                    $Columns3124 = @($Columns3124 | Where-Object {
                        $ColumnName3124 = $_
                        @($Rows3124 | Where-Object { Test-AbrVbazDisplayValue -Value $_.$ColumnName3124 }).Count -gt 0
                    })

                    if ($Columns3124.Count -lt 2) {
                        foreach ($Row3124 in $Rows3124) {
                            if (-not $Row3124.PSObject.Properties['Value']) {
                                $Row3124 | Add-Member -NotePropertyName 'Value' -NotePropertyValue '--' -Force
                            }
                        }
                        $Columns3124 = @($Columns3124 + 'Value')
                    }
                    $TableParams3124['Columns'] = [string[]]$Columns3124
                    if ($List3124) {
                        $TableParams3124['ColumnWidths'] = 40, 60
                    } else {
                        $ColumnCount3124 = @($Columns3124).Count
                        if ($ColumnCount3124 -ge 1) {
                            $Base3124 = [math]::Floor(100 / $ColumnCount3124)
                            $Widths3124 = @(for ($i3124 = 0; $i3124 -lt $ColumnCount3124; $i3124++) { $Base3124 })
                            $Remainder3124 = 100 - ($Base3124 * $ColumnCount3124)
                            for ($i3124 = 0; $i3124 -lt $Remainder3124; $i3124++) { $Widths3124[$i3124] += 1 }
                            $TableParams3124['ColumnWidths'] = [int[]]$Widths3124
                        }
                    }
                    if ($Report.ShowTableCaptions) {
                        $TableParams3124['Caption'] = "- $TableName3124"
                    }

                    if (-not $List3124 -and $TableChunkSize3124 -gt 0 -and $Rows3124.Count -gt $TableChunkSize3124) {
                        Paragraph "$TableName3124 contains $($Rows3124.Count) records. Rendering the table in chunks of $TableChunkSize3124 rows."
                        for ($Start3124 = 0; $Start3124 -lt $Rows3124.Count; $Start3124 += $TableChunkSize3124) {
                            $End3124 = [Math]::Min($Start3124 + $TableChunkSize3124 - 1, $Rows3124.Count - 1)
                            $ChunkRows3124 = @($Rows3124[$Start3124..$End3124])
                            $ChunkParams3124 = $TableParams3124.Clone()
                            $ChunkName3124 = "$TableName3124 (Rows $($Start3124 + 1)-$($End3124 + 1) of $($Rows3124.Count))"
                            $ChunkParams3124['Name'] = $ChunkName3124
                            if ($Report.ShowTableCaptions) {
                                $ChunkParams3124['Caption'] = "- $ChunkName3124"
                            }
                            $ChunkRows3124 | Table @ChunkParams3124
                        }
                    } else {
                        $Rows3124 | Table @TableParams3124
                    }
                }
            }
        }
    }
}
