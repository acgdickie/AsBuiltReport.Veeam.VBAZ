function Get-AbrVbazOverview {
    <#
    .SYNOPSIS
        Used by As Built Report to render the operational Overview sub-section for Veeam Backup for Microsoft Azure.
    .DESCRIPTION
        Documents the dashboard statistics, protected workloads, storage usage, top policies and bottlenecks using PScribo.
    .NOTES
        Version:        0.1.0
        Author:         AsBuiltReport Community
        Github:         AsBuiltReport
    .LINK
        https://github.com/AsBuiltReport/AsBuiltReport.Veeam.VBAZ
    #>
    [CmdletBinding()]
    param ()

    if ($InfoLevel.Operations.Overview -lt 1) {
        return
    }

    $LocalizedData = $reportTranslate.GetAbrVbazOverview

    Section -Style Heading3 $LocalizedData.Heading {
                $TableName745 = 'Overview Statistics'
        $Rows745 = @(((& {
    $Statistics = @($script:AbrVbazInventory.OverviewStatistics) | Select-Object -First 1
    if (-not $Statistics) { return @() }
    $Output = [ordered]@{}
    $Metrics = [ordered]@{
        'Snapshot Restore Points' = @{ Current = 'snapshotsCount'; Total = 'snapshotsTotalCount' }
        'Backup Restore Points' = @{ Current = 'backupsCount'; Total = 'backupsTotalCount' }
        'Archive Restore Points' = @{ Current = 'archivesCount'; Total = 'archivesTotalCount' }
    }
    foreach ($Label in $Metrics.Keys) {
        $Current = Get-AbrVbazPropertyValue -InputObject $Statistics -Name @($Metrics[$Label].Current)
        if (Test-AbrVbazDisplayValue -Value $Current) {
            $Output[$Label] = ConvertTo-AbrVbazDisplayValue -InputObject $Current
            $Total = Get-AbrVbazPropertyValue -InputObject $Statistics -Name @($Metrics[$Label].Total)
            if ((Test-AbrVbazDisplayValue -Value $Total) -and ([string]$Total -ne [string]$Current)) { $Output["$Label (Total)"] = ConvertTo-AbrVbazDisplayValue -InputObject $Total }
        }
    }
    foreach ($Property in $Statistics.PSObject.Properties) {
        if ($Property.Name -match '(?i)(count|usage|space|items|policies|sessions|repositories)' -and $Property.Name -notmatch '(?i)(snapshots|backups|archives)') {
            $Label = Format-AbrVbazPropertyLabel -Name $Property.Name
            if (-not $Output.Contains($Label) -and (Test-AbrVbazDisplayValue -Value $Property.Value)) { $Output[$Label] = ConvertTo-AbrVbazTableValue -PropertyName $Property.Name -Value $Property.Value }
        }
    }
    @([pscustomobject]$Output)
})))
        $Rows745 = @($Rows745 | Where-Object {
            $MeaningfulValues745 = @($_.PSObject.Properties | Where-Object {
                $_.Name -notlike '*__Style' -and (Test-AbrVbazDisplayValue -Value $_.Value)
            })
            $MeaningfulValues745.Count -gt 0
        })
        if (-not $Rows745) {
            Paragraph "No $TableName745 data was returned by the appliance."
        } else {
            $List745 = $true
            if ($List745 -and $Rows745.Count -gt 1) {
                $MergedRow745 = [ordered]@{}
                foreach ($Row745 in $Rows745) {
                    foreach ($Property745 in $Row745.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                        if ((Test-AbrVbazDisplayValue -Value $Property745.Value) -and -not $MergedRow745.Contains($Property745.Name)) {
                            $MergedRow745[$Property745.Name] = $Property745.Value
                            $StyleProperty745 = $Row745.PSObject.Properties["$($Property745.Name)__Style"]
                            if ($StyleProperty745) {
                                $MergedRow745["$($Property745.Name)__Style"] = $StyleProperty745.Value
                            }
                        }
                    }
                }
                $Rows745 = @([pscustomobject]$MergedRow745)
            }

            $MaxTableRows745 = 0
            if ($Options.PSObject.Properties['MaxTableRows'] -and $Options.MaxTableRows) {
                $MaxTableRows745 = [int]$Options.MaxTableRows
            }
            if ($MaxTableRows745 -gt 0 -and $Rows745.Count -gt $MaxTableRows745) {
                Paragraph "$TableName745 contains $($Rows745.Count) records. Showing the first $MaxTableRows745 records returned by the appliance. Increase Options.MaxTableRows or set it to 0 for the full table."
                $Rows745 = @($Rows745 | Select-Object -First $MaxTableRows745)
            }

            $TableChunkSize745 = 0
            if ($Options.PSObject.Properties['TableChunkSize'] -and $Options.TableChunkSize) {
                $TableChunkSize745 = [int]$Options.TableChunkSize
            }

            $TableParams745 = @{
                Name = $TableName745
                List = [bool]$List745
            }
            $ColumnNames745 = [ordered]@{}
            foreach ($Row745 in $Rows745) {
                foreach ($Property745 in $Row745.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                    if (-not $ColumnNames745.Contains($Property745.Name)) {
                        $ColumnNames745[$Property745.Name] = $true
                    }
                }
            }
            $Columns745 = @($ColumnNames745.Keys)
            $Columns745 = @($Columns745 | Where-Object {
                $ColumnName745 = $_
                @($Rows745 | Where-Object { Test-AbrVbazDisplayValue -Value $_.$ColumnName745 }).Count -gt 0
            })

            if ($Columns745.Count -lt 2) {
                foreach ($Row745 in $Rows745) {
                    if (-not $Row745.PSObject.Properties['Value']) {
                        $Row745 | Add-Member -NotePropertyName 'Value' -NotePropertyValue '--' -Force
                    }
                }
                $Columns745 = @($Columns745 + 'Value')
            }
            $TableParams745['Columns'] = [string[]]$Columns745
            if ($List745) {
                $TableParams745['ColumnWidths'] = 40, 60
            } else {
                $ColumnCount745 = @($Columns745).Count
                if ($ColumnCount745 -ge 1) {
                    $Base745 = [math]::Floor(100 / $ColumnCount745)
                    $Widths745 = @(for ($i745 = 0; $i745 -lt $ColumnCount745; $i745++) { $Base745 })
                    $Remainder745 = 100 - ($Base745 * $ColumnCount745)
                    for ($i745 = 0; $i745 -lt $Remainder745; $i745++) { $Widths745[$i745] += 1 }
                    $TableParams745['ColumnWidths'] = [int[]]$Widths745
                }
            }
            if ($Report.ShowTableCaptions) {
                $TableParams745['Caption'] = "- $TableName745"
            }

            if (-not $List745 -and $TableChunkSize745 -gt 0 -and $Rows745.Count -gt $TableChunkSize745) {
                Paragraph "$TableName745 contains $($Rows745.Count) records. Rendering the table in chunks of $TableChunkSize745 rows."
                for ($Start745 = 0; $Start745 -lt $Rows745.Count; $Start745 += $TableChunkSize745) {
                    $End745 = [Math]::Min($Start745 + $TableChunkSize745 - 1, $Rows745.Count - 1)
                    $ChunkRows745 = @($Rows745[$Start745..$End745])
                    $ChunkParams745 = $TableParams745.Clone()
                    $ChunkName745 = "$TableName745 (Rows $($Start745 + 1)-$($End745 + 1) of $($Rows745.Count))"
                    $ChunkParams745['Name'] = $ChunkName745
                    if ($Report.ShowTableCaptions) {
                        $ChunkParams745['Caption'] = "- $ChunkName745"
                    }
                    $ChunkRows745 | Table @ChunkParams745
                }
            } else {
                $Rows745 | Table @TableParams745
            }
        }
        if ($InfoLevel.Operations.Overview -ge 2) {
                        $TableName966 = 'Protected Workloads Overview'
            $Rows966 = @((@($script:AbrVbazInventory.OverviewProtectedWorkloads) | ForEach-Object { (& {
    param ($InputObject)

    $Output = [ordered]@{}
    foreach ($PropertyName in @('type', 'name', 'count', 'protected', 'unprotected')) {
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
            $Rows966 = @($Rows966 | Where-Object {
                $MeaningfulValues966 = @($_.PSObject.Properties | Where-Object {
                    $_.Name -notlike '*__Style' -and (Test-AbrVbazDisplayValue -Value $_.Value)
                })
                $MeaningfulValues966.Count -gt 0
            })
            if (-not $Rows966) {
                Paragraph "No $TableName966 data was returned by the appliance."
            } else {
                $List966 = $false
                if ($List966 -and $Rows966.Count -gt 1) {
                    $MergedRow966 = [ordered]@{}
                    foreach ($Row966 in $Rows966) {
                        foreach ($Property966 in $Row966.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                            if ((Test-AbrVbazDisplayValue -Value $Property966.Value) -and -not $MergedRow966.Contains($Property966.Name)) {
                                $MergedRow966[$Property966.Name] = $Property966.Value
                                $StyleProperty966 = $Row966.PSObject.Properties["$($Property966.Name)__Style"]
                                if ($StyleProperty966) {
                                    $MergedRow966["$($Property966.Name)__Style"] = $StyleProperty966.Value
                                }
                            }
                        }
                    }
                    $Rows966 = @([pscustomobject]$MergedRow966)
                }

                $MaxTableRows966 = 0
                if ($Options.PSObject.Properties['MaxTableRows'] -and $Options.MaxTableRows) {
                    $MaxTableRows966 = [int]$Options.MaxTableRows
                }
                if ($MaxTableRows966 -gt 0 -and $Rows966.Count -gt $MaxTableRows966) {
                    Paragraph "$TableName966 contains $($Rows966.Count) records. Showing the first $MaxTableRows966 records returned by the appliance. Increase Options.MaxTableRows or set it to 0 for the full table."
                    $Rows966 = @($Rows966 | Select-Object -First $MaxTableRows966)
                }

                $TableChunkSize966 = 0
                if ($Options.PSObject.Properties['TableChunkSize'] -and $Options.TableChunkSize) {
                    $TableChunkSize966 = [int]$Options.TableChunkSize
                }

                $TableParams966 = @{
                    Name = $TableName966
                    List = [bool]$List966
                }
                $ColumnNames966 = [ordered]@{}
                foreach ($Row966 in $Rows966) {
                    foreach ($Property966 in $Row966.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                        if (-not $ColumnNames966.Contains($Property966.Name)) {
                            $ColumnNames966[$Property966.Name] = $true
                        }
                    }
                }
                $Columns966 = @($ColumnNames966.Keys)
                $Columns966 = @($Columns966 | Where-Object {
                    $ColumnName966 = $_
                    @($Rows966 | Where-Object { Test-AbrVbazDisplayValue -Value $_.$ColumnName966 }).Count -gt 0
                })

                if ($Columns966.Count -lt 2) {
                    foreach ($Row966 in $Rows966) {
                        if (-not $Row966.PSObject.Properties['Value']) {
                            $Row966 | Add-Member -NotePropertyName 'Value' -NotePropertyValue '--' -Force
                        }
                    }
                    $Columns966 = @($Columns966 + 'Value')
                }
                $TableParams966['Columns'] = [string[]]$Columns966
                if ($List966) {
                    $TableParams966['ColumnWidths'] = 40, 60
                } else {
                    $ColumnCount966 = @($Columns966).Count
                    if ($ColumnCount966 -ge 1) {
                        $Base966 = [math]::Floor(100 / $ColumnCount966)
                        $Widths966 = @(for ($i966 = 0; $i966 -lt $ColumnCount966; $i966++) { $Base966 })
                        $Remainder966 = 100 - ($Base966 * $ColumnCount966)
                        for ($i966 = 0; $i966 -lt $Remainder966; $i966++) { $Widths966[$i966] += 1 }
                        $TableParams966['ColumnWidths'] = [int[]]$Widths966
                    }
                }
                if ($Report.ShowTableCaptions) {
                    $TableParams966['Caption'] = "- $TableName966"
                }

                if (-not $List966 -and $TableChunkSize966 -gt 0 -and $Rows966.Count -gt $TableChunkSize966) {
                    Paragraph "$TableName966 contains $($Rows966.Count) records. Rendering the table in chunks of $TableChunkSize966 rows."
                    for ($Start966 = 0; $Start966 -lt $Rows966.Count; $Start966 += $TableChunkSize966) {
                        $End966 = [Math]::Min($Start966 + $TableChunkSize966 - 1, $Rows966.Count - 1)
                        $ChunkRows966 = @($Rows966[$Start966..$End966])
                        $ChunkParams966 = $TableParams966.Clone()
                        $ChunkName966 = "$TableName966 (Rows $($Start966 + 1)-$($End966 + 1) of $($Rows966.Count))"
                        $ChunkParams966['Name'] = $ChunkName966
                        if ($Report.ShowTableCaptions) {
                            $ChunkParams966['Caption'] = "- $ChunkName966"
                        }
                        $ChunkRows966 | Table @ChunkParams966
                    }
                } else {
                    $Rows966 | Table @TableParams966
                }
            }
            Paragraph $LocalizedData.StorageUsageParagraph
                        $TableName1303 = 'Storage Usage Overview'
            $Rows1303 = @(((& {
    $Rows = @()
    foreach ($Item in @($script:AbrVbazInventory.OverviewStorageUsage)) {
        $MetricMap = [ordered]@{
            'Restore Point Count' = @{ Names = @('snapshotsCount', 'snapshotCount', 'restorePointsCount'); Type = 'Count'; Notes = 'Number of restore point records reported by the dashboard.' }
            'Total Usage' = @{ Names = @('totalUsage', 'totalUsedSpace', 'usedSpace'); Type = 'Capacity'; Notes = 'Total protected data stored across reported storage tiers.' }
            'Cool Tier Usage' = @{ Names = @('coolUsage', 'backupCount', 'backupUsage'); Type = 'Capacity'; Notes = 'Bytes stored in cool/backup tier storage.' }
            'Archive Tier Usage' = @{ Names = @('archiveUsage', 'archivesCount', 'archiveCount'); Type = 'Capacity'; Notes = 'Bytes stored in archive tier storage.' }
        }
        foreach ($MetricName in $MetricMap.Keys) {
            $Definition = $MetricMap[$MetricName]
            $Value = Get-AbrVbazPropertyValue -InputObject $Item -Name $Definition.Names
            if (-not (Test-AbrVbazDisplayValue -Value $Value)) { continue }
            $DisplayValue = if ($Definition.Type -eq 'Capacity') { ConvertTo-AbrVbazByteSize -Value $Value } else { ConvertTo-AbrVbazDisplayValue -InputObject $Value }
            $Rows += [pscustomobject][ordered]@{
                Metric = $MetricName
                Value = $DisplayValue
                'Raw Value' = ConvertTo-AbrVbazDisplayValue -InputObject $Value
                Type = $Definition.Type
                Notes = $Definition.Notes
            }
        }
    }
    $Rows
})))
            $Rows1303 = @($Rows1303 | Where-Object {
                $MeaningfulValues1303 = @($_.PSObject.Properties | Where-Object {
                    $_.Name -notlike '*__Style' -and (Test-AbrVbazDisplayValue -Value $_.Value)
                })
                $MeaningfulValues1303.Count -gt 0
            })
            if (-not $Rows1303) {
                Paragraph "No $TableName1303 data was returned by the appliance."
            } else {
                $List1303 = $false
                if ($List1303 -and $Rows1303.Count -gt 1) {
                    $MergedRow1303 = [ordered]@{}
                    foreach ($Row1303 in $Rows1303) {
                        foreach ($Property1303 in $Row1303.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                            if ((Test-AbrVbazDisplayValue -Value $Property1303.Value) -and -not $MergedRow1303.Contains($Property1303.Name)) {
                                $MergedRow1303[$Property1303.Name] = $Property1303.Value
                                $StyleProperty1303 = $Row1303.PSObject.Properties["$($Property1303.Name)__Style"]
                                if ($StyleProperty1303) {
                                    $MergedRow1303["$($Property1303.Name)__Style"] = $StyleProperty1303.Value
                                }
                            }
                        }
                    }
                    $Rows1303 = @([pscustomobject]$MergedRow1303)
                }

                $MaxTableRows1303 = 0
                if ($Options.PSObject.Properties['MaxTableRows'] -and $Options.MaxTableRows) {
                    $MaxTableRows1303 = [int]$Options.MaxTableRows
                }
                if ($MaxTableRows1303 -gt 0 -and $Rows1303.Count -gt $MaxTableRows1303) {
                    Paragraph "$TableName1303 contains $($Rows1303.Count) records. Showing the first $MaxTableRows1303 records returned by the appliance. Increase Options.MaxTableRows or set it to 0 for the full table."
                    $Rows1303 = @($Rows1303 | Select-Object -First $MaxTableRows1303)
                }

                $TableChunkSize1303 = 0
                if ($Options.PSObject.Properties['TableChunkSize'] -and $Options.TableChunkSize) {
                    $TableChunkSize1303 = [int]$Options.TableChunkSize
                }

                $TableParams1303 = @{
                    Name = $TableName1303
                    List = [bool]$List1303
                }
                $ColumnNames1303 = [ordered]@{}
                foreach ($Row1303 in $Rows1303) {
                    foreach ($Property1303 in $Row1303.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                        if (-not $ColumnNames1303.Contains($Property1303.Name)) {
                            $ColumnNames1303[$Property1303.Name] = $true
                        }
                    }
                }
                $Columns1303 = @($ColumnNames1303.Keys)
                $Columns1303 = @($Columns1303 | Where-Object {
                    $ColumnName1303 = $_
                    @($Rows1303 | Where-Object { Test-AbrVbazDisplayValue -Value $_.$ColumnName1303 }).Count -gt 0
                })

                if ($Columns1303.Count -lt 2) {
                    foreach ($Row1303 in $Rows1303) {
                        if (-not $Row1303.PSObject.Properties['Value']) {
                            $Row1303 | Add-Member -NotePropertyName 'Value' -NotePropertyValue '--' -Force
                        }
                    }
                    $Columns1303 = @($Columns1303 + 'Value')
                }
                $TableParams1303['Columns'] = [string[]]$Columns1303
                if ($List1303) {
                    $TableParams1303['ColumnWidths'] = 40, 60
                } else {
                    $ColumnCount1303 = @($Columns1303).Count
                    if ($ColumnCount1303 -ge 1) {
                        $Base1303 = [math]::Floor(100 / $ColumnCount1303)
                        $Widths1303 = @(for ($i1303 = 0; $i1303 -lt $ColumnCount1303; $i1303++) { $Base1303 })
                        $Remainder1303 = 100 - ($Base1303 * $ColumnCount1303)
                        for ($i1303 = 0; $i1303 -lt $Remainder1303; $i1303++) { $Widths1303[$i1303] += 1 }
                        $TableParams1303['ColumnWidths'] = [int[]]$Widths1303
                    }
                }
                if ($Report.ShowTableCaptions) {
                    $TableParams1303['Caption'] = "- $TableName1303"
                }

                if (-not $List1303 -and $TableChunkSize1303 -gt 0 -and $Rows1303.Count -gt $TableChunkSize1303) {
                    Paragraph "$TableName1303 contains $($Rows1303.Count) records. Rendering the table in chunks of $TableChunkSize1303 rows."
                    for ($Start1303 = 0; $Start1303 -lt $Rows1303.Count; $Start1303 += $TableChunkSize1303) {
                        $End1303 = [Math]::Min($Start1303 + $TableChunkSize1303 - 1, $Rows1303.Count - 1)
                        $ChunkRows1303 = @($Rows1303[$Start1303..$End1303])
                        $ChunkParams1303 = $TableParams1303.Clone()
                        $ChunkName1303 = "$TableName1303 (Rows $($Start1303 + 1)-$($End1303 + 1) of $($Rows1303.Count))"
                        $ChunkParams1303['Name'] = $ChunkName1303
                        if ($Report.ShowTableCaptions) {
                            $ChunkParams1303['Caption'] = "- $ChunkName1303"
                        }
                        $ChunkRows1303 | Table @ChunkParams1303
                    }
                } else {
                    $Rows1303 | Table @TableParams1303
                }
            }
                        $TableName1465 = 'Top Policies Duration'
            $Rows1465 = @((@($script:AbrVbazInventory.OverviewTopPoliciesDuration) | ForEach-Object { (& {
    param ($InputObject)

    $Output = [ordered]@{}
    foreach ($PropertyName in @('policyName', 'duration', 'lastRun', 'workloadType')) {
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
            $Rows1465 = @($Rows1465 | Where-Object {
                $MeaningfulValues1465 = @($_.PSObject.Properties | Where-Object {
                    $_.Name -notlike '*__Style' -and (Test-AbrVbazDisplayValue -Value $_.Value)
                })
                $MeaningfulValues1465.Count -gt 0
            })
            if (-not $Rows1465) {
                Paragraph "No $TableName1465 data was returned by the appliance."
            } else {
                $List1465 = $false
                if ($List1465 -and $Rows1465.Count -gt 1) {
                    $MergedRow1465 = [ordered]@{}
                    foreach ($Row1465 in $Rows1465) {
                        foreach ($Property1465 in $Row1465.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                            if ((Test-AbrVbazDisplayValue -Value $Property1465.Value) -and -not $MergedRow1465.Contains($Property1465.Name)) {
                                $MergedRow1465[$Property1465.Name] = $Property1465.Value
                                $StyleProperty1465 = $Row1465.PSObject.Properties["$($Property1465.Name)__Style"]
                                if ($StyleProperty1465) {
                                    $MergedRow1465["$($Property1465.Name)__Style"] = $StyleProperty1465.Value
                                }
                            }
                        }
                    }
                    $Rows1465 = @([pscustomobject]$MergedRow1465)
                }

                $MaxTableRows1465 = 0
                if ($Options.PSObject.Properties['MaxTableRows'] -and $Options.MaxTableRows) {
                    $MaxTableRows1465 = [int]$Options.MaxTableRows
                }
                if ($MaxTableRows1465 -gt 0 -and $Rows1465.Count -gt $MaxTableRows1465) {
                    Paragraph "$TableName1465 contains $($Rows1465.Count) records. Showing the first $MaxTableRows1465 records returned by the appliance. Increase Options.MaxTableRows or set it to 0 for the full table."
                    $Rows1465 = @($Rows1465 | Select-Object -First $MaxTableRows1465)
                }

                $TableChunkSize1465 = 0
                if ($Options.PSObject.Properties['TableChunkSize'] -and $Options.TableChunkSize) {
                    $TableChunkSize1465 = [int]$Options.TableChunkSize
                }

                $TableParams1465 = @{
                    Name = $TableName1465
                    List = [bool]$List1465
                }
                $ColumnNames1465 = [ordered]@{}
                foreach ($Row1465 in $Rows1465) {
                    foreach ($Property1465 in $Row1465.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                        if (-not $ColumnNames1465.Contains($Property1465.Name)) {
                            $ColumnNames1465[$Property1465.Name] = $true
                        }
                    }
                }
                $Columns1465 = @($ColumnNames1465.Keys)
                $Columns1465 = @($Columns1465 | Where-Object {
                    $ColumnName1465 = $_
                    @($Rows1465 | Where-Object { Test-AbrVbazDisplayValue -Value $_.$ColumnName1465 }).Count -gt 0
                })

                if ($Columns1465.Count -lt 2) {
                    foreach ($Row1465 in $Rows1465) {
                        if (-not $Row1465.PSObject.Properties['Value']) {
                            $Row1465 | Add-Member -NotePropertyName 'Value' -NotePropertyValue '--' -Force
                        }
                    }
                    $Columns1465 = @($Columns1465 + 'Value')
                }
                $TableParams1465['Columns'] = [string[]]$Columns1465
                if ($List1465) {
                    $TableParams1465['ColumnWidths'] = 40, 60
                } else {
                    $ColumnCount1465 = @($Columns1465).Count
                    if ($ColumnCount1465 -ge 1) {
                        $Base1465 = [math]::Floor(100 / $ColumnCount1465)
                        $Widths1465 = @(for ($i1465 = 0; $i1465 -lt $ColumnCount1465; $i1465++) { $Base1465 })
                        $Remainder1465 = 100 - ($Base1465 * $ColumnCount1465)
                        for ($i1465 = 0; $i1465 -lt $Remainder1465; $i1465++) { $Widths1465[$i1465] += 1 }
                        $TableParams1465['ColumnWidths'] = [int[]]$Widths1465
                    }
                }
                if ($Report.ShowTableCaptions) {
                    $TableParams1465['Caption'] = "- $TableName1465"
                }

                if (-not $List1465 -and $TableChunkSize1465 -gt 0 -and $Rows1465.Count -gt $TableChunkSize1465) {
                    Paragraph "$TableName1465 contains $($Rows1465.Count) records. Rendering the table in chunks of $TableChunkSize1465 rows."
                    for ($Start1465 = 0; $Start1465 -lt $Rows1465.Count; $Start1465 += $TableChunkSize1465) {
                        $End1465 = [Math]::Min($Start1465 + $TableChunkSize1465 - 1, $Rows1465.Count - 1)
                        $ChunkRows1465 = @($Rows1465[$Start1465..$End1465])
                        $ChunkParams1465 = $TableParams1465.Clone()
                        $ChunkName1465 = "$TableName1465 (Rows $($Start1465 + 1)-$($End1465 + 1) of $($Rows1465.Count))"
                        $ChunkParams1465['Name'] = $ChunkName1465
                        if ($Report.ShowTableCaptions) {
                            $ChunkParams1465['Caption'] = "- $ChunkName1465"
                        }
                        $ChunkRows1465 | Table @ChunkParams1465
                    }
                } else {
                    $Rows1465 | Table @TableParams1465
                }
            }
                        $TableName1737 = 'Bottlenecks Overview'
            $Rows1737 = @((@($script:AbrVbazInventory.OverviewBottlenecks) | ForEach-Object { (& {
    param ($InputObject)

    $Output = [ordered]@{}
    foreach ($PropertyName in @('name', 'type', 'count', 'duration', 'percentage')) {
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
            $Rows1737 = @($Rows1737 | Where-Object {
                $MeaningfulValues1737 = @($_.PSObject.Properties | Where-Object {
                    $_.Name -notlike '*__Style' -and (Test-AbrVbazDisplayValue -Value $_.Value)
                })
                $MeaningfulValues1737.Count -gt 0
            })
            if (-not $Rows1737) {
                Paragraph "No $TableName1737 data was returned by the appliance."
            } else {
                $List1737 = $false
                if ($List1737 -and $Rows1737.Count -gt 1) {
                    $MergedRow1737 = [ordered]@{}
                    foreach ($Row1737 in $Rows1737) {
                        foreach ($Property1737 in $Row1737.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                            if ((Test-AbrVbazDisplayValue -Value $Property1737.Value) -and -not $MergedRow1737.Contains($Property1737.Name)) {
                                $MergedRow1737[$Property1737.Name] = $Property1737.Value
                                $StyleProperty1737 = $Row1737.PSObject.Properties["$($Property1737.Name)__Style"]
                                if ($StyleProperty1737) {
                                    $MergedRow1737["$($Property1737.Name)__Style"] = $StyleProperty1737.Value
                                }
                            }
                        }
                    }
                    $Rows1737 = @([pscustomobject]$MergedRow1737)
                }

                $MaxTableRows1737 = 0
                if ($Options.PSObject.Properties['MaxTableRows'] -and $Options.MaxTableRows) {
                    $MaxTableRows1737 = [int]$Options.MaxTableRows
                }
                if ($MaxTableRows1737 -gt 0 -and $Rows1737.Count -gt $MaxTableRows1737) {
                    Paragraph "$TableName1737 contains $($Rows1737.Count) records. Showing the first $MaxTableRows1737 records returned by the appliance. Increase Options.MaxTableRows or set it to 0 for the full table."
                    $Rows1737 = @($Rows1737 | Select-Object -First $MaxTableRows1737)
                }

                $TableChunkSize1737 = 0
                if ($Options.PSObject.Properties['TableChunkSize'] -and $Options.TableChunkSize) {
                    $TableChunkSize1737 = [int]$Options.TableChunkSize
                }

                $TableParams1737 = @{
                    Name = $TableName1737
                    List = [bool]$List1737
                }
                $ColumnNames1737 = [ordered]@{}
                foreach ($Row1737 in $Rows1737) {
                    foreach ($Property1737 in $Row1737.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                        if (-not $ColumnNames1737.Contains($Property1737.Name)) {
                            $ColumnNames1737[$Property1737.Name] = $true
                        }
                    }
                }
                $Columns1737 = @($ColumnNames1737.Keys)
                $Columns1737 = @($Columns1737 | Where-Object {
                    $ColumnName1737 = $_
                    @($Rows1737 | Where-Object { Test-AbrVbazDisplayValue -Value $_.$ColumnName1737 }).Count -gt 0
                })

                if ($Columns1737.Count -lt 2) {
                    foreach ($Row1737 in $Rows1737) {
                        if (-not $Row1737.PSObject.Properties['Value']) {
                            $Row1737 | Add-Member -NotePropertyName 'Value' -NotePropertyValue '--' -Force
                        }
                    }
                    $Columns1737 = @($Columns1737 + 'Value')
                }
                $TableParams1737['Columns'] = [string[]]$Columns1737
                if ($List1737) {
                    $TableParams1737['ColumnWidths'] = 40, 60
                } else {
                    $ColumnCount1737 = @($Columns1737).Count
                    if ($ColumnCount1737 -ge 1) {
                        $Base1737 = [math]::Floor(100 / $ColumnCount1737)
                        $Widths1737 = @(for ($i1737 = 0; $i1737 -lt $ColumnCount1737; $i1737++) { $Base1737 })
                        $Remainder1737 = 100 - ($Base1737 * $ColumnCount1737)
                        for ($i1737 = 0; $i1737 -lt $Remainder1737; $i1737++) { $Widths1737[$i1737] += 1 }
                        $TableParams1737['ColumnWidths'] = [int[]]$Widths1737
                    }
                }
                if ($Report.ShowTableCaptions) {
                    $TableParams1737['Caption'] = "- $TableName1737"
                }

                if (-not $List1737 -and $TableChunkSize1737 -gt 0 -and $Rows1737.Count -gt $TableChunkSize1737) {
                    Paragraph "$TableName1737 contains $($Rows1737.Count) records. Rendering the table in chunks of $TableChunkSize1737 rows."
                    for ($Start1737 = 0; $Start1737 -lt $Rows1737.Count; $Start1737 += $TableChunkSize1737) {
                        $End1737 = [Math]::Min($Start1737 + $TableChunkSize1737 - 1, $Rows1737.Count - 1)
                        $ChunkRows1737 = @($Rows1737[$Start1737..$End1737])
                        $ChunkParams1737 = $TableParams1737.Clone()
                        $ChunkName1737 = "$TableName1737 (Rows $($Start1737 + 1)-$($End1737 + 1) of $($Rows1737.Count))"
                        $ChunkParams1737['Name'] = $ChunkName1737
                        if ($Report.ShowTableCaptions) {
                            $ChunkParams1737['Caption'] = "- $ChunkName1737"
                        }
                        $ChunkRows1737 | Table @ChunkParams1737
                    }
                } else {
                    $Rows1737 | Table @TableParams1737
                }
            }
        }
    }
}
