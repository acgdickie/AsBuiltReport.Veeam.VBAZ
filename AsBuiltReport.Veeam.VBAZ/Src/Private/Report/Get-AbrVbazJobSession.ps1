function Get-AbrVbazJobSession {
    <#
    .SYNOPSIS
        Used by As Built Report to render the Job Sessions sub-section for Veeam Backup for Microsoft Azure.
    .DESCRIPTION
        Documents the job session summaries and, when operational detail is enabled, the per-session run history using PScribo.
    .NOTES
        Version:        0.1.0
        Author:         AsBuiltReport Community
        Github:         AsBuiltReport
    .LINK
        https://github.com/AsBuiltReport/AsBuiltReport.Veeam.VBAZ
    #>
    [CmdletBinding()]
    param ()

    if ($InfoLevel.Operations.Sessions -lt 1) {
        return
    }

    $LocalizedData = $reportTranslate.GetAbrVbazJobSession

    Section -Style Heading3 $LocalizedData.Heading {
        $SessionItems = @($script:AbrVbazInventory.JobSessions)
        $Chart = New-AbrVbazStatusChart -Title 'Job Session Results' -Items $script:AbrVbazInventory.JobSessions
        if ($Chart) {
            Image -Text 'Job Session Result Chart' -Align Center -Percent 100 -Base64 $Chart
        }
                $TableName1047 = 'Job Session Summary by Status'
        $Rows1047 = @(((& {
    $Rows = foreach ($Item in @($SessionItems)) {
        $GroupValue = $null
        foreach ($PropertyName in @('lastStatus', 'status', 'state', 'result', 'lastResult')) {
            $GroupValue = Get-AbrVbazPropertyValue -InputObject $Item -Name $PropertyName
            if ($GroupValue) { break }
        }
        if (-not $GroupValue) { $GroupValue = Resolve-AbrVbazOperationalGroup -InputObject $Item }
        if (-not $GroupValue) { $GroupValue = 'Not exposed by API' }
        [pscustomobject][ordered]@{ Group = ConvertTo-AbrVbazDisplayValue -InputObject $GroupValue }
    }
    @($Rows | Group-Object -Property Group | Sort-Object -Property Name | ForEach-Object {
        $Output = [ordered]@{}
        $Output['Status'] = $_.Name
        $Output['Total'] = $_.Count
        [pscustomobject]$Output
    })
})))
        $Rows1047 = @($Rows1047 | Where-Object {
            $MeaningfulValues1047 = @($_.PSObject.Properties | Where-Object {
                $_.Name -notlike '*__Style' -and (Test-AbrVbazDisplayValue -Value $_.Value)
            })
            $MeaningfulValues1047.Count -gt 0
        })
        if (-not $Rows1047) {
            Paragraph "No $TableName1047 data was returned by the appliance."
        } else {
            $List1047 = $false
            if ($List1047 -and $Rows1047.Count -gt 1) {
                $MergedRow1047 = [ordered]@{}
                foreach ($Row1047 in $Rows1047) {
                    foreach ($Property1047 in $Row1047.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                        if ((Test-AbrVbazDisplayValue -Value $Property1047.Value) -and -not $MergedRow1047.Contains($Property1047.Name)) {
                            $MergedRow1047[$Property1047.Name] = $Property1047.Value
                            $StyleProperty1047 = $Row1047.PSObject.Properties["$($Property1047.Name)__Style"]
                            if ($StyleProperty1047) {
                                $MergedRow1047["$($Property1047.Name)__Style"] = $StyleProperty1047.Value
                            }
                        }
                    }
                }
                $Rows1047 = @([pscustomobject]$MergedRow1047)
            }

            $MaxTableRows1047 = 0
            if ($Options.PSObject.Properties['MaxTableRows'] -and $Options.MaxTableRows) {
                $MaxTableRows1047 = [int]$Options.MaxTableRows
            }
            if ($MaxTableRows1047 -gt 0 -and $Rows1047.Count -gt $MaxTableRows1047) {
                Paragraph "$TableName1047 contains $($Rows1047.Count) records. Showing the first $MaxTableRows1047 records returned by the appliance. Increase Options.MaxTableRows or set it to 0 for the full table."
                $Rows1047 = @($Rows1047 | Select-Object -First $MaxTableRows1047)
            }

            $TableChunkSize1047 = 0
            if ($Options.PSObject.Properties['TableChunkSize'] -and $Options.TableChunkSize) {
                $TableChunkSize1047 = [int]$Options.TableChunkSize
            }

            $TableParams1047 = @{
                Name = $TableName1047
                List = [bool]$List1047
            }
            $ColumnNames1047 = [ordered]@{}
            foreach ($Row1047 in $Rows1047) {
                foreach ($Property1047 in $Row1047.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                    if (-not $ColumnNames1047.Contains($Property1047.Name)) {
                        $ColumnNames1047[$Property1047.Name] = $true
                    }
                }
            }
            $Columns1047 = @($ColumnNames1047.Keys)
            $Columns1047 = @($Columns1047 | Where-Object {
                $ColumnName1047 = $_
                @($Rows1047 | Where-Object { Test-AbrVbazDisplayValue -Value $_.$ColumnName1047 }).Count -gt 0
            })

            if ($Columns1047.Count -lt 2) {
                foreach ($Row1047 in $Rows1047) {
                    if (-not $Row1047.PSObject.Properties['Value']) {
                        $Row1047 | Add-Member -NotePropertyName 'Value' -NotePropertyValue '--' -Force
                    }
                }
                $Columns1047 = @($Columns1047 + 'Value')
            }
            $TableParams1047['Columns'] = [string[]]$Columns1047
            if ($List1047) {
                $TableParams1047['ColumnWidths'] = 40, 60
            } else {
                $ColumnCount1047 = @($Columns1047).Count
                if ($ColumnCount1047 -ge 1) {
                    $Base1047 = [math]::Floor(100 / $ColumnCount1047)
                    $Widths1047 = @(for ($i1047 = 0; $i1047 -lt $ColumnCount1047; $i1047++) { $Base1047 })
                    $Remainder1047 = 100 - ($Base1047 * $ColumnCount1047)
                    for ($i1047 = 0; $i1047 -lt $Remainder1047; $i1047++) { $Widths1047[$i1047] += 1 }
                    $TableParams1047['ColumnWidths'] = [int[]]$Widths1047
                }
            }
            if ($Report.ShowTableCaptions) {
                $TableParams1047['Caption'] = "- $TableName1047"
            }

            if (-not $List1047 -and $TableChunkSize1047 -gt 0 -and $Rows1047.Count -gt $TableChunkSize1047) {
                Paragraph "$TableName1047 contains $($Rows1047.Count) records. Rendering the table in chunks of $TableChunkSize1047 rows."
                for ($Start1047 = 0; $Start1047 -lt $Rows1047.Count; $Start1047 += $TableChunkSize1047) {
                    $End1047 = [Math]::Min($Start1047 + $TableChunkSize1047 - 1, $Rows1047.Count - 1)
                    $ChunkRows1047 = @($Rows1047[$Start1047..$End1047])
                    $ChunkParams1047 = $TableParams1047.Clone()
                    $ChunkName1047 = "$TableName1047 (Rows $($Start1047 + 1)-$($End1047 + 1) of $($Rows1047.Count))"
                    $ChunkParams1047['Name'] = $ChunkName1047
                    if ($Report.ShowTableCaptions) {
                        $ChunkParams1047['Caption'] = "- $ChunkName1047"
                    }
                    $ChunkRows1047 | Table @ChunkParams1047
                }
            } else {
                $Rows1047 | Table @TableParams1047
            }
        }
        if ($InfoLevel.Operations.Sessions -ge 2) {
                        $TableName1315 = 'Job Session Summary by Type'
            $Rows1315 = @(((& {
    $Rows = foreach ($Item in @($SessionItems)) {
        $GroupValue = $null
        foreach ($PropertyName in @('type', 'sessionType', 'jobType')) {
            $GroupValue = Get-AbrVbazPropertyValue -InputObject $Item -Name $PropertyName
            if ($GroupValue) { break }
        }
        if (-not $GroupValue) { $GroupValue = Resolve-AbrVbazOperationalGroup -InputObject $Item }
        if (-not $GroupValue) { $GroupValue = 'Not exposed by API' }
        [pscustomobject][ordered]@{ Group = ConvertTo-AbrVbazDisplayValue -InputObject $GroupValue }
    }
    @($Rows | Group-Object -Property Group | Sort-Object -Property Name | ForEach-Object {
        $Output = [ordered]@{}
        $Output['Type'] = $_.Name
        $Output['Total'] = $_.Count
        [pscustomobject]$Output
    })
})))
            $Rows1315 = @($Rows1315 | Where-Object {
                $MeaningfulValues1315 = @($_.PSObject.Properties | Where-Object {
                    $_.Name -notlike '*__Style' -and (Test-AbrVbazDisplayValue -Value $_.Value)
                })
                $MeaningfulValues1315.Count -gt 0
            })
            if (-not $Rows1315) {
                Paragraph "No $TableName1315 data was returned by the appliance."
            } else {
                $List1315 = $false
                if ($List1315 -and $Rows1315.Count -gt 1) {
                    $MergedRow1315 = [ordered]@{}
                    foreach ($Row1315 in $Rows1315) {
                        foreach ($Property1315 in $Row1315.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                            if ((Test-AbrVbazDisplayValue -Value $Property1315.Value) -and -not $MergedRow1315.Contains($Property1315.Name)) {
                                $MergedRow1315[$Property1315.Name] = $Property1315.Value
                                $StyleProperty1315 = $Row1315.PSObject.Properties["$($Property1315.Name)__Style"]
                                if ($StyleProperty1315) {
                                    $MergedRow1315["$($Property1315.Name)__Style"] = $StyleProperty1315.Value
                                }
                            }
                        }
                    }
                    $Rows1315 = @([pscustomobject]$MergedRow1315)
                }

                $MaxTableRows1315 = 0
                if ($Options.PSObject.Properties['MaxTableRows'] -and $Options.MaxTableRows) {
                    $MaxTableRows1315 = [int]$Options.MaxTableRows
                }
                if ($MaxTableRows1315 -gt 0 -and $Rows1315.Count -gt $MaxTableRows1315) {
                    Paragraph "$TableName1315 contains $($Rows1315.Count) records. Showing the first $MaxTableRows1315 records returned by the appliance. Increase Options.MaxTableRows or set it to 0 for the full table."
                    $Rows1315 = @($Rows1315 | Select-Object -First $MaxTableRows1315)
                }

                $TableChunkSize1315 = 0
                if ($Options.PSObject.Properties['TableChunkSize'] -and $Options.TableChunkSize) {
                    $TableChunkSize1315 = [int]$Options.TableChunkSize
                }

                $TableParams1315 = @{
                    Name = $TableName1315
                    List = [bool]$List1315
                }
                $ColumnNames1315 = [ordered]@{}
                foreach ($Row1315 in $Rows1315) {
                    foreach ($Property1315 in $Row1315.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                        if (-not $ColumnNames1315.Contains($Property1315.Name)) {
                            $ColumnNames1315[$Property1315.Name] = $true
                        }
                    }
                }
                $Columns1315 = @($ColumnNames1315.Keys)
                $Columns1315 = @($Columns1315 | Where-Object {
                    $ColumnName1315 = $_
                    @($Rows1315 | Where-Object { Test-AbrVbazDisplayValue -Value $_.$ColumnName1315 }).Count -gt 0
                })

                if ($Columns1315.Count -lt 2) {
                    foreach ($Row1315 in $Rows1315) {
                        if (-not $Row1315.PSObject.Properties['Value']) {
                            $Row1315 | Add-Member -NotePropertyName 'Value' -NotePropertyValue '--' -Force
                        }
                    }
                    $Columns1315 = @($Columns1315 + 'Value')
                }
                $TableParams1315['Columns'] = [string[]]$Columns1315
                if ($List1315) {
                    $TableParams1315['ColumnWidths'] = 40, 60
                } else {
                    $ColumnCount1315 = @($Columns1315).Count
                    if ($ColumnCount1315 -ge 1) {
                        $Base1315 = [math]::Floor(100 / $ColumnCount1315)
                        $Widths1315 = @(for ($i1315 = 0; $i1315 -lt $ColumnCount1315; $i1315++) { $Base1315 })
                        $Remainder1315 = 100 - ($Base1315 * $ColumnCount1315)
                        for ($i1315 = 0; $i1315 -lt $Remainder1315; $i1315++) { $Widths1315[$i1315] += 1 }
                        $TableParams1315['ColumnWidths'] = [int[]]$Widths1315
                    }
                }
                if ($Report.ShowTableCaptions) {
                    $TableParams1315['Caption'] = "- $TableName1315"
                }

                if (-not $List1315 -and $TableChunkSize1315 -gt 0 -and $Rows1315.Count -gt $TableChunkSize1315) {
                    Paragraph "$TableName1315 contains $($Rows1315.Count) records. Rendering the table in chunks of $TableChunkSize1315 rows."
                    for ($Start1315 = 0; $Start1315 -lt $Rows1315.Count; $Start1315 += $TableChunkSize1315) {
                        $End1315 = [Math]::Min($Start1315 + $TableChunkSize1315 - 1, $Rows1315.Count - 1)
                        $ChunkRows1315 = @($Rows1315[$Start1315..$End1315])
                        $ChunkParams1315 = $TableParams1315.Clone()
                        $ChunkName1315 = "$TableName1315 (Rows $($Start1315 + 1)-$($End1315 + 1) of $($Rows1315.Count))"
                        $ChunkParams1315['Name'] = $ChunkName1315
                        if ($Report.ShowTableCaptions) {
                            $ChunkParams1315['Caption'] = "- $ChunkName1315"
                        }
                        $ChunkRows1315 | Table @ChunkParams1315
                    }
                } else {
                    $Rows1315 | Table @TableParams1315
                }
            }
        }
        # Per-session run history is operational data, not as built configuration. Following the
        # VBR report convention (operational detail is a deliberate opt-in, not a function of the
        # detail level), the full per-session tables are rendered only when OperationsDetailMode
        # is explicitly set to 'Full' - never as a side effect of raising InfoLevel to 3.
        if ((Get-AbrVbazOperationsDetailMode) -eq 'Full') {
            $SessionGroups = @($SessionItems | Group-Object -Property { Get-AbrVbazJobSessionType -InputObject $_ })
            $ExcludedGroups = @($SessionGroups | Where-Object { -not (Test-AbrVbazMeaningfulSessionType -Type $_.Name) })
            if ($ExcludedGroups.Count -gt 0) {
                $ExcludedCount = (@($ExcludedGroups) | Measure-Object -Property Count -Sum).Sum
                Paragraph ($LocalizedData.OmittedSessions -f $ExcludedCount, $ExcludedGroups.Count, ((@($ExcludedGroups.Name) | Sort-Object) -join ', '))
                BlankLine
            }
            # Policy/backup session types are split (fanned out) into a smaller table per policy/job.
            $FanOutSessionTypes = @('PolicySnapshot', 'PolicyBackup', 'FileSharePolicySnapshot', 'SqlPolicyBackup')
            $MeaningfulGroups = @($SessionGroups | Where-Object { Test-AbrVbazMeaningfulSessionType -Type $_.Name } | Sort-Object -Property @{ Expression = { Get-AbrVbazSessionTypeSortKey -Type $_.Name } })
            foreach ($SessionGroup in $MeaningfulGroups) {
                $HeadingLabel = if ($SessionGroup.Name -eq 'PolicySnapshot') { $LocalizedData.PolicySnapshotHeading } else { "$($SessionGroup.Name) Sessions" }
                Section -Style Heading4 $HeadingLabel {
                    if ($SessionGroup.Name -in $FanOutSessionTypes) {
                        $PolicyGroups = @($SessionGroup.Group | Group-Object -Property { Get-AbrVbazJobSessionPolicyName -InputObject $_ } | Sort-Object Name)
                        foreach ($PolicyGroup in $PolicyGroups) {
                            $SessionRows = @($PolicyGroup.Group | ForEach-Object { ConvertTo-AbrVbazJobSessionTableObject -InputObject $_ })
                            Set-AbrVbazSessionRowStyle -Rows $SessionRows
                                                        $TableName3758 = "$HeadingLabel - $($PolicyGroup.Name)"
                            $Rows3758 = @($SessionRows)
                            $Rows3758 = @($Rows3758 | Where-Object {
                                $MeaningfulValues3758 = @($_.PSObject.Properties | Where-Object {
                                    $_.Name -notlike '*__Style' -and (Test-AbrVbazDisplayValue -Value $_.Value)
                                })
                                $MeaningfulValues3758.Count -gt 0
                            })
                            if (-not $Rows3758) {
                                Paragraph "No $TableName3758 data was returned by the appliance."
                            } else {
                                $List3758 = $false
                                if ($List3758 -and $Rows3758.Count -gt 1) {
                                    $MergedRow3758 = [ordered]@{}
                                    foreach ($Row3758 in $Rows3758) {
                                        foreach ($Property3758 in $Row3758.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                                            if ((Test-AbrVbazDisplayValue -Value $Property3758.Value) -and -not $MergedRow3758.Contains($Property3758.Name)) {
                                                $MergedRow3758[$Property3758.Name] = $Property3758.Value
                                                $StyleProperty3758 = $Row3758.PSObject.Properties["$($Property3758.Name)__Style"]
                                                if ($StyleProperty3758) {
                                                    $MergedRow3758["$($Property3758.Name)__Style"] = $StyleProperty3758.Value
                                                }
                                            }
                                        }
                                    }
                                    $Rows3758 = @([pscustomobject]$MergedRow3758)
                                }

                                $MaxTableRows3758 = 0
                                if ($Options.PSObject.Properties['MaxTableRows'] -and $Options.MaxTableRows) {
                                    $MaxTableRows3758 = [int]$Options.MaxTableRows
                                }
                                if ($MaxTableRows3758 -gt 0 -and $Rows3758.Count -gt $MaxTableRows3758) {
                                    Paragraph "$TableName3758 contains $($Rows3758.Count) records. Showing the first $MaxTableRows3758 records returned by the appliance. Increase Options.MaxTableRows or set it to 0 for the full table."
                                    $Rows3758 = @($Rows3758 | Select-Object -First $MaxTableRows3758)
                                }

                                $TableChunkSize3758 = 0
                                if ($Options.PSObject.Properties['TableChunkSize'] -and $Options.TableChunkSize) {
                                    $TableChunkSize3758 = [int]$Options.TableChunkSize
                                }

                                $TableParams3758 = @{
                                    Name = $TableName3758
                                    List = [bool]$List3758
                                }
                                $ColumnNames3758 = [ordered]@{}
                                foreach ($Row3758 in $Rows3758) {
                                    foreach ($Property3758 in $Row3758.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                                        if (-not $ColumnNames3758.Contains($Property3758.Name)) {
                                            $ColumnNames3758[$Property3758.Name] = $true
                                        }
                                    }
                                }
                                $Columns3758 = @($ColumnNames3758.Keys)
                                $Columns3758 = @($Columns3758 | Where-Object {
                                    $ColumnName3758 = $_
                                    @($Rows3758 | Where-Object { Test-AbrVbazDisplayValue -Value $_.$ColumnName3758 }).Count -gt 0
                                })

                                if ($Columns3758.Count -lt 2) {
                                    foreach ($Row3758 in $Rows3758) {
                                        if (-not $Row3758.PSObject.Properties['Value']) {
                                            $Row3758 | Add-Member -NotePropertyName 'Value' -NotePropertyValue '--' -Force
                                        }
                                    }
                                    $Columns3758 = @($Columns3758 + 'Value')
                                }
                                $TableParams3758['Columns'] = [string[]]$Columns3758
                                if ($List3758) {
                                    $TableParams3758['ColumnWidths'] = 40, 60
                                } else {
                                    $ColumnCount3758 = @($Columns3758).Count
                                    if ($ColumnCount3758 -ge 1) {
                                        $Base3758 = [math]::Floor(100 / $ColumnCount3758)
                                        $Widths3758 = @(for ($i3758 = 0; $i3758 -lt $ColumnCount3758; $i3758++) { $Base3758 })
                                        $Remainder3758 = 100 - ($Base3758 * $ColumnCount3758)
                                        for ($i3758 = 0; $i3758 -lt $Remainder3758; $i3758++) { $Widths3758[$i3758] += 1 }
                                        $TableParams3758['ColumnWidths'] = [int[]]$Widths3758
                                    }
                                }
                                if ($Report.ShowTableCaptions) {
                                    $TableParams3758['Caption'] = "- $TableName3758"
                                }

                                if (-not $List3758 -and $TableChunkSize3758 -gt 0 -and $Rows3758.Count -gt $TableChunkSize3758) {
                                    Paragraph "$TableName3758 contains $($Rows3758.Count) records. Rendering the table in chunks of $TableChunkSize3758 rows."
                                    for ($Start3758 = 0; $Start3758 -lt $Rows3758.Count; $Start3758 += $TableChunkSize3758) {
                                        $End3758 = [Math]::Min($Start3758 + $TableChunkSize3758 - 1, $Rows3758.Count - 1)
                                        $ChunkRows3758 = @($Rows3758[$Start3758..$End3758])
                                        $ChunkParams3758 = $TableParams3758.Clone()
                                        $ChunkName3758 = "$TableName3758 (Rows $($Start3758 + 1)-$($End3758 + 1) of $($Rows3758.Count))"
                                        $ChunkParams3758['Name'] = $ChunkName3758
                                        if ($Report.ShowTableCaptions) {
                                            $ChunkParams3758['Caption'] = "- $ChunkName3758"
                                        }
                                        $ChunkRows3758 | Table @ChunkParams3758
                                    }
                                } else {
                                    $Rows3758 | Table @TableParams3758
                                }
                            }
                        }
                    } else {
                        $SessionRows = @($SessionGroup.Group | ForEach-Object { ConvertTo-AbrVbazJobSessionTableObject -InputObject $_ })
                        Set-AbrVbazSessionRowStyle -Rows $SessionRows
                                                $TableName4133 = $HeadingLabel
                        $Rows4133 = @($SessionRows)
                        $Rows4133 = @($Rows4133 | Where-Object {
                            $MeaningfulValues4133 = @($_.PSObject.Properties | Where-Object {
                                $_.Name -notlike '*__Style' -and (Test-AbrVbazDisplayValue -Value $_.Value)
                            })
                            $MeaningfulValues4133.Count -gt 0
                        })
                        if (-not $Rows4133) {
                            Paragraph "No $TableName4133 data was returned by the appliance."
                        } else {
                            $List4133 = $false
                            if ($List4133 -and $Rows4133.Count -gt 1) {
                                $MergedRow4133 = [ordered]@{}
                                foreach ($Row4133 in $Rows4133) {
                                    foreach ($Property4133 in $Row4133.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                                        if ((Test-AbrVbazDisplayValue -Value $Property4133.Value) -and -not $MergedRow4133.Contains($Property4133.Name)) {
                                            $MergedRow4133[$Property4133.Name] = $Property4133.Value
                                            $StyleProperty4133 = $Row4133.PSObject.Properties["$($Property4133.Name)__Style"]
                                            if ($StyleProperty4133) {
                                                $MergedRow4133["$($Property4133.Name)__Style"] = $StyleProperty4133.Value
                                            }
                                        }
                                    }
                                }
                                $Rows4133 = @([pscustomobject]$MergedRow4133)
                            }

                            $MaxTableRows4133 = 0
                            if ($Options.PSObject.Properties['MaxTableRows'] -and $Options.MaxTableRows) {
                                $MaxTableRows4133 = [int]$Options.MaxTableRows
                            }
                            if ($MaxTableRows4133 -gt 0 -and $Rows4133.Count -gt $MaxTableRows4133) {
                                Paragraph "$TableName4133 contains $($Rows4133.Count) records. Showing the first $MaxTableRows4133 records returned by the appliance. Increase Options.MaxTableRows or set it to 0 for the full table."
                                $Rows4133 = @($Rows4133 | Select-Object -First $MaxTableRows4133)
                            }

                            $TableChunkSize4133 = 0
                            if ($Options.PSObject.Properties['TableChunkSize'] -and $Options.TableChunkSize) {
                                $TableChunkSize4133 = [int]$Options.TableChunkSize
                            }

                            $TableParams4133 = @{
                                Name = $TableName4133
                                List = [bool]$List4133
                            }
                            $ColumnNames4133 = [ordered]@{}
                            foreach ($Row4133 in $Rows4133) {
                                foreach ($Property4133 in $Row4133.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                                    if (-not $ColumnNames4133.Contains($Property4133.Name)) {
                                        $ColumnNames4133[$Property4133.Name] = $true
                                    }
                                }
                            }
                            $Columns4133 = @($ColumnNames4133.Keys)
                            $Columns4133 = @($Columns4133 | Where-Object {
                                $ColumnName4133 = $_
                                @($Rows4133 | Where-Object { Test-AbrVbazDisplayValue -Value $_.$ColumnName4133 }).Count -gt 0
                            })

                            if ($Columns4133.Count -lt 2) {
                                foreach ($Row4133 in $Rows4133) {
                                    if (-not $Row4133.PSObject.Properties['Value']) {
                                        $Row4133 | Add-Member -NotePropertyName 'Value' -NotePropertyValue '--' -Force
                                    }
                                }
                                $Columns4133 = @($Columns4133 + 'Value')
                            }
                            $TableParams4133['Columns'] = [string[]]$Columns4133
                            if ($List4133) {
                                $TableParams4133['ColumnWidths'] = 40, 60
                            } else {
                                $ColumnCount4133 = @($Columns4133).Count
                                if ($ColumnCount4133 -ge 1) {
                                    $Base4133 = [math]::Floor(100 / $ColumnCount4133)
                                    $Widths4133 = @(for ($i4133 = 0; $i4133 -lt $ColumnCount4133; $i4133++) { $Base4133 })
                                    $Remainder4133 = 100 - ($Base4133 * $ColumnCount4133)
                                    for ($i4133 = 0; $i4133 -lt $Remainder4133; $i4133++) { $Widths4133[$i4133] += 1 }
                                    $TableParams4133['ColumnWidths'] = [int[]]$Widths4133
                                }
                            }
                            if ($Report.ShowTableCaptions) {
                                $TableParams4133['Caption'] = "- $TableName4133"
                            }

                            if (-not $List4133 -and $TableChunkSize4133 -gt 0 -and $Rows4133.Count -gt $TableChunkSize4133) {
                                Paragraph "$TableName4133 contains $($Rows4133.Count) records. Rendering the table in chunks of $TableChunkSize4133 rows."
                                for ($Start4133 = 0; $Start4133 -lt $Rows4133.Count; $Start4133 += $TableChunkSize4133) {
                                    $End4133 = [Math]::Min($Start4133 + $TableChunkSize4133 - 1, $Rows4133.Count - 1)
                                    $ChunkRows4133 = @($Rows4133[$Start4133..$End4133])
                                    $ChunkParams4133 = $TableParams4133.Clone()
                                    $ChunkName4133 = "$TableName4133 (Rows $($Start4133 + 1)-$($End4133 + 1) of $($Rows4133.Count))"
                                    $ChunkParams4133['Name'] = $ChunkName4133
                                    if ($Report.ShowTableCaptions) {
                                        $ChunkParams4133['Caption'] = "- $ChunkName4133"
                                    }
                                    $ChunkRows4133 | Table @ChunkParams4133
                                }
                            } else {
                                $Rows4133 | Table @TableParams4133
                            }
                        }
                    }
                }
            }
        }
    }
}
