function Get-AbrVbazAppliance {
    <#
    .SYNOPSIS
        Used by As Built Report to render the appliance sub-section for Veeam Backup for Microsoft Azure.
    .DESCRIPTION
        Documents the VBAZ appliance summary, support information and private deployment state using PScribo.
    .NOTES
        Version:        0.1.0
        Author:         AsBuiltReport Community
        Github:         AsBuiltReport
    .LINK
        https://github.com/AsBuiltReport/AsBuiltReport.Veeam.VBAZ
    #>
    [CmdletBinding()]
    param ()

    if ($InfoLevel.System.Appliance -lt 1) {
        return
    }

    $LocalizedData = $reportTranslate.GetAbrVbazAppliance

    Section -Style Heading3 $LocalizedData.Heading {
        $Rows = @()
        foreach ($Item in @($script:AbrVbazInventory.SystemAbout + $script:AbrVbazInventory.SystemServerInfo + $script:AbrVbazInventory.SystemStatus + $script:AbrVbazInventory.SystemTime)) {
            if ($Item) {
                $Rows += (& {
    param ($InputObject)

    $Output = [ordered]@{}
    foreach ($PropertyName in @('serverName', 'serverVersion', 'workerVersion', 'flrVersion', 'azureRegionName', 'resourceGroup', 'azureEnvironment', 'state', 'serverTime', 'timeZoneId', 'databaseId')) {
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
} $Item)
            }
        }
                $TableName1244 = 'VBAZ Appliance Summary'
        $Rows1244 = @($Rows)
        $Rows1244 = @($Rows1244 | Where-Object {
            $MeaningfulValues1244 = @($_.PSObject.Properties | Where-Object {
                $_.Name -notlike '*__Style' -and (Test-AbrVbazDisplayValue -Value $_.Value)
            })
            $MeaningfulValues1244.Count -gt 0
        })
        if (-not $Rows1244) {
            Paragraph "No $TableName1244 data was returned by the appliance."
        } else {
            $List1244 = $true
            if ($List1244 -and $Rows1244.Count -gt 1) {
                $MergedRow1244 = [ordered]@{}
                foreach ($Row1244 in $Rows1244) {
                    foreach ($Property1244 in $Row1244.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                        if ((Test-AbrVbazDisplayValue -Value $Property1244.Value) -and -not $MergedRow1244.Contains($Property1244.Name)) {
                            $MergedRow1244[$Property1244.Name] = $Property1244.Value
                            $StyleProperty1244 = $Row1244.PSObject.Properties["$($Property1244.Name)__Style"]
                            if ($StyleProperty1244) {
                                $MergedRow1244["$($Property1244.Name)__Style"] = $StyleProperty1244.Value
                            }
                        }
                    }
                }
                $Rows1244 = @([pscustomobject]$MergedRow1244)
            }

            $MaxTableRows1244 = 0
            if ($Options.PSObject.Properties['MaxTableRows'] -and $Options.MaxTableRows) {
                $MaxTableRows1244 = [int]$Options.MaxTableRows
            }
            if ($MaxTableRows1244 -gt 0 -and $Rows1244.Count -gt $MaxTableRows1244) {
                Paragraph "$TableName1244 contains $($Rows1244.Count) records. Showing the first $MaxTableRows1244 records returned by the appliance. Increase Options.MaxTableRows or set it to 0 for the full table."
                $Rows1244 = @($Rows1244 | Select-Object -First $MaxTableRows1244)
            }

            $TableChunkSize1244 = 0
            if ($Options.PSObject.Properties['TableChunkSize'] -and $Options.TableChunkSize) {
                $TableChunkSize1244 = [int]$Options.TableChunkSize
            }

            $TableParams1244 = @{
                Name = $TableName1244
                List = [bool]$List1244
            }
            $ColumnNames1244 = [ordered]@{}
            foreach ($Row1244 in $Rows1244) {
                foreach ($Property1244 in $Row1244.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                    if (-not $ColumnNames1244.Contains($Property1244.Name)) {
                        $ColumnNames1244[$Property1244.Name] = $true
                    }
                }
            }
            $Columns1244 = @($ColumnNames1244.Keys)
            $Columns1244 = @($Columns1244 | Where-Object {
                $ColumnName1244 = $_
                @($Rows1244 | Where-Object { Test-AbrVbazDisplayValue -Value $_.$ColumnName1244 }).Count -gt 0
            })

            if ($Columns1244.Count -lt 2) {
                foreach ($Row1244 in $Rows1244) {
                    if (-not $Row1244.PSObject.Properties['Value']) {
                        $Row1244 | Add-Member -NotePropertyName 'Value' -NotePropertyValue '--' -Force
                    }
                }
                $Columns1244 = @($Columns1244 + 'Value')
            }
            $TableParams1244['Columns'] = [string[]]$Columns1244
            if ($List1244) {
                $TableParams1244['ColumnWidths'] = 40, 60
            } else {
                $ColumnCount1244 = @($Columns1244).Count
                if ($ColumnCount1244 -ge 1) {
                    $Base1244 = [math]::Floor(100 / $ColumnCount1244)
                    $Widths1244 = @(for ($i1244 = 0; $i1244 -lt $ColumnCount1244; $i1244++) { $Base1244 })
                    $Remainder1244 = 100 - ($Base1244 * $ColumnCount1244)
                    for ($i1244 = 0; $i1244 -lt $Remainder1244; $i1244++) { $Widths1244[$i1244] += 1 }
                    $TableParams1244['ColumnWidths'] = [int[]]$Widths1244
                }
            }
            if ($Report.ShowTableCaptions) {
                $TableParams1244['Caption'] = "- $TableName1244"
            }

            if (-not $List1244 -and $TableChunkSize1244 -gt 0 -and $Rows1244.Count -gt $TableChunkSize1244) {
                Paragraph "$TableName1244 contains $($Rows1244.Count) records. Rendering the table in chunks of $TableChunkSize1244 rows."
                for ($Start1244 = 0; $Start1244 -lt $Rows1244.Count; $Start1244 += $TableChunkSize1244) {
                    $End1244 = [Math]::Min($Start1244 + $TableChunkSize1244 - 1, $Rows1244.Count - 1)
                    $ChunkRows1244 = @($Rows1244[$Start1244..$End1244])
                    $ChunkParams1244 = $TableParams1244.Clone()
                    $ChunkName1244 = "$TableName1244 (Rows $($Start1244 + 1)-$($End1244 + 1) of $($Rows1244.Count))"
                    $ChunkParams1244['Name'] = $ChunkName1244
                    if ($Report.ShowTableCaptions) {
                        $ChunkParams1244['Caption'] = "- $ChunkName1244"
                    }
                    $ChunkRows1244 | Table @ChunkParams1244
                }
            } else {
                $Rows1244 | Table @TableParams1244
            }
        }

        if ($InfoLevel.System.Appliance -ge 2) {
                        $TableName1379 = 'VBAZ Support Information'
            $Rows1379 = @((@($script:AbrVbazInventory.SystemSupportInfo) | ForEach-Object { (& {
    param ($InputObject)

    $Output = [ordered]@{}
    foreach ($PropertyName in @('supportId', 'installationId', 'environmentId', 'serverVersion', 'workerVersion', 'build')) {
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
            $Rows1379 = @($Rows1379 | Where-Object {
                $MeaningfulValues1379 = @($_.PSObject.Properties | Where-Object {
                    $_.Name -notlike '*__Style' -and (Test-AbrVbazDisplayValue -Value $_.Value)
                })
                $MeaningfulValues1379.Count -gt 0
            })
            if (-not $Rows1379) {
                Paragraph "No $TableName1379 data was returned by the appliance."
            } else {
                $List1379 = $true
                if ($List1379 -and $Rows1379.Count -gt 1) {
                    $MergedRow1379 = [ordered]@{}
                    foreach ($Row1379 in $Rows1379) {
                        foreach ($Property1379 in $Row1379.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                            if ((Test-AbrVbazDisplayValue -Value $Property1379.Value) -and -not $MergedRow1379.Contains($Property1379.Name)) {
                                $MergedRow1379[$Property1379.Name] = $Property1379.Value
                                $StyleProperty1379 = $Row1379.PSObject.Properties["$($Property1379.Name)__Style"]
                                if ($StyleProperty1379) {
                                    $MergedRow1379["$($Property1379.Name)__Style"] = $StyleProperty1379.Value
                                }
                            }
                        }
                    }
                    $Rows1379 = @([pscustomobject]$MergedRow1379)
                }

                $MaxTableRows1379 = 0
                if ($Options.PSObject.Properties['MaxTableRows'] -and $Options.MaxTableRows) {
                    $MaxTableRows1379 = [int]$Options.MaxTableRows
                }
                if ($MaxTableRows1379 -gt 0 -and $Rows1379.Count -gt $MaxTableRows1379) {
                    Paragraph "$TableName1379 contains $($Rows1379.Count) records. Showing the first $MaxTableRows1379 records returned by the appliance. Increase Options.MaxTableRows or set it to 0 for the full table."
                    $Rows1379 = @($Rows1379 | Select-Object -First $MaxTableRows1379)
                }

                $TableChunkSize1379 = 0
                if ($Options.PSObject.Properties['TableChunkSize'] -and $Options.TableChunkSize) {
                    $TableChunkSize1379 = [int]$Options.TableChunkSize
                }

                $TableParams1379 = @{
                    Name = $TableName1379
                    List = [bool]$List1379
                }
                $ColumnNames1379 = [ordered]@{}
                foreach ($Row1379 in $Rows1379) {
                    foreach ($Property1379 in $Row1379.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                        if (-not $ColumnNames1379.Contains($Property1379.Name)) {
                            $ColumnNames1379[$Property1379.Name] = $true
                        }
                    }
                }
                $Columns1379 = @($ColumnNames1379.Keys)
                $Columns1379 = @($Columns1379 | Where-Object {
                    $ColumnName1379 = $_
                    @($Rows1379 | Where-Object { Test-AbrVbazDisplayValue -Value $_.$ColumnName1379 }).Count -gt 0
                })

                if ($Columns1379.Count -lt 2) {
                    foreach ($Row1379 in $Rows1379) {
                        if (-not $Row1379.PSObject.Properties['Value']) {
                            $Row1379 | Add-Member -NotePropertyName 'Value' -NotePropertyValue '--' -Force
                        }
                    }
                    $Columns1379 = @($Columns1379 + 'Value')
                }
                $TableParams1379['Columns'] = [string[]]$Columns1379
                if ($List1379) {
                    $TableParams1379['ColumnWidths'] = 40, 60
                } else {
                    $ColumnCount1379 = @($Columns1379).Count
                    if ($ColumnCount1379 -ge 1) {
                        $Base1379 = [math]::Floor(100 / $ColumnCount1379)
                        $Widths1379 = @(for ($i1379 = 0; $i1379 -lt $ColumnCount1379; $i1379++) { $Base1379 })
                        $Remainder1379 = 100 - ($Base1379 * $ColumnCount1379)
                        for ($i1379 = 0; $i1379 -lt $Remainder1379; $i1379++) { $Widths1379[$i1379] += 1 }
                        $TableParams1379['ColumnWidths'] = [int[]]$Widths1379
                    }
                }
                if ($Report.ShowTableCaptions) {
                    $TableParams1379['Caption'] = "- $TableName1379"
                }

                if (-not $List1379 -and $TableChunkSize1379 -gt 0 -and $Rows1379.Count -gt $TableChunkSize1379) {
                    Paragraph "$TableName1379 contains $($Rows1379.Count) records. Rendering the table in chunks of $TableChunkSize1379 rows."
                    for ($Start1379 = 0; $Start1379 -lt $Rows1379.Count; $Start1379 += $TableChunkSize1379) {
                        $End1379 = [Math]::Min($Start1379 + $TableChunkSize1379 - 1, $Rows1379.Count - 1)
                        $ChunkRows1379 = @($Rows1379[$Start1379..$End1379])
                        $ChunkParams1379 = $TableParams1379.Clone()
                        $ChunkName1379 = "$TableName1379 (Rows $($Start1379 + 1)-$($End1379 + 1) of $($Rows1379.Count))"
                        $ChunkParams1379['Name'] = $ChunkName1379
                        if ($Report.ShowTableCaptions) {
                            $ChunkParams1379['Caption'] = "- $ChunkName1379"
                        }
                        $ChunkRows1379 | Table @ChunkParams1379
                    }
                } else {
                    $Rows1379 | Table @TableParams1379
                }
            }
                        $TableName1688 = 'Private Deployment State'
            $Rows1688 = @((@($script:AbrVbazInventory.PrivateDeploymentState) | ForEach-Object { (& {
    param ($InputObject)

    $Output = [ordered]@{}
    foreach ($PropertyName in @('state', 'status', 'enabled', 'message')) {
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
            $Rows1688 = @($Rows1688 | Where-Object {
                $MeaningfulValues1688 = @($_.PSObject.Properties | Where-Object {
                    $_.Name -notlike '*__Style' -and (Test-AbrVbazDisplayValue -Value $_.Value)
                })
                $MeaningfulValues1688.Count -gt 0
            })
            if (-not $Rows1688) {
                Paragraph "No $TableName1688 data was returned by the appliance."
            } else {
                $List1688 = $true
                if ($List1688 -and $Rows1688.Count -gt 1) {
                    $MergedRow1688 = [ordered]@{}
                    foreach ($Row1688 in $Rows1688) {
                        foreach ($Property1688 in $Row1688.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                            if ((Test-AbrVbazDisplayValue -Value $Property1688.Value) -and -not $MergedRow1688.Contains($Property1688.Name)) {
                                $MergedRow1688[$Property1688.Name] = $Property1688.Value
                                $StyleProperty1688 = $Row1688.PSObject.Properties["$($Property1688.Name)__Style"]
                                if ($StyleProperty1688) {
                                    $MergedRow1688["$($Property1688.Name)__Style"] = $StyleProperty1688.Value
                                }
                            }
                        }
                    }
                    $Rows1688 = @([pscustomobject]$MergedRow1688)
                }

                $MaxTableRows1688 = 0
                if ($Options.PSObject.Properties['MaxTableRows'] -and $Options.MaxTableRows) {
                    $MaxTableRows1688 = [int]$Options.MaxTableRows
                }
                if ($MaxTableRows1688 -gt 0 -and $Rows1688.Count -gt $MaxTableRows1688) {
                    Paragraph "$TableName1688 contains $($Rows1688.Count) records. Showing the first $MaxTableRows1688 records returned by the appliance. Increase Options.MaxTableRows or set it to 0 for the full table."
                    $Rows1688 = @($Rows1688 | Select-Object -First $MaxTableRows1688)
                }

                $TableChunkSize1688 = 0
                if ($Options.PSObject.Properties['TableChunkSize'] -and $Options.TableChunkSize) {
                    $TableChunkSize1688 = [int]$Options.TableChunkSize
                }

                $TableParams1688 = @{
                    Name = $TableName1688
                    List = [bool]$List1688
                }
                $ColumnNames1688 = [ordered]@{}
                foreach ($Row1688 in $Rows1688) {
                    foreach ($Property1688 in $Row1688.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                        if (-not $ColumnNames1688.Contains($Property1688.Name)) {
                            $ColumnNames1688[$Property1688.Name] = $true
                        }
                    }
                }
                $Columns1688 = @($ColumnNames1688.Keys)
                $Columns1688 = @($Columns1688 | Where-Object {
                    $ColumnName1688 = $_
                    @($Rows1688 | Where-Object { Test-AbrVbazDisplayValue -Value $_.$ColumnName1688 }).Count -gt 0
                })

                if ($Columns1688.Count -lt 2) {
                    foreach ($Row1688 in $Rows1688) {
                        if (-not $Row1688.PSObject.Properties['Value']) {
                            $Row1688 | Add-Member -NotePropertyName 'Value' -NotePropertyValue '--' -Force
                        }
                    }
                    $Columns1688 = @($Columns1688 + 'Value')
                }
                $TableParams1688['Columns'] = [string[]]$Columns1688
                if ($List1688) {
                    $TableParams1688['ColumnWidths'] = 40, 60
                } else {
                    $ColumnCount1688 = @($Columns1688).Count
                    if ($ColumnCount1688 -ge 1) {
                        $Base1688 = [math]::Floor(100 / $ColumnCount1688)
                        $Widths1688 = @(for ($i1688 = 0; $i1688 -lt $ColumnCount1688; $i1688++) { $Base1688 })
                        $Remainder1688 = 100 - ($Base1688 * $ColumnCount1688)
                        for ($i1688 = 0; $i1688 -lt $Remainder1688; $i1688++) { $Widths1688[$i1688] += 1 }
                        $TableParams1688['ColumnWidths'] = [int[]]$Widths1688
                    }
                }
                if ($Report.ShowTableCaptions) {
                    $TableParams1688['Caption'] = "- $TableName1688"
                }

                if (-not $List1688 -and $TableChunkSize1688 -gt 0 -and $Rows1688.Count -gt $TableChunkSize1688) {
                    Paragraph "$TableName1688 contains $($Rows1688.Count) records. Rendering the table in chunks of $TableChunkSize1688 rows."
                    for ($Start1688 = 0; $Start1688 -lt $Rows1688.Count; $Start1688 += $TableChunkSize1688) {
                        $End1688 = [Math]::Min($Start1688 + $TableChunkSize1688 - 1, $Rows1688.Count - 1)
                        $ChunkRows1688 = @($Rows1688[$Start1688..$End1688])
                        $ChunkParams1688 = $TableParams1688.Clone()
                        $ChunkName1688 = "$TableName1688 (Rows $($Start1688 + 1)-$($End1688 + 1) of $($Rows1688.Count))"
                        $ChunkParams1688['Name'] = $ChunkName1688
                        if ($Report.ShowTableCaptions) {
                            $ChunkParams1688['Caption'] = "- $ChunkName1688"
                        }
                        $ChunkRows1688 | Table @ChunkParams1688
                    }
                } else {
                    $Rows1688 | Table @TableParams1688
                }
            }
        }
    }
}
