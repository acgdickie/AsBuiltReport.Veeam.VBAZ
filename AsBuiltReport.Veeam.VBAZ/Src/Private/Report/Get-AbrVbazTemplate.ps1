function Get-AbrVbazTemplate {
    <#
    .SYNOPSIS
        Used by As Built Report to render the Templates sub-section for Veeam Backup for Microsoft Azure.
    .DESCRIPTION
        Documents the SLA and storage templates registered on the VBAZ appliance using PScribo.
    .NOTES
        Version:        0.1.0
        Author:         AsBuiltReport Community
        Github:         AsBuiltReport
    .LINK
        https://github.com/AsBuiltReport/AsBuiltReport.Veeam.VBAZ
    #>
    [CmdletBinding()]
    param ()

    if ($InfoLevel.Protection.Templates -lt 1) {
        return
    }

    $LocalizedData = $reportTranslate.GetAbrVbazTemplate

    if (@($script:AbrVbazInventory.SlaTemplates).Count -gt 0 -or @($script:AbrVbazInventory.StorageTemplates).Count -gt 0) {
        Section -Style Heading3 $LocalizedData.Heading {
            if (@($script:AbrVbazInventory.SlaTemplates).Count -gt 0) {
                                $TableName916 = 'SLA Templates'
                $Rows916 = @((@($script:AbrVbazInventory.SlaTemplates) | ForEach-Object { (& {
    param ($InputObject)

    $Output = [ordered]@{}
    foreach ($PropertyName in @('name', 'description', 'rpo', 'window', 'isDefault', 'assignedPoliciesCount')) {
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
                $Rows916 = @($Rows916 | Where-Object {
                    $MeaningfulValues916 = @($_.PSObject.Properties | Where-Object {
                        $_.Name -notlike '*__Style' -and (Test-AbrVbazDisplayValue -Value $_.Value)
                    })
                    $MeaningfulValues916.Count -gt 0
                })
                if (-not $Rows916) {
                    Paragraph "No $TableName916 data was returned by the appliance."
                } else {
                    $List916 = $false
                    if ($List916 -and $Rows916.Count -gt 1) {
                        $MergedRow916 = [ordered]@{}
                        foreach ($Row916 in $Rows916) {
                            foreach ($Property916 in $Row916.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                                if ((Test-AbrVbazDisplayValue -Value $Property916.Value) -and -not $MergedRow916.Contains($Property916.Name)) {
                                    $MergedRow916[$Property916.Name] = $Property916.Value
                                    $StyleProperty916 = $Row916.PSObject.Properties["$($Property916.Name)__Style"]
                                    if ($StyleProperty916) {
                                        $MergedRow916["$($Property916.Name)__Style"] = $StyleProperty916.Value
                                    }
                                }
                            }
                        }
                        $Rows916 = @([pscustomobject]$MergedRow916)
                    }

                    $MaxTableRows916 = 0
                    if ($Options.PSObject.Properties['MaxTableRows'] -and $Options.MaxTableRows) {
                        $MaxTableRows916 = [int]$Options.MaxTableRows
                    }
                    if ($MaxTableRows916 -gt 0 -and $Rows916.Count -gt $MaxTableRows916) {
                        Paragraph "$TableName916 contains $($Rows916.Count) records. Showing the first $MaxTableRows916 records returned by the appliance. Increase Options.MaxTableRows or set it to 0 for the full table."
                        $Rows916 = @($Rows916 | Select-Object -First $MaxTableRows916)
                    }

                    $TableChunkSize916 = 0
                    if ($Options.PSObject.Properties['TableChunkSize'] -and $Options.TableChunkSize) {
                        $TableChunkSize916 = [int]$Options.TableChunkSize
                    }

                    $TableParams916 = @{
                        Name = $TableName916
                        List = [bool]$List916
                    }
                    $ColumnNames916 = [ordered]@{}
                    foreach ($Row916 in $Rows916) {
                        foreach ($Property916 in $Row916.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                            if (-not $ColumnNames916.Contains($Property916.Name)) {
                                $ColumnNames916[$Property916.Name] = $true
                            }
                        }
                    }
                    $Columns916 = @($ColumnNames916.Keys)
                    $Columns916 = @($Columns916 | Where-Object {
                        $ColumnName916 = $_
                        @($Rows916 | Where-Object { Test-AbrVbazDisplayValue -Value $_.$ColumnName916 }).Count -gt 0
                    })

                    if ($Columns916.Count -lt 2) {
                        foreach ($Row916 in $Rows916) {
                            if (-not $Row916.PSObject.Properties['Value']) {
                                $Row916 | Add-Member -NotePropertyName 'Value' -NotePropertyValue '--' -Force
                            }
                        }
                        $Columns916 = @($Columns916 + 'Value')
                    }
                    $TableParams916['Columns'] = [string[]]$Columns916
                    if ($List916) {
                        $TableParams916['ColumnWidths'] = 40, 60
                    } else {
                        $ColumnCount916 = @($Columns916).Count
                        if ($ColumnCount916 -ge 1) {
                            $Base916 = [math]::Floor(100 / $ColumnCount916)
                            $Widths916 = @(for ($i916 = 0; $i916 -lt $ColumnCount916; $i916++) { $Base916 })
                            $Remainder916 = 100 - ($Base916 * $ColumnCount916)
                            for ($i916 = 0; $i916 -lt $Remainder916; $i916++) { $Widths916[$i916] += 1 }
                            $TableParams916['ColumnWidths'] = [int[]]$Widths916
                        }
                    }
                    if ($Report.ShowTableCaptions) {
                        $TableParams916['Caption'] = "- $TableName916"
                    }

                    if (-not $List916 -and $TableChunkSize916 -gt 0 -and $Rows916.Count -gt $TableChunkSize916) {
                        Paragraph "$TableName916 contains $($Rows916.Count) records. Rendering the table in chunks of $TableChunkSize916 rows."
                        for ($Start916 = 0; $Start916 -lt $Rows916.Count; $Start916 += $TableChunkSize916) {
                            $End916 = [Math]::Min($Start916 + $TableChunkSize916 - 1, $Rows916.Count - 1)
                            $ChunkRows916 = @($Rows916[$Start916..$End916])
                            $ChunkParams916 = $TableParams916.Clone()
                            $ChunkName916 = "$TableName916 (Rows $($Start916 + 1)-$($End916 + 1) of $($Rows916.Count))"
                            $ChunkParams916['Name'] = $ChunkName916
                            if ($Report.ShowTableCaptions) {
                                $ChunkParams916['Caption'] = "- $ChunkName916"
                            }
                            $ChunkRows916 | Table @ChunkParams916
                        }
                    } else {
                        $Rows916 | Table @TableParams916
                    }
                }
            }
            if (@($script:AbrVbazInventory.StorageTemplates).Count -gt 0) {
                                $TableName1284 = 'Storage Templates'
                $Rows1284 = @((@($script:AbrVbazInventory.StorageTemplates) | ForEach-Object { (& {
    param ($InputObject)

    $Output = [ordered]@{}
    foreach ($PropertyName in @('name', 'description', 'repositoryName', 'retention', 'isDefault', 'assignedPoliciesCount')) {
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
                $Rows1284 = @($Rows1284 | Where-Object {
                    $MeaningfulValues1284 = @($_.PSObject.Properties | Where-Object {
                        $_.Name -notlike '*__Style' -and (Test-AbrVbazDisplayValue -Value $_.Value)
                    })
                    $MeaningfulValues1284.Count -gt 0
                })
                if (-not $Rows1284) {
                    Paragraph "No $TableName1284 data was returned by the appliance."
                } else {
                    $List1284 = $false
                    if ($List1284 -and $Rows1284.Count -gt 1) {
                        $MergedRow1284 = [ordered]@{}
                        foreach ($Row1284 in $Rows1284) {
                            foreach ($Property1284 in $Row1284.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                                if ((Test-AbrVbazDisplayValue -Value $Property1284.Value) -and -not $MergedRow1284.Contains($Property1284.Name)) {
                                    $MergedRow1284[$Property1284.Name] = $Property1284.Value
                                    $StyleProperty1284 = $Row1284.PSObject.Properties["$($Property1284.Name)__Style"]
                                    if ($StyleProperty1284) {
                                        $MergedRow1284["$($Property1284.Name)__Style"] = $StyleProperty1284.Value
                                    }
                                }
                            }
                        }
                        $Rows1284 = @([pscustomobject]$MergedRow1284)
                    }

                    $MaxTableRows1284 = 0
                    if ($Options.PSObject.Properties['MaxTableRows'] -and $Options.MaxTableRows) {
                        $MaxTableRows1284 = [int]$Options.MaxTableRows
                    }
                    if ($MaxTableRows1284 -gt 0 -and $Rows1284.Count -gt $MaxTableRows1284) {
                        Paragraph "$TableName1284 contains $($Rows1284.Count) records. Showing the first $MaxTableRows1284 records returned by the appliance. Increase Options.MaxTableRows or set it to 0 for the full table."
                        $Rows1284 = @($Rows1284 | Select-Object -First $MaxTableRows1284)
                    }

                    $TableChunkSize1284 = 0
                    if ($Options.PSObject.Properties['TableChunkSize'] -and $Options.TableChunkSize) {
                        $TableChunkSize1284 = [int]$Options.TableChunkSize
                    }

                    $TableParams1284 = @{
                        Name = $TableName1284
                        List = [bool]$List1284
                    }
                    $ColumnNames1284 = [ordered]@{}
                    foreach ($Row1284 in $Rows1284) {
                        foreach ($Property1284 in $Row1284.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                            if (-not $ColumnNames1284.Contains($Property1284.Name)) {
                                $ColumnNames1284[$Property1284.Name] = $true
                            }
                        }
                    }
                    $Columns1284 = @($ColumnNames1284.Keys)
                    $Columns1284 = @($Columns1284 | Where-Object {
                        $ColumnName1284 = $_
                        @($Rows1284 | Where-Object { Test-AbrVbazDisplayValue -Value $_.$ColumnName1284 }).Count -gt 0
                    })

                    if ($Columns1284.Count -lt 2) {
                        foreach ($Row1284 in $Rows1284) {
                            if (-not $Row1284.PSObject.Properties['Value']) {
                                $Row1284 | Add-Member -NotePropertyName 'Value' -NotePropertyValue '--' -Force
                            }
                        }
                        $Columns1284 = @($Columns1284 + 'Value')
                    }
                    $TableParams1284['Columns'] = [string[]]$Columns1284
                    if ($List1284) {
                        $TableParams1284['ColumnWidths'] = 40, 60
                    } else {
                        $ColumnCount1284 = @($Columns1284).Count
                        if ($ColumnCount1284 -ge 1) {
                            $Base1284 = [math]::Floor(100 / $ColumnCount1284)
                            $Widths1284 = @(for ($i1284 = 0; $i1284 -lt $ColumnCount1284; $i1284++) { $Base1284 })
                            $Remainder1284 = 100 - ($Base1284 * $ColumnCount1284)
                            for ($i1284 = 0; $i1284 -lt $Remainder1284; $i1284++) { $Widths1284[$i1284] += 1 }
                            $TableParams1284['ColumnWidths'] = [int[]]$Widths1284
                        }
                    }
                    if ($Report.ShowTableCaptions) {
                        $TableParams1284['Caption'] = "- $TableName1284"
                    }

                    if (-not $List1284 -and $TableChunkSize1284 -gt 0 -and $Rows1284.Count -gt $TableChunkSize1284) {
                        Paragraph "$TableName1284 contains $($Rows1284.Count) records. Rendering the table in chunks of $TableChunkSize1284 rows."
                        for ($Start1284 = 0; $Start1284 -lt $Rows1284.Count; $Start1284 += $TableChunkSize1284) {
                            $End1284 = [Math]::Min($Start1284 + $TableChunkSize1284 - 1, $Rows1284.Count - 1)
                            $ChunkRows1284 = @($Rows1284[$Start1284..$End1284])
                            $ChunkParams1284 = $TableParams1284.Clone()
                            $ChunkName1284 = "$TableName1284 (Rows $($Start1284 + 1)-$($End1284 + 1) of $($Rows1284.Count))"
                            $ChunkParams1284['Name'] = $ChunkName1284
                            if ($Report.ShowTableCaptions) {
                                $ChunkParams1284['Caption'] = "- $ChunkName1284"
                            }
                            $ChunkRows1284 | Table @ChunkParams1284
                        }
                    } else {
                        $Rows1284 | Table @TableParams1284
                    }
                }
            }
        }
    }
}
