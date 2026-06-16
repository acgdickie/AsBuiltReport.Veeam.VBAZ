function Get-AbrVbazRepository {
    <#
    .SYNOPSIS
        Used by As Built Report to render the Repositories sub-section for Veeam Backup for Microsoft Azure.
    .DESCRIPTION
        Documents the backup repositories and Veeam vaults registered on the VBAZ appliance using PScribo.
    .NOTES
        Version:        0.1.0
        Author:         AsBuiltReport Community
        Github:         AsBuiltReport
    .LINK
        https://github.com/AsBuiltReport/AsBuiltReport.Veeam.VBAZ
    #>
    [CmdletBinding()]
    param ()

    if ($InfoLevel.Infrastructure.Repositories -lt 1) {
        return
    }

    $LocalizedData = $reportTranslate.GetAbrVbazRepository

    Section -Style Heading3 $LocalizedData.Heading {
        $RepositorySummary = @($script:AbrVbazInventory.Repositories) | ForEach-Object {
            (& {
    param ($InputObject)

    $Output = [ordered]@{}
    foreach ($PropertyName in @('name', 'repositoryType', 'status', 'storageTier', 'regionName', 'immutabilityEnabled')) {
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
} $_)
        }
        if ($HealthCheck.Infrastructure.Repositories) {
            $RepositorySummary | Where-Object { $_.Status -match 'Failed|Unavailable|Error' -or $_.State -match 'Failed|Unavailable|Error' } | Set-Style -Style Critical -Property Status, State
        }
                $TableName1258 = 'Repositories'
        $Rows1258 = @($RepositorySummary)
        $Rows1258 = @($Rows1258 | Where-Object {
            $MeaningfulValues1258 = @($_.PSObject.Properties | Where-Object {
                $_.Name -notlike '*__Style' -and (Test-AbrVbazDisplayValue -Value $_.Value)
            })
            $MeaningfulValues1258.Count -gt 0
        })
        if (-not $Rows1258) {
            Paragraph "No $TableName1258 data was returned by the appliance."
        } else {
            $List1258 = $false
            if ($List1258 -and $Rows1258.Count -gt 1) {
                $MergedRow1258 = [ordered]@{}
                foreach ($Row1258 in $Rows1258) {
                    foreach ($Property1258 in $Row1258.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                        if ((Test-AbrVbazDisplayValue -Value $Property1258.Value) -and -not $MergedRow1258.Contains($Property1258.Name)) {
                            $MergedRow1258[$Property1258.Name] = $Property1258.Value
                            $StyleProperty1258 = $Row1258.PSObject.Properties["$($Property1258.Name)__Style"]
                            if ($StyleProperty1258) {
                                $MergedRow1258["$($Property1258.Name)__Style"] = $StyleProperty1258.Value
                            }
                        }
                    }
                }
                $Rows1258 = @([pscustomobject]$MergedRow1258)
            }

            $MaxTableRows1258 = 0
            if ($Options.PSObject.Properties['MaxTableRows'] -and $Options.MaxTableRows) {
                $MaxTableRows1258 = [int]$Options.MaxTableRows
            }
            if ($MaxTableRows1258 -gt 0 -and $Rows1258.Count -gt $MaxTableRows1258) {
                Paragraph "$TableName1258 contains $($Rows1258.Count) records. Showing the first $MaxTableRows1258 records returned by the appliance. Increase Options.MaxTableRows or set it to 0 for the full table."
                $Rows1258 = @($Rows1258 | Select-Object -First $MaxTableRows1258)
            }

            $TableChunkSize1258 = 0
            if ($Options.PSObject.Properties['TableChunkSize'] -and $Options.TableChunkSize) {
                $TableChunkSize1258 = [int]$Options.TableChunkSize
            }

            $TableParams1258 = @{
                Name = $TableName1258
                List = [bool]$List1258
            }
            $ColumnNames1258 = [ordered]@{}
            foreach ($Row1258 in $Rows1258) {
                foreach ($Property1258 in $Row1258.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                    if (-not $ColumnNames1258.Contains($Property1258.Name)) {
                        $ColumnNames1258[$Property1258.Name] = $true
                    }
                }
            }
            $Columns1258 = @($ColumnNames1258.Keys)
            $Columns1258 = @($Columns1258 | Where-Object {
                $ColumnName1258 = $_
                @($Rows1258 | Where-Object { Test-AbrVbazDisplayValue -Value $_.$ColumnName1258 }).Count -gt 0
            })

            if ($Columns1258.Count -lt 2) {
                foreach ($Row1258 in $Rows1258) {
                    if (-not $Row1258.PSObject.Properties['Value']) {
                        $Row1258 | Add-Member -NotePropertyName 'Value' -NotePropertyValue '--' -Force
                    }
                }
                $Columns1258 = @($Columns1258 + 'Value')
            }
            $TableParams1258['Columns'] = [string[]]$Columns1258
            if ($List1258) {
                $TableParams1258['ColumnWidths'] = 40, 60
            } else {
                $ColumnCount1258 = @($Columns1258).Count
                if ($ColumnCount1258 -ge 1) {
                    $Base1258 = [math]::Floor(100 / $ColumnCount1258)
                    $Widths1258 = @(for ($i1258 = 0; $i1258 -lt $ColumnCount1258; $i1258++) { $Base1258 })
                    $Remainder1258 = 100 - ($Base1258 * $ColumnCount1258)
                    for ($i1258 = 0; $i1258 -lt $Remainder1258; $i1258++) { $Widths1258[$i1258] += 1 }
                    $TableParams1258['ColumnWidths'] = [int[]]$Widths1258
                }
            }
            if ($Report.ShowTableCaptions) {
                $TableParams1258['Caption'] = "- $TableName1258"
            }

            if (-not $List1258 -and $TableChunkSize1258 -gt 0 -and $Rows1258.Count -gt $TableChunkSize1258) {
                Paragraph "$TableName1258 contains $($Rows1258.Count) records. Rendering the table in chunks of $TableChunkSize1258 rows."
                for ($Start1258 = 0; $Start1258 -lt $Rows1258.Count; $Start1258 += $TableChunkSize1258) {
                    $End1258 = [Math]::Min($Start1258 + $TableChunkSize1258 - 1, $Rows1258.Count - 1)
                    $ChunkRows1258 = @($Rows1258[$Start1258..$End1258])
                    $ChunkParams1258 = $TableParams1258.Clone()
                    $ChunkName1258 = "$TableName1258 (Rows $($Start1258 + 1)-$($End1258 + 1) of $($Rows1258.Count))"
                    $ChunkParams1258['Name'] = $ChunkName1258
                    if ($Report.ShowTableCaptions) {
                        $ChunkParams1258['Caption'] = "- $ChunkName1258"
                    }
                    $ChunkRows1258 | Table @ChunkParams1258
                }
            } else {
                $Rows1258 | Table @TableParams1258
            }
        }

        if ($InfoLevel.Infrastructure.Repositories -ge 2) {
            Section -Style Heading4 $LocalizedData.RepositoryDetails {
                foreach ($Repository in @($script:AbrVbazInventory.Repositories | Sort-Object { Get-AbrVbazPropertyValue -InputObject $_ -Name 'name' })) {
                    $RepositoryName = ConvertTo-AbrVbazDisplayValue -InputObject (Get-AbrVbazPropertyValue -InputObject $Repository -Name 'name' -Default 'Repository')
                    $RepositoryRows = (& {
    param ($InputObject)

    $Output = [ordered]@{}
    foreach ($PropertyName in @('name', 'repositoryType', 'environment', 'status', 'storageTier', 'azureStorageAccountName', 'azureStorageContainer', 'azureStorageFolder', 'enableEncryption', 'immutabilityEnabled', 'regionName', 'repositoryOwnership')) {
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
} $Repository)
                                        $TableName2139 = "Repository - $RepositoryName"
                    $Rows2139 = @($RepositoryRows)
                    $Rows2139 = @($Rows2139 | Where-Object {
                        $MeaningfulValues2139 = @($_.PSObject.Properties | Where-Object {
                            $_.Name -notlike '*__Style' -and (Test-AbrVbazDisplayValue -Value $_.Value)
                        })
                        $MeaningfulValues2139.Count -gt 0
                    })
                    if (-not $Rows2139) {
                        Paragraph "No $TableName2139 data was returned by the appliance."
                    } else {
                        $List2139 = $true
                        if ($List2139 -and $Rows2139.Count -gt 1) {
                            $MergedRow2139 = [ordered]@{}
                            foreach ($Row2139 in $Rows2139) {
                                foreach ($Property2139 in $Row2139.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                                    if ((Test-AbrVbazDisplayValue -Value $Property2139.Value) -and -not $MergedRow2139.Contains($Property2139.Name)) {
                                        $MergedRow2139[$Property2139.Name] = $Property2139.Value
                                        $StyleProperty2139 = $Row2139.PSObject.Properties["$($Property2139.Name)__Style"]
                                        if ($StyleProperty2139) {
                                            $MergedRow2139["$($Property2139.Name)__Style"] = $StyleProperty2139.Value
                                        }
                                    }
                                }
                            }
                            $Rows2139 = @([pscustomobject]$MergedRow2139)
                        }

                        $MaxTableRows2139 = 0
                        if ($Options.PSObject.Properties['MaxTableRows'] -and $Options.MaxTableRows) {
                            $MaxTableRows2139 = [int]$Options.MaxTableRows
                        }
                        if ($MaxTableRows2139 -gt 0 -and $Rows2139.Count -gt $MaxTableRows2139) {
                            Paragraph "$TableName2139 contains $($Rows2139.Count) records. Showing the first $MaxTableRows2139 records returned by the appliance. Increase Options.MaxTableRows or set it to 0 for the full table."
                            $Rows2139 = @($Rows2139 | Select-Object -First $MaxTableRows2139)
                        }

                        $TableChunkSize2139 = 0
                        if ($Options.PSObject.Properties['TableChunkSize'] -and $Options.TableChunkSize) {
                            $TableChunkSize2139 = [int]$Options.TableChunkSize
                        }

                        $TableParams2139 = @{
                            Name = $TableName2139
                            List = [bool]$List2139
                        }
                        $ColumnNames2139 = [ordered]@{}
                        foreach ($Row2139 in $Rows2139) {
                            foreach ($Property2139 in $Row2139.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                                if (-not $ColumnNames2139.Contains($Property2139.Name)) {
                                    $ColumnNames2139[$Property2139.Name] = $true
                                }
                            }
                        }
                        $Columns2139 = @($ColumnNames2139.Keys)
                        $Columns2139 = @($Columns2139 | Where-Object {
                            $ColumnName2139 = $_
                            @($Rows2139 | Where-Object { Test-AbrVbazDisplayValue -Value $_.$ColumnName2139 }).Count -gt 0
                        })

                        if ($Columns2139.Count -lt 2) {
                            foreach ($Row2139 in $Rows2139) {
                                if (-not $Row2139.PSObject.Properties['Value']) {
                                    $Row2139 | Add-Member -NotePropertyName 'Value' -NotePropertyValue '--' -Force
                                }
                            }
                            $Columns2139 = @($Columns2139 + 'Value')
                        }
                        $TableParams2139['Columns'] = [string[]]$Columns2139
                        if ($List2139) {
                            $TableParams2139['ColumnWidths'] = 40, 60
                        } else {
                            $ColumnCount2139 = @($Columns2139).Count
                            if ($ColumnCount2139 -ge 1) {
                                $Base2139 = [math]::Floor(100 / $ColumnCount2139)
                                $Widths2139 = @(for ($i2139 = 0; $i2139 -lt $ColumnCount2139; $i2139++) { $Base2139 })
                                $Remainder2139 = 100 - ($Base2139 * $ColumnCount2139)
                                for ($i2139 = 0; $i2139 -lt $Remainder2139; $i2139++) { $Widths2139[$i2139] += 1 }
                                $TableParams2139['ColumnWidths'] = [int[]]$Widths2139
                            }
                        }
                        if ($Report.ShowTableCaptions) {
                            $TableParams2139['Caption'] = "- $TableName2139"
                        }

                        if (-not $List2139 -and $TableChunkSize2139 -gt 0 -and $Rows2139.Count -gt $TableChunkSize2139) {
                            Paragraph "$TableName2139 contains $($Rows2139.Count) records. Rendering the table in chunks of $TableChunkSize2139 rows."
                            for ($Start2139 = 0; $Start2139 -lt $Rows2139.Count; $Start2139 += $TableChunkSize2139) {
                                $End2139 = [Math]::Min($Start2139 + $TableChunkSize2139 - 1, $Rows2139.Count - 1)
                                $ChunkRows2139 = @($Rows2139[$Start2139..$End2139])
                                $ChunkParams2139 = $TableParams2139.Clone()
                                $ChunkName2139 = "$TableName2139 (Rows $($Start2139 + 1)-$($End2139 + 1) of $($Rows2139.Count))"
                                $ChunkParams2139['Name'] = $ChunkName2139
                                if ($Report.ShowTableCaptions) {
                                    $ChunkParams2139['Caption'] = "- $ChunkName2139"
                                }
                                $ChunkRows2139 | Table @ChunkParams2139
                            }
                        } else {
                            $Rows2139 | Table @TableParams2139
                        }
                    }
                }
            }
        }

        if ($InfoLevel.Infrastructure.Repositories -ge 2) {
            if (@($script:AbrVbazInventory.VeeamVaults).Count -gt 0) {
                                $TableName2418 = 'Veeam Vaults'
                $Rows2418 = @((@($script:AbrVbazInventory.VeeamVaults) | ForEach-Object { (& {
    param ($InputObject)

    $Output = [ordered]@{}
    foreach ($PropertyName in @('name', 'regionName', 'subscriptionName', 'status', 'state', 'capacity', 'usedSpace')) {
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
                $Rows2418 = @($Rows2418 | Where-Object {
                    $MeaningfulValues2418 = @($_.PSObject.Properties | Where-Object {
                        $_.Name -notlike '*__Style' -and (Test-AbrVbazDisplayValue -Value $_.Value)
                    })
                    $MeaningfulValues2418.Count -gt 0
                })
                if (-not $Rows2418) {
                    Paragraph "No $TableName2418 data was returned by the appliance."
                } else {
                    $List2418 = $false
                    if ($List2418 -and $Rows2418.Count -gt 1) {
                        $MergedRow2418 = [ordered]@{}
                        foreach ($Row2418 in $Rows2418) {
                            foreach ($Property2418 in $Row2418.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                                if ((Test-AbrVbazDisplayValue -Value $Property2418.Value) -and -not $MergedRow2418.Contains($Property2418.Name)) {
                                    $MergedRow2418[$Property2418.Name] = $Property2418.Value
                                    $StyleProperty2418 = $Row2418.PSObject.Properties["$($Property2418.Name)__Style"]
                                    if ($StyleProperty2418) {
                                        $MergedRow2418["$($Property2418.Name)__Style"] = $StyleProperty2418.Value
                                    }
                                }
                            }
                        }
                        $Rows2418 = @([pscustomobject]$MergedRow2418)
                    }

                    $MaxTableRows2418 = 0
                    if ($Options.PSObject.Properties['MaxTableRows'] -and $Options.MaxTableRows) {
                        $MaxTableRows2418 = [int]$Options.MaxTableRows
                    }
                    if ($MaxTableRows2418 -gt 0 -and $Rows2418.Count -gt $MaxTableRows2418) {
                        Paragraph "$TableName2418 contains $($Rows2418.Count) records. Showing the first $MaxTableRows2418 records returned by the appliance. Increase Options.MaxTableRows or set it to 0 for the full table."
                        $Rows2418 = @($Rows2418 | Select-Object -First $MaxTableRows2418)
                    }

                    $TableChunkSize2418 = 0
                    if ($Options.PSObject.Properties['TableChunkSize'] -and $Options.TableChunkSize) {
                        $TableChunkSize2418 = [int]$Options.TableChunkSize
                    }

                    $TableParams2418 = @{
                        Name = $TableName2418
                        List = [bool]$List2418
                    }
                    $ColumnNames2418 = [ordered]@{}
                    foreach ($Row2418 in $Rows2418) {
                        foreach ($Property2418 in $Row2418.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                            if (-not $ColumnNames2418.Contains($Property2418.Name)) {
                                $ColumnNames2418[$Property2418.Name] = $true
                            }
                        }
                    }
                    $Columns2418 = @($ColumnNames2418.Keys)
                    $Columns2418 = @($Columns2418 | Where-Object {
                        $ColumnName2418 = $_
                        @($Rows2418 | Where-Object { Test-AbrVbazDisplayValue -Value $_.$ColumnName2418 }).Count -gt 0
                    })

                    if ($Columns2418.Count -lt 2) {
                        foreach ($Row2418 in $Rows2418) {
                            if (-not $Row2418.PSObject.Properties['Value']) {
                                $Row2418 | Add-Member -NotePropertyName 'Value' -NotePropertyValue '--' -Force
                            }
                        }
                        $Columns2418 = @($Columns2418 + 'Value')
                    }
                    $TableParams2418['Columns'] = [string[]]$Columns2418
                    if ($List2418) {
                        $TableParams2418['ColumnWidths'] = 40, 60
                    } else {
                        $ColumnCount2418 = @($Columns2418).Count
                        if ($ColumnCount2418 -ge 1) {
                            $Base2418 = [math]::Floor(100 / $ColumnCount2418)
                            $Widths2418 = @(for ($i2418 = 0; $i2418 -lt $ColumnCount2418; $i2418++) { $Base2418 })
                            $Remainder2418 = 100 - ($Base2418 * $ColumnCount2418)
                            for ($i2418 = 0; $i2418 -lt $Remainder2418; $i2418++) { $Widths2418[$i2418] += 1 }
                            $TableParams2418['ColumnWidths'] = [int[]]$Widths2418
                        }
                    }
                    if ($Report.ShowTableCaptions) {
                        $TableParams2418['Caption'] = "- $TableName2418"
                    }

                    if (-not $List2418 -and $TableChunkSize2418 -gt 0 -and $Rows2418.Count -gt $TableChunkSize2418) {
                        Paragraph "$TableName2418 contains $($Rows2418.Count) records. Rendering the table in chunks of $TableChunkSize2418 rows."
                        for ($Start2418 = 0; $Start2418 -lt $Rows2418.Count; $Start2418 += $TableChunkSize2418) {
                            $End2418 = [Math]::Min($Start2418 + $TableChunkSize2418 - 1, $Rows2418.Count - 1)
                            $ChunkRows2418 = @($Rows2418[$Start2418..$End2418])
                            $ChunkParams2418 = $TableParams2418.Clone()
                            $ChunkName2418 = "$TableName2418 (Rows $($Start2418 + 1)-$($End2418 + 1) of $($Rows2418.Count))"
                            $ChunkParams2418['Name'] = $ChunkName2418
                            if ($Report.ShowTableCaptions) {
                                $ChunkParams2418['Caption'] = "- $ChunkName2418"
                            }
                            $ChunkRows2418 | Table @ChunkParams2418
                        }
                    } else {
                        $Rows2418 | Table @TableParams2418
                    }
                }
            }
        }
    }
}
