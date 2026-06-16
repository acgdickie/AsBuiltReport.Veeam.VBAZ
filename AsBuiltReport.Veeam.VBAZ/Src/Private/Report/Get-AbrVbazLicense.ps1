function Get-AbrVbazLicense {
    <#
    .SYNOPSIS
        Used by As Built Report to render the license sub-section for Veeam Backup for Microsoft Azure.
    .DESCRIPTION
        Documents the VBAZ license summary and licensed resources using PScribo.
    .NOTES
        Version:        0.1.0
        Author:         AsBuiltReport Community
        Github:         AsBuiltReport
    .LINK
        https://github.com/AsBuiltReport/AsBuiltReport.Veeam.VBAZ
    #>
    [CmdletBinding()]
    param ()

    if ($InfoLevel.System.License -lt 1) {
        return
    }

    $LocalizedData = $reportTranslate.GetAbrVbazLicense

    Section -Style Heading3 $LocalizedData.Heading {
        $LicenseRows = @($script:AbrVbazInventory.License) | ForEach-Object {
            (& {
    param ($InputObject)

    $Output = [ordered]@{}
    foreach ($PropertyName in @('licenseType', 'isFreeEdition', 'totalInstancesUses', 'vmsInstancesUses', 'sqlInstancesUses', 'fileShareInstancesUses', 'cosmosDbInstancesUses', 'instances', 'gracePeriodDays')) {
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
        if ($HealthCheck.System.License) {
            $LicenseRows | Where-Object { $_.Status -match 'Expired|Invalid|Warning' -or $_.State -match 'Expired|Invalid|Warning' } | Set-Style -Style Critical -Property Status, State
        }
                $TableName1265 = 'VBAZ License'
        $Rows1265 = @($LicenseRows)
        $Rows1265 = @($Rows1265 | Where-Object {
            $MeaningfulValues1265 = @($_.PSObject.Properties | Where-Object {
                $_.Name -notlike '*__Style' -and (Test-AbrVbazDisplayValue -Value $_.Value)
            })
            $MeaningfulValues1265.Count -gt 0
        })
        if (-not $Rows1265) {
            Paragraph "No $TableName1265 data was returned by the appliance."
        } else {
            $List1265 = $true
            if ($List1265 -and $Rows1265.Count -gt 1) {
                $MergedRow1265 = [ordered]@{}
                foreach ($Row1265 in $Rows1265) {
                    foreach ($Property1265 in $Row1265.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                        if ((Test-AbrVbazDisplayValue -Value $Property1265.Value) -and -not $MergedRow1265.Contains($Property1265.Name)) {
                            $MergedRow1265[$Property1265.Name] = $Property1265.Value
                            $StyleProperty1265 = $Row1265.PSObject.Properties["$($Property1265.Name)__Style"]
                            if ($StyleProperty1265) {
                                $MergedRow1265["$($Property1265.Name)__Style"] = $StyleProperty1265.Value
                            }
                        }
                    }
                }
                $Rows1265 = @([pscustomobject]$MergedRow1265)
            }

            $MaxTableRows1265 = 0
            if ($Options.PSObject.Properties['MaxTableRows'] -and $Options.MaxTableRows) {
                $MaxTableRows1265 = [int]$Options.MaxTableRows
            }
            if ($MaxTableRows1265 -gt 0 -and $Rows1265.Count -gt $MaxTableRows1265) {
                Paragraph "$TableName1265 contains $($Rows1265.Count) records. Showing the first $MaxTableRows1265 records returned by the appliance. Increase Options.MaxTableRows or set it to 0 for the full table."
                $Rows1265 = @($Rows1265 | Select-Object -First $MaxTableRows1265)
            }

            $TableChunkSize1265 = 0
            if ($Options.PSObject.Properties['TableChunkSize'] -and $Options.TableChunkSize) {
                $TableChunkSize1265 = [int]$Options.TableChunkSize
            }

            $TableParams1265 = @{
                Name = $TableName1265
                List = [bool]$List1265
            }
            $ColumnNames1265 = [ordered]@{}
            foreach ($Row1265 in $Rows1265) {
                foreach ($Property1265 in $Row1265.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                    if (-not $ColumnNames1265.Contains($Property1265.Name)) {
                        $ColumnNames1265[$Property1265.Name] = $true
                    }
                }
            }
            $Columns1265 = @($ColumnNames1265.Keys)
            $Columns1265 = @($Columns1265 | Where-Object {
                $ColumnName1265 = $_
                @($Rows1265 | Where-Object { Test-AbrVbazDisplayValue -Value $_.$ColumnName1265 }).Count -gt 0
            })

            if ($Columns1265.Count -lt 2) {
                foreach ($Row1265 in $Rows1265) {
                    if (-not $Row1265.PSObject.Properties['Value']) {
                        $Row1265 | Add-Member -NotePropertyName 'Value' -NotePropertyValue '--' -Force
                    }
                }
                $Columns1265 = @($Columns1265 + 'Value')
            }
            $TableParams1265['Columns'] = [string[]]$Columns1265
            if ($List1265) {
                $TableParams1265['ColumnWidths'] = 40, 60
            } else {
                $ColumnCount1265 = @($Columns1265).Count
                if ($ColumnCount1265 -ge 1) {
                    $Base1265 = [math]::Floor(100 / $ColumnCount1265)
                    $Widths1265 = @(for ($i1265 = 0; $i1265 -lt $ColumnCount1265; $i1265++) { $Base1265 })
                    $Remainder1265 = 100 - ($Base1265 * $ColumnCount1265)
                    for ($i1265 = 0; $i1265 -lt $Remainder1265; $i1265++) { $Widths1265[$i1265] += 1 }
                    $TableParams1265['ColumnWidths'] = [int[]]$Widths1265
                }
            }
            if ($Report.ShowTableCaptions) {
                $TableParams1265['Caption'] = "- $TableName1265"
            }

            if (-not $List1265 -and $TableChunkSize1265 -gt 0 -and $Rows1265.Count -gt $TableChunkSize1265) {
                Paragraph "$TableName1265 contains $($Rows1265.Count) records. Rendering the table in chunks of $TableChunkSize1265 rows."
                for ($Start1265 = 0; $Start1265 -lt $Rows1265.Count; $Start1265 += $TableChunkSize1265) {
                    $End1265 = [Math]::Min($Start1265 + $TableChunkSize1265 - 1, $Rows1265.Count - 1)
                    $ChunkRows1265 = @($Rows1265[$Start1265..$End1265])
                    $ChunkParams1265 = $TableParams1265.Clone()
                    $ChunkName1265 = "$TableName1265 (Rows $($Start1265 + 1)-$($End1265 + 1) of $($Rows1265.Count))"
                    $ChunkParams1265['Name'] = $ChunkName1265
                    if ($Report.ShowTableCaptions) {
                        $ChunkParams1265['Caption'] = "- $ChunkName1265"
                    }
                    $ChunkRows1265 | Table @ChunkParams1265
                }
            } else {
                $Rows1265 | Table @TableParams1265
            }
        }

        if ($InfoLevel.System.License -ge 2) {
            $Resources = @($script:AbrVbazInventory.LicenseResources) | ForEach-Object {
                (& {
    param ($InputObject)

    $Output = [ordered]@{}
    foreach ($PropertyName in @('name', 'resourceType', 'lastBackupTime', 'licensedState', 'cost')) {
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
            Section -Style NOTOCHeading4 'Licensed Resources Overview' {
                $Chart = New-AbrVbazCountChart -Title 'Licensed Resource Records' -CountObjects @(
                    [pscustomobject][ordered]@{ Name = 'License Resources'; Total = @($script:AbrVbazInventory.LicenseResources).Count }
                )
                if ($Chart) {
                    Image -Text 'License Resource Chart' -Align Center -Percent 100 -Base64 $Chart
                }
            }
                        $TableName2118 = 'VBAZ Licensed Resources'
            $Rows2118 = @($Resources)
            $Rows2118 = @($Rows2118 | Where-Object {
                $MeaningfulValues2118 = @($_.PSObject.Properties | Where-Object {
                    $_.Name -notlike '*__Style' -and (Test-AbrVbazDisplayValue -Value $_.Value)
                })
                $MeaningfulValues2118.Count -gt 0
            })
            if (-not $Rows2118) {
                Paragraph "No $TableName2118 data was returned by the appliance."
            } else {
                $List2118 = $false
                if ($List2118 -and $Rows2118.Count -gt 1) {
                    $MergedRow2118 = [ordered]@{}
                    foreach ($Row2118 in $Rows2118) {
                        foreach ($Property2118 in $Row2118.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                            if ((Test-AbrVbazDisplayValue -Value $Property2118.Value) -and -not $MergedRow2118.Contains($Property2118.Name)) {
                                $MergedRow2118[$Property2118.Name] = $Property2118.Value
                                $StyleProperty2118 = $Row2118.PSObject.Properties["$($Property2118.Name)__Style"]
                                if ($StyleProperty2118) {
                                    $MergedRow2118["$($Property2118.Name)__Style"] = $StyleProperty2118.Value
                                }
                            }
                        }
                    }
                    $Rows2118 = @([pscustomobject]$MergedRow2118)
                }

                $MaxTableRows2118 = 0
                if ($Options.PSObject.Properties['MaxTableRows'] -and $Options.MaxTableRows) {
                    $MaxTableRows2118 = [int]$Options.MaxTableRows
                }
                if ($MaxTableRows2118 -gt 0 -and $Rows2118.Count -gt $MaxTableRows2118) {
                    Paragraph "$TableName2118 contains $($Rows2118.Count) records. Showing the first $MaxTableRows2118 records returned by the appliance. Increase Options.MaxTableRows or set it to 0 for the full table."
                    $Rows2118 = @($Rows2118 | Select-Object -First $MaxTableRows2118)
                }

                $TableChunkSize2118 = 0
                if ($Options.PSObject.Properties['TableChunkSize'] -and $Options.TableChunkSize) {
                    $TableChunkSize2118 = [int]$Options.TableChunkSize
                }

                $TableParams2118 = @{
                    Name = $TableName2118
                    List = [bool]$List2118
                }
                $ColumnNames2118 = [ordered]@{}
                foreach ($Row2118 in $Rows2118) {
                    foreach ($Property2118 in $Row2118.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                        if (-not $ColumnNames2118.Contains($Property2118.Name)) {
                            $ColumnNames2118[$Property2118.Name] = $true
                        }
                    }
                }
                $Columns2118 = @($ColumnNames2118.Keys)
                $Columns2118 = @($Columns2118 | Where-Object {
                    $ColumnName2118 = $_
                    @($Rows2118 | Where-Object { Test-AbrVbazDisplayValue -Value $_.$ColumnName2118 }).Count -gt 0
                })

                if ($Columns2118.Count -lt 2) {
                    foreach ($Row2118 in $Rows2118) {
                        if (-not $Row2118.PSObject.Properties['Value']) {
                            $Row2118 | Add-Member -NotePropertyName 'Value' -NotePropertyValue '--' -Force
                        }
                    }
                    $Columns2118 = @($Columns2118 + 'Value')
                }
                $TableParams2118['Columns'] = [string[]]$Columns2118
                if ($List2118) {
                    $TableParams2118['ColumnWidths'] = 40, 60
                } else {
                    $ColumnCount2118 = @($Columns2118).Count
                    if ($ColumnCount2118 -ge 1) {
                        $Base2118 = [math]::Floor(100 / $ColumnCount2118)
                        $Widths2118 = @(for ($i2118 = 0; $i2118 -lt $ColumnCount2118; $i2118++) { $Base2118 })
                        $Remainder2118 = 100 - ($Base2118 * $ColumnCount2118)
                        for ($i2118 = 0; $i2118 -lt $Remainder2118; $i2118++) { $Widths2118[$i2118] += 1 }
                        $TableParams2118['ColumnWidths'] = [int[]]$Widths2118
                    }
                }
                if ($Report.ShowTableCaptions) {
                    $TableParams2118['Caption'] = "- $TableName2118"
                }

                if (-not $List2118 -and $TableChunkSize2118 -gt 0 -and $Rows2118.Count -gt $TableChunkSize2118) {
                    Paragraph "$TableName2118 contains $($Rows2118.Count) records. Rendering the table in chunks of $TableChunkSize2118 rows."
                    for ($Start2118 = 0; $Start2118 -lt $Rows2118.Count; $Start2118 += $TableChunkSize2118) {
                        $End2118 = [Math]::Min($Start2118 + $TableChunkSize2118 - 1, $Rows2118.Count - 1)
                        $ChunkRows2118 = @($Rows2118[$Start2118..$End2118])
                        $ChunkParams2118 = $TableParams2118.Clone()
                        $ChunkName2118 = "$TableName2118 (Rows $($Start2118 + 1)-$($End2118 + 1) of $($Rows2118.Count))"
                        $ChunkParams2118['Name'] = $ChunkName2118
                        if ($Report.ShowTableCaptions) {
                            $ChunkParams2118['Caption'] = "- $ChunkName2118"
                        }
                        $ChunkRows2118 | Table @ChunkParams2118
                    }
                } else {
                    $Rows2118 | Table @TableParams2118
                }
            }
        }
    }
}
