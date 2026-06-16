function Get-AbrVbazConfigurationBackup {
    <#
    .SYNOPSIS
        Used by As Built Report to render the configuration backup sub-section for Veeam Backup for Microsoft Azure.
    .DESCRIPTION
        Documents the VBAZ configuration backup settings and restore points using PScribo.
    .NOTES
        Version:        0.1.0
        Author:         AsBuiltReport Community
        Github:         AsBuiltReport
    .LINK
        https://github.com/AsBuiltReport/AsBuiltReport.Veeam.VBAZ
    #>
    [CmdletBinding()]
    param ()

    if ($InfoLevel.System.ConfigurationBackup -lt 1) {
        return
    }

    $LocalizedData = $reportTranslate.GetAbrVbazConfigurationBackup

    Section -Style Heading3 $LocalizedData.Heading {
        # Inventory-count fields from the stats payload are noise in a configuration-backup section.
        $ConfigBackupNoise = @(
            'productinformationcount', 'productinformation', 'serviceaccountcount', 'sessioncount', 'size',
            'protectionpolicyvmcount', 'standardrepositorycount', 'archiverepositorycount',
            'vmpolicycount', 'sqlpolicycount', 'filesharepolicycount', 'cosmosdbpolicycount'
        )
        $ConfigRows = @($script:AbrVbazInventory.ConfigurationBackupSettings + $script:AbrVbazInventory.ConfigurationBackupStats) | ForEach-Object {
            $Row = (& {
    param ($InputObject)

    $Output = [ordered]@{}
    foreach ($PropertyName in @('isEnabled', 'enabled', 'lastResult', 'lastStatus', 'lastRun', 'nextRun', 'repositoryName', 'retentionPolicy', 'restorePointsCount')) {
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
            foreach ($PropertyName in @($Row.PSObject.Properties.Name)) {
                $Normalized = ($PropertyName -replace '[^A-Za-z0-9]', '').ToLowerInvariant()
                if ($ConfigBackupNoise -contains $Normalized) {
                    $Row.PSObject.Properties.Remove($PropertyName)
                }
            }
            $Row
        }
        if ($HealthCheck.System.ConfigurationBackup) {
            $ConfigRows | Where-Object { $_.Enabled -eq 'No' -or $_.'Is Enabled' -eq 'No' } | Set-Style -Style Warning -Property Enabled, 'Is Enabled'
            $ConfigRows | Where-Object { $_.'Last Result' -match 'Failed|Error' -or $_.'Last Status' -match 'Failed|Error' } | Set-Style -Style Critical -Property 'Last Result', 'Last Status'
        }
                $TableName2311 = 'Configuration Backup Settings'
        $Rows2311 = @($ConfigRows)
        $Rows2311 = @($Rows2311 | Where-Object {
            $MeaningfulValues2311 = @($_.PSObject.Properties | Where-Object {
                $_.Name -notlike '*__Style' -and (Test-AbrVbazDisplayValue -Value $_.Value)
            })
            $MeaningfulValues2311.Count -gt 0
        })
        if (-not $Rows2311) {
            Paragraph "No $TableName2311 data was returned by the appliance."
        } else {
            $List2311 = $true
            if ($List2311 -and $Rows2311.Count -gt 1) {
                $MergedRow2311 = [ordered]@{}
                foreach ($Row2311 in $Rows2311) {
                    foreach ($Property2311 in $Row2311.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                        if ((Test-AbrVbazDisplayValue -Value $Property2311.Value) -and -not $MergedRow2311.Contains($Property2311.Name)) {
                            $MergedRow2311[$Property2311.Name] = $Property2311.Value
                            $StyleProperty2311 = $Row2311.PSObject.Properties["$($Property2311.Name)__Style"]
                            if ($StyleProperty2311) {
                                $MergedRow2311["$($Property2311.Name)__Style"] = $StyleProperty2311.Value
                            }
                        }
                    }
                }
                $Rows2311 = @([pscustomobject]$MergedRow2311)
            }

            $MaxTableRows2311 = 0
            if ($Options.PSObject.Properties['MaxTableRows'] -and $Options.MaxTableRows) {
                $MaxTableRows2311 = [int]$Options.MaxTableRows
            }
            if ($MaxTableRows2311 -gt 0 -and $Rows2311.Count -gt $MaxTableRows2311) {
                Paragraph "$TableName2311 contains $($Rows2311.Count) records. Showing the first $MaxTableRows2311 records returned by the appliance. Increase Options.MaxTableRows or set it to 0 for the full table."
                $Rows2311 = @($Rows2311 | Select-Object -First $MaxTableRows2311)
            }

            $TableChunkSize2311 = 0
            if ($Options.PSObject.Properties['TableChunkSize'] -and $Options.TableChunkSize) {
                $TableChunkSize2311 = [int]$Options.TableChunkSize
            }

            $TableParams2311 = @{
                Name = $TableName2311
                List = [bool]$List2311
            }
            $ColumnNames2311 = [ordered]@{}
            foreach ($Row2311 in $Rows2311) {
                foreach ($Property2311 in $Row2311.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                    if (-not $ColumnNames2311.Contains($Property2311.Name)) {
                        $ColumnNames2311[$Property2311.Name] = $true
                    }
                }
            }
            $Columns2311 = @($ColumnNames2311.Keys)
            $Columns2311 = @($Columns2311 | Where-Object {
                $ColumnName2311 = $_
                @($Rows2311 | Where-Object { Test-AbrVbazDisplayValue -Value $_.$ColumnName2311 }).Count -gt 0
            })

            if ($Columns2311.Count -lt 2) {
                foreach ($Row2311 in $Rows2311) {
                    if (-not $Row2311.PSObject.Properties['Value']) {
                        $Row2311 | Add-Member -NotePropertyName 'Value' -NotePropertyValue '--' -Force
                    }
                }
                $Columns2311 = @($Columns2311 + 'Value')
            }
            $TableParams2311['Columns'] = [string[]]$Columns2311
            if ($List2311) {
                $TableParams2311['ColumnWidths'] = 40, 60
            } else {
                $ColumnCount2311 = @($Columns2311).Count
                if ($ColumnCount2311 -ge 1) {
                    $Base2311 = [math]::Floor(100 / $ColumnCount2311)
                    $Widths2311 = @(for ($i2311 = 0; $i2311 -lt $ColumnCount2311; $i2311++) { $Base2311 })
                    $Remainder2311 = 100 - ($Base2311 * $ColumnCount2311)
                    for ($i2311 = 0; $i2311 -lt $Remainder2311; $i2311++) { $Widths2311[$i2311] += 1 }
                    $TableParams2311['ColumnWidths'] = [int[]]$Widths2311
                }
            }
            if ($Report.ShowTableCaptions) {
                $TableParams2311['Caption'] = "- $TableName2311"
            }

            if (-not $List2311 -and $TableChunkSize2311 -gt 0 -and $Rows2311.Count -gt $TableChunkSize2311) {
                Paragraph "$TableName2311 contains $($Rows2311.Count) records. Rendering the table in chunks of $TableChunkSize2311 rows."
                for ($Start2311 = 0; $Start2311 -lt $Rows2311.Count; $Start2311 += $TableChunkSize2311) {
                    $End2311 = [Math]::Min($Start2311 + $TableChunkSize2311 - 1, $Rows2311.Count - 1)
                    $ChunkRows2311 = @($Rows2311[$Start2311..$End2311])
                    $ChunkParams2311 = $TableParams2311.Clone()
                    $ChunkName2311 = "$TableName2311 (Rows $($Start2311 + 1)-$($End2311 + 1) of $($Rows2311.Count))"
                    $ChunkParams2311['Name'] = $ChunkName2311
                    if ($Report.ShowTableCaptions) {
                        $ChunkParams2311['Caption'] = "- $ChunkName2311"
                    }
                    $ChunkRows2311 | Table @ChunkParams2311
                }
            } else {
                $Rows2311 | Table @TableParams2311
            }
        }

        if ($InfoLevel.System.ConfigurationBackup -ge 2) {
            if (@($script:AbrVbazInventory.ConfigurationBackupRestorePoints).Count -gt 0) {
                                $TableName2565 = 'Configuration Backup Restore Points'
                $Rows2565 = @((@($script:AbrVbazInventory.ConfigurationBackupRestorePoints) | ForEach-Object { (& {
    param ($InputObject)

    $Output = [ordered]@{}
    foreach ($PropertyName in @('creationTime', 'creationDate', 'description', 'repositoryName', 'size')) {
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
                $Rows2565 = @($Rows2565 | Where-Object {
                    $MeaningfulValues2565 = @($_.PSObject.Properties | Where-Object {
                        $_.Name -notlike '*__Style' -and (Test-AbrVbazDisplayValue -Value $_.Value)
                    })
                    $MeaningfulValues2565.Count -gt 0
                })
                if (-not $Rows2565) {
                    Paragraph "No $TableName2565 data was returned by the appliance."
                } else {
                    $List2565 = $false
                    if ($List2565 -and $Rows2565.Count -gt 1) {
                        $MergedRow2565 = [ordered]@{}
                        foreach ($Row2565 in $Rows2565) {
                            foreach ($Property2565 in $Row2565.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                                if ((Test-AbrVbazDisplayValue -Value $Property2565.Value) -and -not $MergedRow2565.Contains($Property2565.Name)) {
                                    $MergedRow2565[$Property2565.Name] = $Property2565.Value
                                    $StyleProperty2565 = $Row2565.PSObject.Properties["$($Property2565.Name)__Style"]
                                    if ($StyleProperty2565) {
                                        $MergedRow2565["$($Property2565.Name)__Style"] = $StyleProperty2565.Value
                                    }
                                }
                            }
                        }
                        $Rows2565 = @([pscustomobject]$MergedRow2565)
                    }

                    $MaxTableRows2565 = 0
                    if ($Options.PSObject.Properties['MaxTableRows'] -and $Options.MaxTableRows) {
                        $MaxTableRows2565 = [int]$Options.MaxTableRows
                    }
                    if ($MaxTableRows2565 -gt 0 -and $Rows2565.Count -gt $MaxTableRows2565) {
                        Paragraph "$TableName2565 contains $($Rows2565.Count) records. Showing the first $MaxTableRows2565 records returned by the appliance. Increase Options.MaxTableRows or set it to 0 for the full table."
                        $Rows2565 = @($Rows2565 | Select-Object -First $MaxTableRows2565)
                    }

                    $TableChunkSize2565 = 0
                    if ($Options.PSObject.Properties['TableChunkSize'] -and $Options.TableChunkSize) {
                        $TableChunkSize2565 = [int]$Options.TableChunkSize
                    }

                    $TableParams2565 = @{
                        Name = $TableName2565
                        List = [bool]$List2565
                    }
                    $ColumnNames2565 = [ordered]@{}
                    foreach ($Row2565 in $Rows2565) {
                        foreach ($Property2565 in $Row2565.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                            if (-not $ColumnNames2565.Contains($Property2565.Name)) {
                                $ColumnNames2565[$Property2565.Name] = $true
                            }
                        }
                    }
                    $Columns2565 = @($ColumnNames2565.Keys)
                    $Columns2565 = @($Columns2565 | Where-Object {
                        $ColumnName2565 = $_
                        @($Rows2565 | Where-Object { Test-AbrVbazDisplayValue -Value $_.$ColumnName2565 }).Count -gt 0
                    })

                    if ($Columns2565.Count -lt 2) {
                        foreach ($Row2565 in $Rows2565) {
                            if (-not $Row2565.PSObject.Properties['Value']) {
                                $Row2565 | Add-Member -NotePropertyName 'Value' -NotePropertyValue '--' -Force
                            }
                        }
                        $Columns2565 = @($Columns2565 + 'Value')
                    }
                    $TableParams2565['Columns'] = [string[]]$Columns2565
                    if ($List2565) {
                        $TableParams2565['ColumnWidths'] = 40, 60
                    } else {
                        $ColumnCount2565 = @($Columns2565).Count
                        if ($ColumnCount2565 -ge 1) {
                            $Base2565 = [math]::Floor(100 / $ColumnCount2565)
                            $Widths2565 = @(for ($i2565 = 0; $i2565 -lt $ColumnCount2565; $i2565++) { $Base2565 })
                            $Remainder2565 = 100 - ($Base2565 * $ColumnCount2565)
                            for ($i2565 = 0; $i2565 -lt $Remainder2565; $i2565++) { $Widths2565[$i2565] += 1 }
                            $TableParams2565['ColumnWidths'] = [int[]]$Widths2565
                        }
                    }
                    if ($Report.ShowTableCaptions) {
                        $TableParams2565['Caption'] = "- $TableName2565"
                    }

                    if (-not $List2565 -and $TableChunkSize2565 -gt 0 -and $Rows2565.Count -gt $TableChunkSize2565) {
                        Paragraph "$TableName2565 contains $($Rows2565.Count) records. Rendering the table in chunks of $TableChunkSize2565 rows."
                        for ($Start2565 = 0; $Start2565 -lt $Rows2565.Count; $Start2565 += $TableChunkSize2565) {
                            $End2565 = [Math]::Min($Start2565 + $TableChunkSize2565 - 1, $Rows2565.Count - 1)
                            $ChunkRows2565 = @($Rows2565[$Start2565..$End2565])
                            $ChunkParams2565 = $TableParams2565.Clone()
                            $ChunkName2565 = "$TableName2565 (Rows $($Start2565 + 1)-$($End2565 + 1) of $($Rows2565.Count))"
                            $ChunkParams2565['Name'] = $ChunkName2565
                            if ($Report.ShowTableCaptions) {
                                $ChunkParams2565['Caption'] = "- $ChunkName2565"
                            }
                            $ChunkRows2565 | Table @ChunkParams2565
                        }
                    } else {
                        $Rows2565 | Table @TableParams2565
                    }
                }
            }
        }
    }
}
