function Get-AbrVbazWorker {
    <#
    .SYNOPSIS
        Used by As Built Report to render the Workers sub-section for Veeam Backup for Microsoft Azure.
    .DESCRIPTION
        Documents the worker network configuration, profiles, statistics and details used by the VBAZ appliance using PScribo.
    .NOTES
        Version:        0.1.0
        Author:         AsBuiltReport Community
        Github:         AsBuiltReport
    .LINK
        https://github.com/AsBuiltReport/AsBuiltReport.Veeam.VBAZ
    #>
    [CmdletBinding()]
    param ()

    if ($InfoLevel.Infrastructure.Workers -lt 1) {
        return
    }

    $LocalizedData = $reportTranslate.GetAbrVbazWorker

    Section -Style Heading3 $LocalizedData.Heading {
        if ($InfoLevel.Infrastructure.Workers -ge 2) {
            if (@($script:AbrVbazInventory.WorkerNetworkConfiguration).Count -gt 0) {
                Section -Style Heading4 $LocalizedData.WorkerNetworkConfiguration {
                    foreach ($WorkerNetwork in @($script:AbrVbazInventory.WorkerNetworkConfiguration | Sort-Object { Get-AbrVbazPropertyValue -InputObject $_ -Name @('regionName', 'virtualNetworkName', 'subnetName') })) {
                        $WorkerNetworkName = ConvertTo-AbrVbazDisplayValue -InputObject (Get-AbrVbazPropertyValue -InputObject $WorkerNetwork -Name @('regionName', 'virtualNetworkName', 'subnetName') -Default 'Worker Network')
                                                $TableName1424 = "Worker Network - $WorkerNetworkName"
                        $Rows1424 = @(((& {
    param ($InputObject)

    $Output = [ordered]@{}
    foreach ($PropertyName in @('regionName', 'virtualNetworkName', 'subnetName', 'networkSecurityGroupName')) {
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
} $WorkerNetwork)))
                        $Rows1424 = @($Rows1424 | Where-Object {
                            $MeaningfulValues1424 = @($_.PSObject.Properties | Where-Object {
                                $_.Name -notlike '*__Style' -and (Test-AbrVbazDisplayValue -Value $_.Value)
                            })
                            $MeaningfulValues1424.Count -gt 0
                        })
                        if (-not $Rows1424) {
                            Paragraph "No $TableName1424 data was returned by the appliance."
                        } else {
                            $List1424 = $true
                            if ($List1424 -and $Rows1424.Count -gt 1) {
                                $MergedRow1424 = [ordered]@{}
                                foreach ($Row1424 in $Rows1424) {
                                    foreach ($Property1424 in $Row1424.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                                        if ((Test-AbrVbazDisplayValue -Value $Property1424.Value) -and -not $MergedRow1424.Contains($Property1424.Name)) {
                                            $MergedRow1424[$Property1424.Name] = $Property1424.Value
                                            $StyleProperty1424 = $Row1424.PSObject.Properties["$($Property1424.Name)__Style"]
                                            if ($StyleProperty1424) {
                                                $MergedRow1424["$($Property1424.Name)__Style"] = $StyleProperty1424.Value
                                            }
                                        }
                                    }
                                }
                                $Rows1424 = @([pscustomobject]$MergedRow1424)
                            }

                            $MaxTableRows1424 = 0
                            if ($Options.PSObject.Properties['MaxTableRows'] -and $Options.MaxTableRows) {
                                $MaxTableRows1424 = [int]$Options.MaxTableRows
                            }
                            if ($MaxTableRows1424 -gt 0 -and $Rows1424.Count -gt $MaxTableRows1424) {
                                Paragraph "$TableName1424 contains $($Rows1424.Count) records. Showing the first $MaxTableRows1424 records returned by the appliance. Increase Options.MaxTableRows or set it to 0 for the full table."
                                $Rows1424 = @($Rows1424 | Select-Object -First $MaxTableRows1424)
                            }

                            $TableChunkSize1424 = 0
                            if ($Options.PSObject.Properties['TableChunkSize'] -and $Options.TableChunkSize) {
                                $TableChunkSize1424 = [int]$Options.TableChunkSize
                            }

                            $TableParams1424 = @{
                                Name = $TableName1424
                                List = [bool]$List1424
                            }
                            $ColumnNames1424 = [ordered]@{}
                            foreach ($Row1424 in $Rows1424) {
                                foreach ($Property1424 in $Row1424.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                                    if (-not $ColumnNames1424.Contains($Property1424.Name)) {
                                        $ColumnNames1424[$Property1424.Name] = $true
                                    }
                                }
                            }
                            $Columns1424 = @($ColumnNames1424.Keys)
                            $Columns1424 = @($Columns1424 | Where-Object {
                                $ColumnName1424 = $_
                                @($Rows1424 | Where-Object { Test-AbrVbazDisplayValue -Value $_.$ColumnName1424 }).Count -gt 0
                            })

                            if ($Columns1424.Count -lt 2) {
                                foreach ($Row1424 in $Rows1424) {
                                    if (-not $Row1424.PSObject.Properties['Value']) {
                                        $Row1424 | Add-Member -NotePropertyName 'Value' -NotePropertyValue '--' -Force
                                    }
                                }
                                $Columns1424 = @($Columns1424 + 'Value')
                            }
                            $TableParams1424['Columns'] = [string[]]$Columns1424
                            if ($List1424) {
                                $TableParams1424['ColumnWidths'] = 40, 60
                            } else {
                                $ColumnCount1424 = @($Columns1424).Count
                                if ($ColumnCount1424 -ge 1) {
                                    $Base1424 = [math]::Floor(100 / $ColumnCount1424)
                                    $Widths1424 = @(for ($i1424 = 0; $i1424 -lt $ColumnCount1424; $i1424++) { $Base1424 })
                                    $Remainder1424 = 100 - ($Base1424 * $ColumnCount1424)
                                    for ($i1424 = 0; $i1424 -lt $Remainder1424; $i1424++) { $Widths1424[$i1424] += 1 }
                                    $TableParams1424['ColumnWidths'] = [int[]]$Widths1424
                                }
                            }
                            if ($Report.ShowTableCaptions) {
                                $TableParams1424['Caption'] = "- $TableName1424"
                            }

                            if (-not $List1424 -and $TableChunkSize1424 -gt 0 -and $Rows1424.Count -gt $TableChunkSize1424) {
                                Paragraph "$TableName1424 contains $($Rows1424.Count) records. Rendering the table in chunks of $TableChunkSize1424 rows."
                                for ($Start1424 = 0; $Start1424 -lt $Rows1424.Count; $Start1424 += $TableChunkSize1424) {
                                    $End1424 = [Math]::Min($Start1424 + $TableChunkSize1424 - 1, $Rows1424.Count - 1)
                                    $ChunkRows1424 = @($Rows1424[$Start1424..$End1424])
                                    $ChunkParams1424 = $TableParams1424.Clone()
                                    $ChunkName1424 = "$TableName1424 (Rows $($Start1424 + 1)-$($End1424 + 1) of $($Rows1424.Count))"
                                    $ChunkParams1424['Name'] = $ChunkName1424
                                    if ($Report.ShowTableCaptions) {
                                        $ChunkParams1424['Caption'] = "- $ChunkName1424"
                                    }
                                    $ChunkRows1424 | Table @ChunkParams1424
                                }
                            } else {
                                $Rows1424 | Table @TableParams1424
                            }
                        }
                    }
                }
            }
            if (@($script:AbrVbazInventory.WorkerProfiles).Count -gt 0) {
                Section -Style Heading4 $LocalizedData.WorkerProfiles {
                                        $TableName1884 = 'Worker Profiles'
                    $Rows1884 = @((@($script:AbrVbazInventory.WorkerProfiles) | ForEach-Object { (& {
    param ($InputObject)

    $Output = [ordered]@{}
    foreach ($PropertyName in @('regionName', 'vmSize', 'networkName', 'subnetName', 'resourceGroupName')) {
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
                    $Rows1884 = @($Rows1884 | Where-Object {
                        $MeaningfulValues1884 = @($_.PSObject.Properties | Where-Object {
                            $_.Name -notlike '*__Style' -and (Test-AbrVbazDisplayValue -Value $_.Value)
                        })
                        $MeaningfulValues1884.Count -gt 0
                    })
                    if (-not $Rows1884) {
                        Paragraph "No $TableName1884 data was returned by the appliance."
                    } else {
                        $List1884 = $false
                        if ($List1884 -and $Rows1884.Count -gt 1) {
                            $MergedRow1884 = [ordered]@{}
                            foreach ($Row1884 in $Rows1884) {
                                foreach ($Property1884 in $Row1884.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                                    if ((Test-AbrVbazDisplayValue -Value $Property1884.Value) -and -not $MergedRow1884.Contains($Property1884.Name)) {
                                        $MergedRow1884[$Property1884.Name] = $Property1884.Value
                                        $StyleProperty1884 = $Row1884.PSObject.Properties["$($Property1884.Name)__Style"]
                                        if ($StyleProperty1884) {
                                            $MergedRow1884["$($Property1884.Name)__Style"] = $StyleProperty1884.Value
                                        }
                                    }
                                }
                            }
                            $Rows1884 = @([pscustomobject]$MergedRow1884)
                        }

                        $MaxTableRows1884 = 0
                        if ($Options.PSObject.Properties['MaxTableRows'] -and $Options.MaxTableRows) {
                            $MaxTableRows1884 = [int]$Options.MaxTableRows
                        }
                        if ($MaxTableRows1884 -gt 0 -and $Rows1884.Count -gt $MaxTableRows1884) {
                            Paragraph "$TableName1884 contains $($Rows1884.Count) records. Showing the first $MaxTableRows1884 records returned by the appliance. Increase Options.MaxTableRows or set it to 0 for the full table."
                            $Rows1884 = @($Rows1884 | Select-Object -First $MaxTableRows1884)
                        }

                        $TableChunkSize1884 = 0
                        if ($Options.PSObject.Properties['TableChunkSize'] -and $Options.TableChunkSize) {
                            $TableChunkSize1884 = [int]$Options.TableChunkSize
                        }

                        $TableParams1884 = @{
                            Name = $TableName1884
                            List = [bool]$List1884
                        }
                        $ColumnNames1884 = [ordered]@{}
                        foreach ($Row1884 in $Rows1884) {
                            foreach ($Property1884 in $Row1884.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                                if (-not $ColumnNames1884.Contains($Property1884.Name)) {
                                    $ColumnNames1884[$Property1884.Name] = $true
                                }
                            }
                        }
                        $Columns1884 = @($ColumnNames1884.Keys)
                        $Columns1884 = @($Columns1884 | Where-Object {
                            $ColumnName1884 = $_
                            @($Rows1884 | Where-Object { Test-AbrVbazDisplayValue -Value $_.$ColumnName1884 }).Count -gt 0
                        })

                        if ($Columns1884.Count -lt 2) {
                            foreach ($Row1884 in $Rows1884) {
                                if (-not $Row1884.PSObject.Properties['Value']) {
                                    $Row1884 | Add-Member -NotePropertyName 'Value' -NotePropertyValue '--' -Force
                                }
                            }
                            $Columns1884 = @($Columns1884 + 'Value')
                        }
                        $TableParams1884['Columns'] = [string[]]$Columns1884
                        if ($List1884) {
                            $TableParams1884['ColumnWidths'] = 40, 60
                        } else {
                            $ColumnCount1884 = @($Columns1884).Count
                            if ($ColumnCount1884 -ge 1) {
                                $Base1884 = [math]::Floor(100 / $ColumnCount1884)
                                $Widths1884 = @(for ($i1884 = 0; $i1884 -lt $ColumnCount1884; $i1884++) { $Base1884 })
                                $Remainder1884 = 100 - ($Base1884 * $ColumnCount1884)
                                for ($i1884 = 0; $i1884 -lt $Remainder1884; $i1884++) { $Widths1884[$i1884] += 1 }
                                $TableParams1884['ColumnWidths'] = [int[]]$Widths1884
                            }
                        }
                        if ($Report.ShowTableCaptions) {
                            $TableParams1884['Caption'] = "- $TableName1884"
                        }

                        if (-not $List1884 -and $TableChunkSize1884 -gt 0 -and $Rows1884.Count -gt $TableChunkSize1884) {
                            Paragraph "$TableName1884 contains $($Rows1884.Count) records. Rendering the table in chunks of $TableChunkSize1884 rows."
                            for ($Start1884 = 0; $Start1884 -lt $Rows1884.Count; $Start1884 += $TableChunkSize1884) {
                                $End1884 = [Math]::Min($Start1884 + $TableChunkSize1884 - 1, $Rows1884.Count - 1)
                                $ChunkRows1884 = @($Rows1884[$Start1884..$End1884])
                                $ChunkParams1884 = $TableParams1884.Clone()
                                $ChunkName1884 = "$TableName1884 (Rows $($Start1884 + 1)-$($End1884 + 1) of $($Rows1884.Count))"
                                $ChunkParams1884['Name'] = $ChunkName1884
                                if ($Report.ShowTableCaptions) {
                                    $ChunkParams1884['Caption'] = "- $ChunkName1884"
                                }
                                $ChunkRows1884 | Table @ChunkParams1884
                            }
                        } else {
                            $Rows1884 | Table @TableParams1884
                        }
                    }
                }
            }
            if (@($script:AbrVbazInventory.WorkerStatistics).Count -gt 0) {
                Section -Style Heading4 $LocalizedData.WorkerStatistics {
                                        $TableName2348 = 'Worker Statistics'
                    $Rows2348 = @((@($script:AbrVbazInventory.WorkerStatistics) | ForEach-Object { (& {
    param ($InputObject)

    $Output = [ordered]@{}
    foreach ($PropertyName in @('regionName', 'region', 'runningWorkers', 'countOfWorkers', 'usedWorkers', 'deployedWorkers', 'failedWorkers', 'busyWorkers', 'idleWorkers', 'totalCycleTime')) {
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
                    $Rows2348 = @($Rows2348 | Where-Object {
                        $MeaningfulValues2348 = @($_.PSObject.Properties | Where-Object {
                            $_.Name -notlike '*__Style' -and (Test-AbrVbazDisplayValue -Value $_.Value)
                        })
                        $MeaningfulValues2348.Count -gt 0
                    })
                    if (-not $Rows2348) {
                        Paragraph "No $TableName2348 data was returned by the appliance."
                    } else {
                        $List2348 = $false
                        if ($List2348 -and $Rows2348.Count -gt 1) {
                            $MergedRow2348 = [ordered]@{}
                            foreach ($Row2348 in $Rows2348) {
                                foreach ($Property2348 in $Row2348.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                                    if ((Test-AbrVbazDisplayValue -Value $Property2348.Value) -and -not $MergedRow2348.Contains($Property2348.Name)) {
                                        $MergedRow2348[$Property2348.Name] = $Property2348.Value
                                        $StyleProperty2348 = $Row2348.PSObject.Properties["$($Property2348.Name)__Style"]
                                        if ($StyleProperty2348) {
                                            $MergedRow2348["$($Property2348.Name)__Style"] = $StyleProperty2348.Value
                                        }
                                    }
                                }
                            }
                            $Rows2348 = @([pscustomobject]$MergedRow2348)
                        }

                        $MaxTableRows2348 = 0
                        if ($Options.PSObject.Properties['MaxTableRows'] -and $Options.MaxTableRows) {
                            $MaxTableRows2348 = [int]$Options.MaxTableRows
                        }
                        if ($MaxTableRows2348 -gt 0 -and $Rows2348.Count -gt $MaxTableRows2348) {
                            Paragraph "$TableName2348 contains $($Rows2348.Count) records. Showing the first $MaxTableRows2348 records returned by the appliance. Increase Options.MaxTableRows or set it to 0 for the full table."
                            $Rows2348 = @($Rows2348 | Select-Object -First $MaxTableRows2348)
                        }

                        $TableChunkSize2348 = 0
                        if ($Options.PSObject.Properties['TableChunkSize'] -and $Options.TableChunkSize) {
                            $TableChunkSize2348 = [int]$Options.TableChunkSize
                        }

                        $TableParams2348 = @{
                            Name = $TableName2348
                            List = [bool]$List2348
                        }
                        $ColumnNames2348 = [ordered]@{}
                        foreach ($Row2348 in $Rows2348) {
                            foreach ($Property2348 in $Row2348.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                                if (-not $ColumnNames2348.Contains($Property2348.Name)) {
                                    $ColumnNames2348[$Property2348.Name] = $true
                                }
                            }
                        }
                        $Columns2348 = @($ColumnNames2348.Keys)
                        $Columns2348 = @($Columns2348 | Where-Object {
                            $ColumnName2348 = $_
                            @($Rows2348 | Where-Object { Test-AbrVbazDisplayValue -Value $_.$ColumnName2348 }).Count -gt 0
                        })

                        if ($Columns2348.Count -lt 2) {
                            foreach ($Row2348 in $Rows2348) {
                                if (-not $Row2348.PSObject.Properties['Value']) {
                                    $Row2348 | Add-Member -NotePropertyName 'Value' -NotePropertyValue '--' -Force
                                }
                            }
                            $Columns2348 = @($Columns2348 + 'Value')
                        }
                        $TableParams2348['Columns'] = [string[]]$Columns2348
                        if ($List2348) {
                            $TableParams2348['ColumnWidths'] = 40, 60
                        } else {
                            $ColumnCount2348 = @($Columns2348).Count
                            if ($ColumnCount2348 -ge 1) {
                                $Base2348 = [math]::Floor(100 / $ColumnCount2348)
                                $Widths2348 = @(for ($i2348 = 0; $i2348 -lt $ColumnCount2348; $i2348++) { $Base2348 })
                                $Remainder2348 = 100 - ($Base2348 * $ColumnCount2348)
                                for ($i2348 = 0; $i2348 -lt $Remainder2348; $i2348++) { $Widths2348[$i2348] += 1 }
                                $TableParams2348['ColumnWidths'] = [int[]]$Widths2348
                            }
                        }
                        if ($Report.ShowTableCaptions) {
                            $TableParams2348['Caption'] = "- $TableName2348"
                        }

                        if (-not $List2348 -and $TableChunkSize2348 -gt 0 -and $Rows2348.Count -gt $TableChunkSize2348) {
                            Paragraph "$TableName2348 contains $($Rows2348.Count) records. Rendering the table in chunks of $TableChunkSize2348 rows."
                            for ($Start2348 = 0; $Start2348 -lt $Rows2348.Count; $Start2348 += $TableChunkSize2348) {
                                $End2348 = [Math]::Min($Start2348 + $TableChunkSize2348 - 1, $Rows2348.Count - 1)
                                $ChunkRows2348 = @($Rows2348[$Start2348..$End2348])
                                $ChunkParams2348 = $TableParams2348.Clone()
                                $ChunkName2348 = "$TableName2348 (Rows $($Start2348 + 1)-$($End2348 + 1) of $($Rows2348.Count))"
                                $ChunkParams2348['Name'] = $ChunkName2348
                                if ($Report.ShowTableCaptions) {
                                    $ChunkParams2348['Caption'] = "- $ChunkName2348"
                                }
                                $ChunkRows2348 | Table @ChunkParams2348
                            }
                        } else {
                            $Rows2348 | Table @TableParams2348
                        }
                    }
                }
            }
        }
        if (@($script:AbrVbazInventory.Workers).Count -gt 0) {
            Section -Style Heading4 $LocalizedData.WorkerDetails {
                foreach ($Worker in @($script:AbrVbazInventory.Workers | Sort-Object { Get-AbrVbazPropertyValue -InputObject $_ -Name @('name', 'host', 'region') })) {
                    $WorkerName = ConvertTo-AbrVbazDisplayValue -InputObject (Get-AbrVbazPropertyValue -InputObject $Worker -Name @('name', 'host', 'region') -Default 'Worker')
                                        $TableName3236 = "Worker - $WorkerName"
                    $Rows3236 = @(((& {
    param ($InputObject)

    $Output = [ordered]@{}
    foreach ($PropertyName in @('name', 'host', 'region', 'regionId', 'network', 'subnetName', 'instanceType', 'profile', 'status')) {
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
} $Worker)))
                    $Rows3236 = @($Rows3236 | Where-Object {
                        $MeaningfulValues3236 = @($_.PSObject.Properties | Where-Object {
                            $_.Name -notlike '*__Style' -and (Test-AbrVbazDisplayValue -Value $_.Value)
                        })
                        $MeaningfulValues3236.Count -gt 0
                    })
                    if (-not $Rows3236) {
                        Paragraph "No $TableName3236 data was returned by the appliance."
                    } else {
                        $List3236 = $true
                        if ($List3236 -and $Rows3236.Count -gt 1) {
                            $MergedRow3236 = [ordered]@{}
                            foreach ($Row3236 in $Rows3236) {
                                foreach ($Property3236 in $Row3236.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                                    if ((Test-AbrVbazDisplayValue -Value $Property3236.Value) -and -not $MergedRow3236.Contains($Property3236.Name)) {
                                        $MergedRow3236[$Property3236.Name] = $Property3236.Value
                                        $StyleProperty3236 = $Row3236.PSObject.Properties["$($Property3236.Name)__Style"]
                                        if ($StyleProperty3236) {
                                            $MergedRow3236["$($Property3236.Name)__Style"] = $StyleProperty3236.Value
                                        }
                                    }
                                }
                            }
                            $Rows3236 = @([pscustomobject]$MergedRow3236)
                        }

                        $MaxTableRows3236 = 0
                        if ($Options.PSObject.Properties['MaxTableRows'] -and $Options.MaxTableRows) {
                            $MaxTableRows3236 = [int]$Options.MaxTableRows
                        }
                        if ($MaxTableRows3236 -gt 0 -and $Rows3236.Count -gt $MaxTableRows3236) {
                            Paragraph "$TableName3236 contains $($Rows3236.Count) records. Showing the first $MaxTableRows3236 records returned by the appliance. Increase Options.MaxTableRows or set it to 0 for the full table."
                            $Rows3236 = @($Rows3236 | Select-Object -First $MaxTableRows3236)
                        }

                        $TableChunkSize3236 = 0
                        if ($Options.PSObject.Properties['TableChunkSize'] -and $Options.TableChunkSize) {
                            $TableChunkSize3236 = [int]$Options.TableChunkSize
                        }

                        $TableParams3236 = @{
                            Name = $TableName3236
                            List = [bool]$List3236
                        }
                        $ColumnNames3236 = [ordered]@{}
                        foreach ($Row3236 in $Rows3236) {
                            foreach ($Property3236 in $Row3236.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                                if (-not $ColumnNames3236.Contains($Property3236.Name)) {
                                    $ColumnNames3236[$Property3236.Name] = $true
                                }
                            }
                        }
                        $Columns3236 = @($ColumnNames3236.Keys)
                        $Columns3236 = @($Columns3236 | Where-Object {
                            $ColumnName3236 = $_
                            @($Rows3236 | Where-Object { Test-AbrVbazDisplayValue -Value $_.$ColumnName3236 }).Count -gt 0
                        })

                        if ($Columns3236.Count -lt 2) {
                            foreach ($Row3236 in $Rows3236) {
                                if (-not $Row3236.PSObject.Properties['Value']) {
                                    $Row3236 | Add-Member -NotePropertyName 'Value' -NotePropertyValue '--' -Force
                                }
                            }
                            $Columns3236 = @($Columns3236 + 'Value')
                        }
                        $TableParams3236['Columns'] = [string[]]$Columns3236
                        if ($List3236) {
                            $TableParams3236['ColumnWidths'] = 40, 60
                        } else {
                            $ColumnCount3236 = @($Columns3236).Count
                            if ($ColumnCount3236 -ge 1) {
                                $Base3236 = [math]::Floor(100 / $ColumnCount3236)
                                $Widths3236 = @(for ($i3236 = 0; $i3236 -lt $ColumnCount3236; $i3236++) { $Base3236 })
                                $Remainder3236 = 100 - ($Base3236 * $ColumnCount3236)
                                for ($i3236 = 0; $i3236 -lt $Remainder3236; $i3236++) { $Widths3236[$i3236] += 1 }
                                $TableParams3236['ColumnWidths'] = [int[]]$Widths3236
                            }
                        }
                        if ($Report.ShowTableCaptions) {
                            $TableParams3236['Caption'] = "- $TableName3236"
                        }

                        if (-not $List3236 -and $TableChunkSize3236 -gt 0 -and $Rows3236.Count -gt $TableChunkSize3236) {
                            Paragraph "$TableName3236 contains $($Rows3236.Count) records. Rendering the table in chunks of $TableChunkSize3236 rows."
                            for ($Start3236 = 0; $Start3236 -lt $Rows3236.Count; $Start3236 += $TableChunkSize3236) {
                                $End3236 = [Math]::Min($Start3236 + $TableChunkSize3236 - 1, $Rows3236.Count - 1)
                                $ChunkRows3236 = @($Rows3236[$Start3236..$End3236])
                                $ChunkParams3236 = $TableParams3236.Clone()
                                $ChunkName3236 = "$TableName3236 (Rows $($Start3236 + 1)-$($End3236 + 1) of $($Rows3236.Count))"
                                $ChunkParams3236['Name'] = $ChunkName3236
                                if ($Report.ShowTableCaptions) {
                                    $ChunkParams3236['Caption'] = "- $ChunkName3236"
                                }
                                $ChunkRows3236 | Table @ChunkParams3236
                            }
                        } else {
                            $Rows3236 | Table @TableParams3236
                        }
                    }
                }
            }
        }
    }
}
