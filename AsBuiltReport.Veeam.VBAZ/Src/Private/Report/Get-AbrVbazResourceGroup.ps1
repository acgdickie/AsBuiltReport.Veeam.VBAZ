function Get-AbrVbazResourceGroup {
    <#
    .SYNOPSIS
        Used by As Built Report to render the Resource Groups sub-section for Veeam Backup for Microsoft Azure.
    .DESCRIPTION
        Documents the Azure resource groups discovered by the VBAZ appliance, grouped by subscription, using PScribo.
    .NOTES
        Version:        0.1.0
        Author:         AsBuiltReport Community
        Github:         AsBuiltReport
    .LINK
        https://github.com/AsBuiltReport/AsBuiltReport.Veeam.VBAZ
    #>
    [CmdletBinding()]
    param ()

    if (-not ($InfoLevel.Infrastructure.Subscriptions -ge 3 -or $InfoLevel.Infrastructure.Regions -ge 3)) {
        return
    }

    $LocalizedData = $reportTranslate.GetAbrVbazResourceGroup
    $ResourceGroups = @($script:AbrVbazInventory.ResourceGroups)

    Section -Style Heading3 $LocalizedData.Heading {
        Paragraph $LocalizedData.Paragraph
                $TableName912 = 'Resource Group Summary by Subscription'
        $Rows912 = @(((& {
    $Rows = foreach ($Item in @($ResourceGroups)) {
        $Subscription = Resolve-AbrVbazSubscriptionName -SubscriptionId ([string](Get-AbrVbazPropertyValue -InputObject $Item -Name @('subscriptionName', 'subscriptionId')))
        if (-not (Test-AbrVbazDisplayValue -Value $Subscription)) { $Subscription = 'Not exposed by API' }
        [pscustomobject][ordered]@{ Subscription = ConvertTo-AbrVbazDisplayValue -InputObject $Subscription }
    }
    @($Rows | Group-Object -Property Subscription | Sort-Object -Property Name | ForEach-Object {
        [pscustomobject][ordered]@{
            Subscription = $_.Name
            'Resource Groups' = $_.Count
        }
    })
})))
        $Rows912 = @($Rows912 | Where-Object {
            $MeaningfulValues912 = @($_.PSObject.Properties | Where-Object {
                $_.Name -notlike '*__Style' -and (Test-AbrVbazDisplayValue -Value $_.Value)
            })
            $MeaningfulValues912.Count -gt 0
        })
        if (-not $Rows912) {
            Paragraph "No $TableName912 data was returned by the appliance."
        } else {
            $List912 = $false
            if ($List912 -and $Rows912.Count -gt 1) {
                $MergedRow912 = [ordered]@{}
                foreach ($Row912 in $Rows912) {
                    foreach ($Property912 in $Row912.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                        if ((Test-AbrVbazDisplayValue -Value $Property912.Value) -and -not $MergedRow912.Contains($Property912.Name)) {
                            $MergedRow912[$Property912.Name] = $Property912.Value
                            $StyleProperty912 = $Row912.PSObject.Properties["$($Property912.Name)__Style"]
                            if ($StyleProperty912) {
                                $MergedRow912["$($Property912.Name)__Style"] = $StyleProperty912.Value
                            }
                        }
                    }
                }
                $Rows912 = @([pscustomobject]$MergedRow912)
            }

            $MaxTableRows912 = 0
            if ($Options.PSObject.Properties['MaxTableRows'] -and $Options.MaxTableRows) {
                $MaxTableRows912 = [int]$Options.MaxTableRows
            }
            if ($MaxTableRows912 -gt 0 -and $Rows912.Count -gt $MaxTableRows912) {
                Paragraph "$TableName912 contains $($Rows912.Count) records. Showing the first $MaxTableRows912 records returned by the appliance. Increase Options.MaxTableRows or set it to 0 for the full table."
                $Rows912 = @($Rows912 | Select-Object -First $MaxTableRows912)
            }

            $TableChunkSize912 = 0
            if ($Options.PSObject.Properties['TableChunkSize'] -and $Options.TableChunkSize) {
                $TableChunkSize912 = [int]$Options.TableChunkSize
            }

            $TableParams912 = @{
                Name = $TableName912
                List = [bool]$List912
            }
            $ColumnNames912 = [ordered]@{}
            foreach ($Row912 in $Rows912) {
                foreach ($Property912 in $Row912.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                    if (-not $ColumnNames912.Contains($Property912.Name)) {
                        $ColumnNames912[$Property912.Name] = $true
                    }
                }
            }
            $Columns912 = @($ColumnNames912.Keys)
            $Columns912 = @($Columns912 | Where-Object {
                $ColumnName912 = $_
                @($Rows912 | Where-Object { Test-AbrVbazDisplayValue -Value $_.$ColumnName912 }).Count -gt 0
            })

            if ($Columns912.Count -lt 2) {
                foreach ($Row912 in $Rows912) {
                    if (-not $Row912.PSObject.Properties['Value']) {
                        $Row912 | Add-Member -NotePropertyName 'Value' -NotePropertyValue '--' -Force
                    }
                }
                $Columns912 = @($Columns912 + 'Value')
            }
            $TableParams912['Columns'] = [string[]]$Columns912
            if ($List912) {
                $TableParams912['ColumnWidths'] = 40, 60
            } else {
                $ColumnCount912 = @($Columns912).Count
                if ($ColumnCount912 -ge 1) {
                    $Base912 = [math]::Floor(100 / $ColumnCount912)
                    $Widths912 = @(for ($i912 = 0; $i912 -lt $ColumnCount912; $i912++) { $Base912 })
                    $Remainder912 = 100 - ($Base912 * $ColumnCount912)
                    for ($i912 = 0; $i912 -lt $Remainder912; $i912++) { $Widths912[$i912] += 1 }
                    $TableParams912['ColumnWidths'] = [int[]]$Widths912
                }
            }
            if ($Report.ShowTableCaptions) {
                $TableParams912['Caption'] = "- $TableName912"
            }

            if (-not $List912 -and $TableChunkSize912 -gt 0 -and $Rows912.Count -gt $TableChunkSize912) {
                Paragraph "$TableName912 contains $($Rows912.Count) records. Rendering the table in chunks of $TableChunkSize912 rows."
                for ($Start912 = 0; $Start912 -lt $Rows912.Count; $Start912 += $TableChunkSize912) {
                    $End912 = [Math]::Min($Start912 + $TableChunkSize912 - 1, $Rows912.Count - 1)
                    $ChunkRows912 = @($Rows912[$Start912..$End912])
                    $ChunkParams912 = $TableParams912.Clone()
                    $ChunkName912 = "$TableName912 (Rows $($Start912 + 1)-$($End912 + 1) of $($Rows912.Count))"
                    $ChunkParams912['Name'] = $ChunkName912
                    if ($Report.ShowTableCaptions) {
                        $ChunkParams912['Caption'] = "- $ChunkName912"
                    }
                    $ChunkRows912 | Table @ChunkParams912
                }
            } else {
                $Rows912 | Table @TableParams912
            }
        }
        if ($InfoLevel.Infrastructure.Subscriptions -ge 3) {
                        $TableName1131 = 'Resource Groups'
            $Rows1131 = @(($ResourceGroups | ForEach-Object {
                            [pscustomobject][ordered]@{
                                Name = ConvertTo-AbrVbazDisplayValue -InputObject (Get-AbrVbazPropertyValue -InputObject $_ -Name 'name')
                                Subscription = ConvertTo-AbrVbazDisplayValue -InputObject (Resolve-AbrVbazSubscriptionName -SubscriptionId ([string](Get-AbrVbazPropertyValue -InputObject $_ -Name @('subscriptionName', 'subscriptionId'))))
                                State = ConvertTo-AbrVbazDisplayValue -InputObject (Get-AbrVbazPropertyValue -InputObject $_ -Name 'state')
                            }
                        }))
            $Rows1131 = @($Rows1131 | Where-Object {
                $MeaningfulValues1131 = @($_.PSObject.Properties | Where-Object {
                    $_.Name -notlike '*__Style' -and (Test-AbrVbazDisplayValue -Value $_.Value)
                })
                $MeaningfulValues1131.Count -gt 0
            })
            if (-not $Rows1131) {
                Paragraph "No $TableName1131 data was returned by the appliance."
            } else {
                $List1131 = $false
                if ($List1131 -and $Rows1131.Count -gt 1) {
                    $MergedRow1131 = [ordered]@{}
                    foreach ($Row1131 in $Rows1131) {
                        foreach ($Property1131 in $Row1131.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                            if ((Test-AbrVbazDisplayValue -Value $Property1131.Value) -and -not $MergedRow1131.Contains($Property1131.Name)) {
                                $MergedRow1131[$Property1131.Name] = $Property1131.Value
                                $StyleProperty1131 = $Row1131.PSObject.Properties["$($Property1131.Name)__Style"]
                                if ($StyleProperty1131) {
                                    $MergedRow1131["$($Property1131.Name)__Style"] = $StyleProperty1131.Value
                                }
                            }
                        }
                    }
                    $Rows1131 = @([pscustomobject]$MergedRow1131)
                }

                $MaxTableRows1131 = 0
                if ($Options.PSObject.Properties['MaxTableRows'] -and $Options.MaxTableRows) {
                    $MaxTableRows1131 = [int]$Options.MaxTableRows
                }
                if ($MaxTableRows1131 -gt 0 -and $Rows1131.Count -gt $MaxTableRows1131) {
                    Paragraph "$TableName1131 contains $($Rows1131.Count) records. Showing the first $MaxTableRows1131 records returned by the appliance. Increase Options.MaxTableRows or set it to 0 for the full table."
                    $Rows1131 = @($Rows1131 | Select-Object -First $MaxTableRows1131)
                }

                $TableChunkSize1131 = 0
                if ($Options.PSObject.Properties['TableChunkSize'] -and $Options.TableChunkSize) {
                    $TableChunkSize1131 = [int]$Options.TableChunkSize
                }

                $TableParams1131 = @{
                    Name = $TableName1131
                    List = [bool]$List1131
                }
                $ColumnNames1131 = [ordered]@{}
                foreach ($Row1131 in $Rows1131) {
                    foreach ($Property1131 in $Row1131.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                        if (-not $ColumnNames1131.Contains($Property1131.Name)) {
                            $ColumnNames1131[$Property1131.Name] = $true
                        }
                    }
                }
                $Columns1131 = @($ColumnNames1131.Keys)
                $Columns1131 = @($Columns1131 | Where-Object {
                    $ColumnName1131 = $_
                    @($Rows1131 | Where-Object { Test-AbrVbazDisplayValue -Value $_.$ColumnName1131 }).Count -gt 0
                })

                if ($Columns1131.Count -lt 2) {
                    foreach ($Row1131 in $Rows1131) {
                        if (-not $Row1131.PSObject.Properties['Value']) {
                            $Row1131 | Add-Member -NotePropertyName 'Value' -NotePropertyValue '--' -Force
                        }
                    }
                    $Columns1131 = @($Columns1131 + 'Value')
                }
                $TableParams1131['Columns'] = [string[]]$Columns1131
                if ($List1131) {
                    $TableParams1131['ColumnWidths'] = 40, 60
                } else {
                    $ColumnCount1131 = @($Columns1131).Count
                    if ($ColumnCount1131 -ge 1) {
                        $Base1131 = [math]::Floor(100 / $ColumnCount1131)
                        $Widths1131 = @(for ($i1131 = 0; $i1131 -lt $ColumnCount1131; $i1131++) { $Base1131 })
                        $Remainder1131 = 100 - ($Base1131 * $ColumnCount1131)
                        for ($i1131 = 0; $i1131 -lt $Remainder1131; $i1131++) { $Widths1131[$i1131] += 1 }
                        $TableParams1131['ColumnWidths'] = [int[]]$Widths1131
                    }
                }
                if ($Report.ShowTableCaptions) {
                    $TableParams1131['Caption'] = "- $TableName1131"
                }

                if (-not $List1131 -and $TableChunkSize1131 -gt 0 -and $Rows1131.Count -gt $TableChunkSize1131) {
                    Paragraph "$TableName1131 contains $($Rows1131.Count) records. Rendering the table in chunks of $TableChunkSize1131 rows."
                    for ($Start1131 = 0; $Start1131 -lt $Rows1131.Count; $Start1131 += $TableChunkSize1131) {
                        $End1131 = [Math]::Min($Start1131 + $TableChunkSize1131 - 1, $Rows1131.Count - 1)
                        $ChunkRows1131 = @($Rows1131[$Start1131..$End1131])
                        $ChunkParams1131 = $TableParams1131.Clone()
                        $ChunkName1131 = "$TableName1131 (Rows $($Start1131 + 1)-$($End1131 + 1) of $($Rows1131.Count))"
                        $ChunkParams1131['Name'] = $ChunkName1131
                        if ($Report.ShowTableCaptions) {
                            $ChunkParams1131['Caption'] = "- $ChunkName1131"
                        }
                        $ChunkRows1131 | Table @ChunkParams1131
                    }
                } else {
                    $Rows1131 | Table @TableParams1131
                }
            }
        }
    }
}
