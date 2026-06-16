function Get-AbrVbazSubscription {
    <#
    .SYNOPSIS
        Used by As Built Report to render the Subscriptions sub-section for Veeam Backup for Microsoft Azure.
    .DESCRIPTION
        Documents the Azure subscriptions connected to the VBAZ appliance using PScribo.
    .NOTES
        Version:        0.1.0
        Author:         AsBuiltReport Community
        Github:         AsBuiltReport
    .LINK
        https://github.com/AsBuiltReport/AsBuiltReport.Veeam.VBAZ
    #>
    [CmdletBinding()]
    param ()

    if ($InfoLevel.Infrastructure.Subscriptions -lt 1) {
        return
    }

    $LocalizedData = $reportTranslate.GetAbrVbazSubscription

    Section -Style Heading3 $LocalizedData.Heading {
                $TableName720 = 'Subscriptions'
        $Rows720 = @((@($script:AbrVbazInventory.Subscriptions) | ForEach-Object { (& {
    param ($InputObject)

    $Output = [ordered]@{}
    foreach ($PropertyName in @('name', 'id', 'tenantId', 'environment', 'status')) {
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
        $Rows720 = @($Rows720 | Where-Object {
            $MeaningfulValues720 = @($_.PSObject.Properties | Where-Object {
                $_.Name -notlike '*__Style' -and (Test-AbrVbazDisplayValue -Value $_.Value)
            })
            $MeaningfulValues720.Count -gt 0
        })
        if (-not $Rows720) {
            Paragraph "No $TableName720 data was returned by the appliance."
        } else {
            $List720 = $false
            if ($List720 -and $Rows720.Count -gt 1) {
                $MergedRow720 = [ordered]@{}
                foreach ($Row720 in $Rows720) {
                    foreach ($Property720 in $Row720.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                        if ((Test-AbrVbazDisplayValue -Value $Property720.Value) -and -not $MergedRow720.Contains($Property720.Name)) {
                            $MergedRow720[$Property720.Name] = $Property720.Value
                            $StyleProperty720 = $Row720.PSObject.Properties["$($Property720.Name)__Style"]
                            if ($StyleProperty720) {
                                $MergedRow720["$($Property720.Name)__Style"] = $StyleProperty720.Value
                            }
                        }
                    }
                }
                $Rows720 = @([pscustomobject]$MergedRow720)
            }

            $MaxTableRows720 = 0
            if ($Options.PSObject.Properties['MaxTableRows'] -and $Options.MaxTableRows) {
                $MaxTableRows720 = [int]$Options.MaxTableRows
            }
            if ($MaxTableRows720 -gt 0 -and $Rows720.Count -gt $MaxTableRows720) {
                Paragraph "$TableName720 contains $($Rows720.Count) records. Showing the first $MaxTableRows720 records returned by the appliance. Increase Options.MaxTableRows or set it to 0 for the full table."
                $Rows720 = @($Rows720 | Select-Object -First $MaxTableRows720)
            }

            $TableChunkSize720 = 0
            if ($Options.PSObject.Properties['TableChunkSize'] -and $Options.TableChunkSize) {
                $TableChunkSize720 = [int]$Options.TableChunkSize
            }

            $TableParams720 = @{
                Name = $TableName720
                List = [bool]$List720
            }
            $ColumnNames720 = [ordered]@{}
            foreach ($Row720 in $Rows720) {
                foreach ($Property720 in $Row720.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                    if (-not $ColumnNames720.Contains($Property720.Name)) {
                        $ColumnNames720[$Property720.Name] = $true
                    }
                }
            }
            $Columns720 = @($ColumnNames720.Keys)
            $Columns720 = @($Columns720 | Where-Object {
                $ColumnName720 = $_
                @($Rows720 | Where-Object { Test-AbrVbazDisplayValue -Value $_.$ColumnName720 }).Count -gt 0
            })

            if ($Columns720.Count -lt 2) {
                foreach ($Row720 in $Rows720) {
                    if (-not $Row720.PSObject.Properties['Value']) {
                        $Row720 | Add-Member -NotePropertyName 'Value' -NotePropertyValue '--' -Force
                    }
                }
                $Columns720 = @($Columns720 + 'Value')
            }
            $TableParams720['Columns'] = [string[]]$Columns720
            if ($List720) {
                $TableParams720['ColumnWidths'] = 40, 60
            } else {
                $ColumnCount720 = @($Columns720).Count
                if ($ColumnCount720 -ge 1) {
                    $Base720 = [math]::Floor(100 / $ColumnCount720)
                    $Widths720 = @(for ($i720 = 0; $i720 -lt $ColumnCount720; $i720++) { $Base720 })
                    $Remainder720 = 100 - ($Base720 * $ColumnCount720)
                    for ($i720 = 0; $i720 -lt $Remainder720; $i720++) { $Widths720[$i720] += 1 }
                    $TableParams720['ColumnWidths'] = [int[]]$Widths720
                }
            }
            if ($Report.ShowTableCaptions) {
                $TableParams720['Caption'] = "- $TableName720"
            }

            if (-not $List720 -and $TableChunkSize720 -gt 0 -and $Rows720.Count -gt $TableChunkSize720) {
                Paragraph "$TableName720 contains $($Rows720.Count) records. Rendering the table in chunks of $TableChunkSize720 rows."
                for ($Start720 = 0; $Start720 -lt $Rows720.Count; $Start720 += $TableChunkSize720) {
                    $End720 = [Math]::Min($Start720 + $TableChunkSize720 - 1, $Rows720.Count - 1)
                    $ChunkRows720 = @($Rows720[$Start720..$End720])
                    $ChunkParams720 = $TableParams720.Clone()
                    $ChunkName720 = "$TableName720 (Rows $($Start720 + 1)-$($End720 + 1) of $($Rows720.Count))"
                    $ChunkParams720['Name'] = $ChunkName720
                    if ($Report.ShowTableCaptions) {
                        $ChunkParams720['Caption'] = "- $ChunkName720"
                    }
                    $ChunkRows720 | Table @ChunkParams720
                }
            } else {
                $Rows720 | Table @TableParams720
            }
        }
    }
}
