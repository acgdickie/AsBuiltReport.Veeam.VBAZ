function Get-AbrVbazHealthCheckSection {
    <#
    .SYNOPSIS
        Used by As Built Report to render the consolidated health check summary for Veeam Backup for Microsoft Azure.
    .DESCRIPTION
        Documents the configuration and operational exceptions identified by the enabled health checks using PScribo.
    .NOTES
        Version:        0.1.0
        Author:         AsBuiltReport Community
        Github:         AsBuiltReport
    .LINK
        https://github.com/AsBuiltReport/AsBuiltReport.Veeam.VBAZ
    #>
    [CmdletBinding()]
    param ()

    if (-not (Test-AbrVbazAnyHealthCheckEnabled)) {
        return
    }

    $LocalizedData = $reportTranslate.GetAbrVbazHealthCheckSection
    $Findings = @(Get-AbrVbazHealthFindings)

    Section -Style Heading2 $LocalizedData.Heading {
        Paragraph $LocalizedData.Paragraph
        BlankLine
        if (-not $Findings) {
            Paragraph $LocalizedData.NoFindings
            return
        }
        foreach ($Finding in $Findings) {
            if ($Finding.Severity -eq 'Critical') {
                $Finding | Set-Style -Style Critical -Property 'Severity', 'Category', 'Item', 'Detail'
            } elseif ($Finding.Severity -eq 'Warning') {
                $Finding | Set-Style -Style Warning -Property 'Severity', 'Category', 'Item', 'Detail'
            }
        }
                $TableName1359 = 'Health Check Findings'
        $Rows1359 = @($Findings)
        $Rows1359 = @($Rows1359 | Where-Object {
            $MeaningfulValues1359 = @($_.PSObject.Properties | Where-Object {
                $_.Name -notlike '*__Style' -and (Test-AbrVbazDisplayValue -Value $_.Value)
            })
            $MeaningfulValues1359.Count -gt 0
        })
        if (-not $Rows1359) {
            Paragraph "No $TableName1359 data was returned by the appliance."
        } else {
            $List1359 = $false
            if ($List1359 -and $Rows1359.Count -gt 1) {
                $MergedRow1359 = [ordered]@{}
                foreach ($Row1359 in $Rows1359) {
                    foreach ($Property1359 in $Row1359.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                        if ((Test-AbrVbazDisplayValue -Value $Property1359.Value) -and -not $MergedRow1359.Contains($Property1359.Name)) {
                            $MergedRow1359[$Property1359.Name] = $Property1359.Value
                            $StyleProperty1359 = $Row1359.PSObject.Properties["$($Property1359.Name)__Style"]
                            if ($StyleProperty1359) {
                                $MergedRow1359["$($Property1359.Name)__Style"] = $StyleProperty1359.Value
                            }
                        }
                    }
                }
                $Rows1359 = @([pscustomobject]$MergedRow1359)
            }

            $MaxTableRows1359 = 0
            if ($Options.PSObject.Properties['MaxTableRows'] -and $Options.MaxTableRows) {
                $MaxTableRows1359 = [int]$Options.MaxTableRows
            }
            if ($MaxTableRows1359 -gt 0 -and $Rows1359.Count -gt $MaxTableRows1359) {
                Paragraph "$TableName1359 contains $($Rows1359.Count) records. Showing the first $MaxTableRows1359 records returned by the appliance. Increase Options.MaxTableRows or set it to 0 for the full table."
                $Rows1359 = @($Rows1359 | Select-Object -First $MaxTableRows1359)
            }

            $TableChunkSize1359 = 0
            if ($Options.PSObject.Properties['TableChunkSize'] -and $Options.TableChunkSize) {
                $TableChunkSize1359 = [int]$Options.TableChunkSize
            }

            $TableParams1359 = @{
                Name = $TableName1359
                List = [bool]$List1359
            }
            $ColumnNames1359 = [ordered]@{}
            foreach ($Row1359 in $Rows1359) {
                foreach ($Property1359 in $Row1359.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                    if (-not $ColumnNames1359.Contains($Property1359.Name)) {
                        $ColumnNames1359[$Property1359.Name] = $true
                    }
                }
            }
            $Columns1359 = @($ColumnNames1359.Keys)
            $Columns1359 = @($Columns1359 | Where-Object {
                $ColumnName1359 = $_
                @($Rows1359 | Where-Object { Test-AbrVbazDisplayValue -Value $_.$ColumnName1359 }).Count -gt 0
            })

            if ($Columns1359.Count -lt 2) {
                foreach ($Row1359 in $Rows1359) {
                    if (-not $Row1359.PSObject.Properties['Value']) {
                        $Row1359 | Add-Member -NotePropertyName 'Value' -NotePropertyValue '--' -Force
                    }
                }
                $Columns1359 = @($Columns1359 + 'Value')
            }
            $TableParams1359['Columns'] = [string[]]$Columns1359
            if ($List1359) {
                $TableParams1359['ColumnWidths'] = 40, 60
            } else {
                $ColumnCount1359 = @($Columns1359).Count
                if ($ColumnCount1359 -ge 1) {
                    $Base1359 = [math]::Floor(100 / $ColumnCount1359)
                    $Widths1359 = @(for ($i1359 = 0; $i1359 -lt $ColumnCount1359; $i1359++) { $Base1359 })
                    $Remainder1359 = 100 - ($Base1359 * $ColumnCount1359)
                    for ($i1359 = 0; $i1359 -lt $Remainder1359; $i1359++) { $Widths1359[$i1359] += 1 }
                    $TableParams1359['ColumnWidths'] = [int[]]$Widths1359
                }
            }
            if ($Report.ShowTableCaptions) {
                $TableParams1359['Caption'] = "- $TableName1359"
            }

            if (-not $List1359 -and $TableChunkSize1359 -gt 0 -and $Rows1359.Count -gt $TableChunkSize1359) {
                Paragraph "$TableName1359 contains $($Rows1359.Count) records. Rendering the table in chunks of $TableChunkSize1359 rows."
                for ($Start1359 = 0; $Start1359 -lt $Rows1359.Count; $Start1359 += $TableChunkSize1359) {
                    $End1359 = [Math]::Min($Start1359 + $TableChunkSize1359 - 1, $Rows1359.Count - 1)
                    $ChunkRows1359 = @($Rows1359[$Start1359..$End1359])
                    $ChunkParams1359 = $TableParams1359.Clone()
                    $ChunkName1359 = "$TableName1359 (Rows $($Start1359 + 1)-$($End1359 + 1) of $($Rows1359.Count))"
                    $ChunkParams1359['Name'] = $ChunkName1359
                    if ($Report.ShowTableCaptions) {
                        $ChunkParams1359['Caption'] = "- $ChunkName1359"
                    }
                    $ChunkRows1359 | Table @ChunkParams1359
                }
            } else {
                $Rows1359 | Table @TableParams1359
            }
        }
    }
}
