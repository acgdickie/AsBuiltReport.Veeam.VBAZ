function Get-AbrVbazTenant {
    <#
    .SYNOPSIS
        Used by As Built Report to render the Azure Tenants sub-section for Veeam Backup for Microsoft Azure.
    .DESCRIPTION
        Documents the Microsoft Entra tenants known to the VBAZ appliance through connected accounts using PScribo.
    .NOTES
        Version:        0.1.0
        Author:         AsBuiltReport Community
        Github:         AsBuiltReport
    .LINK
        https://github.com/AsBuiltReport/AsBuiltReport.Veeam.VBAZ
    #>
    [CmdletBinding()]
    param ()

    if ($InfoLevel.Infrastructure.Accounts -lt 2) {
        return
    }

    $LocalizedData = $reportTranslate.GetAbrVbazTenant

    Section -Style Heading3 $LocalizedData.Heading {
        Paragraph $LocalizedData.Paragraph
                $TableName773 = 'Tenants'
        $Rows773 = @((@($script:AbrVbazInventory.Tenants) | ForEach-Object {
                    $TenantId = ConvertTo-AbrVbazDisplayValue -InputObject (Get-AbrVbazPropertyValue -InputObject $_ -Name @('tenantId', 'id'))
                    $TenantName = ConvertTo-AbrVbazDisplayValue -InputObject (Get-AbrVbazPropertyValue -InputObject $_ -Name @('tenantName', 'displayName', 'name'))
                    if (-not (Test-AbrVbazDisplayValue -Value $TenantName) -or $TenantName -eq $TenantId) {
                        $TenantName = 'Not exposed by API'
                    }
                    [pscustomobject][ordered]@{
                        'Tenant Name' = $TenantName
                        'Tenant ID' = $TenantId
                        'Account Name' = ConvertTo-AbrVbazDisplayValue -InputObject (Get-AbrVbazPropertyValue -InputObject $_ -Name 'accountName')
                    }
                }))
        $Rows773 = @($Rows773 | Where-Object {
            $MeaningfulValues773 = @($_.PSObject.Properties | Where-Object {
                $_.Name -notlike '*__Style' -and (Test-AbrVbazDisplayValue -Value $_.Value)
            })
            $MeaningfulValues773.Count -gt 0
        })
        if (-not $Rows773) {
            Paragraph "No $TableName773 data was returned by the appliance."
        } else {
            $List773 = $false
            if ($List773 -and $Rows773.Count -gt 1) {
                $MergedRow773 = [ordered]@{}
                foreach ($Row773 in $Rows773) {
                    foreach ($Property773 in $Row773.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                        if ((Test-AbrVbazDisplayValue -Value $Property773.Value) -and -not $MergedRow773.Contains($Property773.Name)) {
                            $MergedRow773[$Property773.Name] = $Property773.Value
                            $StyleProperty773 = $Row773.PSObject.Properties["$($Property773.Name)__Style"]
                            if ($StyleProperty773) {
                                $MergedRow773["$($Property773.Name)__Style"] = $StyleProperty773.Value
                            }
                        }
                    }
                }
                $Rows773 = @([pscustomobject]$MergedRow773)
            }

            $MaxTableRows773 = 0
            if ($Options.PSObject.Properties['MaxTableRows'] -and $Options.MaxTableRows) {
                $MaxTableRows773 = [int]$Options.MaxTableRows
            }
            if ($MaxTableRows773 -gt 0 -and $Rows773.Count -gt $MaxTableRows773) {
                Paragraph "$TableName773 contains $($Rows773.Count) records. Showing the first $MaxTableRows773 records returned by the appliance. Increase Options.MaxTableRows or set it to 0 for the full table."
                $Rows773 = @($Rows773 | Select-Object -First $MaxTableRows773)
            }

            $TableChunkSize773 = 0
            if ($Options.PSObject.Properties['TableChunkSize'] -and $Options.TableChunkSize) {
                $TableChunkSize773 = [int]$Options.TableChunkSize
            }

            $TableParams773 = @{
                Name = $TableName773
                List = [bool]$List773
            }
            $ColumnNames773 = [ordered]@{}
            foreach ($Row773 in $Rows773) {
                foreach ($Property773 in $Row773.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                    if (-not $ColumnNames773.Contains($Property773.Name)) {
                        $ColumnNames773[$Property773.Name] = $true
                    }
                }
            }
            $Columns773 = @($ColumnNames773.Keys)
            $Columns773 = @($Columns773 | Where-Object {
                $ColumnName773 = $_
                @($Rows773 | Where-Object { Test-AbrVbazDisplayValue -Value $_.$ColumnName773 }).Count -gt 0
            })

            if ($Columns773.Count -lt 2) {
                foreach ($Row773 in $Rows773) {
                    if (-not $Row773.PSObject.Properties['Value']) {
                        $Row773 | Add-Member -NotePropertyName 'Value' -NotePropertyValue '--' -Force
                    }
                }
                $Columns773 = @($Columns773 + 'Value')
            }
            $TableParams773['Columns'] = [string[]]$Columns773
            if ($List773) {
                $TableParams773['ColumnWidths'] = 40, 60
            } else {
                $ColumnCount773 = @($Columns773).Count
                if ($ColumnCount773 -ge 1) {
                    $Base773 = [math]::Floor(100 / $ColumnCount773)
                    $Widths773 = @(for ($i773 = 0; $i773 -lt $ColumnCount773; $i773++) { $Base773 })
                    $Remainder773 = 100 - ($Base773 * $ColumnCount773)
                    for ($i773 = 0; $i773 -lt $Remainder773; $i773++) { $Widths773[$i773] += 1 }
                    $TableParams773['ColumnWidths'] = [int[]]$Widths773
                }
            }
            if ($Report.ShowTableCaptions) {
                $TableParams773['Caption'] = "- $TableName773"
            }

            if (-not $List773 -and $TableChunkSize773 -gt 0 -and $Rows773.Count -gt $TableChunkSize773) {
                Paragraph "$TableName773 contains $($Rows773.Count) records. Rendering the table in chunks of $TableChunkSize773 rows."
                for ($Start773 = 0; $Start773 -lt $Rows773.Count; $Start773 += $TableChunkSize773) {
                    $End773 = [Math]::Min($Start773 + $TableChunkSize773 - 1, $Rows773.Count - 1)
                    $ChunkRows773 = @($Rows773[$Start773..$End773])
                    $ChunkParams773 = $TableParams773.Clone()
                    $ChunkName773 = "$TableName773 (Rows $($Start773 + 1)-$($End773 + 1) of $($Rows773.Count))"
                    $ChunkParams773['Name'] = $ChunkName773
                    if ($Report.ShowTableCaptions) {
                        $ChunkParams773['Caption'] = "- $ChunkName773"
                    }
                    $ChunkRows773 | Table @ChunkParams773
                }
            } else {
                $Rows773 | Table @TableParams773
            }
        }
    }
}
