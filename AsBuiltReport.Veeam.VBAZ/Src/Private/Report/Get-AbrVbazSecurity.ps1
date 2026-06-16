function Get-AbrVbazSecurity {
    <#
    .SYNOPSIS
        Used by As Built Report to render the security sub-section for Veeam Backup for Microsoft Azure.
    .DESCRIPTION
        Documents the VBAZ users, certificates and SAML identity provider configuration using PScribo.
    .NOTES
        Version:        0.1.0
        Author:         AsBuiltReport Community
        Github:         AsBuiltReport
    .LINK
        https://github.com/AsBuiltReport/AsBuiltReport.Veeam.VBAZ
    #>
    [CmdletBinding()]
    param ()

    if ($InfoLevel.System.Security -lt 1) {
        return
    }

    $LocalizedData = $reportTranslate.GetAbrVbazSecurity

    Section -Style Heading3 $LocalizedData.Heading {
                $TableName708 = 'Users'
        $Rows708 = @((@($script:AbrVbazInventory.Users) | ForEach-Object { (& {
    param ($InputObject)

    $Output = [ordered]@{}
    foreach ($PropertyName in @('name', 'description', 'role', 'type', 'mfaEnabled', 'createdBy', 'creationTimeUtc')) {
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
        $Rows708 = @($Rows708 | Where-Object {
            $MeaningfulValues708 = @($_.PSObject.Properties | Where-Object {
                $_.Name -notlike '*__Style' -and (Test-AbrVbazDisplayValue -Value $_.Value)
            })
            $MeaningfulValues708.Count -gt 0
        })
        if (-not $Rows708) {
            Paragraph "No $TableName708 data was returned by the appliance."
        } else {
            $List708 = $false
            if ($List708 -and $Rows708.Count -gt 1) {
                $MergedRow708 = [ordered]@{}
                foreach ($Row708 in $Rows708) {
                    foreach ($Property708 in $Row708.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                        if ((Test-AbrVbazDisplayValue -Value $Property708.Value) -and -not $MergedRow708.Contains($Property708.Name)) {
                            $MergedRow708[$Property708.Name] = $Property708.Value
                            $StyleProperty708 = $Row708.PSObject.Properties["$($Property708.Name)__Style"]
                            if ($StyleProperty708) {
                                $MergedRow708["$($Property708.Name)__Style"] = $StyleProperty708.Value
                            }
                        }
                    }
                }
                $Rows708 = @([pscustomobject]$MergedRow708)
            }

            $MaxTableRows708 = 0
            if ($Options.PSObject.Properties['MaxTableRows'] -and $Options.MaxTableRows) {
                $MaxTableRows708 = [int]$Options.MaxTableRows
            }
            if ($MaxTableRows708 -gt 0 -and $Rows708.Count -gt $MaxTableRows708) {
                Paragraph "$TableName708 contains $($Rows708.Count) records. Showing the first $MaxTableRows708 records returned by the appliance. Increase Options.MaxTableRows or set it to 0 for the full table."
                $Rows708 = @($Rows708 | Select-Object -First $MaxTableRows708)
            }

            $TableChunkSize708 = 0
            if ($Options.PSObject.Properties['TableChunkSize'] -and $Options.TableChunkSize) {
                $TableChunkSize708 = [int]$Options.TableChunkSize
            }

            $TableParams708 = @{
                Name = $TableName708
                List = [bool]$List708
            }
            $ColumnNames708 = [ordered]@{}
            foreach ($Row708 in $Rows708) {
                foreach ($Property708 in $Row708.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                    if (-not $ColumnNames708.Contains($Property708.Name)) {
                        $ColumnNames708[$Property708.Name] = $true
                    }
                }
            }
            $Columns708 = @($ColumnNames708.Keys)
            $Columns708 = @($Columns708 | Where-Object {
                $ColumnName708 = $_
                @($Rows708 | Where-Object { Test-AbrVbazDisplayValue -Value $_.$ColumnName708 }).Count -gt 0
            })

            if ($Columns708.Count -lt 2) {
                foreach ($Row708 in $Rows708) {
                    if (-not $Row708.PSObject.Properties['Value']) {
                        $Row708 | Add-Member -NotePropertyName 'Value' -NotePropertyValue '--' -Force
                    }
                }
                $Columns708 = @($Columns708 + 'Value')
            }
            $TableParams708['Columns'] = [string[]]$Columns708
            if ($List708) {
                $TableParams708['ColumnWidths'] = 40, 60
            } else {
                $ColumnCount708 = @($Columns708).Count
                if ($ColumnCount708 -ge 1) {
                    $Base708 = [math]::Floor(100 / $ColumnCount708)
                    $Widths708 = @(for ($i708 = 0; $i708 -lt $ColumnCount708; $i708++) { $Base708 })
                    $Remainder708 = 100 - ($Base708 * $ColumnCount708)
                    for ($i708 = 0; $i708 -lt $Remainder708; $i708++) { $Widths708[$i708] += 1 }
                    $TableParams708['ColumnWidths'] = [int[]]$Widths708
                }
            }
            if ($Report.ShowTableCaptions) {
                $TableParams708['Caption'] = "- $TableName708"
            }

            if (-not $List708 -and $TableChunkSize708 -gt 0 -and $Rows708.Count -gt $TableChunkSize708) {
                Paragraph "$TableName708 contains $($Rows708.Count) records. Rendering the table in chunks of $TableChunkSize708 rows."
                for ($Start708 = 0; $Start708 -lt $Rows708.Count; $Start708 += $TableChunkSize708) {
                    $End708 = [Math]::Min($Start708 + $TableChunkSize708 - 1, $Rows708.Count - 1)
                    $ChunkRows708 = @($Rows708[$Start708..$End708])
                    $ChunkParams708 = $TableParams708.Clone()
                    $ChunkName708 = "$TableName708 (Rows $($Start708 + 1)-$($End708 + 1) of $($Rows708.Count))"
                    $ChunkParams708['Name'] = $ChunkName708
                    if ($Report.ShowTableCaptions) {
                        $ChunkParams708['Caption'] = "- $ChunkName708"
                    }
                    $ChunkRows708 | Table @ChunkParams708
                }
            } else {
                $Rows708 | Table @TableParams708
            }
        }
        if ($InfoLevel.System.Security -ge 2) {
            $Certificates = @($script:AbrVbazInventory.Certificates) | ForEach-Object {
                (& {
    param ($InputObject)

    $Output = [ordered]@{}
    foreach ($PropertyName in @('name', 'subject', 'issuer', 'expirationDate', 'notAfter', 'thumbprint')) {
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
                        $TableName1281 = 'Certificates'
            $Rows1281 = @($Certificates)
            $Rows1281 = @($Rows1281 | Where-Object {
                $MeaningfulValues1281 = @($_.PSObject.Properties | Where-Object {
                    $_.Name -notlike '*__Style' -and (Test-AbrVbazDisplayValue -Value $_.Value)
                })
                $MeaningfulValues1281.Count -gt 0
            })
            if (-not $Rows1281) {
                Paragraph "No $TableName1281 data was returned by the appliance."
            } else {
                $List1281 = $true
                if ($List1281 -and $Rows1281.Count -gt 1) {
                    $MergedRow1281 = [ordered]@{}
                    foreach ($Row1281 in $Rows1281) {
                        foreach ($Property1281 in $Row1281.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                            if ((Test-AbrVbazDisplayValue -Value $Property1281.Value) -and -not $MergedRow1281.Contains($Property1281.Name)) {
                                $MergedRow1281[$Property1281.Name] = $Property1281.Value
                                $StyleProperty1281 = $Row1281.PSObject.Properties["$($Property1281.Name)__Style"]
                                if ($StyleProperty1281) {
                                    $MergedRow1281["$($Property1281.Name)__Style"] = $StyleProperty1281.Value
                                }
                            }
                        }
                    }
                    $Rows1281 = @([pscustomobject]$MergedRow1281)
                }

                $MaxTableRows1281 = 0
                if ($Options.PSObject.Properties['MaxTableRows'] -and $Options.MaxTableRows) {
                    $MaxTableRows1281 = [int]$Options.MaxTableRows
                }
                if ($MaxTableRows1281 -gt 0 -and $Rows1281.Count -gt $MaxTableRows1281) {
                    Paragraph "$TableName1281 contains $($Rows1281.Count) records. Showing the first $MaxTableRows1281 records returned by the appliance. Increase Options.MaxTableRows or set it to 0 for the full table."
                    $Rows1281 = @($Rows1281 | Select-Object -First $MaxTableRows1281)
                }

                $TableChunkSize1281 = 0
                if ($Options.PSObject.Properties['TableChunkSize'] -and $Options.TableChunkSize) {
                    $TableChunkSize1281 = [int]$Options.TableChunkSize
                }

                $TableParams1281 = @{
                    Name = $TableName1281
                    List = [bool]$List1281
                }
                $ColumnNames1281 = [ordered]@{}
                foreach ($Row1281 in $Rows1281) {
                    foreach ($Property1281 in $Row1281.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                        if (-not $ColumnNames1281.Contains($Property1281.Name)) {
                            $ColumnNames1281[$Property1281.Name] = $true
                        }
                    }
                }
                $Columns1281 = @($ColumnNames1281.Keys)
                $Columns1281 = @($Columns1281 | Where-Object {
                    $ColumnName1281 = $_
                    @($Rows1281 | Where-Object { Test-AbrVbazDisplayValue -Value $_.$ColumnName1281 }).Count -gt 0
                })

                if ($Columns1281.Count -lt 2) {
                    foreach ($Row1281 in $Rows1281) {
                        if (-not $Row1281.PSObject.Properties['Value']) {
                            $Row1281 | Add-Member -NotePropertyName 'Value' -NotePropertyValue '--' -Force
                        }
                    }
                    $Columns1281 = @($Columns1281 + 'Value')
                }
                $TableParams1281['Columns'] = [string[]]$Columns1281
                if ($List1281) {
                    $TableParams1281['ColumnWidths'] = 40, 60
                } else {
                    $ColumnCount1281 = @($Columns1281).Count
                    if ($ColumnCount1281 -ge 1) {
                        $Base1281 = [math]::Floor(100 / $ColumnCount1281)
                        $Widths1281 = @(for ($i1281 = 0; $i1281 -lt $ColumnCount1281; $i1281++) { $Base1281 })
                        $Remainder1281 = 100 - ($Base1281 * $ColumnCount1281)
                        for ($i1281 = 0; $i1281 -lt $Remainder1281; $i1281++) { $Widths1281[$i1281] += 1 }
                        $TableParams1281['ColumnWidths'] = [int[]]$Widths1281
                    }
                }
                if ($Report.ShowTableCaptions) {
                    $TableParams1281['Caption'] = "- $TableName1281"
                }

                if (-not $List1281 -and $TableChunkSize1281 -gt 0 -and $Rows1281.Count -gt $TableChunkSize1281) {
                    Paragraph "$TableName1281 contains $($Rows1281.Count) records. Rendering the table in chunks of $TableChunkSize1281 rows."
                    for ($Start1281 = 0; $Start1281 -lt $Rows1281.Count; $Start1281 += $TableChunkSize1281) {
                        $End1281 = [Math]::Min($Start1281 + $TableChunkSize1281 - 1, $Rows1281.Count - 1)
                        $ChunkRows1281 = @($Rows1281[$Start1281..$End1281])
                        $ChunkParams1281 = $TableParams1281.Clone()
                        $ChunkName1281 = "$TableName1281 (Rows $($Start1281 + 1)-$($End1281 + 1) of $($Rows1281.Count))"
                        $ChunkParams1281['Name'] = $ChunkName1281
                        if ($Report.ShowTableCaptions) {
                            $ChunkParams1281['Caption'] = "- $ChunkName1281"
                        }
                        $ChunkRows1281 | Table @ChunkParams1281
                    }
                } else {
                    $Rows1281 | Table @TableParams1281
                }
            }
            if (@($script:AbrVbazInventory.SamlIdentityProvider).Count -gt 0) {
                $SamlRows = @($script:AbrVbazInventory.SamlIdentityProvider) | ForEach-Object {
                    (& {
    param ($InputObject)

    $Output = [ordered]@{}
    foreach ($PropertyName in @('isEnabled', 'enabled', 'entityId', 'signOnUrl', 'certificateThumbprint')) {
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
                } | Where-Object {
                    @($_.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' -and (Test-AbrVbazDisplayValue -Value $_.Value) }).Count -gt 0
                }
                if ($SamlRows) {
                                        $TableName1949 = 'SAML Identity Provider'
                    $Rows1949 = @($SamlRows)
                    $Rows1949 = @($Rows1949 | Where-Object {
                        $MeaningfulValues1949 = @($_.PSObject.Properties | Where-Object {
                            $_.Name -notlike '*__Style' -and (Test-AbrVbazDisplayValue -Value $_.Value)
                        })
                        $MeaningfulValues1949.Count -gt 0
                    })
                    if (-not $Rows1949) {
                        Paragraph "No $TableName1949 data was returned by the appliance."
                    } else {
                        $List1949 = $true
                        if ($List1949 -and $Rows1949.Count -gt 1) {
                            $MergedRow1949 = [ordered]@{}
                            foreach ($Row1949 in $Rows1949) {
                                foreach ($Property1949 in $Row1949.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                                    if ((Test-AbrVbazDisplayValue -Value $Property1949.Value) -and -not $MergedRow1949.Contains($Property1949.Name)) {
                                        $MergedRow1949[$Property1949.Name] = $Property1949.Value
                                        $StyleProperty1949 = $Row1949.PSObject.Properties["$($Property1949.Name)__Style"]
                                        if ($StyleProperty1949) {
                                            $MergedRow1949["$($Property1949.Name)__Style"] = $StyleProperty1949.Value
                                        }
                                    }
                                }
                            }
                            $Rows1949 = @([pscustomobject]$MergedRow1949)
                        }

                        $MaxTableRows1949 = 0
                        if ($Options.PSObject.Properties['MaxTableRows'] -and $Options.MaxTableRows) {
                            $MaxTableRows1949 = [int]$Options.MaxTableRows
                        }
                        if ($MaxTableRows1949 -gt 0 -and $Rows1949.Count -gt $MaxTableRows1949) {
                            Paragraph "$TableName1949 contains $($Rows1949.Count) records. Showing the first $MaxTableRows1949 records returned by the appliance. Increase Options.MaxTableRows or set it to 0 for the full table."
                            $Rows1949 = @($Rows1949 | Select-Object -First $MaxTableRows1949)
                        }

                        $TableChunkSize1949 = 0
                        if ($Options.PSObject.Properties['TableChunkSize'] -and $Options.TableChunkSize) {
                            $TableChunkSize1949 = [int]$Options.TableChunkSize
                        }

                        $TableParams1949 = @{
                            Name = $TableName1949
                            List = [bool]$List1949
                        }
                        $ColumnNames1949 = [ordered]@{}
                        foreach ($Row1949 in $Rows1949) {
                            foreach ($Property1949 in $Row1949.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                                if (-not $ColumnNames1949.Contains($Property1949.Name)) {
                                    $ColumnNames1949[$Property1949.Name] = $true
                                }
                            }
                        }
                        $Columns1949 = @($ColumnNames1949.Keys)
                        $Columns1949 = @($Columns1949 | Where-Object {
                            $ColumnName1949 = $_
                            @($Rows1949 | Where-Object { Test-AbrVbazDisplayValue -Value $_.$ColumnName1949 }).Count -gt 0
                        })

                        if ($Columns1949.Count -lt 2) {
                            foreach ($Row1949 in $Rows1949) {
                                if (-not $Row1949.PSObject.Properties['Value']) {
                                    $Row1949 | Add-Member -NotePropertyName 'Value' -NotePropertyValue '--' -Force
                                }
                            }
                            $Columns1949 = @($Columns1949 + 'Value')
                        }
                        $TableParams1949['Columns'] = [string[]]$Columns1949
                        if ($List1949) {
                            $TableParams1949['ColumnWidths'] = 40, 60
                        } else {
                            $ColumnCount1949 = @($Columns1949).Count
                            if ($ColumnCount1949 -ge 1) {
                                $Base1949 = [math]::Floor(100 / $ColumnCount1949)
                                $Widths1949 = @(for ($i1949 = 0; $i1949 -lt $ColumnCount1949; $i1949++) { $Base1949 })
                                $Remainder1949 = 100 - ($Base1949 * $ColumnCount1949)
                                for ($i1949 = 0; $i1949 -lt $Remainder1949; $i1949++) { $Widths1949[$i1949] += 1 }
                                $TableParams1949['ColumnWidths'] = [int[]]$Widths1949
                            }
                        }
                        if ($Report.ShowTableCaptions) {
                            $TableParams1949['Caption'] = "- $TableName1949"
                        }

                        if (-not $List1949 -and $TableChunkSize1949 -gt 0 -and $Rows1949.Count -gt $TableChunkSize1949) {
                            Paragraph "$TableName1949 contains $($Rows1949.Count) records. Rendering the table in chunks of $TableChunkSize1949 rows."
                            for ($Start1949 = 0; $Start1949 -lt $Rows1949.Count; $Start1949 += $TableChunkSize1949) {
                                $End1949 = [Math]::Min($Start1949 + $TableChunkSize1949 - 1, $Rows1949.Count - 1)
                                $ChunkRows1949 = @($Rows1949[$Start1949..$End1949])
                                $ChunkParams1949 = $TableParams1949.Clone()
                                $ChunkName1949 = "$TableName1949 (Rows $($Start1949 + 1)-$($End1949 + 1) of $($Rows1949.Count))"
                                $ChunkParams1949['Name'] = $ChunkName1949
                                if ($Report.ShowTableCaptions) {
                                    $ChunkParams1949['Caption'] = "- $ChunkName1949"
                                }
                                $ChunkRows1949 | Table @ChunkParams1949
                            }
                        } else {
                            $Rows1949 | Table @TableParams1949
                        }
                    }
                }
            }
        }
    }
}
