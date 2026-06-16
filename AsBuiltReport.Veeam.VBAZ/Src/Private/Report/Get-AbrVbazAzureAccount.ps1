function Get-AbrVbazAzureAccount {
    <#
    .SYNOPSIS
        Used by As Built Report to render the Azure Service Accounts sub-section for Veeam Backup for Microsoft Azure.
    .DESCRIPTION
        Documents the Azure service accounts connected to the VBAZ appliance using PScribo.
    .NOTES
        Version:        0.1.0
        Author:         AsBuiltReport Community
        Github:         AsBuiltReport
    .LINK
        https://github.com/AsBuiltReport/AsBuiltReport.Veeam.VBAZ
    #>
    [CmdletBinding()]
    param ()

    if ($InfoLevel.Infrastructure.Accounts -lt 1) {
        return
    }

    $LocalizedData = $reportTranslate.GetAbrVbazAzureAccount

    Section -Style Heading3 $LocalizedData.Heading {
                $TableName727 = 'Azure Service Accounts'
        $Rows727 = @((@($script:AbrVbazInventory.AzureServiceAccounts) | ForEach-Object {
                    [pscustomobject][ordered]@{
                        Name = ConvertTo-AbrVbazDisplayValue -InputObject (Get-AbrVbazPropertyValue -InputObject $_ -Name 'name')
                        Region = ConvertTo-AbrVbazDisplayValue -InputObject (Get-AbrVbazPropertyValue -InputObject $_ -Name 'region')
                        'Tenant ID' = ConvertTo-AbrVbazDisplayValue -InputObject (Get-AbrVbazPropertyValue -InputObject $_ -Name 'tenantId')
                        'Cloud State' = ConvertTo-AbrVbazDisplayValue -InputObject (Get-AbrVbazPropertyValue -InputObject $_ -Name 'cloudState')
                        'Azure Permissions State' = ConvertTo-AbrVbazDisplayValue -InputObject (Get-AbrVbazPropertyValue -InputObject $_ -Name 'azurePermissionsState')
                        'Used for Workers' = ConvertTo-AbrVbazDisplayValue -InputObject (Get-AbrVbazPropertyValue -InputObject $_ -Name 'selectedForWorkermanagement')
                        'Subscription for Worker Deployment' = ConvertTo-AbrVbazDisplayValue -InputObject (Get-AbrVbazPropertyValue -InputObject $_ -Name 'subscriptionIdForWorkerDeployment')
                    }
                }))
        $Rows727 = @($Rows727 | Where-Object {
            $MeaningfulValues727 = @($_.PSObject.Properties | Where-Object {
                $_.Name -notlike '*__Style' -and (Test-AbrVbazDisplayValue -Value $_.Value)
            })
            $MeaningfulValues727.Count -gt 0
        })
        if (-not $Rows727) {
            Paragraph "No $TableName727 data was returned by the appliance."
        } else {
            $List727 = $false
            if ($List727 -and $Rows727.Count -gt 1) {
                $MergedRow727 = [ordered]@{}
                foreach ($Row727 in $Rows727) {
                    foreach ($Property727 in $Row727.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                        if ((Test-AbrVbazDisplayValue -Value $Property727.Value) -and -not $MergedRow727.Contains($Property727.Name)) {
                            $MergedRow727[$Property727.Name] = $Property727.Value
                            $StyleProperty727 = $Row727.PSObject.Properties["$($Property727.Name)__Style"]
                            if ($StyleProperty727) {
                                $MergedRow727["$($Property727.Name)__Style"] = $StyleProperty727.Value
                            }
                        }
                    }
                }
                $Rows727 = @([pscustomobject]$MergedRow727)
            }

            $MaxTableRows727 = 0
            if ($Options.PSObject.Properties['MaxTableRows'] -and $Options.MaxTableRows) {
                $MaxTableRows727 = [int]$Options.MaxTableRows
            }
            if ($MaxTableRows727 -gt 0 -and $Rows727.Count -gt $MaxTableRows727) {
                Paragraph "$TableName727 contains $($Rows727.Count) records. Showing the first $MaxTableRows727 records returned by the appliance. Increase Options.MaxTableRows or set it to 0 for the full table."
                $Rows727 = @($Rows727 | Select-Object -First $MaxTableRows727)
            }

            $TableChunkSize727 = 0
            if ($Options.PSObject.Properties['TableChunkSize'] -and $Options.TableChunkSize) {
                $TableChunkSize727 = [int]$Options.TableChunkSize
            }

            $TableParams727 = @{
                Name = $TableName727
                List = [bool]$List727
            }
            $ColumnNames727 = [ordered]@{}
            foreach ($Row727 in $Rows727) {
                foreach ($Property727 in $Row727.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                    if (-not $ColumnNames727.Contains($Property727.Name)) {
                        $ColumnNames727[$Property727.Name] = $true
                    }
                }
            }
            $Columns727 = @($ColumnNames727.Keys)
            $Columns727 = @($Columns727 | Where-Object {
                $ColumnName727 = $_
                @($Rows727 | Where-Object { Test-AbrVbazDisplayValue -Value $_.$ColumnName727 }).Count -gt 0
            })

            if ($Columns727.Count -lt 2) {
                foreach ($Row727 in $Rows727) {
                    if (-not $Row727.PSObject.Properties['Value']) {
                        $Row727 | Add-Member -NotePropertyName 'Value' -NotePropertyValue '--' -Force
                    }
                }
                $Columns727 = @($Columns727 + 'Value')
            }
            $TableParams727['Columns'] = [string[]]$Columns727
            if ($List727) {
                $TableParams727['ColumnWidths'] = 40, 60
            } else {
                $ColumnCount727 = @($Columns727).Count
                if ($ColumnCount727 -ge 1) {
                    $Base727 = [math]::Floor(100 / $ColumnCount727)
                    $Widths727 = @(for ($i727 = 0; $i727 -lt $ColumnCount727; $i727++) { $Base727 })
                    $Remainder727 = 100 - ($Base727 * $ColumnCount727)
                    for ($i727 = 0; $i727 -lt $Remainder727; $i727++) { $Widths727[$i727] += 1 }
                    $TableParams727['ColumnWidths'] = [int[]]$Widths727
                }
            }
            if ($Report.ShowTableCaptions) {
                $TableParams727['Caption'] = "- $TableName727"
            }

            if (-not $List727 -and $TableChunkSize727 -gt 0 -and $Rows727.Count -gt $TableChunkSize727) {
                Paragraph "$TableName727 contains $($Rows727.Count) records. Rendering the table in chunks of $TableChunkSize727 rows."
                for ($Start727 = 0; $Start727 -lt $Rows727.Count; $Start727 += $TableChunkSize727) {
                    $End727 = [Math]::Min($Start727 + $TableChunkSize727 - 1, $Rows727.Count - 1)
                    $ChunkRows727 = @($Rows727[$Start727..$End727])
                    $ChunkParams727 = $TableParams727.Clone()
                    $ChunkName727 = "$TableName727 (Rows $($Start727 + 1)-$($End727 + 1) of $($Rows727.Count))"
                    $ChunkParams727['Name'] = $ChunkName727
                    if ($Report.ShowTableCaptions) {
                        $ChunkParams727['Caption'] = "- $ChunkName727"
                    }
                    $ChunkRows727 | Table @ChunkParams727
                }
            } else {
                $Rows727 | Table @TableParams727
            }
        }
    }
}
