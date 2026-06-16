function Get-AbrVbazPolicy {
    <#
    .SYNOPSIS
        Used by As Built Report to render the Policies sub-section for Veeam Backup for Microsoft Azure.
    .DESCRIPTION
        Documents the backup policies, their status and (at deep detail) their selected/excluded items using PScribo.
    .NOTES
        Version:        0.1.0
        Author:         AsBuiltReport Community
        Github:         AsBuiltReport
    .LINK
        https://github.com/AsBuiltReport/AsBuiltReport.Veeam.VBAZ
    #>
    [CmdletBinding()]
    param ()

    if ($InfoLevel.Protection.Policies -lt 1) {
        return
    }

    $LocalizedData = $reportTranslate.GetAbrVbazPolicy

    $PolicySets = [ordered]@{
        'VM Policies' = $script:AbrVbazInventory.VmPolicies
        'SLA VM Policies' = $script:AbrVbazInventory.SlaVmPolicies
        'File Share Policies' = $script:AbrVbazInventory.FileSharePolicies
        'SQL Policies' = $script:AbrVbazInventory.SqlPolicies
        'Cosmos DB Policies' = $script:AbrVbazInventory.CosmosDbPolicies
        'VNet Policy' = $script:AbrVbazInventory.VnetPolicy
    }

    # Maps each policy display set to the inventory collection name used for level 3 child fan-out.
    $PolicyCollectionNames = @{
        'VM Policies' = 'VmPolicies'
        'SLA VM Policies' = 'SlaVmPolicies'
        'File Share Policies' = 'FileSharePolicies'
        'SQL Policies' = 'SqlPolicies'
        'Cosmos DB Policies' = 'CosmosDbPolicies'
    }

    Section -Style Heading3 $LocalizedData.Heading {
        foreach ($Key in $PolicySets.Keys) {
            if ($Key -in @('SLA VM Policies', 'Cosmos DB Policies') -and @($PolicySets[$Key]).Count -eq 0) {
                continue
            }
            if ($Key -eq 'VM Policies') {
                $Rows = @($PolicySets[$Key]) | ForEach-Object {
                    (& {
    param ($InputObject)
    $Output = [ordered]@{}
    foreach ($PropertyName in @('name', 'priority', 'isEnabled', 'backupType', 'snapshotStatus', 'backupStatus')) {
        $Value = Get-AbrVbazPropertyValue -InputObject $InputObject -Name $PropertyName
        if (Test-AbrVbazDisplayValue -Value $Value) { $Output[(Format-AbrVbazPropertyLabel -Name $PropertyName)] = ConvertTo-AbrVbazDisplayValue -InputObject $Value }
    }
    $ArchiveConfigured = Get-AbrVbazPropertyValue -InputObject $InputObject -Name 'isArchiveBackupConfigured'
    if ($ArchiveConfigured -eq $true) {
        $ArchiveStatus = Get-AbrVbazPropertyValue -InputObject $InputObject -Name 'archiveStatus'
        if (Test-AbrVbazDisplayValue -Value $ArchiveStatus) { $Output['Archive Status'] = ConvertTo-AbrVbazDisplayValue -InputObject $ArchiveStatus }
    }
    foreach ($PropertyName in @('healthCheckStatus', 'indexingStatus', 'nextExecutionTime')) {
        $Value = Get-AbrVbazPropertyValue -InputObject $InputObject -Name $PropertyName
        if (Test-AbrVbazDisplayValue -Value $Value) { $Output[(Format-AbrVbazPropertyLabel -Name $PropertyName)] = ConvertTo-AbrVbazDisplayValue -InputObject $Value }
    }
    $BackupType = ConvertTo-AbrVbazDisplayValue -InputObject (Get-AbrVbazPropertyValue -InputObject $InputObject -Name 'backupType') -Default ''
    if ($BackupType -notmatch 'selected\s*items?') {
        $ExcludedItemsCount = Get-AbrVbazPropertyValue -InputObject $InputObject -Name 'excludedItemsCount'
        if (Test-AbrVbazDisplayValue -Value $ExcludedItemsCount) { $Output['Excluded Items Count'] = ConvertTo-AbrVbazDisplayValue -InputObject $ExcludedItemsCount }
    }
    [pscustomobject]$Output
} $_)
                }
            } else {
                $Rows = @($PolicySets[$Key]) | ForEach-Object {
                    (& {
    param ($InputObject)

    $Output = [ordered]@{}
    foreach ($PropertyName in @('name', 'priority', 'isEnabled', 'backupType', 'snapshotStatus', 'backupStatus', 'archiveStatus', 'healthCheckStatus', 'indexingStatus', 'nextExecutionTime', 'isScheduleConfigured', 'isBackupConfigured', 'isArchiveBackupConfigured', 'excludedItemsCount')) {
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
            }
            if ($HealthCheck.Protection.Policies) {
                $Rows | Where-Object { $_.'Is Enabled' -eq 'No' -or $_.Enabled -eq 'No' } | Set-Style -Style Warning -Property 'Is Enabled', Enabled
                $Rows | Where-Object { $_.Status -match 'Failed|Error' -or $_.State -match 'Failed|Error' -or $_.'Last Result' -match 'Failed|Error' } | Set-Style -Style Critical -Property Status, State, 'Last Result'
            }
            if ($InfoLevel.Protection.Policies -ge 2 -and $Key -eq 'VM Policies') {
                $Chart = New-AbrVbazPolicyStatusChart -Title "$Key Status" -Items $PolicySets[$Key]
                if ($Chart) {
                    Image -Text "$Key Status Chart" -Align Center -Percent 100 -Base64 $Chart
                }
            }
                        $TableName3145 = $Key
            $Rows3145 = @($Rows)
            $Rows3145 = @($Rows3145 | Where-Object {
                $MeaningfulValues3145 = @($_.PSObject.Properties | Where-Object {
                    $_.Name -notlike '*__Style' -and (Test-AbrVbazDisplayValue -Value $_.Value)
                })
                $MeaningfulValues3145.Count -gt 0
            })
            if (-not $Rows3145) {
                Paragraph "No $TableName3145 data was returned by the appliance."
            } else {
                $List3145 = $false
                if ($List3145 -and $Rows3145.Count -gt 1) {
                    $MergedRow3145 = [ordered]@{}
                    foreach ($Row3145 in $Rows3145) {
                        foreach ($Property3145 in $Row3145.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                            if ((Test-AbrVbazDisplayValue -Value $Property3145.Value) -and -not $MergedRow3145.Contains($Property3145.Name)) {
                                $MergedRow3145[$Property3145.Name] = $Property3145.Value
                                $StyleProperty3145 = $Row3145.PSObject.Properties["$($Property3145.Name)__Style"]
                                if ($StyleProperty3145) {
                                    $MergedRow3145["$($Property3145.Name)__Style"] = $StyleProperty3145.Value
                                }
                            }
                        }
                    }
                    $Rows3145 = @([pscustomobject]$MergedRow3145)
                }

                $MaxTableRows3145 = 0
                if ($Options.PSObject.Properties['MaxTableRows'] -and $Options.MaxTableRows) {
                    $MaxTableRows3145 = [int]$Options.MaxTableRows
                }
                if ($MaxTableRows3145 -gt 0 -and $Rows3145.Count -gt $MaxTableRows3145) {
                    Paragraph "$TableName3145 contains $($Rows3145.Count) records. Showing the first $MaxTableRows3145 records returned by the appliance. Increase Options.MaxTableRows or set it to 0 for the full table."
                    $Rows3145 = @($Rows3145 | Select-Object -First $MaxTableRows3145)
                }

                $TableChunkSize3145 = 0
                if ($Options.PSObject.Properties['TableChunkSize'] -and $Options.TableChunkSize) {
                    $TableChunkSize3145 = [int]$Options.TableChunkSize
                }

                $TableParams3145 = @{
                    Name = $TableName3145
                    List = [bool]$List3145
                }
                $ColumnNames3145 = [ordered]@{}
                foreach ($Row3145 in $Rows3145) {
                    foreach ($Property3145 in $Row3145.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                        if (-not $ColumnNames3145.Contains($Property3145.Name)) {
                            $ColumnNames3145[$Property3145.Name] = $true
                        }
                    }
                }
                $Columns3145 = @($ColumnNames3145.Keys)
                $Columns3145 = @($Columns3145 | Where-Object {
                    $ColumnName3145 = $_
                    @($Rows3145 | Where-Object { Test-AbrVbazDisplayValue -Value $_.$ColumnName3145 }).Count -gt 0
                })

                if ($Columns3145.Count -lt 2) {
                    foreach ($Row3145 in $Rows3145) {
                        if (-not $Row3145.PSObject.Properties['Value']) {
                            $Row3145 | Add-Member -NotePropertyName 'Value' -NotePropertyValue '--' -Force
                        }
                    }
                    $Columns3145 = @($Columns3145 + 'Value')
                }
                $TableParams3145['Columns'] = [string[]]$Columns3145
                if ($List3145) {
                    $TableParams3145['ColumnWidths'] = 40, 60
                } else {
                    $ColumnCount3145 = @($Columns3145).Count
                    if ($ColumnCount3145 -ge 1) {
                        $Base3145 = [math]::Floor(100 / $ColumnCount3145)
                        $Widths3145 = @(for ($i3145 = 0; $i3145 -lt $ColumnCount3145; $i3145++) { $Base3145 })
                        $Remainder3145 = 100 - ($Base3145 * $ColumnCount3145)
                        for ($i3145 = 0; $i3145 -lt $Remainder3145; $i3145++) { $Widths3145[$i3145] += 1 }
                        $TableParams3145['ColumnWidths'] = [int[]]$Widths3145
                    }
                }
                if ($Report.ShowTableCaptions) {
                    $TableParams3145['Caption'] = "- $TableName3145"
                }

                if (-not $List3145 -and $TableChunkSize3145 -gt 0 -and $Rows3145.Count -gt $TableChunkSize3145) {
                    Paragraph "$TableName3145 contains $($Rows3145.Count) records. Rendering the table in chunks of $TableChunkSize3145 rows."
                    for ($Start3145 = 0; $Start3145 -lt $Rows3145.Count; $Start3145 += $TableChunkSize3145) {
                        $End3145 = [Math]::Min($Start3145 + $TableChunkSize3145 - 1, $Rows3145.Count - 1)
                        $ChunkRows3145 = @($Rows3145[$Start3145..$End3145])
                        $ChunkParams3145 = $TableParams3145.Clone()
                        $ChunkName3145 = "$TableName3145 (Rows $($Start3145 + 1)-$($End3145 + 1) of $($Rows3145.Count))"
                        $ChunkParams3145['Name'] = $ChunkName3145
                        if ($Report.ShowTableCaptions) {
                            $ChunkParams3145['Caption'] = "- $ChunkName3145"
                        }
                        $ChunkRows3145 | Table @ChunkParams3145
                    }
                } else {
                    $Rows3145 | Table @TableParams3145
                }
            }
            if ($InfoLevel.Protection.Policies -ge 2 -and $Key -ne 'VM Policies') {
                $Chart = New-AbrVbazPolicyStatusChart -Title "$Key Status" -Items $PolicySets[$Key]
                if ($Chart) {
                    Image -Text "$Key Status Chart" -Align Center -Percent 100 -Base64 $Chart
                }
            }

            if ($InfoLevel.Protection.Policies -ge 3 -and $PolicyCollectionNames[$Key]) {
                $CollectionName = $PolicyCollectionNames[$Key]
                foreach ($Policy in @($PolicySets[$Key])) {
                    $PolicyName = ConvertTo-AbrVbazDisplayValue -InputObject (Get-AbrVbazPropertyValue -InputObject $Policy -Name @('name', 'displayName') -Default 'Policy')
                    $SelectedItems = @(Get-AbrVbazPolicyChildItems -CollectionName $CollectionName -Policy $Policy -Child SelectedItems)
                    $ExcludedItems = @(Get-AbrVbazPolicyChildItems -CollectionName $CollectionName -Policy $Policy -Child ExcludedItems)
                    $RegionItems = @(Get-AbrVbazPolicyChildItems -CollectionName $CollectionName -Policy $Policy -Child Regions)
                    $ProtectedItems = @(Get-AbrVbazPolicyChildItems -CollectionName $CollectionName -Policy $Policy -Child ProtectedItems)
                    if (($SelectedItems.Count + $ExcludedItems.Count) -eq 0) {
                        continue
                    }
                    Section -Style Heading4 ($LocalizedData.Configuration -f $PolicyName) {
                        $BackupType = ConvertTo-AbrVbazDisplayValue -InputObject (Get-AbrVbazPropertyValue -InputObject $Policy -Name 'backupType' -Default '--')
                        $RegionList = @($RegionItems | ForEach-Object { ConvertTo-AbrVbazDisplayValue -InputObject (Get-AbrVbazPropertyValue -InputObject $_ -Name @('name', 'regionName', 'displayName')) } | Where-Object { Test-AbrVbazDisplayValue -Value $_ } | Sort-Object -Unique)
                        $RegionText = if ($RegionList.Count) { $RegionList -join ', ' } else { 'Not exposed by API' }
                        Paragraph ($LocalizedData.ConfigurationSummary -f $BackupType, $SelectedItems.Count, $ExcludedItems.Count, $ProtectedItems.Count, $RegionText)
                        if ($SelectedItems.Count -gt 0) {
                                                        $TableName5503 = "$PolicyName - Selected Items"
                            $Rows5503 = @((@($SelectedItems) | ForEach-Object { (& {
    param ($InputObject)
    $Output = [ordered]@{}
    $Name = Get-AbrVbazPropertyValue -InputObject $InputObject -Name @('name', 'displayName', 'virtualNetworkName')
    if (Test-AbrVbazDisplayValue -Value $Name) { $Output['Name'] = ConvertTo-AbrVbazDisplayValue -InputObject $Name }
    $Type = Get-AbrVbazPropertyValue -InputObject $InputObject -Name @('osType', 'databaseType', 'type')
    if (Test-AbrVbazDisplayValue -Value $Type) { $Output['Type'] = ConvertTo-AbrVbazDisplayValue -InputObject $Type }
    $Server = Get-AbrVbazPropertyValue -InputObject $InputObject -Name @('serverName')
    if (Test-AbrVbazDisplayValue -Value $Server) { $Output['Server'] = ConvertTo-AbrVbazDisplayValue -InputObject $Server }
    $StorageAccount = Get-AbrVbazPropertyValue -InputObject $InputObject -Name @('storageAccountName', 'storageAccount')
    if (Test-AbrVbazDisplayValue -Value $StorageAccount) { $Output['Storage Account'] = ConvertTo-AbrVbazDisplayValue -InputObject $StorageAccount }
    $Region = Get-AbrVbazPropertyValue -InputObject $InputObject -Name @('regionDisplayName', 'regionName', 'region')
    if (Test-AbrVbazDisplayValue -Value $Region) { $Output['Region'] = ConvertTo-AbrVbazDisplayValue -InputObject $Region }
    $Subscription = Get-AbrVbazPropertyValue -InputObject $InputObject -Name @('subscriptionName')
    if (-not (Test-AbrVbazDisplayValue -Value $Subscription)) { $Subscription = Resolve-AbrVbazSubscriptionName -SubscriptionId ([string](Get-AbrVbazPropertyValue -InputObject $InputObject -Name 'subscriptionId')) }
    if (Test-AbrVbazDisplayValue -Value $Subscription) { $Output['Subscription'] = ConvertTo-AbrVbazDisplayValue -InputObject $Subscription }
    $ResourceGroup = Get-AbrVbazPropertyValue -InputObject $InputObject -Name @('resourceGroupName', 'resourceGroup')
    if (Test-AbrVbazDisplayValue -Value $ResourceGroup) { $Output['Resource Group'] = ConvertTo-AbrVbazDisplayValue -InputObject $ResourceGroup }
    $VmSize = Get-AbrVbazPropertyValue -InputObject $InputObject -Name @('vmSize')
    if (Test-AbrVbazDisplayValue -Value $VmSize) { $Output['VM Size'] = ConvertTo-AbrVbazDisplayValue -InputObject $VmSize }
    $SizeGb = Get-AbrVbazPropertyValue -InputObject $InputObject -Name @('totalSizeInGB')
    $SizeMb = Get-AbrVbazPropertyValue -InputObject $InputObject -Name @('sizeInMb')
    if ((Test-AbrVbazDisplayValue -Value $SizeGb) -and ([double]$SizeGb -gt 0)) { $Output['Size'] = ConvertTo-AbrVbazSizeFromUnit -Value $SizeGb -Unit GB } elseif ((Test-AbrVbazDisplayValue -Value $SizeMb) -and ([double]$SizeMb -gt 0)) { $Output['Size'] = ConvertTo-AbrVbazSizeFromUnit -Value $SizeMb -Unit MB }
    $Status = Get-AbrVbazPropertyValue -InputObject $InputObject -Name @('status')
    if (Test-AbrVbazDisplayValue -Value $Status) { $Output['Status'] = ConvertTo-AbrVbazDisplayValue -InputObject $Status }
    [pscustomobject]$Output
} $_) }))
                            $Rows5503 = @($Rows5503 | Where-Object {
                                $MeaningfulValues5503 = @($_.PSObject.Properties | Where-Object {
                                    $_.Name -notlike '*__Style' -and (Test-AbrVbazDisplayValue -Value $_.Value)
                                })
                                $MeaningfulValues5503.Count -gt 0
                            })
                            if (-not $Rows5503) {
                                Paragraph "No $TableName5503 data was returned by the appliance."
                            } else {
                                $List5503 = $false
                                if ($List5503 -and $Rows5503.Count -gt 1) {
                                    $MergedRow5503 = [ordered]@{}
                                    foreach ($Row5503 in $Rows5503) {
                                        foreach ($Property5503 in $Row5503.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                                            if ((Test-AbrVbazDisplayValue -Value $Property5503.Value) -and -not $MergedRow5503.Contains($Property5503.Name)) {
                                                $MergedRow5503[$Property5503.Name] = $Property5503.Value
                                                $StyleProperty5503 = $Row5503.PSObject.Properties["$($Property5503.Name)__Style"]
                                                if ($StyleProperty5503) {
                                                    $MergedRow5503["$($Property5503.Name)__Style"] = $StyleProperty5503.Value
                                                }
                                            }
                                        }
                                    }
                                    $Rows5503 = @([pscustomobject]$MergedRow5503)
                                }

                                $MaxTableRows5503 = 0
                                if ($Options.PSObject.Properties['MaxTableRows'] -and $Options.MaxTableRows) {
                                    $MaxTableRows5503 = [int]$Options.MaxTableRows
                                }
                                if ($MaxTableRows5503 -gt 0 -and $Rows5503.Count -gt $MaxTableRows5503) {
                                    Paragraph "$TableName5503 contains $($Rows5503.Count) records. Showing the first $MaxTableRows5503 records returned by the appliance. Increase Options.MaxTableRows or set it to 0 for the full table."
                                    $Rows5503 = @($Rows5503 | Select-Object -First $MaxTableRows5503)
                                }

                                $TableChunkSize5503 = 0
                                if ($Options.PSObject.Properties['TableChunkSize'] -and $Options.TableChunkSize) {
                                    $TableChunkSize5503 = [int]$Options.TableChunkSize
                                }

                                $TableParams5503 = @{
                                    Name = $TableName5503
                                    List = [bool]$List5503
                                }
                                $ColumnNames5503 = [ordered]@{}
                                foreach ($Row5503 in $Rows5503) {
                                    foreach ($Property5503 in $Row5503.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                                        if (-not $ColumnNames5503.Contains($Property5503.Name)) {
                                            $ColumnNames5503[$Property5503.Name] = $true
                                        }
                                    }
                                }
                                $Columns5503 = @($ColumnNames5503.Keys)
                                $Columns5503 = @($Columns5503 | Where-Object {
                                    $ColumnName5503 = $_
                                    @($Rows5503 | Where-Object { Test-AbrVbazDisplayValue -Value $_.$ColumnName5503 }).Count -gt 0
                                })

                                if ($Columns5503.Count -lt 2) {
                                    foreach ($Row5503 in $Rows5503) {
                                        if (-not $Row5503.PSObject.Properties['Value']) {
                                            $Row5503 | Add-Member -NotePropertyName 'Value' -NotePropertyValue '--' -Force
                                        }
                                    }
                                    $Columns5503 = @($Columns5503 + 'Value')
                                }
                                $TableParams5503['Columns'] = [string[]]$Columns5503
                                if ($List5503) {
                                    $TableParams5503['ColumnWidths'] = 40, 60
                                } else {
                                    $ColumnCount5503 = @($Columns5503).Count
                                    if ($ColumnCount5503 -ge 1) {
                                        $Base5503 = [math]::Floor(100 / $ColumnCount5503)
                                        $Widths5503 = @(for ($i5503 = 0; $i5503 -lt $ColumnCount5503; $i5503++) { $Base5503 })
                                        $Remainder5503 = 100 - ($Base5503 * $ColumnCount5503)
                                        for ($i5503 = 0; $i5503 -lt $Remainder5503; $i5503++) { $Widths5503[$i5503] += 1 }
                                        $TableParams5503['ColumnWidths'] = [int[]]$Widths5503
                                    }
                                }
                                if ($Report.ShowTableCaptions) {
                                    $TableParams5503['Caption'] = "- $TableName5503"
                                }

                                if (-not $List5503 -and $TableChunkSize5503 -gt 0 -and $Rows5503.Count -gt $TableChunkSize5503) {
                                    Paragraph "$TableName5503 contains $($Rows5503.Count) records. Rendering the table in chunks of $TableChunkSize5503 rows."
                                    for ($Start5503 = 0; $Start5503 -lt $Rows5503.Count; $Start5503 += $TableChunkSize5503) {
                                        $End5503 = [Math]::Min($Start5503 + $TableChunkSize5503 - 1, $Rows5503.Count - 1)
                                        $ChunkRows5503 = @($Rows5503[$Start5503..$End5503])
                                        $ChunkParams5503 = $TableParams5503.Clone()
                                        $ChunkName5503 = "$TableName5503 (Rows $($Start5503 + 1)-$($End5503 + 1) of $($Rows5503.Count))"
                                        $ChunkParams5503['Name'] = $ChunkName5503
                                        if ($Report.ShowTableCaptions) {
                                            $ChunkParams5503['Caption'] = "- $ChunkName5503"
                                        }
                                        $ChunkRows5503 | Table @ChunkParams5503
                                    }
                                } else {
                                    $Rows5503 | Table @TableParams5503
                                }
                            }
                        }
                        if ($ExcludedItems.Count -gt 0) {
                                                        $TableName5771 = "$PolicyName - Excluded Items"
                            $Rows5771 = @((@($ExcludedItems) | ForEach-Object { (& {
    param ($InputObject)
    $Output = [ordered]@{}
    $Name = Get-AbrVbazPropertyValue -InputObject $InputObject -Name @('name', 'displayName', 'virtualNetworkName')
    if (Test-AbrVbazDisplayValue -Value $Name) { $Output['Name'] = ConvertTo-AbrVbazDisplayValue -InputObject $Name }
    $Type = Get-AbrVbazPropertyValue -InputObject $InputObject -Name @('osType', 'databaseType', 'type')
    if (Test-AbrVbazDisplayValue -Value $Type) { $Output['Type'] = ConvertTo-AbrVbazDisplayValue -InputObject $Type }
    $Server = Get-AbrVbazPropertyValue -InputObject $InputObject -Name @('serverName')
    if (Test-AbrVbazDisplayValue -Value $Server) { $Output['Server'] = ConvertTo-AbrVbazDisplayValue -InputObject $Server }
    $StorageAccount = Get-AbrVbazPropertyValue -InputObject $InputObject -Name @('storageAccountName', 'storageAccount')
    if (Test-AbrVbazDisplayValue -Value $StorageAccount) { $Output['Storage Account'] = ConvertTo-AbrVbazDisplayValue -InputObject $StorageAccount }
    $Region = Get-AbrVbazPropertyValue -InputObject $InputObject -Name @('regionDisplayName', 'regionName', 'region')
    if (Test-AbrVbazDisplayValue -Value $Region) { $Output['Region'] = ConvertTo-AbrVbazDisplayValue -InputObject $Region }
    $Subscription = Get-AbrVbazPropertyValue -InputObject $InputObject -Name @('subscriptionName')
    if (-not (Test-AbrVbazDisplayValue -Value $Subscription)) { $Subscription = Resolve-AbrVbazSubscriptionName -SubscriptionId ([string](Get-AbrVbazPropertyValue -InputObject $InputObject -Name 'subscriptionId')) }
    if (Test-AbrVbazDisplayValue -Value $Subscription) { $Output['Subscription'] = ConvertTo-AbrVbazDisplayValue -InputObject $Subscription }
    $ResourceGroup = Get-AbrVbazPropertyValue -InputObject $InputObject -Name @('resourceGroupName', 'resourceGroup')
    if (Test-AbrVbazDisplayValue -Value $ResourceGroup) { $Output['Resource Group'] = ConvertTo-AbrVbazDisplayValue -InputObject $ResourceGroup }
    $VmSize = Get-AbrVbazPropertyValue -InputObject $InputObject -Name @('vmSize')
    if (Test-AbrVbazDisplayValue -Value $VmSize) { $Output['VM Size'] = ConvertTo-AbrVbazDisplayValue -InputObject $VmSize }
    $SizeGb = Get-AbrVbazPropertyValue -InputObject $InputObject -Name @('totalSizeInGB')
    $SizeMb = Get-AbrVbazPropertyValue -InputObject $InputObject -Name @('sizeInMb')
    if ((Test-AbrVbazDisplayValue -Value $SizeGb) -and ([double]$SizeGb -gt 0)) { $Output['Size'] = ConvertTo-AbrVbazSizeFromUnit -Value $SizeGb -Unit GB } elseif ((Test-AbrVbazDisplayValue -Value $SizeMb) -and ([double]$SizeMb -gt 0)) { $Output['Size'] = ConvertTo-AbrVbazSizeFromUnit -Value $SizeMb -Unit MB }
    $Status = Get-AbrVbazPropertyValue -InputObject $InputObject -Name @('status')
    if (Test-AbrVbazDisplayValue -Value $Status) { $Output['Status'] = ConvertTo-AbrVbazDisplayValue -InputObject $Status }
    [pscustomobject]$Output
} $_) }))
                            $Rows5771 = @($Rows5771 | Where-Object {
                                $MeaningfulValues5771 = @($_.PSObject.Properties | Where-Object {
                                    $_.Name -notlike '*__Style' -and (Test-AbrVbazDisplayValue -Value $_.Value)
                                })
                                $MeaningfulValues5771.Count -gt 0
                            })
                            if (-not $Rows5771) {
                                Paragraph "No $TableName5771 data was returned by the appliance."
                            } else {
                                $List5771 = $false
                                if ($List5771 -and $Rows5771.Count -gt 1) {
                                    $MergedRow5771 = [ordered]@{}
                                    foreach ($Row5771 in $Rows5771) {
                                        foreach ($Property5771 in $Row5771.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                                            if ((Test-AbrVbazDisplayValue -Value $Property5771.Value) -and -not $MergedRow5771.Contains($Property5771.Name)) {
                                                $MergedRow5771[$Property5771.Name] = $Property5771.Value
                                                $StyleProperty5771 = $Row5771.PSObject.Properties["$($Property5771.Name)__Style"]
                                                if ($StyleProperty5771) {
                                                    $MergedRow5771["$($Property5771.Name)__Style"] = $StyleProperty5771.Value
                                                }
                                            }
                                        }
                                    }
                                    $Rows5771 = @([pscustomobject]$MergedRow5771)
                                }

                                $MaxTableRows5771 = 0
                                if ($Options.PSObject.Properties['MaxTableRows'] -and $Options.MaxTableRows) {
                                    $MaxTableRows5771 = [int]$Options.MaxTableRows
                                }
                                if ($MaxTableRows5771 -gt 0 -and $Rows5771.Count -gt $MaxTableRows5771) {
                                    Paragraph "$TableName5771 contains $($Rows5771.Count) records. Showing the first $MaxTableRows5771 records returned by the appliance. Increase Options.MaxTableRows or set it to 0 for the full table."
                                    $Rows5771 = @($Rows5771 | Select-Object -First $MaxTableRows5771)
                                }

                                $TableChunkSize5771 = 0
                                if ($Options.PSObject.Properties['TableChunkSize'] -and $Options.TableChunkSize) {
                                    $TableChunkSize5771 = [int]$Options.TableChunkSize
                                }

                                $TableParams5771 = @{
                                    Name = $TableName5771
                                    List = [bool]$List5771
                                }
                                $ColumnNames5771 = [ordered]@{}
                                foreach ($Row5771 in $Rows5771) {
                                    foreach ($Property5771 in $Row5771.PSObject.Properties | Where-Object { $_.Name -notlike '*__Style' }) {
                                        if (-not $ColumnNames5771.Contains($Property5771.Name)) {
                                            $ColumnNames5771[$Property5771.Name] = $true
                                        }
                                    }
                                }
                                $Columns5771 = @($ColumnNames5771.Keys)
                                $Columns5771 = @($Columns5771 | Where-Object {
                                    $ColumnName5771 = $_
                                    @($Rows5771 | Where-Object { Test-AbrVbazDisplayValue -Value $_.$ColumnName5771 }).Count -gt 0
                                })

                                if ($Columns5771.Count -lt 2) {
                                    foreach ($Row5771 in $Rows5771) {
                                        if (-not $Row5771.PSObject.Properties['Value']) {
                                            $Row5771 | Add-Member -NotePropertyName 'Value' -NotePropertyValue '--' -Force
                                        }
                                    }
                                    $Columns5771 = @($Columns5771 + 'Value')
                                }
                                $TableParams5771['Columns'] = [string[]]$Columns5771
                                if ($List5771) {
                                    $TableParams5771['ColumnWidths'] = 40, 60
                                } else {
                                    $ColumnCount5771 = @($Columns5771).Count
                                    if ($ColumnCount5771 -ge 1) {
                                        $Base5771 = [math]::Floor(100 / $ColumnCount5771)
                                        $Widths5771 = @(for ($i5771 = 0; $i5771 -lt $ColumnCount5771; $i5771++) { $Base5771 })
                                        $Remainder5771 = 100 - ($Base5771 * $ColumnCount5771)
                                        for ($i5771 = 0; $i5771 -lt $Remainder5771; $i5771++) { $Widths5771[$i5771] += 1 }
                                        $TableParams5771['ColumnWidths'] = [int[]]$Widths5771
                                    }
                                }
                                if ($Report.ShowTableCaptions) {
                                    $TableParams5771['Caption'] = "- $TableName5771"
                                }

                                if (-not $List5771 -and $TableChunkSize5771 -gt 0 -and $Rows5771.Count -gt $TableChunkSize5771) {
                                    Paragraph "$TableName5771 contains $($Rows5771.Count) records. Rendering the table in chunks of $TableChunkSize5771 rows."
                                    for ($Start5771 = 0; $Start5771 -lt $Rows5771.Count; $Start5771 += $TableChunkSize5771) {
                                        $End5771 = [Math]::Min($Start5771 + $TableChunkSize5771 - 1, $Rows5771.Count - 1)
                                        $ChunkRows5771 = @($Rows5771[$Start5771..$End5771])
                                        $ChunkParams5771 = $TableParams5771.Clone()
                                        $ChunkName5771 = "$TableName5771 (Rows $($Start5771 + 1)-$($End5771 + 1) of $($Rows5771.Count))"
                                        $ChunkParams5771['Name'] = $ChunkName5771
                                        if ($Report.ShowTableCaptions) {
                                            $ChunkParams5771['Caption'] = "- $ChunkName5771"
                                        }
                                        $ChunkRows5771 | Table @ChunkParams5771
                                    }
                                } else {
                                    $Rows5771 | Table @TableParams5771
                                }
                            }
                        }
                    }
                }
            }
        }
    }
}
