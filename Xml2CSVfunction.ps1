function ConvertFrom-XmlToNestedCsv {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$XmlFilePath,
        
        [Parameter(Mandatory = $true)]
        [string]$OutputDirectory,
        
        [Parameter(Mandatory = $false)]
        [string]$Delimiter = ",",
        
        [Parameter(Mandatory = $false)]
        [switch]$PreserveXmlAttributes,
        
        [Parameter(Mandatory = $false)]
        [switch]$ShowDetails,
        
        [Parameter(Mandatory = $false)]
        [switch]$CombineRelatedData,
        
        [Parameter(Mandatory = $false)]
        [int]$MaxPathLength = 200
    )
    
    function Write-DetailInfo {
        param([string]$Message)
        if ($ShowDetails) {
            Write-Host "[INFO] $Message" -ForegroundColor Magenta
        }
    }
    
    function Get-SafeFileName {
        param(
            [string]$FileName,
            [string]$OutputDirectory,
            [int]$MaxLength = 200
        )
        
        $safeFileName = $FileName -replace '[<>:"/\\|?*]', '_'
        $fullPath = Join-Path $OutputDirectory "$safeFileName.csv"
        
        if ($fullPath.Length -le $MaxLength) {
            return $safeFileName
        }
        
        $maxFileNameLength = $MaxLength - $OutputDirectory.Length - 10
        
        if ($maxFileNameLength -lt 20) {
            $hash = [System.Security.Cryptography.MD5]::Create().ComputeHash([System.Text.Encoding]::UTF8.GetBytes($FileName))
            $hashString = [System.BitConverter]::ToString($hash) -replace '-', ''
            return "File_$($hashString.Substring(0,16))"
        }
        
        $truncated = $safeFileName.Substring(0, [Math]::Min($safeFileName.Length, $maxFileNameLength - 10))
        $hash = [System.Security.Cryptography.MD5]::Create().ComputeHash([System.Text.Encoding]::UTF8.GetBytes($FileName))
        $hashString = [System.BitConverter]::ToString($hash) -replace '-', ''
        
        return "$truncated`_$($hashString.Substring(0,8))"
    }
    
    # Global storage for all data
    $script:allLevelData = @{}
    $script:levelHierarchy = @{}
    $script:levelCounter = 1
    $script:levelMapping = @{}
    $script:levelToOriginalName = @{}
    
    function Get-ShortLevelName {
        param([string]$LongName)
        
        if (-not $script:levelMapping.ContainsKey($LongName)) {
            $script:levelMapping[$LongName] = "Level$($script:levelCounter)"
            $script:levelToOriginalName["Level$($script:levelCounter)"] = $LongName
            $script:levelCounter++
        }
        
        return $script:levelMapping[$LongName]
    }
    
    function Process-XmlNode {
        param(
            [Parameter(Mandatory = $true)]
            $XmlNode,
            
            [Parameter(Mandatory = $true)]
            [string]$Level,
            
            [Parameter(Mandatory = $false)]
            [string]$ParentId = ""
        )
        
        Write-DetailInfo "Processing level: $Level"
        
        $levelData = @()
        $childLevels = @{}
        
        # Handle multiple nodes at the same level
        if ($XmlNode -is [System.Array]) {
            $nodes = $XmlNode
        } elseif ($XmlNode -ne $null) {
            $nodes = @($XmlNode)
        } else {
            return
        }
        
        $nodeCount = if ($nodes -is [System.Array]) { $nodes.Count } else { 1 }
        Write-DetailInfo "Processing $nodeCount nodes at level $Level"
        
        for ($i = 0; $i -lt $nodeCount; $i++) {
            $node = if ($nodeCount -eq 1 -and $nodes -isnot [System.Array]) { $nodes } else { $nodes[$i] }
            $currentId = if ($ParentId) { "$ParentId-$i" } else { "$i" }
            
            # Create object for current level
            $levelObject = [PSCustomObject]@{
                ID = $currentId
                ParentID = $ParentId
                NodeName = $node.Name
                OriginalLevel = $Level
            }
            
            # Add XML attributes
            if ($PreserveXmlAttributes -and $node.Attributes -and $node.Attributes.Count -gt 0) {
                foreach ($attr in $node.Attributes) {
                    $attrName = "@$($attr.Name)"
                    $levelObject | Add-Member -MemberType NoteProperty -Name $attrName -Value $attr.Value
                }
            }
            
            # Get all child elements
            $childElements = @($node.ChildNodes | Where-Object { $_.NodeType -eq 'Element' })
            Write-DetailInfo "Found $($childElements.Count) child elements"
            
            if ($childElements.Count -eq 0) {
                # No child elements, check for text content
                $textContent = if ($node.InnerText) { $node.InnerText.Trim() } else { "" }
                if ($textContent) {
                    $maxTextLength = 1000
                    $truncatedText = if ($textContent.Length -gt $maxTextLength) { 
                        $textContent.Substring(0, $maxTextLength) + "..." 
                    } else { 
                        $textContent 
                    }
                    $levelObject | Add-Member -MemberType NoteProperty -Name "TextContent" -Value $truncatedText
                }
            } else {
                # Group child elements by name
                $childGroups = $childElements | Group-Object Name
                
                # Process each group of child elements
                foreach ($group in $childGroups) {
                    $elementName = $group.Name
                    $elements = @($group.Group)
                    
                    # Check if all elements in this group are simple text nodes
                    $areSimpleElements = $true
                    foreach ($element in $elements) {
                        $elementChildren = @($element.ChildNodes | Where-Object { $_.NodeType -eq 'Element' })
                        $hasChildElements = $elementChildren.Count -gt 0
                        $hasAttributes = $PreserveXmlAttributes -and $element.Attributes -and $element.Attributes.Count -gt 0
                        
                        if ($hasChildElements -or $hasAttributes) {
                            $areSimpleElements = $false
                            break
                        }
                    }
                    
                    if ($areSimpleElements) {
                        # Simple text elements - add as properties
                        if ($elements.Count -eq 1) {
                            $value = if ($elements[0].InnerText) { $elements[0].InnerText.Trim() } else { "" }
                            if ($value.Length -gt 500) {
                                $value = $value.Substring(0, 497) + "..."
                            }
                            $levelObject | Add-Member -MemberType NoteProperty -Name $elementName -Value $value
                        } else {
                            # Multiple simple elements - join with semicolon
                            $values = @()
                            foreach ($element in $elements) {
                                $value = if ($element.InnerText) { $element.InnerText.Trim() } else { "" }
                                if ($value) { 
                                    if ($value.Length -gt 100) {
                                        $value = $value.Substring(0, 97) + "..."
                                    }
                                    $values += $value 
                                }
                            }
                            if ($values.Count -gt 0) {
                                $joinedValue = $values -join "; "
                                if ($joinedValue.Length -gt 500) {
                                    $joinedValue = $joinedValue.Substring(0, 497) + "..."
                                }
                                $levelObject | Add-Member -MemberType NoteProperty -Name $elementName -Value $joinedValue
                            }
                        }
                    } else {
                        # Complex elements - process as child level
                        $childLevelName = "$Level.$elementName"
                        if (-not $childLevels.ContainsKey($childLevelName)) {
                            $childLevels[$childLevelName] = @()
                        }
                        $childLevels[$childLevelName] += $elements
                        
                        # Store hierarchy relationship
                        $script:levelHierarchy[$childLevelName] = $Level
                        
                        # Add reference in parent
                        if ($elements.Count -eq 1) {
                            $levelObject | Add-Member -MemberType NoteProperty -Name "$elementName`_HasChild" -Value $true
                        } else {
                            $levelObject | Add-Member -MemberType NoteProperty -Name "$elementName`_Count" -Value $elements.Count
                        }
                    }
                }
            }
            
            $levelData += $levelObject
        }
        
        # Store data instead of immediately exporting
        if ($levelData.Count -gt 0) {
            $script:allLevelData[$Level] = $levelData
            Write-DetailInfo "Stored $($levelData.Count) records for level: $Level"
        }
        
        # Recursively process child levels
        foreach ($childLevel in $childLevels.Keys) {
            $childElements = $childLevels[$childLevel]
            Process-XmlNode -XmlNode $childElements -Level $childLevel -ParentId $currentId
        }
    }
    
    function Export-CombinedData {
        Write-Host "Combining and exporting related data..." -ForegroundColor Yellow
        
        $exportedLevels = @{}
        $combinedFiles = @{}
        
        foreach ($level in $script:allLevelData.Keys) {
            if ($exportedLevels.ContainsKey($level)) {
                continue
            }
            
            Write-DetailInfo "Processing level for export: $level"
            
            # Find all child levels for this level
            $relatedLevels = @($level)
            $childLevels = $script:levelHierarchy.Keys | Where-Object { $_.StartsWith("$level.") }
            $relatedLevels += $childLevels
            
            Write-DetailInfo "Found $($relatedLevels.Count) related levels for $level"
            
            if ($relatedLevels.Count -eq 1) {
                # Single level - export as is
                $levelData = $script:allLevelData[$level]
                
                # Use original level name for filename
                $originalLevelName = $level
                $safeFileName = Get-SafeFileName -FileName $originalLevelName -OutputDirectory $OutputDirectory -MaxLength $MaxPathLength
                $csvPath = Join-Path $OutputDirectory "$safeFileName.csv"
                
                $levelData | Export-Csv -Path $csvPath -NoTypeInformation -Delimiter $Delimiter
                Write-Host "Exported single level '$originalLevelName' to: $csvPath ($($levelData.Count) records)" -ForegroundColor Green
                $exportedLevels[$level] = $true
                $combinedFiles[$csvPath] = @($level)
            } else {
                # Multiple related levels - combine them
                $combinedData = @()
                $allProperties = [System.Collections.Generic.HashSet[string]]::new()
                
                # Collect all unique properties from all related levels
                foreach ($relLevel in $relatedLevels) {
                    if ($script:allLevelData.ContainsKey($relLevel)) {
                        foreach ($record in $script:allLevelData[$relLevel]) {
                            foreach ($prop in $record.PSObject.Properties) {
                                [void]$allProperties.Add($prop.Name)
                            }
                        }
                    }
                }
                
                # Combine data from all related levels
                foreach ($relLevel in $relatedLevels) {
                    if ($script:allLevelData.ContainsKey($relLevel)) {
                        foreach ($record in $script:allLevelData[$relLevel]) {
                            $combinedRecord = [PSCustomObject]@{}
                            
                            # Add all properties, filling missing ones with empty values
                            foreach ($prop in $allProperties) {
                                if ($record.PSObject.Properties[$prop]) {
                                    $combinedRecord | Add-Member -MemberType NoteProperty -Name $prop -Value $record.PSObject.Properties[$prop].Value -Force
                                } else {
                                    $combinedRecord | Add-Member -MemberType NoteProperty -Name $prop -Value "" -Force
                                }
                            }
                            
                            # Add source level information
                            $combinedRecord | Add-Member -MemberType NoteProperty -Name "SourceLevel" -Value $relLevel -Force
                            
                            $combinedData += $combinedRecord
                        }
                        $exportedLevels[$relLevel] = $true
                    }
                }
                
                # Export combined data using original level name
                if ($combinedData.Count -gt 0) {
                    $originalLevelName = $level
                    $safeFileName = Get-SafeFileName -FileName $originalLevelName -OutputDirectory $OutputDirectory -MaxLength $MaxPathLength
                    $csvPath = Join-Path $OutputDirectory "$safeFileName`_Combined.csv"
                    
                    $combinedData | Export-Csv -Path $csvPath -NoTypeInformation -Delimiter $Delimiter
                    Write-Host "Exported combined data '$originalLevelName' to: $csvPath ($($combinedData.Count) records from $($relatedLevels.Count) levels)" -ForegroundColor Green
                    $combinedFiles[$csvPath] = $relatedLevels
                }
            }
        }
        
        # Create a summary file showing what was combined
        $summaryPath = Join-Path $OutputDirectory "combination_summary.csv"
        $summaryData = @()
        foreach ($file in $combinedFiles.Keys) {
            $fileName = [System.IO.Path]::GetFileName($file)
            $levels = $combinedFiles[$file] -join "; "
            $summaryData += [PSCustomObject]@{
                FileName = $fileName
                CombinedLevels = $levels
                LevelCount = $combinedFiles[$file].Count
            }
        }
        $summaryData | Export-Csv -Path $summaryPath -NoTypeInformation
        Write-Host "Combination summary saved to: $summaryPath" -ForegroundColor Yellow
    }
    
    try {
        if (-not (Test-Path $XmlFilePath)) {
            throw "XML file not found: $XmlFilePath"
        }
        
        if (-not (Test-Path $OutputDirectory)) {
            Write-Host "Creating output directory: $OutputDirectory" -ForegroundColor Yellow
            New-Item -ItemType Directory -Path $OutputDirectory -Force | Out-Null
        }
        
        Write-Host "Loading XML file: $XmlFilePath" -ForegroundColor Yellow
        [xml]$xmlContent = Get-Content $XmlFilePath -Raw
        
        Write-Host "XML Root Element: $($xmlContent.DocumentElement.Name)" -ForegroundColor Cyan
        Write-Host "XML Root Child Count: $($xmlContent.DocumentElement.ChildNodes.Count)" -ForegroundColor Cyan
        
        # Initialize storage
        $script:allLevelData = @{}
        $script:levelHierarchy = @{}
        $script:levelCounter = 1
        $script:levelMapping = @{}
        $script:levelToOriginalName = @{}
        
        Write-Host "Processing XML structure..." -ForegroundColor Yellow
        
        $rootElementName = $xmlContent.DocumentElement.Name
        Process-XmlNode -XmlNode $xmlContent.DocumentElement -Level $rootElementName
        
        # Export data
        if ($CombineRelatedData) {
            Export-CombinedData
        } else {
            # Export individual files using original names
            Write-Host "Exporting individual CSV files..." -ForegroundColor Yellow
            foreach ($level in $script:allLevelData.Keys) {
                $levelData = $script:allLevelData[$level]
                $safeFileName = Get-SafeFileName -FileName $level -OutputDirectory $OutputDirectory -MaxLength $MaxPathLength
                $csvPath = Join-Path $OutputDirectory "$safeFileName.csv"
                
                $levelData | Export-Csv -Path $csvPath -NoTypeInformation -Delimiter $Delimiter
                Write-Host "Exported level '$level' to: $csvPath ($($levelData.Count) records)" -ForegroundColor Green
            }
        }
        
        # Create mapping file
        $mappingPath = Join-Path $OutputDirectory "level_mapping.csv"
        $mappingData = @()
        foreach ($key in $script:levelMapping.Keys) {
            $mappingData += [PSCustomObject]@{
                OriginalLevel = $key
                ShortName = $script:levelMapping[$key]
            }
        }
        $mappingData | Export-Csv -Path $mappingPath -NoTypeInformation
        Write-Host "Level name mapping saved to: $mappingPath" -ForegroundColor Yellow
        
        Write-Host "`nXML to CSV conversion completed!" -ForegroundColor Green
        Write-Host "Output directory: $OutputDirectory" -ForegroundColor Green
        
        # Show summary
        $csvFiles = Get-ChildItem -Path $OutputDirectory -Filter "*.csv" | Sort-Object Name
        Write-Host "`nCreated CSV files:" -ForegroundColor Cyan
        foreach ($file in $csvFiles) {
            if ($file.Name -notin @("level_mapping.csv", "combination_summary.csv")) {
                $recordCount = (Import-Csv $file.FullName).Count
                Write-Host "  - $($file.Name) ($recordCount records)" -ForegroundColor White
            }
        }
        
    }
    catch {
        Write-Error "Error processing XML file: $($_.Exception.Message)"
        if ($ShowDetails) {
            Write-Host "Stack trace:" -ForegroundColor Red
            Write-Host $_.ScriptStackTrace -ForegroundColor Red
        }
    }
}
