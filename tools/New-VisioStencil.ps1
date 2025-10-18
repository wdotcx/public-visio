#
# Import SVG files as Visio stencils
# Usage: Get-ChildItem "*.svg" -Recurse | New-VisioStencil -StencilPath "..\Architecture Icons.vssx"
#
#Requires -Version 5.1
using namespace Microsoft.Office.Interop.Visio

[CmdletBinding()]
param()

# Configuration constants
$script:ScaleFactor = 0.5
$script:DefaultStencilType = "vssx"
$script:DefaultFontName = "Segoe UI"
$script:DefaultFontSize = "8 pt"

function Initialize-VisioStencil {
    [CmdletBinding()]
    [OutputType([System.Object[]])]
    param(
        [ValidateSet("vssx", "vss")]
        [string]$StencilType = $script:DefaultStencilType
    )

    $visioApplication = $null
    $visioStencil = $null

    try {
        Write-Verbose "Creating Visio Application instance..."
        $visioApplication = New-Object -ComObject Visio.Application
        $visioApplication.Visible = $false  # Hide Visio during processing
        
        Write-Verbose "Adding new stencil document of type: $StencilType"
        $visioStencil = $visioApplication.Documents.Add($StencilType)
        
        return @($visioApplication, $visioStencil)
    }
    catch {
        $errorMessage = if ($_.Exception.Message -match "0x800401F3") {
            "Visio is not installed or not properly registered. Please install Microsoft Visio."
        }
        elseif ($_.Exception.Message -match "0x80040154") {
            "Visio COM components are not available. Please repair your Visio installation."
        }
        else {
            "Could not create Visio Application instance: $($_.Exception.Message)"
        }
        
        # Cleanup on failure
        if ($visioStencil) { 
            try { $visioStencil.Close() } catch { }
            Close-ComObject $visioStencil 
        }
        if ($visioApplication) { 
            try { $visioApplication.Quit() } catch { }
            Close-ComObject $visioApplication 
        }
        
        Write-Error $errorMessage -ErrorAction Stop
    }
}

function Close-ComObject {
    [CmdletBinding()]
    param(
        [Parameter(ValueFromPipeline = $true)]
        [AllowNull()]
        $ComObject
    )
    
    Process {
        if ($null -ne $ComObject -and $ComObject -is [System.__ComObject]) {
            try {
                [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($ComObject)
            }
            catch {
                Write-Warning "Failed to release COM object: $_"
            }
        }
    }
}

function Import-SvgFile {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [ValidateScript({ 
            if (-not (Test-Path $_ -PathType Leaf)) {
                throw "File '$_' does not exist."
            }
            if ($_.Extension -ne '.svg') {
                throw "File '$_' is not an SVG file."
            }
            return $true
        })]
        [System.IO.FileInfo]$SvgFile,

        [Parameter(Mandatory = $true)]
        [ValidateNotNull()]
        $VisioMasters,

        [Parameter(Mandatory = $false)]
        [hashtable]$ImportedNames = @{}
    )

    try {
        # Generate unique master name
        $baseName = [System.IO.Path]::GetFileNameWithoutExtension($SvgFile.Name)
        $masterName = Get-UniqueMasterName -BaseName $baseName -ImportedNames $ImportedNames
        
        Write-Verbose "Importing SVG: $($SvgFile.Name) as master: $masterName"
        
        $master = $VisioMasters.Add()
        $master.Name = $masterName
        
        # Import the SVG file
        $shape = $master.Import($SvgFile.FullName)
        
        # Configure the shape
        Set-ShapeSize -Shape $shape -ScaleFactor $script:ScaleFactor
        Set-ShapeData -Shape $shape
        
        $ImportedNames[$masterName] = $true
        
        Write-Verbose "Successfully imported: $masterName"
        return $masterName
    }
    catch {
        $errorMsg = "Failed to import SVG file '$($SvgFile.FullName)': $($_.Exception.Message)"
        Write-Error $errorMsg
        throw $errorMsg
    }
}

function Get-UniqueMasterName {
    [CmdletBinding()]
    [OutputType([string])]
    param(
        [Parameter(Mandatory = $true)]
        [string]$BaseName,
        
        [Parameter(Mandatory = $true)]
        [hashtable]$ImportedNames
    )
    
    # Sanitize the name for Visio (remove invalid characters)
    $sanitizedName = $BaseName -replace '[\\/:*?"<>|]', '_'
    
    if (-not $ImportedNames.ContainsKey($sanitizedName)) {
        return $sanitizedName
    }
    
    # Find unique name by appending counter
    $counter = 1
    do {
        $uniqueName = "${sanitizedName}_$counter"
        $counter++
    } while ($ImportedNames.ContainsKey($uniqueName))
    
    return $uniqueName
}

function Set-ShapeSize {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [ValidateNotNull()]
        $Shape,
        
        [Parameter(Mandatory = $false)]
        [ValidateRange(0.1, 10.0)]
        [double]$ScaleFactor = $script:ScaleFactor
    )

    try {
        $oldWidth = $Shape.CellsU("Width").ResultIU
        
        if ($oldWidth -le 0) {
            Write-Warning "Invalid shape width detected, skipping size adjustment"
            return
        }
        
        # Scale width and maintain aspect ratio
        $Shape.CellsU("Width").ResultIU = $ScaleFactor
        $Shape.CellsU("Height").ResultIU *= $ScaleFactor / $oldWidth
        
        # Prevent group selection behavior
        $Shape.CellsSrc(
            [VisSectionIndices]::visSectionObject, 
            [VisRowIndices]::visRowGroup, 
            [VisCellIndices]::visGroupSelectMode
        ).FormulaU = "0"
        
        Write-Verbose "Shape resized with scale factor: $ScaleFactor"
    }
    catch {
        Write-Warning "Failed to set shape size: $($_.Exception.Message)"
        throw
    }
}

function Set-ShapeData {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [ValidateNotNull()]
        $Shape
    )

    try {
        # Add connection points section
        if (-not $Shape.SectionExists([VisSectionIndices]::visSectionConnectionPts, $false)) {
            $Shape.AddSection([VisSectionIndices]::visSectionConnectionPts) | Out-Null
        }

        # Add connection points with improved positioning
        Add-ConnectionPoints -Shape $Shape
        
        # Configure connector behavior
        Set-ConnectorBehavior -Shape $Shape
        
        # Add text control
        Add-TextControl -Shape $Shape
        
        # Set text formatting
        Set-TextFormatting -Shape $Shape
        
        # Set text transformation
        Set-TextTransformation -Shape $Shape
        
        Write-Verbose "Shape data configuration completed"
    }
    catch {
        Write-Warning "Failed to set shape data: $($_.Exception.Message)"
        throw
    }
}

function Add-ConnectionPoints {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        $Shape
    )
    
    # More evenly distributed connection points
    $positions = @('0.2', '0.5', '0.8')
    
    foreach ($pos in $positions) {
        # Left side
        Add-SingleConnectionPoint -Shape $Shape -X "0" -Y "$pos*Height"
        
        # Right side  
        Add-SingleConnectionPoint -Shape $Shape -X "Width" -Y "$pos*Height"
        
        # Top side
        Add-SingleConnectionPoint -Shape $Shape -X "$pos*Width" -Y "Height"
        
        # Bottom side
        Add-SingleConnectionPoint -Shape $Shape -X "$pos*Width" -Y "0"
    }
    
    # Add corner connection points
    Add-SingleConnectionPoint -Shape $Shape -X "0" -Y "0"           # Bottom-left
    Add-SingleConnectionPoint -Shape $Shape -X "Width" -Y "0"       # Bottom-right
    Add-SingleConnectionPoint -Shape $Shape -X "0" -Y "Height"      # Top-left
    Add-SingleConnectionPoint -Shape $Shape -X "Width" -Y "Height"  # Top-right
}

function Add-SingleConnectionPoint {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        $Shape,
        [Parameter(Mandatory = $true)]
        [string]$X,
        [Parameter(Mandatory = $true)]
        [string]$Y
    )
    
    $Shape.AddRow([VisSectionIndices]::visSectionConnectionPts, [VisRowIndices]::visRowLast, [VisRowTags]::visTagDefault) | Out-Null
    $rowIndex = $Shape.RowCount([VisSectionIndices]::visSectionConnectionPts) - 1
    $Shape.CellsSRC([VisSectionIndices]::visSectionConnectionPts, $rowIndex, [VisCellIndices]::visCnnctX).FormulaU = $X
    $Shape.CellsSRC([VisSectionIndices]::visSectionConnectionPts, $rowIndex, [VisCellIndices]::visCnnctY).FormulaU = $Y
}

function Set-ConnectorBehavior {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        $Shape
    )
    
    # Make dynamic connectors connect to connection points instead of shape geometry
    $Shape.CellsSRC(
        [VisSectionIndices]::visSectionObject, 
        [VisRowIndices]::visRowShapeLayout, 
        [VisCellIndices]::visSLOConFixedCode
    ).FormulaU = [VisCellVals]::visSLOFixedConnPtsIgnore
}

function Add-TextControl {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        $Shape
    )
    
    if (-not $Shape.SectionExists([VisSectionIndices]::visSectionControls, $false)) {
        $Shape.AddSection([VisSectionIndices]::visSectionControls) | Out-Null
    }
    
    $Shape.AddRow([VisSectionIndices]::visSectionControls, [VisRowIndices]::visRowLast, [VisRowTags]::visTagDefault) | Out-Null
    
    # Improved text control positioning formulas
    $Shape.CellsSRC([VisSectionIndices]::visSectionControls, 0, [VisCellIndices]::visCtlX).FormulaU = "Width*0.5"
    $Shape.CellsSRC([VisSectionIndices]::visSectionControls, 0, [VisCellIndices]::visCtlY).FormulaU = "-0.25 in"
    $Shape.CellsSRC([VisSectionIndices]::visSectionControls, 0, [VisCellIndices]::visCtlXDyn).FormulaU = "Width*0.5"
    $Shape.CellsSRC([VisSectionIndices]::visSectionControls, 0, [VisCellIndices]::visCtlYDyn).FormulaU = "Height*0.5"
    $Shape.CellsSRC([VisSectionIndices]::visSectionControls, 0, [VisCellIndices]::visCtlXCon).FormulaU = "2"
    $Shape.CellsSRC([VisSectionIndices]::visSectionControls, 0, [VisCellIndices]::visCtlYCon).FormulaU = "2"
    $Shape.CellsSRC([VisSectionIndices]::visSectionControls, 0, [VisCellIndices]::visCtlGlue).FormulaU = "TRUE"
    $Shape.CellsSRC([VisSectionIndices]::visSectionControls, 0, [VisCellIndices]::visCtlTip).FormulaU = '"Reposition text"'
}

function Set-TextFormatting {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        $Shape
    )
    
    # Ensure character section exists
    if (-not $Shape.SectionExists([VisSectionIndices]::visSectionCharacter, $false)) {
        $Shape.AddSection([VisSectionIndices]::visSectionCharacter) | Out-Null
        $Shape.AddRow([VisSectionIndices]::visSectionCharacter, [VisRowIndices]::visRowLast, [VisRowTags]::visTagDefault) | Out-Null
    }
    
    # Set modern font and styling
    $Shape.CellsSRC([VisSectionIndices]::visSectionCharacter, 0, [VisCellIndices]::visCharacterFont).FormulaU = "FONT(`"$script:DefaultFontName`")"
    $Shape.CellsSRC([VisSectionIndices]::visSectionCharacter, 0, [VisCellIndices]::visCharacterSize).FormulaU = "`"$script:DefaultFontSize`""
    $Shape.CellsSRC([VisSectionIndices]::visSectionCharacter, 0, [VisCellIndices]::visCharacterColor).FormulaU = "RGB(50,50,50)"
}

function Set-TextTransformation {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        $Shape
    )
    
    # Improved text transformation with better positioning
    $Shape.CellsSRC([VisSectionIndices]::visSectionObject, [VisRowIndices]::visRowTextXForm, [VisCellIndices]::visXFormWidth).FormulaU = "MAX(TEXTWIDTH(TheText), 0.5 in)"
    $Shape.CellsSRC([VisSectionIndices]::visSectionObject, [VisRowIndices]::visRowTextXForm, [VisCellIndices]::visXFormHeight).FormulaU = "TEXTHEIGHT(TheText, TxtWidth)"
    $Shape.CellsSRC([VisSectionIndices]::visSectionObject, [VisRowIndices]::visRowTextXForm, [VisCellIndices]::visXFormAngle).FormulaU = "0 deg"
    $Shape.CellsSRC([VisSectionIndices]::visSectionObject, [VisRowIndices]::visRowTextXForm, [VisCellIndices]::visXFormPinX).FormulaU = "Controls.Row_1"
    $Shape.CellsSRC([VisSectionIndices]::visSectionObject, [VisRowIndices]::visRowTextXForm, [VisCellIndices]::visXFormPinY).FormulaU = "Controls.Row_1.Y"
    $Shape.CellsSRC([VisSectionIndices]::visSectionObject, [VisRowIndices]::visRowTextXForm, [VisCellIndices]::visXFormLocPinX).FormulaU = "TxtWidth*0.5"
    $Shape.CellsSRC([VisSectionIndices]::visSectionObject, [VisRowIndices]::visRowTextXForm, [VisCellIndices]::visXFormLocPinY).FormulaU = "TxtHeight*0.5"
}

function New-VisioStencil {
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [Parameter(ValueFromPipeline = $true, ValueFromPipelineByPropertyName = $true)]
        [ValidateScript({
            if (-not (Test-Path $_ -PathType Leaf)) {
                throw "File '$_' does not exist."
            }
            if ([System.IO.Path]::GetExtension($_) -ne '.svg') {
                throw "File '$_' is not an SVG file."
            }
            return $true
        })]
        [Alias("FullName")]
        [string[]]$SvgPath,

        [Parameter(Mandatory = $true)]
        [ValidateNotNullOrEmpty()]
        [string]$StencilPath,
        
        [ValidateSet("vssx", "vss")]
        [string]$StencilType = $script:DefaultStencilType,
        
        [switch]$Force
    )

    Begin {
        $visioApplication = $null
        $visioStencil = $null
        $importedNames = @{}
        $successCount = 0
        $failureCount = 0
        $allSvgFiles = @()
        
        # Check if output file already exists
        if ((Test-Path $StencilPath) -and -not $Force -and -not $PSCmdlet.ShouldProcess($StencilPath, "Overwrite existing stencil")) {
            throw "Stencil file '$StencilPath' already exists. Use -Force to overwrite."
        }
        
        try {
            Write-Host "Initializing Visio..." -ForegroundColor Green
            $visioApplication, $visioStencil = Initialize-VisioStencil -StencilType $StencilType
            Write-Verbose "Visio initialized successfully"
        }
        catch {
            Write-Error "Failed to initialize Visio: $_"
            return
        }
    }

    Process {
        $allSvgFiles += $SvgPath
    }
    
    End {
        if ($allSvgFiles.Count -eq 0) {
            Write-Warning "No SVG files provided for import."
            return
        }
        
        $totalFiles = $allSvgFiles.Count
        Write-Host "Processing $totalFiles SVG file$(if($totalFiles -gt 1){'s'})..." -ForegroundColor Green
        
        try {
            for ($i = 0; $i -lt $totalFiles; $i++) {
                $svgFile = [System.IO.FileInfo]$allSvgFiles[$i]
                
                if ($totalFiles -gt 1) {
                    $percentComplete = [math]::Round(($i / $totalFiles) * 100, 1)
                    Write-Progress -Id 1 -Activity "Creating Visio Stencil" -Status "Processing: $($svgFile.Name)" -PercentComplete $percentComplete
                }

                try {
                    if ($PSCmdlet.ShouldProcess($svgFile.FullName, "Import SVG")) {
                        $masterName = Import-SvgFile -SvgFile $svgFile -VisioMasters $visioStencil.Masters -ImportedNames $importedNames
                        $successCount++
                        Write-Host "  ✓ Imported: $($svgFile.Name) → $masterName" -ForegroundColor DarkGreen
                    }
                }
                catch {
                    $failureCount++
                    Write-Warning "  ✗ Failed to import: $($svgFile.Name) - $($_.Exception.Message)"
                }
            }
        }
        finally {
            if ($totalFiles -gt 1) { 
                Write-Progress -Id 1 -Activity "Creating Visio Stencil" -Completed 
            }
        }

        # Save the stencil
        try {
            if ($PSCmdlet.ShouldProcess($StencilPath, "Save stencil")) {
                $resolvedPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($StencilPath)
                
                # Ensure directory exists
                $parentDir = Split-Path $resolvedPath -Parent
                if ($parentDir -and -not (Test-Path $parentDir)) {
                    New-Item -Path $parentDir -ItemType Directory -Force | Out-Null
                }
                
                Write-Host "Saving stencil..." -ForegroundColor Green
                $visioStencil.SaveAs($resolvedPath) | Out-Null
                
                Write-Host "`nStencil creation completed!" -ForegroundColor Green
                Write-Host "  Location: $resolvedPath" -ForegroundColor Cyan
                Write-Host "  Successfully imported: $successCount shapes" -ForegroundColor Green
                if ($failureCount -gt 0) {
                    Write-Host "  Failed imports: $failureCount shapes" -ForegroundColor Yellow
                }
            }
        }
        catch {
            Write-Error "Failed to save stencil to '$StencilPath': $($_.Exception.Message)"
        }
        finally {
            # Cleanup
            Write-Verbose "Cleaning up Visio resources..."
            
            if ($visioStencil) {
                try { $visioStencil.Close() } catch { }
                Close-ComObject $visioStencil
            }
            
            if ($visioApplication) {
                try { $visioApplication.Quit() } catch { }
                Close-ComObject $visioApplication
            }

            # Force garbage collection
            [GC]::Collect()
            [GC]::WaitForPendingFinalizers()
            [GC]::Collect()
            
            Write-Verbose "Cleanup completed"
        }
    }
}

# Export the main function
Export-ModuleMember -Function New-VisioStencil
