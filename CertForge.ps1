#Requires -Version 5.1

<#
.SYNOPSIS
    CertForge

.DESCRIPTION
    Generates certificates from an Excel workbook and a
    PowerPoint template.

    Excel columns:
        Gender
        Name
        Competition
        Position

    PowerPoint placeholders:
        [Gender]
        [Name]
        [Competition]
        [Position]

    Template rules:
        1 slide:
            All certificates use slide 1.

        2 slides:
            Slide 1 = Merit certificates
            Slide 2 = Participation certificates

    Participation is detected from the Position column.

    Output:
        All_Certificates.pptx
        All_Certificates.pdf (optional)

.NOTES
    Version: 1.0.0
    Platform: Windows
    PowerShell: Windows PowerShell 5.1

    Requirements:
        Microsoft Excel Desktop
        Microsoft PowerPoint Desktop

    Designed for packaging with PS2EXE.
#>

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

[System.Windows.Forms.Application]::EnableVisualStyles()

# ============================================================
# APPLICATION CONFIGURATION
# ============================================================

$AppName = "CertForge"
$AppVersion = "1.0.0"

$BaseDirectory = if ($PSScriptRoot) {
    $PSScriptRoot
}
else {
    [System.AppDomain]::CurrentDomain.BaseDirectory
}

# ============================================================
# HELPER FUNCTIONS
# ============================================================

function Release-ComObject {

    param(
        $ComObject
    )

    if (
        $null -ne $ComObject -and
        [System.Runtime.InteropServices.Marshal]::IsComObject($ComObject)
    ) {
        [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject(
            $ComObject
        )
    }
}

function Set-ApplicationStatus {

    param(
        [string]$Message,
        [string]$Color = "Blue"
    )

    $StatusLabel.Text = $Message

    $StatusLabel.ForeColor = [System.Drawing.Color]::FromName(
        $Color
    )

    [System.Windows.Forms.Application]::DoEvents()
}

function Show-ApplicationError {

    param(
        [string]$Message
    )

    Set-ApplicationStatus "Error: $Message" "Red"

    [System.Windows.Forms.MessageBox]::Show(
        $Message,
        "CertForge - Error",
        [System.Windows.Forms.MessageBoxButtons]::OK,
        [System.Windows.Forms.MessageBoxIcon]::Error
    ) | Out-Null
}

# ============================================================
# EXISTING OUTPUT FILE HANDLING
# ============================================================

function Confirm-FileOverwrite {

    param(
        [string[]]$FilePaths
    )

    $ExistingFiles = @(
        $FilePaths | Where-Object {
            Test-Path -LiteralPath $_ -PathType Leaf
        }
    )

    if ($ExistingFiles.Count -eq 0) {
        return $true
    }

    $FileNames = (
        $ExistingFiles | ForEach-Object {
            [System.IO.Path]::GetFileName($_)
        }
    ) -join "`n"

    $Message = @"
The following output files already exist:

$FileNames

Do you want to replace them?

The existing files will be permanently overwritten.
"@

    $Result = [System.Windows.Forms.MessageBox]::Show(
        $Message,
        "Existing Certificate Files",
        [System.Windows.Forms.MessageBoxButtons]::YesNo,
        [System.Windows.Forms.MessageBoxIcon]::Warning,
        [System.Windows.Forms.MessageBoxDefaultButton]::Button2
    )

    return ($Result -eq [System.Windows.Forms.DialogResult]::Yes)
}

function Get-ExcelCellValue {

    param(
        $Worksheet,
        [int]$Row,
        [int]$Column
    )

    $Value = $Worksheet.Cells.Item(
        $Row,
        $Column
    ).Value2

    if ($null -eq $Value) {
        return ""
    }

    return ([string]$Value).Trim()
}

function Test-Participation {

    param(
        [string]$Position
    )

    return (
        $Position -match "participation"
    )
}

# ============================================================
# POWERPOINT PLACEHOLDER REPLACEMENT
# ============================================================

function Replace-CertificatePlaceholders {

    param(
        $Shapes,
        $Record
    )

    $Replacements = [ordered]@{
        "Gender"      = [string]$Record.Gender
        "Name"        = [string]$Record.Name
        "Competition" = [string]$Record.Competition
        "Position"    = [string]$Record.Position
    }

    foreach ($Shape in $Shapes) {

        # ----------------------------------------------------
        # HANDLE GROUPED SHAPES
        # ----------------------------------------------------

        if ($Shape.Type -eq 6) {

            Replace-CertificatePlaceholders `
                -Shapes $Shape.GroupItems `
                -Record $Record

            continue
        }

        # ----------------------------------------------------
        # IGNORE SHAPES WITHOUT TEXT
        # ----------------------------------------------------

        if (-not $Shape.HasTextFrame) {
            continue
        }

        if (-not $Shape.TextFrame.HasText) {
            continue
        }

        $TextRange = $Shape.TextFrame.TextRange

        # ----------------------------------------------------
        # REPLACE EACH PLACEHOLDER
        # ----------------------------------------------------

        foreach ($Key in $Replacements.Keys) {

            $Placeholder = "[$Key]"
            $Replacement = $Replacements[$Key]

            $SearchStart = 0

            while ($true) {

                # PowerPoint TextRange.Replace:
                # FindWhat, ReplaceWhat, After, MatchCase, WholeWords
                $FoundRange = $TextRange.Replace(
                    $Placeholder,
                    $Replacement,
                    $SearchStart,
                    0,
                    0
                )

                if ($null -eq $FoundRange) {
                    break
                }

                # Continue searching after the replacement.
                $SearchStart = $FoundRange.Start +
                               $FoundRange.Length - 1

                if ($SearchStart -ge $TextRange.Length) {
                    break
                }
            }
        }
    }
}

# ============================================================
# PDF EXPORT
# ============================================================

function Export-CertificatePDF {

    param(
        [string]$PowerPointPath,
        [string]$PDFPath
    )

    $PowerPoint = $null
    $Presentation = $null

    try {

        $PowerPoint = New-Object -ComObject PowerPoint.Application

        $Presentation = $PowerPoint.Presentations.Open(
            $PowerPointPath,
            -1,
            0,
            0
        )

        # PowerPoint PDF format = 32
        $Presentation.SaveAs(
            $PDFPath,
            32
        )
    }
    finally {

        if ($null -ne $Presentation) {

            try {
                $Presentation.Close()
            }
            catch {}

            Release-ComObject $Presentation
        }

        if ($null -ne $PowerPoint) {

            try {
                $PowerPoint.Quit()
            }
            catch {}

            Release-ComObject $PowerPoint
        }

        [GC]::Collect()
        [GC]::WaitForPendingFinalizers()
    }
}

# ============================================================
# MAIN APPLICATION WINDOW
# ============================================================

$Form = New-Object System.Windows.Forms.Form

$Form.Text = "$AppName - v$AppVersion"

$Form.Size = New-Object System.Drawing.Size(
    660,
    660
)

$Form.StartPosition = "CenterScreen"

$Form.FormBorderStyle = "FixedDialog"

$Form.MaximizeBox = $false

$Form.Font = New-Object System.Drawing.Font(
    "Segoe UI",
    9
)

# ============================================================
# INSTRUCTIONS PANEL - SCROLLABLE
# ============================================================

$InstructionsGroup = New-Object System.Windows.Forms.GroupBox

$InstructionsGroup.Text = "Instructions"

$InstructionsGroup.Location = New-Object System.Drawing.Point(
    20,
    15
)

$InstructionsGroup.Size = New-Object System.Drawing.Size(
    600,
    175
)

$Form.Controls.Add($InstructionsGroup)

# Scrollable container
$InstructionsPanel = New-Object System.Windows.Forms.Panel

$InstructionsPanel.Location = New-Object System.Drawing.Point(
    10,
    20
)

$InstructionsPanel.Size = New-Object System.Drawing.Size(
    580,
    145
)

$InstructionsPanel.AutoScroll = $true

$InstructionsGroup.Controls.Add($InstructionsPanel)

# Instructions text
$InstructionsLabel = New-Object System.Windows.Forms.Label

$InstructionsLabel.Location = New-Object System.Drawing.Point(
    5,
    5
)

$InstructionsLabel.AutoSize = $true

$InstructionsLabel.MaximumSize = New-Object System.Drawing.Size(
    540,
    0
)

$InstructionsLabel.Text = @"
1. Excel workbook columns:
   Gender, Name, Competition, Position

2. PowerPoint placeholders:
   [Gender], [Name], [Competition], [Position]

3. PowerPoint template:
   One slide = All certificates
   Two slides = Merit first, Participation second

4. Certificate sorting:
   Merit certificates are generated first.
   Participation certificates are placed at the end.

5. Participation detection:
   Any Position containing "Participation" is treated
   as a participation certificate.

6. Output files:
   All_Certificates.pptx
   All_Certificates.pdf (optional)

7. Requirements:
   Windows PowerShell 5.1
   Microsoft Excel Desktop
   Microsoft PowerPoint Desktop
"@

$InstructionsPanel.Controls.Add($InstructionsLabel)

# ============================================================
# EXCEL FILE SELECTION
# ============================================================

$ExcelLabel = New-Object System.Windows.Forms.Label

$ExcelLabel.Text = "Excel Data File"

$ExcelLabel.Location = New-Object System.Drawing.Point(
    20,
    205
)

$ExcelLabel.Size = New-Object System.Drawing.Size(
    400,
    20
)

$Form.Controls.Add($ExcelLabel)

$ExcelTextBox = New-Object System.Windows.Forms.TextBox

$ExcelTextBox.Location = New-Object System.Drawing.Point(
    20,
    230
)

$ExcelTextBox.Size = New-Object System.Drawing.Size(
    490,
    25
)

$ExcelTextBox.Text = Join-Path $BaseDirectory "names.xlsx"

$Form.Controls.Add($ExcelTextBox)

$BrowseExcelButton = New-Object System.Windows.Forms.Button

$BrowseExcelButton.Text = "Browse"

$BrowseExcelButton.Location = New-Object System.Drawing.Point(
    520,
    229
)

$BrowseExcelButton.Size = New-Object System.Drawing.Size(
    100,
    27
)

$Form.Controls.Add($BrowseExcelButton)

$BrowseExcelButton.Add_Click({

    $Dialog = New-Object System.Windows.Forms.OpenFileDialog

    $Dialog.Filter = "Excel Files (*.xlsx;*.xls)|*.xlsx;*.xls"

    if (
        $Dialog.ShowDialog() -eq
        [System.Windows.Forms.DialogResult]::OK
    ) {
        $ExcelTextBox.Text = $Dialog.FileName
    }

    $Dialog.Dispose()
})

# ============================================================
# POWERPOINT TEMPLATE SELECTION
# ============================================================

$TemplateLabel = New-Object System.Windows.Forms.Label

$TemplateLabel.Text = "PowerPoint Certificate Template"

$TemplateLabel.Location = New-Object System.Drawing.Point(
    20,
    275
)

$TemplateLabel.Size = New-Object System.Drawing.Size(
    400,
    20
)

$Form.Controls.Add($TemplateLabel)

$TemplateTextBox = New-Object System.Windows.Forms.TextBox

$TemplateTextBox.Location = New-Object System.Drawing.Point(
    20,
    300
)

$TemplateTextBox.Size = New-Object System.Drawing.Size(
    490,
    25
)

$TemplateTextBox.Text = Join-Path $BaseDirectory "CertificateTemplate.pptx"

$Form.Controls.Add($TemplateTextBox)

$BrowseTemplateButton = New-Object System.Windows.Forms.Button

$BrowseTemplateButton.Text = "Browse"

$BrowseTemplateButton.Location = New-Object System.Drawing.Point(
    520,
    299
)

$BrowseTemplateButton.Size = New-Object System.Drawing.Size(
    100,
    27
)

$Form.Controls.Add($BrowseTemplateButton)

$BrowseTemplateButton.Add_Click({

    $Dialog = New-Object System.Windows.Forms.OpenFileDialog

    $Dialog.Filter = "PowerPoint Files (*.pptx)|*.pptx"

    if (
        $Dialog.ShowDialog() -eq
        [System.Windows.Forms.DialogResult]::OK
    ) {
        $TemplateTextBox.Text = $Dialog.FileName
    }

    $Dialog.Dispose()
})

# ============================================================
# OUTPUT FOLDER SELECTION
# ============================================================

$OutputLabel = New-Object System.Windows.Forms.Label

$OutputLabel.Text = "Output Folder"

$OutputLabel.Location = New-Object System.Drawing.Point(
    20,
    345
)

$OutputLabel.Size = New-Object System.Drawing.Size(
    400,
    20
)

$Form.Controls.Add($OutputLabel)

$OutputTextBox = New-Object System.Windows.Forms.TextBox

$OutputTextBox.Location = New-Object System.Drawing.Point(
    20,
    370
)

$OutputTextBox.Size = New-Object System.Drawing.Size(
    490,
    25
)

$OutputTextBox.Text = $BaseDirectory

$Form.Controls.Add($OutputTextBox)

$BrowseOutputButton = New-Object System.Windows.Forms.Button

$BrowseOutputButton.Text = "Browse"

$BrowseOutputButton.Location = New-Object System.Drawing.Point(
    520,
    369
)

$BrowseOutputButton.Size = New-Object System.Drawing.Size(
    100,
    27
)

$Form.Controls.Add($BrowseOutputButton)

$BrowseOutputButton.Add_Click({

    $Dialog = New-Object System.Windows.Forms.FolderBrowserDialog

    if (
        $Dialog.ShowDialog() -eq
        [System.Windows.Forms.DialogResult]::OK
    ) {
        $OutputTextBox.Text = $Dialog.SelectedPath
    }

    $Dialog.Dispose()
})

# ============================================================
# PDF EXPORT OPTION
# ============================================================

$PDFCheckBox = New-Object System.Windows.Forms.CheckBox

$PDFCheckBox.Text = "Also generate PDF"

$PDFCheckBox.Location = New-Object System.Drawing.Point(
    20,
    415
)

$PDFCheckBox.Size = New-Object System.Drawing.Size(
    250,
    25
)

$PDFCheckBox.Checked = $false

$Form.Controls.Add($PDFCheckBox)

# ============================================================
# PROGRESS BAR
# ============================================================

$ProgressBar = New-Object System.Windows.Forms.ProgressBar

$ProgressBar.Location = New-Object System.Drawing.Point(
    20,
    455
)

$ProgressBar.Size = New-Object System.Drawing.Size(
    600,
    23
)

$ProgressBar.Minimum = 0
$ProgressBar.Maximum = 100
$ProgressBar.Value = 0

$Form.Controls.Add($ProgressBar)

# ============================================================
# STATUS LABEL
# ============================================================

$StatusLabel = New-Object System.Windows.Forms.Label

$StatusLabel.Text = "Status: Ready"

$StatusLabel.Location = New-Object System.Drawing.Point(
    20,
    490
)

$StatusLabel.Size = New-Object System.Drawing.Size(
    600,
    35
)

$StatusLabel.ForeColor = [System.Drawing.Color]::Blue

$Form.Controls.Add($StatusLabel)

# ============================================================
# GENERATE BUTTON
# ============================================================

$GenerateButton = New-Object System.Windows.Forms.Button

$GenerateButton.Text = "Generate Certificates"

$GenerateButton.Location = New-Object System.Drawing.Point(
    20,
    540
)

$GenerateButton.Size = New-Object System.Drawing.Size(
    290,
    45
)

$GenerateButton.BackColor = [System.Drawing.Color]::LightGray

$Form.Controls.Add($GenerateButton)

# ============================================================
# PDF CONVERSION BUTTON
# ============================================================

$ConvertPDFButton = New-Object System.Windows.Forms.Button

$ConvertPDFButton.Text = "Convert Existing PPTX to PDF"

$ConvertPDFButton.Location = New-Object System.Drawing.Point(
    330,
    540
)

$ConvertPDFButton.Size = New-Object System.Drawing.Size(
    290,
    45
)

$ConvertPDFButton.BackColor = [System.Drawing.Color]::LightGray

$Form.Controls.Add($ConvertPDFButton)

# ============================================================
# GENERATE CERTIFICATES
# ============================================================

$GenerateButton.Add_Click({

    $GenerateButton.Enabled = $false
    $ConvertPDFButton.Enabled = $false

    $ProgressBar.Value = 0

    $Excel = $null
    $Workbook = $null
    $Worksheet = $null
    $UsedRange = $null

    $PowerPoint = $null
    $Presentation = $null

    try {

        # ----------------------------------------------------
        # VALIDATE PATHS
        # ----------------------------------------------------

        $ExcelPath = $ExcelTextBox.Text.Trim().Trim('"')
        $TemplatePath = $TemplateTextBox.Text.Trim().Trim('"')
        $OutputFolder = $OutputTextBox.Text.Trim().Trim('"')

        if (-not (Test-Path -LiteralPath $ExcelPath -PathType Leaf)) {
            throw "Excel file not found."
        }

        if (-not (Test-Path -LiteralPath $TemplatePath -PathType Leaf)) {
            throw "PowerPoint template not found."
        }

        if (-not (Test-Path -LiteralPath $OutputFolder -PathType Container)) {
            throw "Output folder does not exist."
        }

        $OutputPPTX = Join-Path $OutputFolder "All_Certificates.pptx"
        $OutputPDF = Join-Path $OutputFolder "All_Certificates.pdf"

        # ----------------------------------------------------
        # HANDLE EXISTING OUTPUT FILES
        # ----------------------------------------------------

        $FilesToCheck = @($OutputPPTX)

        if ($PDFCheckBox.Checked) {
            $FilesToCheck += $OutputPDF
        }

        if (-not (Confirm-FileOverwrite -FilePaths $FilesToCheck)) {
            Set-ApplicationStatus "Operation cancelled."
            return
        }

        foreach ($FilePath in $FilesToCheck) {

            if (Test-Path -LiteralPath $FilePath) {
                Remove-Item -LiteralPath $FilePath -Force -ErrorAction Stop
            }
        }

        # ----------------------------------------------------
        # OPEN EXCEL
        # ----------------------------------------------------

        Set-ApplicationStatus "Reading Excel workbook..."

        $Excel = New-Object -ComObject Excel.Application

        $Excel.Visible = $false
        $Excel.DisplayAlerts = $false

        $Workbook = $Excel.Workbooks.Open(
            $ExcelPath,
            0,
            $true
        )

        $Worksheet = $Workbook.Worksheets.Item(1)

        $UsedRange = $Worksheet.UsedRange

        # ----------------------------------------------------
        # IDENTIFY COLUMNS
        # ----------------------------------------------------

        $Columns = @{}

        for (
            $Column = 1;
            $Column -le $UsedRange.Columns.Count;
            $Column++
        ) {

            $Header = Get-ExcelCellValue `
                -Worksheet $Worksheet `
                -Row 1 `
                -Column $Column

            $Header = $Header.ToLowerInvariant()

            if (
                $Header -in @(
                    "gender",
                    "name",
                    "competition",
                    "position"
                )
            ) {

                if ($Columns.ContainsKey($Header)) {
                    throw "Duplicate Excel column: $Header"
                }

                $Columns[$Header] = $Column
            }
        }

        $RequiredColumns = @(
            "gender",
            "name",
            "competition",
            "position"
        )

        foreach ($RequiredColumn in $RequiredColumns) {

            if (-not $Columns.ContainsKey($RequiredColumn)) {
                throw "Missing Excel column: $RequiredColumn"
            }
        }

        # ----------------------------------------------------
        # READ RECORDS
        # ----------------------------------------------------

        $Records = New-Object System.Collections.Generic.List[object]

        for (
            $Row = 2;
            $Row -le $UsedRange.Rows.Count;
            $Row++
        ) {

            $Name = Get-ExcelCellValue `
                $Worksheet `
                $Row `
                $Columns["name"]

            if ([string]::IsNullOrWhiteSpace($Name)) {
                continue
            }

            $Gender = Get-ExcelCellValue `
                $Worksheet `
                $Row `
                $Columns["gender"]

            $Competition = Get-ExcelCellValue `
                $Worksheet `
                $Row `
                $Columns["competition"]

            $Position = Get-ExcelCellValue `
                $Worksheet `
                $Row `
                $Columns["position"]

            $IsParticipation = Test-Participation $Position

            $Records.Add(
                [PSCustomObject]@{
                    Gender          = $Gender
                    Name            = $Name
                    Competition     = $Competition
                    Position        = $Position
                    IsParticipation = $IsParticipation
                }
            )
        }

        if ($Records.Count -eq 0) {
            throw "No participant records found."
        }

        # ----------------------------------------------------
        # CLOSE EXCEL
        # ----------------------------------------------------

        $Workbook.Close($false)

        Release-ComObject $UsedRange
        Release-ComObject $Worksheet
        Release-ComObject $Workbook

        $UsedRange = $null
        $Worksheet = $null
        $Workbook = $null

        $Excel.Quit()

        Release-ComObject $Excel
        $Excel = $null

        # ----------------------------------------------------
        # SORT RECORDS
        # ----------------------------------------------------

        $MeritRecords = @(
            $Records | Where-Object {
                -not $_.IsParticipation
            }
        )

        $ParticipationRecords = @(
            $Records | Where-Object {
                $_.IsParticipation
            }
        )

        $SortedRecords = @(
            $MeritRecords
        ) + @(
            $ParticipationRecords
        )

        # ----------------------------------------------------
        # OPEN POWERPOINT
        # ----------------------------------------------------

        Set-ApplicationStatus "Opening PowerPoint template..."

        $PowerPoint = New-Object -ComObject PowerPoint.Application

        $Presentation = $PowerPoint.Presentations.Open(
            $TemplatePath,
            -1,
            0,
            0
        )

        $TemplateSlideCount = $Presentation.Slides.Count

        if (
            $TemplateSlideCount -lt 1 -or
            $TemplateSlideCount -gt 2
        ) {
            throw "PowerPoint template must contain one or two slides."
        }

        # ----------------------------------------------------
        # GENERATE CERTIFICATES
        # ----------------------------------------------------

        $TotalRecords = $SortedRecords.Count

        $ProgressBar.Maximum = $TotalRecords

        $CurrentRecord = 0

        foreach ($Record in $SortedRecords) {

            $CurrentRecord++

            Set-ApplicationStatus (
                "Generating certificate " +
                "$CurrentRecord of $TotalRecords..."
            )

            # Select template slide.
            $TemplateSlideIndex = 1

            if (
                $Record.IsParticipation -and
                $TemplateSlideCount -eq 2
            ) {
                $TemplateSlideIndex = 2
            }

            # Duplicate template.
            $DuplicatedSlides = $Presentation.Slides.Item(
                $TemplateSlideIndex
            ).Duplicate()

            $NewSlide = $DuplicatedSlides.Item(1)

            # Move generated certificate to the end.
            $NewSlide.MoveTo(
                $Presentation.Slides.Count
            )

            # Replace editable text placeholders.
            Replace-CertificatePlaceholders `
                -Shapes $NewSlide.Shapes `
                -Record $Record

            Release-ComObject $NewSlide
            Release-ComObject $DuplicatedSlides

            $ProgressBar.Value = $CurrentRecord
        }

        # ----------------------------------------------------
        # REMOVE ORIGINAL TEMPLATE SLIDES
        # ----------------------------------------------------

        for (
            $Index = 0;
            $Index -lt $TemplateSlideCount;
            $Index++
        ) {
            $Presentation.Slides.Item(1).Delete()
        }

        # ----------------------------------------------------
        # SAVE POWERPOINT
        # ----------------------------------------------------

        Set-ApplicationStatus "Saving PowerPoint presentation..."

        # 24 = PPTX format
        $Presentation.SaveAs(
            $OutputPPTX,
            24
        )

        # ----------------------------------------------------
        # OPTIONAL PDF EXPORT
        # ----------------------------------------------------

        if ($PDFCheckBox.Checked) {

            Set-ApplicationStatus "Exporting PDF..."

            # 32 = PDF format
            $Presentation.SaveAs(
                $OutputPDF,
                32
            )
        }

        # ----------------------------------------------------
        # SUCCESS
        # ----------------------------------------------------

        Set-ApplicationStatus `
            "Successfully generated $TotalRecords certificates." `
            "ForestGreen"

        $SuccessMessage = @"
Certificates generated successfully!

Total certificates: $TotalRecords
Merit certificates: $($MeritRecords.Count)
Participation certificates: $($ParticipationRecords.Count)

Output folder:
$OutputFolder
"@

        [System.Windows.Forms.MessageBox]::Show(
            $SuccessMessage,
            "CertForge",
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Information
        ) | Out-Null

    }
    catch {

        Show-ApplicationError $_.Exception.Message
    }
    finally {

        # ----------------------------------------------------
        # CLEAN UP EXCEL
        # ----------------------------------------------------

        if ($null -ne $Workbook) {

            try {
                $Workbook.Close($false)
            }
            catch {}

            Release-ComObject $Workbook
        }

        Release-ComObject $UsedRange
        Release-ComObject $Worksheet

        if ($null -ne $Excel) {

            try {
                $Excel.Quit()
            }
            catch {}

            Release-ComObject $Excel
        }

        # ----------------------------------------------------
        # CLEAN UP POWERPOINT
        # ----------------------------------------------------

        if ($null -ne $Presentation) {

            try {
                $Presentation.Close()
            }
            catch {}

            Release-ComObject $Presentation
        }

        if ($null -ne $PowerPoint) {

            try {
                $PowerPoint.Quit()
            }
            catch {}

            Release-ComObject $PowerPoint
        }

        $GenerateButton.Enabled = $true
        $ConvertPDFButton.Enabled = $true

        [GC]::Collect()
        [GC]::WaitForPendingFinalizers()
    }
})

# ============================================================
# CONVERT EXISTING PPTX TO PDF
# ============================================================

$ConvertPDFButton.Add_Click({

    $GenerateButton.Enabled = $false
    $ConvertPDFButton.Enabled = $false

    try {

        $OutputFolder = $OutputTextBox.Text.Trim().Trim('"')

        if (-not (Test-Path -LiteralPath $OutputFolder -PathType Container)) {
            throw "Output folder does not exist."
        }

        $OutputPPTX = Join-Path $OutputFolder "All_Certificates.pptx"
        $OutputPDF = Join-Path $OutputFolder "All_Certificates.pdf"

        if (-not (Test-Path -LiteralPath $OutputPPTX -PathType Leaf)) {
            throw "All_Certificates.pptx not found. Generate certificates first."
        }

        # ----------------------------------------------------
        # HANDLE EXISTING PDF
        # ----------------------------------------------------

        if (Test-Path -LiteralPath $OutputPDF) {

            if (-not (Confirm-FileOverwrite -FilePaths @($OutputPDF))) {
                Set-ApplicationStatus "PDF conversion cancelled."
                return
            }

            Remove-Item -LiteralPath $OutputPDF -Force -ErrorAction Stop
        }

        Set-ApplicationStatus "Converting PowerPoint to PDF..."

        Export-CertificatePDF `
            -PowerPointPath $OutputPPTX `
            -PDFPath $OutputPDF

        Set-ApplicationStatus "PDF generated successfully." "ForestGreen"

        [System.Windows.Forms.MessageBox]::Show(
            "PDF generated successfully.`n`n$OutputPDF",
            "CertForge",
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Information
        ) | Out-Null

    }
    catch {

        Show-ApplicationError $_.Exception.Message
    }
    finally {

        $GenerateButton.Enabled = $true
        $ConvertPDFButton.Enabled = $true
    }
})

# ============================================================
# START APPLICATION
# ============================================================

[void]$Form.ShowDialog()

$Form.Dispose()