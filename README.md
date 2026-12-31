# CertForge

<table>
  <tr>
    <td width="40%">
      <img src="icon.png" width="40%">
    </td>
    <td width="60%">
      <p>
        CertForge is a Windows desktop tool that generates personalized certificates in bulk using Excel data and PowerPoint templates.
      </p>
    </td>
  </tr>
</table>


## Features

- Bulk certificate generation
- Custom PowerPoint templates
- Automatic placeholder replacement
- Merit and participation certificate support
- Participation certificates sorted last
- PowerPoint and optional PDF output
- Simple graphical interface

<img src="application.png">

## Requirements

- Windows
- Microsoft Excel Desktop
- Microsoft PowerPoint Desktop

## How to Use

1. Download `CertForge.exe` from Releases.
2. Open the application.
3. Select an Excel workbook containing:
   - Gender
   - Name
   - Competition
   - Position
4. Select a PowerPoint template with these tags:
   - `[Gender]`
   - `[Name]`
   - `[Competition]`
   - `[Position]`
5. Choose an output folder.
6. Click **Generate Certificates**.

## Template Setup

- **One slide:** Used for all certificates.
- **Two slides:** Slide 1 for merit, slide 2 for participation.

The tool automatically identifies participation certificates when the Position column contains `Participation`.

## Output

- `All_Certificates.pptx`
- `All_Certificates.pdf` (optional)

## Notes

- Existing output files require confirmation before replacement.
- Original input files are not modified.
- Microsoft Excel and PowerPoint must be installed.
- The executable is not digitally signed.

## Version

v1.0.0
