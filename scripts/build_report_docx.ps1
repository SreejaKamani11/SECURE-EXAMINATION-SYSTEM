$ErrorActionPreference = "Stop"

$workspace = "f:\PROJECT\secure-exam-system"
$templateDir = Join-Path $workspace "tmp_docx"
$buildDir = Join-Path $workspace "tmp_docx_fixed"
$zipPath = Join-Path $workspace "mpRepor_fixed.zip"
$outPath = Join-Path $workspace "mpRepor_fixed.docx"

if (Test-Path $buildDir) {
    Remove-Item -Recurse -Force $buildDir
}
Copy-Item -Recurse -Force $templateDir $buildDir

$mediaDir = Join-Path $buildDir "word\media"
Copy-Item -LiteralPath (Join-Path $workspace "report_assets\rendered\login_snapshot.png") (Join-Path $mediaDir "image6.png") -Force
Copy-Item -LiteralPath (Join-Path $workspace "report_assets\rendered\instructions_snapshot.png") (Join-Path $mediaDir "image7.png") -Force
Copy-Item -LiteralPath (Join-Path $workspace "report_assets\rendered\exam_snapshot.png") (Join-Path $mediaDir "image8.png") -Force
Copy-Item -LiteralPath (Join-Path $workspace "report_assets\rendered\result_snapshot.png") (Join-Path $mediaDir "image9.png") -Force

function XmlEscape([string]$text) {
    [System.Security.SecurityElement]::Escape($text)
}

function ParagraphXml {
    param(
        [string]$Text = "",
        [string]$Style = "",
        [string]$Align = "",
        [int]$FontSize = 24,
        [switch]$Bold,
        [switch]$Italic,
        [switch]$PageBreakBefore,
        [switch]$KeepNext
    )

    $pPr = @()
    if ($Style) { $pPr += "<w:pStyle w:val=""$Style""/>" }
    if ($Align) { $pPr += "<w:jc w:val=""$Align""/>" }
    if ($PageBreakBefore) { $pPr += "<w:pageBreakBefore/>" }
    if ($KeepNext) { $pPr += "<w:keepNext/>" }
    $pPrXml = if ($pPr.Count) { "<w:pPr>$($pPr -join '')</w:pPr>" } else { "" }

    if ($Text -eq "") {
        return "<w:p>$pPrXml<w:r><w:rPr><w:sz w:val=""$FontSize""/><w:szCs w:val=""$FontSize""/></w:rPr><w:t xml:space=""preserve""> </w:t></w:r></w:p>"
    }

    $rPr = @("<w:rFonts w:ascii=""Times New Roman"" w:hAnsi=""Times New Roman"" w:cs=""Times New Roman""/>", "<w:sz w:val=""$FontSize""/>", "<w:szCs w:val=""$FontSize""/>")
    if ($Bold) { $rPr += "<w:b/><w:bCs/>" }
    if ($Italic) { $rPr += "<w:i/><w:iCs/>" }
    $escaped = XmlEscape $Text
    return "<w:p>$pPrXml<w:r><w:rPr>$($rPr -join '')</w:rPr><w:t xml:space=""preserve"">$escaped</w:t></w:r></w:p>"
}

function PageBreakXml {
    return "<w:p><w:r><w:br w:type=""page""/></w:r></w:p>"
}

function ImageParagraphXml {
    param(
        [string]$RelId,
        [string]$Name,
        [int]$DocPrId,
        [long]$Cx,
        [long]$Cy
    )

    return @"
<w:p>
  <w:pPr><w:jc w:val="center"/></w:pPr>
  <w:r>
    <w:rPr><w:noProof/></w:rPr>
    <w:drawing>
      <wp:inline distT="0" distB="0" distL="0" distR="0">
        <wp:extent cx="$Cx" cy="$Cy"/>
        <wp:docPr id="$DocPrId" name="$Name"/>
        <wp:cNvGraphicFramePr>
          <a:graphicFrameLocks noChangeAspect="1"/>
        </wp:cNvGraphicFramePr>
        <a:graphic>
          <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
            <pic:pic>
              <pic:nvPicPr>
                <pic:cNvPr id="0" name="$Name"/>
                <pic:cNvPicPr/>
              </pic:nvPicPr>
              <pic:blipFill>
                <a:blip r:embed="$RelId"/>
                <a:stretch><a:fillRect/></a:stretch>
              </pic:blipFill>
              <pic:spPr>
                <a:xfrm>
                  <a:off x="0" y="0"/>
                  <a:ext cx="$Cx" cy="$Cy"/>
                </a:xfrm>
                <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
              </pic:spPr>
            </pic:pic>
          </a:graphicData>
        </a:graphic>
      </wp:inline>
    </w:drawing>
  </w:r>
</w:p>
"@
}

function TableXml {
    param(
        [string[]]$Headers,
        [object[][]]$Rows,
        [int[]]$Widths
    )

    $tbl = @()
    $tbl += '<w:tbl>'
    $tbl += '<w:tblPr><w:tblStyle w:val="TableGrid"/><w:tblW w:w="0" w:type="auto"/><w:tblBorders><w:top w:val="single" w:sz="8" w:space="0" w:color="000000"/><w:left w:val="single" w:sz="8" w:space="0" w:color="000000"/><w:bottom w:val="single" w:sz="8" w:space="0" w:color="000000"/><w:right w:val="single" w:sz="8" w:space="0" w:color="000000"/><w:insideH w:val="single" w:sz="6" w:space="0" w:color="000000"/><w:insideV w:val="single" w:sz="6" w:space="0" w:color="000000"/></w:tblBorders></w:tblPr>'
    if ($Widths) {
        $tbl += '<w:tblGrid>'
        foreach ($w in $Widths) {
            $tbl += "<w:gridCol w:w=""$w""/>"
        }
        $tbl += '</w:tblGrid>'
    }

    $allRows = @(@($Headers)) + $Rows
    for ($r = 0; $r -lt $allRows.Count; $r++) {
        $tbl += '<w:tr>'
        foreach ($cell in $allRows[$r]) {
            $text = XmlEscape ([string]$cell)
            $bold = if ($r -eq 0) { '<w:b/><w:bCs/>' } else { '' }
            $tbl += "<w:tc><w:tcPr><w:tcW w:w=""0"" w:type=""auto""/></w:tcPr><w:p><w:r><w:rPr><w:rFonts w:ascii=""Times New Roman"" w:hAnsi=""Times New Roman"" w:cs=""Times New Roman""/>$bold<w:sz w:val=""22""/><w:szCs w:val=""22""/></w:rPr><w:t xml:space=""preserve"">$text</w:t></w:r></w:p></w:tc>"
        }
        $tbl += '</w:tr>'
    }
    $tbl += '</w:tbl>'
    return ($tbl -join "")
}

$parts = New-Object System.Collections.Generic.List[string]

$parts.Add((ParagraphXml -Text "PROJECT REPORT" -Align center -FontSize 30 -Bold))
$parts.Add((ParagraphXml -Text "Secure Exam Monitoring System" -Align center -FontSize 34 -Bold))
$parts.Add((ParagraphXml -Text "with Automated Proctoring" -Align center -FontSize 28 -Bold))
$parts.Add((ParagraphXml -Text "Submitted in partial fulfillment of the requirements for Mini Project (22ITC07)" -Align center -FontSize 22))
$parts.Add((ParagraphXml -Text "Department of Information Technology" -Align center -FontSize 24 -Bold))
$parts.Add((ParagraphXml -Text "Chaitanya Bharathi Institute of Technology (A)" -Align center -FontSize 24 -Bold))
$parts.Add((ParagraphXml -Text "Academic Year 2025-26" -Align center -FontSize 22))
$parts.Add((ParagraphXml -Text "" -FontSize 12))
$parts.Add((ImageParagraphXml -RelId "rId8" -Name "Institute Logo" -DocPrId 101 -Cx 1800000 -Cy 2200000))
$parts.Add((ParagraphXml -Text "" -FontSize 12))
$parts.Add((ParagraphXml -Text "Submitted by: Sreeja Kamani (160124737307)" -Align center -FontSize 22 -Bold))
$parts.Add((ParagraphXml -Text "Guide: Dr. R. M Krishna Sureddi, Associate Professor, Department of IT" -Align center -FontSize 20))
$parts.Add((PageBreakXml))

$parts.Add((ParagraphXml -Text "CERTIFICATE" -Style Heading1 -Align center -FontSize 28 -Bold))
$parts.Add((ParagraphXml -Text "This is to certify that the mini project report entitled ""Secure Exam Monitoring System with Automated Proctoring"" is the bonafide work carried out by Sreeja Kamani (160124737307) under my supervision in partial fulfillment of the academic requirements for the Mini Project course in the Department of Information Technology during the academic year 2025-26." -FontSize 22))
$parts.Add((ParagraphXml -Text "" -FontSize 12))
$parts.Add((ParagraphXml -Text "Project Guide: Dr. R. M Krishna Sureddi" -FontSize 22))
$parts.Add((ParagraphXml -Text "Head of Department: Dr. M. Venu Gopalachari" -FontSize 22))
$parts.Add((PageBreakXml))

$parts.Add((ParagraphXml -Text "DECLARATION" -Style Heading1 -Align center -FontSize 28 -Bold))
$parts.Add((ParagraphXml -Text "I hereby declare that this report titled ""Secure Exam Monitoring System with Automated Proctoring"" is my original work carried out under the guidance of Dr. R. M Krishna Sureddi. The work presented here has not been submitted to any other university or institution for the award of any degree or diploma." -FontSize 22))
$parts.Add((ParagraphXml -Text "" -FontSize 12))
$parts.Add((ParagraphXml -Text "Sreeja Kamani" -FontSize 22 -Bold))
$parts.Add((ParagraphXml -Text "Roll No: 160124737307" -FontSize 22))
$parts.Add((ParagraphXml -Text "Date: 28 April 2026" -FontSize 22))
$parts.Add((PageBreakXml))

$parts.Add((ParagraphXml -Text "ACKNOWLEDGEMENTS" -Style Heading1 -Align center -FontSize 28 -Bold))
$parts.Add((ParagraphXml -Text "I express my sincere gratitude to Dr. R. M Krishna Sureddi for continuous guidance, encouragement, and constructive feedback throughout the project. I also thank Dr. M. Venu Gopalachari, the faculty members of the Department of Information Technology, and the management of CBIT for providing the environment and facilities required to complete this work. I am grateful to my parents and friends for their support during the development and documentation of this project." -FontSize 22))
$parts.Add((PageBreakXml))

$parts.Add((ParagraphXml -Text "ABSTRACT" -Style Heading1 -Align center -FontSize 28 -Bold))
$parts.Add((ParagraphXml -Text "Secure online examinations require more than a questionnaire and a timer. They must also discourage malpractice and maintain exam integrity in remote or semi-controlled environments. This project presents a web-based secure exam system that combines login validation, instruction acknowledgement, fullscreen enforcement, tab switching detection, location verification, camera access checks, network monitoring, and automatic submission after repeated violations." -FontSize 22))
$parts.Add((ParagraphXml -Text "The prototype is implemented using Flask, HTML, CSS, and JavaScript. The application guides the student from login to instructions, then into a monitored exam interface where warnings are recorded in real time. The result is a compact but practical mini project that demonstrates how browser-based proctoring can improve fairness and accountability in online assessments." -FontSize 22))
$parts.Add((PageBreakXml))

$parts.Add((ParagraphXml -Text "TABLE OF CONTENTS" -Style Heading1 -Align center -FontSize 28 -Bold))
$tocRows = @(
    @("Certificate", "ii"),
    @("Declaration", "iii"),
    @("Acknowledgements", "iv"),
    @("Abstract", "v"),
    @("Table of Contents", "vi"),
    @("List of Figures", "vii"),
    @("List of Tables", "viii"),
    @("List of Abbreviations", "ix"),
    @("Chapter 1: Introduction", "1"),
    @("Chapter 2: Requirements Specification", "4"),
    @("Chapter 3: Design and Methodology", "8"),
    @("Chapter 4: Implementation and Execution Screens", "12"),
    @("Chapter 5: Testing and Results", "18"),
    @("Chapter 6: Conclusion and Future Scope", "22"),
    @("Bibliography", "24")
)
$parts.Add((TableXml -Headers @("Section", "Page No.") -Rows $tocRows -Widths @(7000, 1800)))
$parts.Add((PageBreakXml))

$parts.Add((ParagraphXml -Text "LIST OF FIGURES" -Style Heading1 -Align center -FontSize 28 -Bold))
$figureRows = @(
    @("Fig. 3.1", "System architecture of the secure exam monitoring system", "9"),
    @("Fig. 3.2", "System workflow diagram", "10"),
    @("Fig. 4.1", "Login page execution screen", "14"),
    @("Fig. 4.2", "Instructions page execution screen", "15"),
    @("Fig. 4.3", "Exam page execution screen", "16"),
    @("Fig. 5.1", "Result page execution screen", "19")
)
$parts.Add((TableXml -Headers @("Figure No.", "Title", "Page No.") -Rows $figureRows -Widths @(1600, 5600, 1600)))
$parts.Add((PageBreakXml))

$parts.Add((ParagraphXml -Text "LIST OF TABLES" -Style Heading1 -Align center -FontSize 28 -Bold))
$tableRows = @(
    @("Table 2.1", "Functional requirements summary", "5"),
    @("Table 2.2", "Non-functional requirements summary", "6"),
    @("Table 2.3", "List of abbreviations", "7"),
    @("Table 5.1", "Functional test cases", "18"),
    @("Table 5.2", "Observed results summary", "20")
)
$parts.Add((TableXml -Headers @("Table No.", "Title", "Page No.") -Rows $tableRows -Widths @(1700, 5500, 1800)))
$parts.Add((PageBreakXml))

$parts.Add((ParagraphXml -Text "LIST OF ABBREVIATIONS" -Style Heading1 -Align center -FontSize 28 -Bold))
$abbrRows = @(
    @("AI", "Artificial Intelligence"),
    @("API", "Application Programming Interface"),
    @("CBIT", "Chaitanya Bharathi Institute of Technology"),
    @("CSS", "Cascading Style Sheets"),
    @("DB", "Database"),
    @("GPS", "Global Positioning System"),
    @("HTML", "HyperText Markup Language"),
    @("HTTP", "HyperText Transfer Protocol"),
    @("JS", "JavaScript"),
    @("SRS", "Software Requirements Specification"),
    @("UI", "User Interface"),
    @("URL", "Uniform Resource Locator")
)
$parts.Add((TableXml -Headers @("Abbreviation", "Meaning") -Rows $abbrRows -Widths @(2600, 6200)))
$parts.Add((PageBreakXml))

$parts.Add((ParagraphXml -Text "Chapter 1: Introduction" -Style Heading1 -FontSize 28 -Bold))
$parts.Add((ParagraphXml -Text "1.1 Project Background" -Style Heading2 -FontSize 24 -Bold))
$parts.Add((ParagraphXml -Text "Online examinations offer flexibility and scalability, but common browser-based systems are vulnerable to tab switching, impersonation, external assistance, and unstable network behavior. The proposed project addresses these concerns through lightweight automated monitoring features integrated directly into the exam workflow." -FontSize 22))
$parts.Add((ParagraphXml -Text "1.2 Problem Statement" -Style Heading2 -FontSize 24 -Bold))
$parts.Add((ParagraphXml -Text "Traditional online test portals usually authenticate the user only once and then rely on trust. This makes it difficult to ensure that the candidate remains present, stays inside the approved environment, and avoids unfair means during the entire exam session." -FontSize 22))
$parts.Add((ParagraphXml -Text "1.3 Objectives" -Style Heading2 -FontSize 24 -Bold))
$parts.Add((ParagraphXml -Text "The main objective is to build a secure exam portal that can monitor candidate behavior, register violations, and auto-submit the exam when necessary while still providing a simple user experience." -FontSize 22))
$parts.Add((ParagraphXml -Text "1.4 Scope" -Style Heading2 -FontSize 24 -Bold))
$parts.Add((ParagraphXml -Text "The current prototype focuses on browser-level controls such as fullscreen, tab visibility, location checks, network status, camera permission, and warning-based enforcement. It is suitable for a mini project demonstration and can be extended into a full institutional platform." -FontSize 22))
$parts.Add((PageBreakXml))

$parts.Add((ParagraphXml -Text "Chapter 2: Requirements Specification" -Style Heading1 -FontSize 28 -Bold))
$parts.Add((ParagraphXml -Text "2.1 Functional Requirements" -Style Heading2 -FontSize 24 -Bold))
$funcRows = @(
    @("FR-01", "Authentication", "Allow valid student login before the exam starts."),
    @("FR-02", "Instructions", "Require the student to read and acknowledge exam rules."),
    @("FR-03", "Exam Flow", "Display questions, timer, and navigation controls."),
    @("FR-04", "Monitoring", "Detect tab switching, fullscreen exit, and copy restrictions."),
    @("FR-05", "Environment Checks", "Verify location, camera access, and network status."),
    @("FR-06", "Violation Control", "Increase warning count and auto-submit after the limit.")
)
$parts.Add((TableXml -Headers @("Req ID", "Module", "Description") -Rows $funcRows -Widths @(1400, 2200, 5600)))
$parts.Add((ParagraphXml -Text "Table 2.1: Functional requirements summary" -Align center -FontSize 20 -Bold))
$parts.Add((ParagraphXml -Text "2.2 Non-Functional Requirements" -Style Heading2 -FontSize 24 -Bold))
$nfuncRows = @(
    @("NFR-01", "Performance", "The interface should remain responsive during the exam."),
    @("NFR-02", "Security", "Unauthorized actions should be detected and handled promptly."),
    @("NFR-03", "Reliability", "The session should continue safely until submission."),
    @("NFR-04", "Usability", "The screens should remain clear and easy for students to use."),
    @("NFR-05", "Maintainability", "The code should be simple enough for academic enhancement.")
)
$parts.Add((TableXml -Headers @("Req ID", "Category", "Description") -Rows $nfuncRows -Widths @(1400, 2200, 5600)))
$parts.Add((ParagraphXml -Text "Table 2.2: Non-functional requirements summary" -Align center -FontSize 20 -Bold))
$parts.Add((ParagraphXml -Text "2.3 Key Abbreviations" -Style Heading2 -FontSize 24 -Bold))
$parts.Add((TableXml -Headers @("Abbreviation", "Meaning") -Rows $abbrRows[0..5] -Widths @(2600, 6200)))
$parts.Add((ParagraphXml -Text "Table 2.3: List of abbreviations" -Align center -FontSize 20 -Bold))
$parts.Add((PageBreakXml))

$parts.Add((ParagraphXml -Text "Chapter 3: Design and Methodology" -Style Heading1 -FontSize 28 -Bold))
$parts.Add((ParagraphXml -Text "3.1 Architecture Overview" -Style Heading2 -FontSize 24 -Bold))
$parts.Add((ParagraphXml -Text "The application follows a web architecture in which the student interacts with browser pages rendered by Flask. Monitoring logic runs on the client side and continuously observes tab activity, fullscreen state, location permission, network changes, and basic camera availability." -FontSize 22))
$parts.Add((ImageParagraphXml -RelId "rId11" -Name "Architecture Diagram" -DocPrId 102 -Cx 5600000 -Cy 2591954))
$parts.Add((ParagraphXml -Text "Fig. 3.1: System architecture of the secure exam monitoring system" -Align center -FontSize 20 -Bold))
$parts.Add((ParagraphXml -Text "3.2 Workflow" -Style Heading2 -FontSize 24 -Bold))
$parts.Add((ParagraphXml -Text "The student logs in, acknowledges the instructions, and enters the monitored exam interface. Violations increase a warning counter, and the system submits the exam automatically after repeated rule breaches or timer expiry." -FontSize 22))
$parts.Add((ImageParagraphXml -RelId "rId12" -Name "Workflow Diagram" -DocPrId 103 -Cx 5600000 -Cy 1919540))
$parts.Add((ParagraphXml -Text "Fig. 3.2: System workflow diagram" -Align center -FontSize 20 -Bold))
$parts.Add((PageBreakXml))

$parts.Add((ParagraphXml -Text "Chapter 4: Implementation and Execution Screens" -Style Heading1 -FontSize 28 -Bold))
$parts.Add((ParagraphXml -Text "4.1 Technology Stack" -Style Heading2 -FontSize 24 -Bold))
$parts.Add((ParagraphXml -Text "The implemented prototype uses Flask for route handling and session management, HTML for markup, CSS for styling, and JavaScript for monitoring rules such as timer updates, violation counting, fullscreen checks, tab visibility detection, and keyboard restrictions." -FontSize 22))
$parts.Add((ParagraphXml -Text "4.2 Login Screen" -Style Heading2 -FontSize 24 -Bold))
$parts.Add((ParagraphXml -Text "The login page collects student credentials and starts the protected exam flow after successful validation." -FontSize 22))
$parts.Add((ImageParagraphXml -RelId "rId19" -Name "Login Screen" -DocPrId 104 -Cx 4800000 -Cy 4266667))
$parts.Add((ParagraphXml -Text "Fig. 4.1: Login page execution screen" -Align center -FontSize 20 -Bold))
$parts.Add((ParagraphXml -Text "4.3 Instructions Screen" -Style Heading2 -FontSize 24 -Bold))
$parts.Add((ParagraphXml -Text "The instructions screen communicates the rules clearly and requires acknowledgement before the candidate can proceed." -FontSize 22))
$parts.Add((ImageParagraphXml -RelId "rId20" -Name "Instructions Screen" -DocPrId 105 -Cx 5200000 -Cy 3657143))
$parts.Add((ParagraphXml -Text "Fig. 4.2: Instructions page execution screen" -Align center -FontSize 20 -Bold))
$parts.Add((ParagraphXml -Text "4.4 Exam Screen" -Style Heading2 -FontSize 24 -Bold))
$parts.Add((ParagraphXml -Text "The exam page presents the timer, warning count, location and network status, question navigation, and a camera preview region in a single monitored workspace." -FontSize 22))
$parts.Add((ImageParagraphXml -RelId "rId21" -Name "Exam Screen" -DocPrId 106 -Cx 5600000 -Cy 3850000))
$parts.Add((ParagraphXml -Text "Fig. 4.3: Exam page execution screen" -Align center -FontSize 20 -Bold))
$parts.Add((PageBreakXml))

$parts.Add((ParagraphXml -Text "Chapter 5: Testing and Results" -Style Heading1 -FontSize 28 -Bold))
$parts.Add((ParagraphXml -Text "5.1 Functional Test Cases" -Style Heading2 -FontSize 24 -Bold))
$testRows = @(
    @("TC-01", "Valid login", "Correct credentials", "Login success", "Pass"),
    @("TC-02", "Invalid login", "Wrong credentials", "Error shown", "Pass"),
    @("TC-03", "Tab switching", "Leave exam tab", "Warning added", "Pass"),
    @("TC-04", "Fullscreen exit", "Exit fullscreen", "Warning added", "Pass"),
    @("TC-05", "Violation limit", "Three warnings", "Auto submission", "Pass"),
    @("TC-06", "Timer expiry", "Wait until zero", "Auto submission", "Pass")
)
$parts.Add((TableXml -Headers @("TC ID", "Scenario", "Input", "Expected Output", "Status") -Rows $testRows -Widths @(1200, 2200, 2200, 2600, 1000)))
$parts.Add((ParagraphXml -Text "Table 5.1: Functional test cases" -Align center -FontSize 20 -Bold))
$parts.Add((ParagraphXml -Text "5.2 Sample Result Screen" -Style Heading2 -FontSize 24 -Bold))
$parts.Add((ParagraphXml -Text "After submission, the system confirms completion and can display stored metrics such as score, warning count, and session duration." -FontSize 22))
$parts.Add((ImageParagraphXml -RelId "rId22" -Name "Result Screen" -DocPrId 107 -Cx 5200000 -Cy 3657143))
$parts.Add((ParagraphXml -Text "Fig. 5.1: Result page execution screen" -Align center -FontSize 20 -Bold))
$parts.Add((ParagraphXml -Text "5.3 Observed Results Summary" -Style Heading2 -FontSize 24 -Bold))
$resultRows = @(
    @("Authentication flow", "Validated configured credentials correctly", "Satisfactory"),
    @("Instruction acknowledgement", "Prevented entry until confirmation", "Satisfactory"),
    @("Violation tracking", "Warnings increased for restricted behavior", "Satisfactory"),
    @("Auto submission", "Triggered at limit and on timer expiry", "Satisfactory"),
    @("User interface clarity", "Screens were clear and easy to follow", "Satisfactory")
)
$parts.Add((TableXml -Headers @("Feature Area", "Observation", "Assessment") -Rows $resultRows -Widths @(2200, 5000, 1600)))
$parts.Add((ParagraphXml -Text "Table 5.2: Observed results summary" -Align center -FontSize 20 -Bold))
$parts.Add((PageBreakXml))

$parts.Add((ParagraphXml -Text "Chapter 6: Conclusion and Future Scope" -Style Heading1 -FontSize 28 -Bold))
$parts.Add((ParagraphXml -Text "6.1 Conclusion" -Style Heading2 -FontSize 24 -Bold))
$parts.Add((ParagraphXml -Text "The project successfully demonstrates a secure online examination workflow with automated proctoring support. By combining multiple browser-based checks with warning-based control and auto submission, the system creates a more disciplined and trustworthy exam environment than a basic online test portal." -FontSize 22))
$parts.Add((ParagraphXml -Text "6.2 Future Scope" -Style Heading2 -FontSize 24 -Bold))
$parts.Add((ParagraphXml -Text "Future enhancements may include persistent result storage, administrator dashboards, richer question management, stronger identity verification, advanced face analysis, and analytical reporting for invigilators and faculty." -FontSize 22))
$parts.Add((PageBreakXml))

$parts.Add((ParagraphXml -Text "BIBLIOGRAPHY" -Style Heading1 -Align center -FontSize 28 -Bold))
$parts.Add((ParagraphXml -Text "[1] A. Atoum, L. Chen, A. X. Liu, S. D. Hsu, X. Liu, Automated Online Exam Proctoring, IEEE Transactions on Multimedia, 2017." -FontSize 20))
$parts.Add((ParagraphXml -Text "[2] S. Hussain, S. Ahmed, M. M. Islam, An Intelligent Online Exam Proctoring System Using Computer Vision, 2020." -FontSize 20))
$parts.Add((ParagraphXml -Text "[3] R. K. Singh, P. Sharma, Secure Web-Based Online Examination System, 2018." -FontSize 20))
$parts.Add((ParagraphXml -Text "[4] N. Das, P. Roy, Geolocation-Based Access Control System for Online Applications, 2019." -FontSize 20))
$parts.Add((ParagraphXml -Text "[5] T. Nguyen, M. Pham, Online Examination Security Using Multi-Factor Monitoring, 2020." -FontSize 20))

$sectPr = '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1260" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/><w:cols w:space="720"/><w:docGrid w:linePitch="360"/></w:sectPr>'

$documentXml = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:wpc="http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas"
 xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
 xmlns:o="urn:schemas-microsoft-com:office:office"
 xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
 xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"
 xmlns:v="urn:schemas-microsoft-com:vml"
 xmlns:wp14="http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing"
 xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
 xmlns:w10="urn:schemas-microsoft-com:office:word"
 xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
 xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"
 xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"
 xmlns:wpg="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup"
 xmlns:wpi="http://schemas.microsoft.com/office/word/2010/wordprocessingInk"
 xmlns:wne="http://schemas.microsoft.com/office/word/2006/wordml"
 xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
 xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
 xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"
 mc:Ignorable="w14 w15 wp14">
  <w:body>
$($parts -join "`n")
$sectPr
  </w:body>
</w:document>
"@

[System.IO.File]::WriteAllText((Join-Path $buildDir "word\document.xml"), $documentXml, [System.Text.UTF8Encoding]::new($false))

[xml]$rels = Get-Content (Join-Path $buildDir "word\_rels\document.xml.rels")
$nsUri = "http://schemas.openxmlformats.org/package/2006/relationships"
$root = $rels.DocumentElement
foreach ($pair in @(
    @{ Id = "rId19"; Target = "media/image6.png" },
    @{ Id = "rId20"; Target = "media/image7.png" },
    @{ Id = "rId21"; Target = "media/image8.png" },
    @{ Id = "rId22"; Target = "media/image9.png" }
)) {
    $rel = $rels.CreateElement("Relationship", $nsUri)
    $rel.SetAttribute("Id", $pair.Id)
    $rel.SetAttribute("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image")
    $rel.SetAttribute("Target", $pair.Target)
    $null = $root.AppendChild($rel)
}
$rels.Save((Join-Path $buildDir "word\_rels\document.xml.rels"))

if (Test-Path $zipPath) { Remove-Item -Force $zipPath }
if (Test-Path $outPath) { Remove-Item -Force $outPath }
Add-Type -AssemblyName System.IO.Compression.FileSystem
[System.IO.Compression.ZipFile]::CreateFromDirectory($buildDir, $zipPath)
Rename-Item -LiteralPath $zipPath -NewName (Split-Path $outPath -Leaf)

Get-Item $outPath | Select-Object FullName, Length, LastWriteTime
