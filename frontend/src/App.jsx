
import { useEffect, useState } from 'react'
import './App.css'
import { jsPDF } from 'jspdf'
import autoTable from 'jspdf-autotable'
import ExcelJS from 'exceljs'
const API_BASE_URL = import.meta.env.VITE_API_BASE_URL || 'http://127.0.0.1:8000'

function App() {
  const [assets, setAssets] = useState([])
  const [indicators, setIndicators] = useState([])
  const [maintenanceData, setMaintenanceData] = useState(null)
  const [inspectionData, setInspectionData] = useState(null)
  const [inspectionSearch, setInspectionSearch] = useState('')
  const [severityFilter, setSeverityFilter] = useState('All')
  const [statusFilter, setStatusFilter] = useState('All')
  const [savingInspection, setSavingInspection] = useState(false)
  const [inspectionMessage, setInspectionMessage] = useState('')
  const [inspectionForm, setInspectionForm] = useState({
  riser: '',
  inspection_date: '',
  method: '',
  description: '',
  severity: 'Medium',
  status: 'Open'
})
  const [reportsData, setReportsData] = useState(null)
  const [riserData, setRiserData] = useState(null)
  const [mooringData, setMooringData] = useState(null)
  const [pipelineData, setPipelineData] = useState(null)
  const [monitoringData, setMonitoringData] = useState(null)
  const [loading, setLoading] = useState(true)
  const [error, setError] = useState('')


  
  const downloadReport = async () => {
    if (!reportsData) return

    const workbook = new ExcelJS.Workbook()
    workbook.creator = 'Group 3 Subsea Integrity Platform'
    workbook.created = new Date()

    const worksheet = workbook.addWorksheet('Project Report')

    worksheet.columns = [
      { width: 42 },
      { width: 30 }
    ]

    worksheet.mergeCells('A1:B1')
    worksheet.getCell('A1').value =
      'GROUP 3 — SUBSEA ASSET INTEGRITY'
    worksheet.getCell('A1').font = {
      name: 'Arial',
      size: 18,
      bold: true,
      color: { argb: 'FFFFFFFF' }
    }
    worksheet.getCell('A1').fill = {
      type: 'pattern',
      pattern: 'solid',
      fgColor: { argb: 'FF173653' }
    }
    worksheet.getCell('A1').alignment = {
      horizontal: 'center',
      vertical: 'middle'
    }
    worksheet.getRow(1).height = 38

    worksheet.mergeCells('A2:B2')
    worksheet.getCell('A2').value =
      'GULF HORIZON — PROJECT INTEGRITY REPORT'
    worksheet.getCell('A2').font = {
      bold: true,
      size: 13,
      color: { argb: 'FF159C94' }
    }
    worksheet.getCell('A2').alignment = {
      horizontal: 'center'
    }

    worksheet.mergeCells('A3:B3')
    worksheet.getCell('A3').value =
      `Generated: ${new Date().toLocaleString()}`
    worksheet.getCell('A3').font = {
      italic: true,
      size: 9,
      color: { argb: 'FF666666' }
    }
    worksheet.getCell('A3').alignment = {
      horizontal: 'center'
    }

    const addSection = (title, rows) => {
      const sectionRow = worksheet.addRow([title, ''])
      sectionRow.height = 25

      sectionRow.eachCell(cell => {
        cell.font = {
          bold: true,
          color: { argb: 'FFFFFFFF' }
        }
        cell.fill = {
          type: 'pattern',
          pattern: 'solid',
          fgColor: { argb: 'FF159C94' }
        }
      })

      rows.forEach(([label, value]) => {
        const row = worksheet.addRow([label, value ?? 'Not available'])
        row.height = 23

        row.eachCell(cell => {
          cell.font = { name: 'Arial', size: 10 }
          cell.alignment = {
            vertical: 'middle',
            wrapText: true
          }
          cell.border = {
            bottom: {
              style: 'thin',
              color: { argb: 'FFDCE5ED' }
            }
          }
        })

        row.getCell(1).font = {
          bold: true,
          size: 10,
          color: { argb: 'FF173653' }
        }
      })

      worksheet.addRow([])
    }

    addSection('PROJECT OVERVIEW', [
      ['Company', reportsData.project.company],
      ['Location', reportsData.project.location],
      ['Water Depth (m)', reportsData.project.water_depth_m],
      ['Facility', reportsData.project.facility]
    ])

    addSection('ASSET SUMMARY', [
      ['Production Wells', reportsData.asset_summary.total_wells],
      ['Steel Catenary Risers', reportsData.asset_summary.total_risers],
      ['Mooring Lines', reportsData.asset_summary.total_mooring_lines],
      ['Flowline Network (km)', reportsData.asset_summary.flowline_network_km]
    ])
    addSection('DESIGN BASIS & ENGINEERING STANDARDS', [
      ['Safety Class', 'Normal'],
      ['Base-Case Design Fatigue Factor (DFF)', '6'],
      ['DFF 3 and DFF 10', 'Sensitivity cases only'],
      ['Fatigue Standard', 'DNV-RP-C203, Edition 2024-10, including Amendment 2025-10'],
      ['Riser Standard', 'DNV-ST-F201, Edition 2020-01, amended 2021-10'],
      ['Operating History', '15 years'],
      ['Proposed Life Extension', '15 years (2026-2041)']
    ])

    addSection('RISER INTEGRITY & ENGINEERING INDICATORS', [
      ['Riser Fatigue Damage', reportsData.integrity_summary.riser_fatigue_damage],
      ['Mooring Utilisation (%)', reportsData.integrity_summary.mooring_utilisation_percent],
      ['Pipeline VIV Frequency (Hz)', reportsData.integrity_summary.pipeline_viv_frequency_hz],
      ['Remaining Fatigue Life (years)', riserData.remaining_fatigue_life_years.toFixed(1)],
      ['Safety Class', riserData.safety_class],
      ['Base-Case DFF', riserData.base_case_dff],
      ['DFF 6 Allowable Damage', riserData.dff_6_allowable_damage.toFixed(4)],
      ['DFF 6 Current Status', riserData.dff_6_exceeded ? 'Exceeded' : 'Not exceeded'],
      ['DFF 6 Damage Margin', riserData.dff_6_margin.toFixed(4)],
      ['DFF 3 Sensitivity Allowable Damage', riserData.dff_3_allowable_damage.toFixed(4)],
      ['DFF 3 Sensitivity Time to Limit (years)', riserData.dff_3_remaining_life_years.toFixed(1)],
      ['DFF 10 Sensitivity Allowable Damage', riserData.dff_10_allowable_damage.toFixed(2)],
      ['DFF 10 Sensitivity Limit Status', riserData.dff_10_exceeded ? 'Exceeded' : 'Not exceeded']
    ])

    addSection('MAINTENANCE PERFORMANCE', [
      ['Planned Inspections', reportsData.maintenance_summary.planned_inspections],
      ['Completed Inspections', reportsData.maintenance_summary.completed_inspections],
      ['Completion Rate (%)', reportsData.maintenance_summary.completion_rate],
      ['Open Corrective Actions', reportsData.maintenance_summary.open_corrective_actions]
    ])

        addSection('REPORT STATUS & DATA GOVERNANCE', [
      ['Report Status', reportsData.report_status],
      ['Data Note', reportsData.data_note],
      ['Data Classification', 'Approved project assumptions and illustrative academic scenario data.'],
      ['Operational Data', 'The platform does not represent live operational measurements.'],
      ['Inspection Evidence', 'Training or simulated entries must not be treated as verified inspection findings.'],
      ['Engineering Use', 'Preliminary screening only; results are not certified engineering conclusions or proof of fitness for service.'],
      ['Before Operational Decisions', 'Detailed engineering verification, validated inspection records, site-specific data and qualified technical review are required.']
    ])

    worksheet.eachRow(row => {
      row.eachCell(cell => {
        if (!cell.alignment) {
          cell.alignment = { vertical: 'middle', wrapText: true }
        }
      })
    })

    worksheet.views = [
      { state: 'frozen', ySplit: 3 }
    ]

    const buffer = await workbook.xlsx.writeBuffer()
    const blob = new Blob([buffer], {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    })

    const url = window.URL.createObjectURL(blob)
    const link = document.createElement('a')

    link.href = url
    link.download = 'Group3_Gulf_Horizon_Project_Report.xlsx'
    link.click()

    window.URL.revokeObjectURL(url)
  }


const downloadPdfReport = () => {
  if (!reportsData) return

  const doc = new jsPDF()
    // Professional report cover page
  doc.setFillColor(23, 54, 83)
  doc.rect(0, 0, 210, 297, "F")

  doc.setTextColor(255, 255, 255)
  doc.setFontSize(13)
  doc.text("PROFESSIONAL CERTIFICATE", 105, 55, {
    align: "center"
  })

  doc.setFontSize(12)
  doc.text("IN SUBSEA ASSET AND STRUCTURAL INTEGRITY", 105, 65, {
    align: "center"
  })

  doc.setDrawColor(40, 190, 170)
  doc.setLineWidth(1)
  doc.line(45, 82, 165, 82)

  doc.setFontSize(23)
  doc.setFont("helvetica", "bold")
  doc.text("GROUP 3", 105, 112, {
    align: "center"
  })

  doc.setFontSize(20)
  doc.text("SUBSEA INTEGRITY", 105, 128, {
    align: "center"
  })

  doc.text("TECHNICAL REPORT", 105, 143, {
    align: "center"
  })

  doc.setFont("helvetica", "normal")
  doc.setFontSize(12)
  doc.text(
    "Risk-Based Integrity and Real-Time Monitoring of",
    105, 170, { align: "center" }
  )
  doc.text(
    "Deepwater Risers, Mooring Systems and Subsea Infrastructure",
    105, 180, { align: "center" }
  )

  doc.setFontSize(14)
  doc.text("ADEOYE OIL SERVICES LTD", 105, 215, {
    align: "center"
  })

  doc.setFontSize(11)
  doc.text("US Gulf of Mexico", 105, 225, {
    align: "center"
  })

  doc.setFontSize(10)
  doc.text(
    `Generated: ${new Date().toLocaleDateString()}`,
    105, 260, { align: "center" }
  )

  doc.setFontSize(9)
  doc.text("GROUP 3 | SUBSEA INTEGRITY PLATFORM", 105, 280, {
    align: "center"
  })

  // Start report content on the next page
  doc.addPage()
    // Table of contents
  doc.setFontSize(19)
  doc.setFont("helvetica", "bold")
  doc.setTextColor(23, 54, 83)
  doc.text("TABLE OF CONTENTS", 14, 25)

  doc.setDrawColor(8, 124, 112)
  doc.setLineWidth(1)
  doc.line(14, 32, 196, 32)

    const contents = [
    ["01", "Project Overview"],
    ["02", "Asset Register"],
    ["03", "Integrity Indicators"],
    ["04", "Maintenance Performance"],
    ["05", "Maintenance & Economic Analysis"],
    ["06", "Engineering Calculations"],
    ["07", "AI & Digital Twin"],
    ["08", "Engineering Review Notes"],
    ["09", "Conclusion & Key Recommendations"],
    ["10", "Report Limitations"]
  ]

  let contentsY = 48

  contents.forEach(([number, section]) => {
    doc.setFontSize(10)
    doc.setFont("helvetica", "bold")
    doc.setTextColor(8, 124, 112)
    doc.text(number, 18, contentsY)

    doc.setFont("helvetica", "normal")
    doc.setTextColor(45, 60, 70)
    doc.text(section, 34, contentsY)

    doc.setDrawColor(225, 232, 237)
    doc.setLineWidth(0.2)
    doc.line(34, contentsY + 4, 190, contentsY + 4)

    contentsY += 17
  })

  doc.setFontSize(8)
  doc.setTextColor(110, 125, 135)
  doc.text(
    "ADEOYE OIL SERVICES LTD | GROUP 3 SUBSEA INTEGRITY",
    105,
    265,
    { align: "center" }
  )

  // Start main report content on a new page
  doc.addPage()

  // Report heading
  doc.setFontSize(19)
  doc.setTextColor(20, 55, 80)
  doc.text("GROUP 3 SUBSEA INTEGRITY REPORT", 14, 20)

  doc.setFontSize(11)
  doc.setTextColor(90, 110, 125)
  doc.text("ADEOYE OIL SERVICES LTD", 14, 29)
  doc.text("US Gulf of Mexico | Deepwater Asset", 14, 36)
    doc.setFontSize(9)
  doc.setFont("helvetica", "normal")
  doc.setTextColor(65, 80, 95)

  const scopeText =
    "PROJECT SCOPE: Risk-based integrity assessment and proposed 15-year life extension of the Gulf Horizon semisubmersible, covering risers, mooring systems and subsea flowlines. This report uses the approved project basis and illustrative engineering data for screening and planning."

  const scopeLines = doc.splitTextToSize(scopeText, 180)
  doc.text(scopeLines, 14, 44)

  // Project overview
  autoTable(doc, {
    startY: 58,
    head: [["PROJECT OVERVIEW", "DETAILS"]],
    body: [
      ["Company", reportsData.project.company],
      ["Location", reportsData.project.location],
      ["Water Depth", `${reportsData.project.water_depth_m} m`],
      ["Facility", reportsData.project.facility],
      ["Operating History", `${reportsData.project.operating_history_years} years`],
      ["Proposed Extension", `${reportsData.project.proposed_extension_years} years`]
    ],
    theme: "grid",
    headStyles: { fillColor: [23, 54, 83] }
  })

  // Asset summary
  autoTable(doc, {
    startY: doc.lastAutoTable.finalY + 10,
    head: [["ASSET REGISTER", "QUANTITY"]],
    body: [
      ["Production Wells", reportsData.asset_summary.total_wells],
      ["Steel Catenary Risers", reportsData.asset_summary.total_risers],
      ["Mooring Lines", reportsData.asset_summary.total_mooring_lines],
      ["Flowline Network", `${reportsData.asset_summary.flowline_network_km} km`]
    ],
    theme: "grid",
    headStyles: { fillColor: [23, 54, 83] }
  })
    // Approved project design and assessment basis
  autoTable(doc, {
    startY: doc.lastAutoTable.finalY + 10,
    head: [["DESIGN BASIS", "APPROVED PROJECT ASSUMPTION"]],
    body: [
      ["Safety Class", "Normal"],
      ["Base-Case Design Fatigue Factor (DFF)", "6"],
      ["DFF Sensitivity Cases", "3 and 10 (sensitivity only)"],
      ["Fatigue Assessment Standard", "DNV-RP-C203, Edition 2024-10, including Amendment 2025-10"],
      ["Operating History", "15 years"],
      ["Proposed Life Extension", "15 years (2026–2041)"],
      ["Water Depth", "1,500 m"]
    ],
    theme: "grid",
    headStyles: { fillColor: [23, 54, 83] },
    styles: {
      fontSize: 8,
      cellPadding: 3,
      overflow: "linebreak"
    },
    columnStyles: {
      0: { cellWidth: 65 },
      1: { cellWidth: 115 }
    }
  })
  // Integrity indicators
  autoTable(doc, {
    startY: doc.lastAutoTable.finalY + 10,
    head: [["INTEGRITY INDICATOR", "RESULT"]],
    body: [
      ["Projected Riser Fatigue Damage", reportsData.integrity_summary.riser_fatigue_damage],
      ["Mooring Tension Utilisation", `${reportsData.integrity_summary.mooring_utilisation_percent}%`],
      ["Pipeline VIV Frequency", `${reportsData.integrity_summary.pipeline_viv_frequency_hz} Hz`]
    ],
    theme: "grid",
    headStyles: { fillColor: [23, 54, 83] }
  })

  // Maintenance performance
  autoTable(doc, {
    startY: doc.lastAutoTable.finalY + 10,
    head: [["MAINTENANCE KPI", "RESULT"]],
    body: [
      ["Planned Inspections", reportsData.maintenance_summary.planned_inspections],
      ["Completed Inspections", reportsData.maintenance_summary.completed_inspections],
      ["Completion Rate", `${reportsData.maintenance_summary.completion_rate}%`],
      ["Open Corrective Actions", reportsData.maintenance_summary.open_corrective_actions]
    ],
    theme: "grid",
    headStyles: { fillColor: [23, 54, 83] }
  })
    // Maintenance and economic analysis
  const maintenanceTitleY = doc.lastAutoTable.finalY + 13

  doc.setFontSize(13)
  doc.setFont("helvetica", "bold")
  doc.setTextColor(23, 54, 83)
  doc.text("MAINTENANCE & ECONOMIC ANALYSIS", 14, maintenanceTitleY)

  doc.setFontSize(8)
  doc.setFont("helvetica", "normal")
  doc.setTextColor(100, 115, 125)
  doc.text(
    "Maintenance performance and illustrative production impact",
    14,
    maintenanceTitleY + 6
  )

  autoTable(doc, {
    startY: maintenanceTitleY + 11,
    head: [["PERFORMANCE INDICATOR", "VALUE", "ASSESSMENT"]],
    body: [
      [
        "Planned inspections",
        "48",
        "Annual inspection target"
      ],
      [
        "Completed inspections",
        "39",
        "9 inspections outstanding"
      ],
      [
        "Inspection completion",
        "81.25%",
        "Below full completion"
      ],
      [
        "Open corrective actions",
        "14",
        "Requires prioritisation"
      ],
      [
        "Annual maintenance cost",
        "USD 12 million",
        "Illustrative annual expenditure"
      ],
      [
        "Annual unplanned downtime",
        "260 hours",
        "Production availability impact"
      ],
      [
        "Production contribution margin",
        "USD 450,000/hour",
        "Illustrative hourly margin"
      ],
      [
        "Estimated annual downtime loss",
        "USD 117 million",
        "260 × USD 450,000"
      ]
    ],
    theme: "grid",
    styles: {
      font: "helvetica",
      fontSize: 8,
      cellPadding: 4,
      overflow: "linebreak",
      valign: "middle",
      lineColor: [215, 225, 232],
      lineWidth: 0.2,
      textColor: [45, 60, 70]
    },
    headStyles: {
      fillColor: [23, 54, 83],
      textColor: [255, 255, 255],
      fontStyle: "bold",
      fontSize: 8,
      cellPadding: 5
    },
    alternateRowStyles: {
      fillColor: [242, 247, 250]
    },
    columnStyles: {
      0: { cellWidth: 55, fontStyle: "bold" },
      1: {
        cellWidth: 43,
        fontStyle: "bold",
        textColor: [8, 124, 112]
      },
      2: { cellWidth: 84 }
    },
    margin: { left: 14, right: 14 }
  })

  const economicNoteY = doc.lastAutoTable.finalY + 8

  doc.setFillColor(255, 248, 235)
  doc.roundedRect(14, economicNoteY, 182, 22, 2, 2, "F")

  doc.setFontSize(8)
  doc.setFont("helvetica", "bold")
  doc.setTextColor(160, 90, 20)
  doc.text("ECONOMIC ASSUMPTION", 19, economicNoteY + 6)

  doc.setFont("helvetica", "normal")
  doc.setTextColor(90, 80, 65)
  doc.text(
    "The USD 117 million figure represents an illustrative gross production contribution exposure, not verified revenue loss or net financial loss. It assumes all 260 downtime hours affect production at the stated hourly contribution margin.",
    19,
    economicNoteY + 12,
    { maxWidth: 172 }
  )
   // Engineering calculations
  const calculationTitleY = economicNoteY + 32

  doc.setFontSize(13)
  doc.setFont("helvetica", "bold")
  doc.setTextColor(23, 54, 83)
  doc.text("ENGINEERING CALCULATIONS", 14, calculationTitleY)

  doc.setFontSize(8)
  doc.setFont("helvetica", "normal")
  doc.setTextColor(100, 115, 125)
  doc.text(
    "Summary of preliminary integrity assessment calculations",
    14,
    calculationTitleY + 6
  )

  autoTable(doc, {
    startY: calculationTitleY + 11,
    head: [["CALCULATION", "FORMULA / WORKING", "RESULT"]],
    body: [
      [
        "Riser Fatigue Life",
        "N = A / (Δσ)^m\n1.2 × 10¹³ / 100³",
        "12 million cycles"
      ],
      [
        "Annual Fatigue Damage",
        "D = Annual cycles / N\n400,000 / 12,000,000",
        "0.0333 / year"
      ],
      [
        "15-Year Additional Damage",
        "D = 0.0333 × 15",
        "0.50"
      ],
      [
        "Projected Fatigue Damage",
        "D total = Current + Additional\n0.32 + 0.50",
        "0.82"
      ],
      [
        "Remaining Fatigue Life",
        "Life = (1.0 - Current Damage) / Annual Damage\n(1.0 - 0.32) / 0.0333",
        "20.4 years"
      ],
      [
        "DFF 6 Base-Case Allowable Damage",
        "D allowable = 1 / 6",
        "0.1667 (Exceeded)"
      ],
      [
        "DFF 3 Allowable Damage",
        "D allowable = 1 / 3",
        "0.3333"
      ],
      [
        "DFF 10 Allowable Damage",
        "D allowable = 1 / 10",
        "0.10 (Exceeded)"
      ],
      [
        "Mooring Tension Utilisation",
        "U = (8,200 / 15,000) × 100",
        "54.67%"
      ],
      [
        "Mooring Tension Margin",
        "Allowable = 15,000 × 0.60\nMargin = 9,000 − 8,200",
        "800 kN"
      ],
      [
        "Pipeline VIV Frequency",
        "f = St × V / D\n0.20 × 1.0 / 0.4064",
        "0.492 Hz"
      ],
      [
        "Inspection Completion Rate",
        "Rate = (39 / 48) × 100",
        "81.25%"
      ]
    ],
    theme: "grid",
    styles: {
      font: "helvetica",
      fontSize: 8,
      cellPadding: 4,
      overflow: "linebreak",
      valign: "middle",
      lineColor: [215, 225, 232],
      lineWidth: 0.2,
      textColor: [45, 60, 70]
    },
    headStyles: {
      fillColor: [23, 54, 83],
      textColor: [255, 255, 255],
      fontStyle: "bold",
      fontSize: 8,
      cellPadding: 5
    },
    alternateRowStyles: {
      fillColor: [242, 247, 250]
    },
    columnStyles: {
      0: { cellWidth: 48, fontStyle: "bold" },
      1: { cellWidth: 82 },
      2: {
        cellWidth: 52,
        fontStyle: "bold",
        textColor: [8, 124, 112]
      }
    },
    margin: { left: 14, right: 14 }
  })

    // Engineering calculation disclaimer
  const noteY = doc.lastAutoTable.finalY + 12

  doc.setFillColor(255, 248, 235)
  doc.roundedRect(14, noteY, 182, 30, 2, 2, "F")

  doc.setFontSize(8)
  doc.setFont("helvetica", "bold")
  doc.setTextColor(160, 90, 20)

  doc.text("ENGINEERING NOTE", 19, noteY + 6)

  doc.setFont("helvetica", "normal")
  doc.setTextColor(90, 80, 65)

  doc.text(
    "The current Miner damage of 0.32 already exceeds the DFF 6 allowable damage of 0.1667. The projected damage of 0.82 includes the proposed 15-year extension. The unfactored remaining life of 20.4 years does not demonstrate DFF 6 compliance or establish extension acceptability. Detailed fatigue reassessment and mitigation are required.",
    19,
    noteY + 12,
    { maxWidth: 172 }
  )

    // AI and Digital Twin section
   // Mooring tension interpretation note
  const mooringNoteY = noteY + 36

  doc.setFillColor(235, 243, 250)
  doc.roundedRect(14, mooringNoteY, 182, 30, 2, 2, "F")

  doc.setFontSize(8)
  doc.setFont("helvetica", "bold")
  doc.setTextColor(23, 70, 110)
  doc.text("MOORING ASSESSMENT NOTE", 19, mooringNoteY + 6)

  doc.setFont("helvetica", "normal")
  doc.setTextColor(65, 75, 85)

  doc.text(
    "The reported maximum tension of 8,200 kN is treated as a system measurement, not an individual line tension. The 60% MBL threshold is an illustrative intact-condition screening assumption, not a universal code limit or a damaged-line acceptance criterion. Damaged-line conditions require separate assessment against the applicable design requirements.",
    19,
    mooringNoteY + 12,
    { maxWidth: 172 }
  )

  // AI and Digital Twin section
  let aiSectionY = mooringNoteY + 43

  if (aiSectionY > 235) {
    doc.addPage()
    aiSectionY = 25
  }

  doc.setFontSize(14)
  doc.setFont("helvetica", "bold")
  doc.setTextColor(23, 54, 83)
  doc.text("AI & DIGITAL TWIN", 14, aiSectionY)

  doc.setFontSize(9)
  doc.setFont("helvetica", "normal")
  doc.setTextColor(65, 80, 90)

  const aiDescription =
    "The platform uses simulated sensor inputs and rule-based screening to support subsea integrity monitoring. The monitoring workflow presents asset indicators, identifies conditions requiring engineering attention and supports maintenance decision-making."

  doc.text(
    doc.splitTextToSize(aiDescription, 182),
    14,
    aiSectionY + 9
  )

  const aiDetailsY = aiSectionY + 27

  autoTable(doc, {
    startY: aiDetailsY,
    head: [["MONITORING CONFIGURATION", "CURRENT STATUS"]],
    body: [
      [
        "Monitoring Mode",
        monitoringData?.monitoring_mode || "Not available"
      ],
      [
        "Detection Method",
        monitoringData?.detection_method || "Not available"
      ],
      [
        "Monitoring Approach",
        "Simulated sensor data and rule-based screening"
      ]
    ],
    theme: "grid",
    styles: {
      fontSize: 8,
      cellPadding: 4,
      lineColor: [215, 225, 232]
    },
    headStyles: {
      fillColor: [23, 54, 83],
      textColor: [255, 255, 255]
    },
    columnStyles: {
      0: { cellWidth: 65, fontStyle: "bold" },
      1: { cellWidth: 115 }
    }
  })

  autoTable(doc, {
    startY: doc.lastAutoTable.finalY + 9,
    head: [["MONITORED ASSET", "PARAMETER", "READING"]],
    body: monitoringData?.sensor_indicators?.length
      ? monitoringData.sensor_indicators.map((item) => [
          item.asset,
          item.parameter,
          `${item.value} ${item.unit}`
        ])
      : [["No sensor data available", "-", "-"]],
    theme: "grid",
    styles: {
      fontSize: 8,
      cellPadding: 4,
      lineColor: [215, 225, 232]
    },
    headStyles: {
      fillColor: [8, 124, 112],
      textColor: [255, 255, 255]
    },
    alternateRowStyles: {
      fillColor: [242, 247, 250]
    }
  })

  autoTable(doc, {
    startY: doc.lastAutoTable.finalY + 9,
    head: [["SCREENING ALERT", "ENGINEERING RESPONSE"]],
    body: [
      [
        "Projected riser fatigue damage: 0.82",
        "Prioritise detailed fatigue assessment and remaining-life verification."
      ],
      [
        "Mooring tension utilisation: 54.67%",
        "Continue monitoring and verify against applicable design criteria."
      ],
      [
        "Pipeline VIV screening frequency: 0.492 Hz",
        "Perform detailed VIV response assessment where required."
      ]
    ],
    theme: "grid",
    styles: {
      fontSize: 8,
      cellPadding: 4,
      overflow: "linebreak",
      lineColor: [215, 225, 232]
    },
    headStyles: {
      fillColor: [23, 54, 83],
      textColor: [255, 255, 255]
    },
    columnStyles: {
      0: { cellWidth: 75, fontStyle: "bold" },
      1: { cellWidth: 105 }
    }
  })

  const aiNoteY = doc.lastAutoTable.finalY + 9

  doc.setFillColor(255, 248, 235)
  doc.roundedRect(14, aiNoteY, 182, 20, 2, 2, "F")

  doc.setFontSize(8)
  doc.setFont("helvetica", "bold")
  doc.setTextColor(160, 90, 20)
  doc.text("DIGITAL TWIN LIMITATION", 19, aiNoteY + 6)

  doc.setFont("helvetica", "normal")
  doc.setTextColor(90, 80, 65)
  doc.text(
    "This is a prototype using simulated data and rule-based detection. It is not connected to live subsea sensors and does not replace engineering judgement.",
    19,
    aiNoteY + 12,
    { maxWidth: 172 }
  )

  // Engineering recommendations
  autoTable(doc, {
    startY: doc.lastAutoTable.finalY + 10,
    head: [["ENGINEERING REVIEW NOTES"]],
    body: [
      ["Review riser fatigue performance before approving the proposed extension."],
      ["Verify mooring utilisation against applicable design criteria."],
      ["Complete detailed pipeline VIV and fatigue assessment where required."],
      ["Prioritise overdue inspections and corrective actions."]
    ],
    theme: "grid",
    headStyles: { fillColor: [8, 124, 112] }
  })

    // Conclusion and key engineering recommendations
  const conclusionTitleY = doc.lastAutoTable.finalY + 15

  doc.setFontSize(14)
  doc.setFont("helvetica", "bold")
  doc.setTextColor(23, 54, 83)
  doc.text("CONCLUSION & KEY RECOMMENDATIONS", 14, conclusionTitleY)

  doc.setFontSize(9)
  doc.setFont("helvetica", "normal")
  doc.setTextColor(65, 80, 90)

  const conclusionText =
    "The preliminary assessment identifies important integrity and maintenance priorities for the proposed 15-year extension of the deepwater subsea infrastructure operated by ADEOYE OIL SERVICES LTD. The projected riser fatigue damage of 0.82 requires detailed engineering review. Mooring tension utilisation is 54.67% against the illustrative 60% screening threshold. Pipeline VIV frequency screening indicates 0.492 Hz and requires further assessment against the actual hydrodynamic and structural response."

  const conclusionLines = doc.splitTextToSize(conclusionText, 182)

  doc.text(conclusionLines, 14, conclusionTitleY + 10)

  const recommendationY =
    conclusionTitleY + 10 + conclusionLines.length * 5 + 10

  autoTable(doc, {
    startY: recommendationY,
    head: [["PRIORITY", "KEY ENGINEERING RECOMMENDATION"]],
    body: [
      [
        "HIGH",
        "Complete detailed riser fatigue assessment and verify remaining fatigue life before approving the proposed extension."
      ],
      [
        "HIGH",
        "Review the 14 open corrective actions and prioritise safety-critical and overdue maintenance activities."
      ],
      [
        "HIGH",
        "Verify mooring line tension, strength and fatigue performance against applicable design and operating criteria."
      ],
      [
        "MEDIUM",
        "Conduct detailed pipeline VIV screening and response assessment using project-specific environmental and structural data."
      ],
      [
        "MEDIUM",
        "Improve inspection completion from 81.25% towards the approved maintenance target."
      ],
      [
        "MEDIUM",
        "Evaluate downtime reduction opportunities and validate the economic assumptions using actual production data."
      ]
    ],
    theme: "grid",
    styles: {
      font: "helvetica",
      fontSize: 8,
      cellPadding: 4,
      overflow: "linebreak",
      valign: "middle",
      lineColor: [215, 225, 232],
      lineWidth: 0.2
    },
    headStyles: {
      fillColor: [23, 54, 83],
      textColor: [255, 255, 255],
      fontStyle: "bold"
    },
    alternateRowStyles: {
      fillColor: [242, 247, 250]
    },
    columnStyles: {
      0: { cellWidth: 25, fontStyle: "bold" },
      1: { cellWidth: 155 }
    },
    margin: { left: 14, right: 14 }
  })

    // References and engineering standards
  doc.addPage()

  doc.setFontSize(16)
  doc.setFont("helvetica", "bold")
  doc.setTextColor(23, 54, 83)
  doc.text("REFERENCES & ENGINEERING STANDARDS", 14, 25)

  doc.setDrawColor(8, 124, 112)
  doc.setLineWidth(1)
  doc.line(14, 32, 196, 32)

  doc.setFontSize(9)
  doc.setFont("helvetica", "normal")
  doc.setTextColor(80, 95, 105)

  doc.text(
    "The following standards and recommended practices provide technical guidance relevant to the subsea integrity assessments in this report.",
    14,
    43,
    { maxWidth: 180 }
  )

  autoTable(doc, {
    startY: 55,
    head: [["REFERENCE", "TITLE / APPLICATION"]],
    body: [
      [
        "API RP 2RD",
        "Design of Risers for Floating Production Systems."
      ],
      [
        "DNV-ST-F201",
        "Dynamic Risers. Edition 2020-01, amended 2021-10."
      ],
      [
        "DNV-RP-C203",
        "Fatigue Design of Offshore Steel Structures. Edition 2024-10, including Amendment 2025-10."
      ],
      [
        "DNV-RP-F105",
        "Free Spanning Pipelines."
      ],
      [
        "API RP 2SK",
        "Design and Analysis of Stationkeeping Systems for Floating Structures."
      ]
    ],
    theme: "grid",
    styles: {
      font: "helvetica",
      fontSize: 9,
      cellPadding: 6,
      overflow: "linebreak",
      valign: "middle",
      lineColor: [215, 225, 232],
      lineWidth: 0.2
    },
    headStyles: {
      fillColor: [23, 54, 83],
      textColor: [255, 255, 255],
      fontStyle: "bold"
    },
    alternateRowStyles: {
      fillColor: [242, 247, 250]
    },
    columnStyles: {
      0: { cellWidth: 42, fontStyle: "bold" },
      1: { cellWidth: 138 }
    },
    margin: { left: 14, right: 14 }
  })

  const referenceNoteY = doc.lastAutoTable.finalY + 12

  doc.setFillColor(255, 248, 235)
  doc.roundedRect(14, referenceNoteY, 182, 24, 2, 2, "F")

  doc.setFontSize(8)
  doc.setFont("helvetica", "bold")
  doc.setTextColor(160, 90, 20)
  doc.text("REFERENCE NOTE", 19, referenceNoteY + 7)

  doc.setFont("helvetica", "normal")
  doc.setTextColor(90, 80, 65)
  doc.text(
    "Consult the applicable current editions and project specifications before engineering application. Listing a standard does not constitute verified compliance.",
    19,
    referenceNoteY + 14,
    { maxWidth: 172 }
  )

  // Report limitations
  const finalY = doc.lastAutoTable.finalY + 10

  if (finalY > 260) {
    doc.addPage()
  }

    // Professional report limitations panel
  const limitationY = finalY > 260 ? 20 : finalY

  doc.setFillColor(242, 247, 250)
  doc.roundedRect(14, limitationY, 182, 48, 2, 2, "F")

  // Teal accent line
  doc.setFillColor(8, 124, 112)
  doc.roundedRect(14, limitationY, 2, 48, 1, 1, "F")

  // Section heading
  doc.setFont("helvetica", "bold")
  doc.setFontSize(10)
  doc.setTextColor(23, 54, 83)
  doc.text("REPORT LIMITATIONS", 21, limitationY + 10)

  // Divider
  doc.setDrawColor(205, 218, 226)
  doc.setLineWidth(0.3)
  doc.line(21, limitationY + 15, 188, limitationY + 15)

  // Limitation text
  doc.setFont("helvetica", "normal")
  doc.setFontSize(8)
  doc.setTextColor(65, 80, 95)

  const limitationText =
    "This preliminary academic assessment uses approved project assumptions and illustrative data. It does not represent live operational measurements or verified inspection results. Detailed engineering verification and qualified technical review are required before operational or life-extension decisions."

  const limitationLines = doc.splitTextToSize(limitationText, 165)

  doc.text(limitationLines, 21, limitationY + 23)

  // Page numbers
  const pageCount = doc.internal.getNumberOfPages()

  for (let i = 1; i <= pageCount; i++) {
    doc.setPage(i)
    doc.setFontSize(8)
    doc.setTextColor(120, 130, 140)
    doc.text(
      `Group 3 Subsea Integrity Platform | Page ${i} of ${pageCount}`,
      14,
      290
    )
  }

  doc.save("Group3_Subsea_Integrity_Report.pdf")
}



  useEffect(() => {
    async function loadDashboard() {
      try {
        setLoading(true)
        setError('')

        const [
            assetsResponse,
            indicatorsResponse,
            monitoringResponse,
            maintenanceResponse,
            inspectionResponse,
            reportsResponse
          ] = await Promise.all([
            fetch(`${API_BASE_URL}/api/assets`),
            fetch(`${API_BASE_URL}/api/indicators`),
            fetch(`${API_BASE_URL}/api/monitoring`),
            fetch(`${API_BASE_URL}/api/maintenance`),
            fetch(`${API_BASE_URL}/api/inspection-findings`),
            fetch(`${API_BASE_URL}/api/reports`)
        ])

        if (
          !assetsResponse.ok ||
          !indicatorsResponse.ok ||
          !monitoringResponse.ok ||
          !reportsResponse.ok ||
          !maintenanceResponse.ok ||
          !inspectionResponse.ok
          
          
        ) {
          throw new Error('Unable to load dashboard data.')
        }

        const assetsData = await assetsResponse.json()
        const indicatorsData = await indicatorsResponse.json()
        const monitoringResult = await monitoringResponse.json()
        const maintenanceData = await maintenanceResponse.json()
        const inspectionResult = await inspectionResponse.json()
        const reportsResult = await reportsResponse.json()

        setMonitoringData(monitoringResult)
        setRiserData(indicatorsData.riser_fatigue)
        setMooringData(indicatorsData.mooring)
        setPipelineData(indicatorsData.pipeline_viv)
        setMaintenanceData(maintenanceData)
        setInspectionData(inspectionResult)
        setReportsData(reportsResult)

        setAssets(assetsData)

        setIndicators([
          {
            name: 'Riser fatigue damage',
            value: indicatorsData.riser_fatigue.projected_damage.toFixed(2),
            note: 'Projected after 15-year extension',
            level: 'warning',
          },
          {
            name: 'Mooring tension utilisation',
            value: `${indicatorsData.mooring.utilisation_percent.toFixed(2)}%`,
            note: 'Based on maximum measured tension',
            level: 'normal',
          },
          {
            name: 'Pipeline VIV screening',
            value: `${indicatorsData.pipeline_viv.screening_frequency_hz.toFixed(3)} Hz`,
            note: 'Estimated screening frequency',
            level: 'normal',
          },
          {
            name: 'Annual maintenance cost',
            value: '$12M',
            note: 'Current project baseline',
            level: 'normal',
          },
        ])

      } catch (err) {
        setError(err.message || 'Unable to connect to the backend.')
      } finally {
        setLoading(false)
      }
  }
      loadDashboard()
  }, [])

  const handleInspectionChange = (event) => {
    const { name, value } = event.target

    setInspectionForm(previous => ({
      ...previous,
      [name]: value
    }))
  }

  const handleInspectionSubmit = async (event) => {
    event.preventDefault()

    try {
      setSavingInspection(true)
      setInspectionMessage('')

      const response = await fetch(
        `${API_BASE_URL}/api/inspection-findings`,
        {
          method: 'POST',
          headers: {
            'Content-Type': 'application/json'
          },
          body: JSON.stringify(inspectionForm)
        }
      )

      const result = await response.json()

      if (!response.ok) {
        throw new Error(
          typeof result.detail === 'string'
            ? result.detail
            : 'Please check the inspection details and try again.'
        )
      }

      const refreshResponse = await fetch(
        `${API_BASE_URL}/api/inspection-findings`
      )

      if (!refreshResponse.ok) {
        throw new Error('Finding saved, but the register could not refresh.')
      }

      const refreshedData = await refreshResponse.json()

      setInspectionData(refreshedData)

      setInspectionForm({
        riser: '',
        inspection_date: '',
        method: '',
        description: '',
        severity: 'Medium',
        status: 'Open'
      })

      setInspectionMessage('Inspection finding saved successfully.')

    } catch (err) {
      setInspectionMessage(err.message || 'Unable to save inspection finding.')
    } finally {
      setSavingInspection(false)
    }
  }

  const downloadInspectionExcel = async () => {
    if (!inspectionData?.findings) return

    // Apply the same search and filters used by the register
    const searchTerm = inspectionSearch.toLowerCase().trim()

    const filteredFindings = inspectionData.findings.filter((item) => {
      const matchesSearch =
        String(item.id || '').toLowerCase().includes(searchTerm) ||
        String(item.riser || '').toLowerCase().includes(searchTerm)

      const matchesSeverity =
        severityFilter === 'All' || item.severity === severityFilter

      const matchesStatus =
        statusFilter === 'All' || item.status === statusFilter

      return matchesSearch && matchesSeverity && matchesStatus
    })

    const workbook = new ExcelJS.Workbook()
    workbook.creator = 'Group 3 Subsea Integrity Platform'
    workbook.created = new Date()

    const worksheet = workbook.addWorksheet('Inspection Findings')

    worksheet.columns = [
      { key: 'id', width: 20 },
      { key: 'riser', width: 20 },
      { key: 'date', width: 18 },
      { key: 'method', width: 25 },
      { key: 'description', width: 65 },
      { key: 'severity', width: 16 },
      { key: 'status', width: 18 }
    ]

    worksheet.mergeCells('A1:G1')
    worksheet.getCell('A1').value = 'GROUP 3 — SUBSEA INTEGRITY'
    worksheet.getCell('A1').font = {
      name: 'Arial',
      size: 16,
      bold: true,
      color: { argb: 'FFFFFFFF' }
    }
    worksheet.getCell('A1').fill = {
      type: 'pattern',
      pattern: 'solid',
      fgColor: { argb: 'FF173653' }
    }
    worksheet.getCell('A1').alignment = {
      horizontal: 'center',
      vertical: 'middle'
    }
    worksheet.getRow(1).height = 32

    worksheet.mergeCells('A2:G2')
    worksheet.getCell('A2').value =
      'RISER INSPECTION & FINDINGS REGISTER'
    worksheet.getCell('A2').font = {
      bold: true,
      size: 12,
      color: { argb: 'FF159C94' }
    }
    worksheet.getCell('A2').alignment = {
      horizontal: 'center'
    }

    worksheet.mergeCells('A3:G3')
    worksheet.getCell('A3').value =
      inspectionData.data_note || 'Inspection register export'
    worksheet.getCell('A3').font = {
      italic: true,
      size: 10,
      color: { argb: 'FF666666' }
    }
    worksheet.getCell('A3').alignment = {
      wrapText: true,
      vertical: 'middle'
    }
    worksheet.getRow(3).height = 35

    worksheet.addRow([])
    const headerRow = worksheet.addRow([
      'Finding ID',
      'Riser',
      'Inspection Date',
      'Inspection Method',
      'Finding Description',
      'Severity',
      'Status'
    ])

    headerRow.height = 28
    headerRow.eachCell((cell) => {
      cell.font = {
        bold: true,
        color: { argb: 'FFFFFFFF' }
      }
      cell.fill = {
        type: 'pattern',
        pattern: 'solid',
        fgColor: { argb: 'FF159C94' }
      }
      cell.alignment = {
        horizontal: 'center',
        vertical: 'middle',
        wrapText: true
      }
      cell.border = {
        top: { style: 'thin', color: { argb: 'FFB8C7D3' } },
        bottom: { style: 'thin', color: { argb: 'FFB8C7D3' } },
        left: { style: 'thin', color: { argb: 'FFB8C7D3' } },
        right: { style: 'thin', color: { argb: 'FFB8C7D3' } }
      }
    })

    filteredFindings.forEach((item) => {
      const row = worksheet.addRow([
        item.id,
        item.riser,
        item.inspection_date,
        item.method,
        item.description,
        item.severity,
        item.status
      ])

      row.height = 45

      row.eachCell((cell) => {
        cell.font = { name: 'Arial', size: 10 }
        cell.alignment = {
          vertical: 'middle',
          wrapText: true
        }
        cell.border = {
          top: { style: 'thin', color: { argb: 'FFDCE5ED' } },
          bottom: { style: 'thin', color: { argb: 'FFDCE5ED' } },
          left: { style: 'thin', color: { argb: 'FFDCE5ED' } },
          right: { style: 'thin', color: { argb: 'FFDCE5ED' } }
        }
      })

      const severityCell = row.getCell(6)
      const severityColors = {
        Critical: 'FFFEE2E2',
        High: 'FFFFEDD5',
        Medium: 'FFFEF3C7',
        Low: 'FFDCFCE7'
      }

      severityCell.fill = {
        type: 'pattern',
        pattern: 'solid',
        fgColor: { argb: severityColors[item.severity] || 'FFFFFFFF' }
      }
      severityCell.font = { bold: true }

      const statusCell = row.getCell(7)
      const statusColors = {
        Open: 'FFFEE2E2',
        'In Progress': 'FFDBEAFE',
        Closed: 'FFDCFCE7'
      }

      statusCell.fill = {
        type: 'pattern',
        pattern: 'solid',
        fgColor: { argb: statusColors[item.status] || 'FFFFFFFF' }
      }
      statusCell.font = { bold: true }
    })

    worksheet.autoFilter = {
      from: 'A5',
      to: 'G5'
    }

    worksheet.views = [
      { state: 'frozen', ySplit: 5 }
    ]

    // Create inspection summary worksheet
    const summarySheet = workbook.addWorksheet('Summary')

    summarySheet.columns = [
      { width: 34 },
      { width: 22 }
    ]

    summarySheet.mergeCells('A1:B1')
    summarySheet.getCell('A1').value = 'INSPECTION REGISTER SUMMARY'
    summarySheet.getCell('A1').font = {
      bold: true,
      size: 16,
      color: { argb: 'FFFFFFFF' }
    }
    summarySheet.getCell('A1').fill = {
      type: 'pattern',
      pattern: 'solid',
      fgColor: { argb: 'FF173653' }
    }
    summarySheet.getCell('A1').alignment = {
      horizontal: 'center',
      vertical: 'middle'
    }
    summarySheet.getRow(1).height = 32

    summarySheet.addRow([])
    summarySheet.addRow(['METRIC', 'COUNT'])

    const summaryItems = [
      ['Total Exported Findings', filteredFindings.length],
      ['Open Findings', filteredFindings.filter(item => item.status === 'Open').length],
      ['In Progress Findings', filteredFindings.filter(item => item.status === 'In Progress').length],
      ['Closed Findings', filteredFindings.filter(item => item.status === 'Closed').length],
      ['Critical Severity', filteredFindings.filter(item => item.severity === 'Critical').length],
      ['High Severity', filteredFindings.filter(item => item.severity === 'High').length],
      ['Medium Severity', filteredFindings.filter(item => item.severity === 'Medium').length],
      ['Low Severity', filteredFindings.filter(item => item.severity === 'Low').length]
    ]

    summaryItems.forEach(item => summarySheet.addRow(item))

    summarySheet.getRow(3).eachCell(cell => {
      cell.font = { bold: true, color: { argb: 'FFFFFFFF' } }
      cell.fill = {
        type: 'pattern',
        pattern: 'solid',
        fgColor: { argb: 'FF159C94' }
      }
    })

    summarySheet.eachRow((row, rowNumber) => {
      if (rowNumber >= 3) {
        row.eachCell(cell => {
          cell.border = {
            top: { style: 'thin', color: { argb: 'FFDCE5ED' } },
            bottom: { style: 'thin', color: { argb: 'FFDCE5ED' } },
            left: { style: 'thin', color: { argb: 'FFDCE5ED' } },
            right: { style: 'thin', color: { argb: 'FFDCE5ED' } }
          }
          cell.alignment = { vertical: 'middle' }
        })
      }
    })

    summarySheet.getCell('A13').value =
      'Note: Counts reflect the findings included in this export after applying the current search and filters.'
    summarySheet.getCell('A13').font = {
      italic: true,
      size: 9,
      color: { argb: 'FF666666' }
    }
    summarySheet.mergeCells('A13:B13')
    summarySheet.getCell('A13').alignment = { wrapText: true }
    summarySheet.getRow(13).height = 30

    const buffer = await workbook.xlsx.writeBuffer()
    const blob = new Blob([buffer], {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    })

    const url = window.URL.createObjectURL(blob)
    const link = document.createElement('a')

    link.href = url
    link.download = 'Group3_Inspection_Findings.xlsx'
    link.click()

    window.URL.revokeObjectURL(url)
  }


  const assetDetails = {
    'WELL-001': 'Subsea production wells',
    'RISER-001': 'Riser integrity monitoring',
    'MOORING-001': 'Station-keeping system',
    'PIPE-001': 'Subsea pipeline network',
  }

  return (
    <div className="app">
      <aside className="sidebar">
        <div className="brand">
          <div className="brand-icon">G3</div>
          <div>
            <h2>SUBSEA INTEGRITY</h2>
            <span>GROUP 3 PLATFORM</span>
          </div>
        </div>

        <p className="nav-label">WORKSPACE</p>
        <nav>
          <a className="active" href="#dashboard">▦ &nbsp; Dashboard</a>
          <a href="#assets">◈ &nbsp; Asset Register</a>
          <a href="#risers">〰 &nbsp; Riser Integrity</a>
          <a href="#mooring">⌁ &nbsp; Mooring Systems</a>
          <a href="#pipelines">▤ &nbsp; Pipeline Monitoring</a>
          <a href="#ai">✧ &nbsp; AI & Digital Twin</a>
          <a href="#maintenance">⚙ &nbsp; Maintenance</a>
          <a href="#inspection-register">▤ &nbsp; Inspection Register</a>
          <a href="#reports">▧ &nbsp; Reports & KPIs</a>
        </nav>

        <div className="sidebar-footer">
          <span className="online-dot"></span>
          Prototype environment
          <small>Version 0.1.0</small>
        </div>
      </aside>

      <main className="main" id="dashboard">
        <header className="topbar">
          <div>
            <span className="eyebrow">ADEOYE OIL SERVICES LTD</span>
            <h1>Subsea Integrity Dashboard</h1>
          </div>
          <div className="topbar-right">
            <span className="environment">SIMULATED DATA</span>
            <div className="avatar">G3</div>
          </div>
        </header>

        <section className="welcome">
          <div>
            <span className="eyebrow light">GULF OF MEXICO · DEEPWATER ASSET</span>
            <h2>Asset Integrity Overview</h2>
            <p>Monitor critical subsea infrastructure, integrity indicators and maintenance performance.</p>
          </div>
          <div className="depth">
            <strong>1,500 m</strong>
            <span>Water depth</span>
          </div>
        </section>

        {loading && (
          <p className="section">Loading dashboard data from backend...</p>
        )}

        {error && (
          <p className="section warning-text">
            Backend connection error: {error}
          </p>
        )}

        {!loading && !error && (
          <>
            <section className="section" id="assets">
              <div className="section-heading">
                <div>
                  <h2>Asset Register</h2>
                  <p>Overview of the project's critical subsea assets</p>
                </div>
                <span className="muted-tag">15-year extension assessment</span>
              </div>

              <div className="asset-grid">
                {assets.map((asset) => (
                  <article className="asset-card" key={asset.id}>
                    <div className="card-top">
                      <span className="asset-symbol">◇</span>
                      <span className={asset.status === 'Monitor' ? 'status warning' : 'status'}>
                        {asset.status}
                      </span>
                    </div>
                    <strong className="asset-value">
                      {asset.quantity}{asset.unit === 'km' ? ' km' : ''}
                    </strong>
                    <h3>{asset.name}</h3>
                    <p>{assetDetails[asset.id] || asset.unit}</p>
                  </article>
                ))}
              </div>
            </section>

            <section className="section" id="risers">
              <div className="section-heading">
                <div>
                  <h2>Riser Integrity Assessment</h2>
                  <p>Steel catenary risers — fatigue performance and 15-year life extension</p>
                </div>
                <span className="muted-tag">Engineering screening</span>
              </div>

              {riserData && (
                <>
                  <div className="indicator-grid">
                    <article className="indicator-card">
                      <span className="indicator-name">Stress range</span>
                      <strong className="indicator-value">{riserData.stress_range_mpa} MPa</strong>
                      <p>Applied fatigue stress range</p>
                    </article>

                    <article className="indicator-card">
                      <span className="indicator-name">Fatigue life</span>
                      <strong className="indicator-value">
                        {(riserData.fatigue_life_cycles / 1000000).toFixed(2)}M
                      </strong>
                      <p>Estimated cycles to failure from S-N relationship</p>
                    </article>

                    <article className="indicator-card">
                      <span className="indicator-name">Annual damage</span>
                      <strong className="indicator-value">{riserData.annual_damage.toFixed(4)}</strong>
                      <p>Calculated annual fatigue damage</p>
                    </article>

                    <article className="indicator-card">
                      <span className="indicator-name">Current damage</span>
                      <strong className="indicator-value">{riserData.current_damage.toFixed(2)}</strong>
                      <p>Accumulated fatigue damage</p>
                    </article>

                    <article className="indicator-card">
                      <span className="indicator-name">Additional 15-year damage</span>
                      <strong className="indicator-value">{riserData.additional_15_year_damage.toFixed(2)}</strong>
                      <p>Projected additional damage</p>
                    </article>

                    <article className="indicator-card">
                      <span className="indicator-name">Projected total damage</span>
                      <strong className="indicator-value warning-text">
                        {riserData.projected_damage.toFixed(2)}
                      </strong>
                      <p>Current plus projected damage</p>
                      <span className="indicator-status warning">
                        Requires engineering review
                      </span>
                    </article>
                    <article className="indicator-card">
                      <span className="indicator-name">Remaining fatigue life</span>
                      <strong className="indicator-value">
                        {riserData.remaining_fatigue_life_years.toFixed(1)} years
                      </strong>
                      <p>Unfactored remaining life to Miner damage of 1.0</p>
                    </article>


                    <article className="indicator-card">
                      <span className="indicator-name">Safety class / Base-case DFF</span>
                      <strong className="indicator-value">
                        {riserData.safety_class} / DFF {riserData.base_case_dff}
                      </strong>
                      <p>Approved project screening basis</p>
                    </article>

                    <article className="indicator-card">
                      <span className="indicator-name">DFF 6 allowable damage</span>
                      <strong className="indicator-value">
                        {riserData.dff_6_allowable_damage.toFixed(4)}
                      </strong>
                      <p>Gulf Horizon base-case allowable damage</p>
                    </article>

                    <article className="indicator-card">
                      <span className="indicator-name">DFF 6 base-case status</span>
                      <strong className="indicator-value warning-text">
                        {riserData.dff_6_exceeded ? 'Exceeded' : 'Not exceeded'}
                      </strong>
                      <p>
                        Damage margin: {riserData.dff_6_margin.toFixed(4)}
                      </p>
                    </article>

                    <article className="indicator-card">
                      <span className="indicator-name">DFF 3 sensitivity — allowable damage</span>
                      <strong className="indicator-value">
                        {riserData.dff_3_allowable_damage.toFixed(4)}
                      </strong>
                      <p>Sensitivity case only; not the project base case</p>
                    </article>

                    <article className="indicator-card">
                      <span className="indicator-name">Time to DFF 3 limit</span>
                      <strong className="indicator-value warning-text">
                        {riserData.dff_3_remaining_life_years.toFixed(1)} years
                      </strong>
                     <p>Sensitivity case only; estimated time until DFF 3 allowable damage is reached</p>
                    </article>

                    <article className="indicator-card">
                      <span className="indicator-name">DFF 10 sensitivity — allowable damage</span>
                      <strong className="indicator-value">
                        {riserData.dff_10_allowable_damage.toFixed(2)}
                      </strong>
                      <p>Sensitivity case only; not the project base case</p>
                    </article>

                    <article className="indicator-card">
                      <span className="indicator-name">DFF 10 limit status</span>
                      <strong className="indicator-value warning-text">
                        {riserData.dff_10_exceeded ? 'Exceeded' : 'Not exceeded'}
                      </strong>
                      <p>Current damage compared with DFF 10 allowable damage</p>
                    </article>
                  </div>

                  
                <article className="panel engineering-assessment">
                  <h2>Engineering Assessment</h2>

                  <div className="assessment-summary">
                    <div className="assessment-icon">!</div>
                    <div>
                      <strong>Riser fatigue life extension review required</strong>
                      <p>
                        The projected fatigue damage is{' '}
                        {riserData.projected_damage.toFixed(2)} over the proposed
                        15-year extension. This screening assessment assumes
                        constant stress range and annual fatigue cycles and applies
                        the linear Miner damage rule.
                      </p>
                    </div>
                  </div>

                  <div className="recommendation-block">
                    <h4>Recommended Engineering Actions</h4>

                    <div className="recommendation-list">
                      <div className="recommendation-item">
                        <span className="recommendation-number">1</span>
                        Review and validate the riser fatigue analysis.
                      </div>
                      <div className="recommendation-item">
                        <span className="recommendation-number">2</span>
                        Verify environmental loading and operating assumptions.
                      </div>
                      <div className="recommendation-item">
                        <span className="recommendation-number">3</span>
                        Inspect identified fatigue hotspots.
                      </div>
                      <div className="recommendation-item">
                        <span className="recommendation-number">4</span>
                        Complete a detailed engineering assessment before approving the extension.
                      </div>
                    </div>
                  </div>

                  <span className="assessment-status">
                    {riserData.assessment}
                  </span>
                </article>

                </>
              )}
            </section>
 
            <section className="section" id="mooring">
              <div className="section-heading">
                <div>
                  <h2>Mooring Systems Assessment</h2>
                  <p>Station-keeping performance and tension utilisation</p>
                </div>
                <span className="muted-tag">Engineering screening</span>
              </div>

              {mooringData && (
                <>
                  <div className="indicator-grid">
                    <article className="indicator-card">
                      <span className="indicator-name">Maximum tension</span>
                      <strong className="indicator-value">
                        {mooringData.maximum_tension_kn.toLocaleString()} kN
                      </strong>
                      <p>Illustrative maximum system tension used in the project scenario</p>
                    </article>

                    <article className="indicator-card">
                      <span className="indicator-name">Minimum Breaking Load</span>
                      <strong className="indicator-value">
                        {mooringData.minimum_breaking_load_kn.toLocaleString()} kN
                      </strong>
                      <p>Reference line breaking strength</p>
                    </article>

                    <article className="indicator-card">
                      <span className="indicator-name">Tension utilisation</span>
                      <strong className="indicator-value">
                        {mooringData.utilisation_percent.toFixed(2)}%
                      </strong>
                      <p>Maximum tension divided by MBL</p>
                    </article>

                    <article className="indicator-card">
                      <span className="indicator-name">Illustrative screening limit</span>
                      <strong className="indicator-value">
                        {mooringData.illustrative_limit_percent}%
                      </strong>
                      <p>Project screening assumption</p>
                    </article>

                    <article className="indicator-card">
                      <span className="indicator-name">Limit tension</span>
                      <strong className="indicator-value">
                        {mooringData.illustrative_limit_kn.toLocaleString()} kN
                      </strong>
                      <p>Tension at the illustrative screening limit</p>
                    </article>

                    <article className="indicator-card">
                      <span className="indicator-name">Margin to limit</span>
                      <strong className="indicator-value">
                        {(mooringData.illustrative_limit_kn - mooringData.maximum_tension_kn).toLocaleString()} kN
                      </strong>
                      <p>Difference between limit and maximum tension</p>
                    </article>
                  </div>
                
                  <article className="panel engineering-assessment">
                    <h2>Engineering Assessment</h2>

                    <div className="assessment-summary">
                      <div className="assessment-icon">✓</div>
                      <div>
                        <strong>Mooring tension within illustrative screening limit</strong>
                        <p>
                          The calculated tension utilisation is{' '}
                          {mooringData.utilisation_percent.toFixed(2)}%, based on a
                          maximum tension of {mooringData.maximum_tension_kn.toLocaleString()} kN
                          and a Minimum Breaking Load of{' '}
                          {mooringData.minimum_breaking_load_kn.toLocaleString()} kN.
                          The result is below the illustrative 60% screening limit,
                          with a margin of{' '}
                          {(mooringData.illustrative_limit_kn -
                            mooringData.maximum_tension_kn).toLocaleString()} kN.
                        </p>
                      </div>
                    </div>

                    <div className="recommendation-block">
                      <h4>Recommended Engineering Actions</h4>

                      <div className="recommendation-list">
                        <div className="recommendation-item">
                          <span className="recommendation-number">1</span>
                          Continue monitoring mooring line tension.
                        </div>
                        <div className="recommendation-item">
                          <span className="recommendation-number">2</span>
                          Inspect chain links, connectors and termination points.
                        </div>
                        <div className="recommendation-item">
                          <span className="recommendation-number">3</span>
                          Review corrosion and fatigue condition.
                        </div>
                        <div className="recommendation-item">
                          <span className="recommendation-number">4</span>
                          Verify the assessment against applicable mooring design criteria.
                        </div>
                      </div>
                    </div>

                    <span className="assessment-status normal">
                      {mooringData.assessment}
                    </span>
                  </article>

                </>
              )}
            </section>

            <section className="section" id="pipelines">
              <div className="section-heading">
                <div>
                  <h2>Pipeline Monitoring</h2>
                  <p>Flowline network and preliminary vortex-induced vibration screening</p>
                </div>
                <span className="muted-tag">Engineering screening</span>
              </div>

              {pipelineData && (
                <>
                  <div className="indicator-grid">
                    <article className="indicator-card">
                      <span className="indicator-name">Flowline network</span>
                      <strong className="indicator-value">48 km</strong>
                      <p>Total subsea pipeline network</p>
                    </article>

                    <article className="indicator-card">
                      <span className="indicator-name">Outer diameter</span>
                      <strong className="indicator-value">
                        {pipelineData.outer_diameter_m} m
                      </strong>
                      <p>Pipeline outside diameter</p>
                    </article>

                    <article className="indicator-card">
                      <span className="indicator-name">Current velocity</span>
                      <strong className="indicator-value">
                        {pipelineData.current_velocity_m_s.toFixed(2)} m/s
                      </strong>
                      <p>Assumed seawater current velocity</p>
                    </article>

                    <article className="indicator-card">
                      <span className="indicator-name">Strouhal number</span>
                      <strong className="indicator-value">
                        {pipelineData.strouhal_number.toFixed(2)}
                      </strong>
                      <p>VIV screening parameter</p>
                    </article>

                    <article className="indicator-card">
                      <span className="indicator-name">VIV screening frequency</span>
                      <strong className="indicator-value">
                        {pipelineData.screening_frequency_hz.toFixed(3)} Hz
                      </strong>
                      <p>Estimated vortex shedding frequency</p>
                    </article>
                  </div>

                  <article className="panel engineering-assessment">
                    <h2>VIV Engineering Assessment</h2>

                    <div className="assessment-summary">
                      <div className="assessment-icon">i</div>
                      <div>
                        <strong>Preliminary VIV screening completed</strong>
                        <p>
                          The estimated vortex shedding frequency is{' '}
                          {pipelineData.screening_frequency_hz.toFixed(3)} Hz,
                          calculated using the Strouhal relationship. This is a
                          preliminary screening result and does not confirm whether
                          damaging pipeline vibration will occur.
                        </p>
                      </div>
                    </div>

                    <div className="recommendation-block">
                      <h4>Recommended Engineering Actions</h4>

                      <div className="recommendation-list">
                        <div className="recommendation-item">
                          <span className="recommendation-number">1</span>
                          Review pipeline hydrodynamic loading and current conditions.
                        </div>
                        <div className="recommendation-item">
                          <span className="recommendation-number">2</span>
                          Assess potential VIV response and natural frequency interaction.
                        </div>
                        <div className="recommendation-item">
                          <span className="recommendation-number">3</span>
                          Inspect pipeline spans and support conditions.
                        </div>
                        <div className="recommendation-item">
                          <span className="recommendation-number">4</span>
                          Conduct detailed VIV and fatigue analysis where required.
                        </div>
                      </div>
                    </div>

                    <span className="assessment-status normal">
                      {pipelineData.assessment}
                    </span>
                  </article>

                </>
              )}
            </section>

            <section className="section">
              <div className="section-heading">
                <div>
                  <h2>Key Integrity Indicators</h2>
                  <p>Preliminary engineering calculations from the project scenario</p>
                </div>
                <span className="muted-tag">Illustrative values</span>
              </div>

              <div className="indicator-grid">
                {indicators.map((item) => (
                  <article className="indicator-card" key={item.name}>
                    <span className="indicator-name">{item.name}</span>
                    <strong className={item.level === 'warning' ? 'indicator-value warning-text' : 'indicator-value'}>
                      {item.value}
                    </strong>
                    <p>{item.note}</p>
                    <span className={`indicator-status ${item.level}`}>
                      {item.level === 'warning' ? 'Requires engineering review' : 'Baseline indicator'}
                    </span>
                  </article>
                ))}
              </div>
            </section>
            
            {maintenanceData && (
              <section className="section" id="maintenance">
                <div className="section-heading">
                  <div>
                    <h2>Maintenance Management</h2>
                    <p>Inspection schedules and corrective maintenance activities</p>
                  </div>
                  <span className="muted-tag">BACKEND CONNECTED</span>
                </div>

                <div className="indicator-grid">
                  <article className="indicator-card">
                    <span className="indicator-name">Planned Inspections</span>
                    <strong className="indicator-value">
                      {maintenanceData.planned_inspections}
                    </strong>
                    <p>Scheduled inspection activities</p>
                  </article>

                  <article className="indicator-card">
                    <span className="indicator-name">Completed</span>
                    <strong className="indicator-value">
                      {maintenanceData.completed_inspections}
                    </strong>
                    <p>Inspection activities completed</p>
                  </article>

                  <article className="indicator-card">
                    <span className="indicator-name">Corrective Actions</span>
                    <strong className="indicator-value warning-text">
                      {maintenanceData.corrective_actions}
                    </strong>
                    <p>Actions requiring follow-up</p>
                  </article>

                  <article className="indicator-card">
                    <span className="indicator-name">Completion Rate</span>
                    <strong className="indicator-value">
                      {maintenanceData.completion_rate.toFixed(2)}%
                    </strong>
                    <p>Inspection completion performance</p>
                  </article>
                </div>

                <div className="maintenance-table">
                  <h3>Maintenance Activity Register</h3>
                  <table>
                    <thead>
                      <tr>
                        <th>Asset</th>
                        <th>Activity</th>
                        <th>Priority</th>
                        <th>Status</th>
                      </tr>
                    </thead>

                    <tbody>
                      {maintenanceData.activities.map((activity, index) => (
                        <tr key={`${activity.asset}-${index}`}>
                          <td>{activity.asset}</td>
                          <td>{activity.activity}</td>
                          <td>{activity.priority}</td>
                          <td>
                            <span className={`maintenance-status ${
                              activity.status === 'Overdue'
                                ? 'overdue'
                                : activity.status === 'In Progress'
                                ? 'progress'
                                : activity.status === 'Completed'
                                ? 'completed'
                                : 'planned'
                            }`}>
                              {activity.status}
                            </span>
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              </section>
            )}

          </>
        )}

        <section className="section" id="inspection-register">
          <div className="section-heading">
            <div>
              <h2>Riser Inspection & Findings Register</h2>
              <p>Inspection records and integrity findings for Gulf Horizon risers</p>
            </div>
            <span className="muted-tag">INSPECTION RECORDS</span>
          </div>

          {inspectionData && (
            <>
              <div className="stats-grid">
                <article className="stat-card">
                  <span>Total Findings</span>
                  <strong>{inspectionData.total_findings}</strong>
                </article>

                <article className="stat-card">
                  <span>Open Findings</span>
                  <strong>
                    {inspectionData.findings.filter(
                      item => item.status === 'Open'
                    ).length}
                  </strong>
                </article>

                <article className="stat-card">
                  <span>In Progress</span>
                  <strong>
                    {inspectionData.findings.filter(
                      item => item.status === 'In Progress'
                    ).length}
                  </strong>
                </article>

                <article className="stat-card">
                  <span>Closed Findings</span>
                  <strong>
                    {inspectionData.findings.filter(
                      item => item.status === 'Closed'
                    ).length}
                  </strong>
                </article>
              </div>
                            
              <div className="inspection-form-panel">
                <div className="inspection-form-heading">
                  <div>
                    <h3>Add Inspection Finding</h3>
                    <p>Enter details from a verified inspection record.</p>
                  </div>
                  <span className="muted-tag">NEW RECORD</span>
                </div>

                <form onSubmit={handleInspectionSubmit}>
                  <div className="inspection-form-grid">
                    <label>
                      Riser Identification
                      <input
                        type="text"
                        name="riser"
                        value={inspectionForm.riser}
                        onChange={handleInspectionChange}
                        placeholder="e.g. SCR-001"
                        required
                      />
                    </label>

                    <label>
                      Inspection Date
                      <input
                        type="date"
                        name="inspection_date"
                        value={inspectionForm.inspection_date}
                        onChange={handleInspectionChange}
                        required
                      />
                    </label>

                    <label>
                      Inspection Method
                      <select
                        name="method"
                        value={inspectionForm.method}
                        onChange={handleInspectionChange}
                        required
                      >
                        <option value="">Select method</option>
                        <option value="ROV Visual Inspection">ROV Visual Inspection</option>
                        <option value="Ultrasonic Testing">Ultrasonic Testing</option>
                        <option value="Non-Destructive Testing">Non-Destructive Testing</option>
                        <option value="Diver Visual Inspection">Diver Visual Inspection</option>
                        <option value="Other">Other</option>
                      </select>
                    </label>

                    <label>
                      Severity
                      <select
                        name="severity"
                        value={inspectionForm.severity}
                        onChange={handleInspectionChange}
                      >
                        <option value="Low">Low</option>
                        <option value="Medium">Medium</option>
                        <option value="High">High</option>
                        <option value="Critical">Critical</option>
                      </select>
                    </label>

                    <label>
                      Finding Status
                      <select
                        name="status"
                        value={inspectionForm.status}
                        onChange={handleInspectionChange}
                      >
                        <option value="Open">Open</option>
                        <option value="In Progress">In Progress</option>
                        <option value="Closed">Closed</option>
                      </select>
                    </label>

                    <label className="inspection-description">
                      Finding Description
                      <textarea
                        name="description"
                        value={inspectionForm.description}
                        onChange={handleInspectionChange}
                        placeholder="Describe the verified inspection finding..."
                        rows="4"
                        required
                      />
                    </label>
                  </div>

                  <div className="inspection-form-actions">
                    <button type="submit" disabled={savingInspection}>
                      {savingInspection ? 'Saving...' : 'Save Inspection Finding'}
                    </button>

                    {inspectionMessage && (
                      <p role="status">{inspectionMessage}</p>
                    )}
                  </div>
                </form>
              </div>
              <div className="maintenance-table">
                <h3>Inspection Findings</h3>
                  <div className="inspection-search">
                    <input
                      type="text"
                      placeholder="Search by Finding ID or Riser ID..."
                      value={inspectionSearch}
                      onChange={(e) => setInspectionSearch(e.target.value)}
                    />
                  </div>
                  <div className="inspection-filters">
                    <select
                      value={severityFilter}
                      onChange={(e) => setSeverityFilter(e.target.value)}
                    >
                      <option value="All">All Severities</option>
                      <option value="Critical">Critical</option>
                      <option value="High">High</option>
                      <option value="Medium">Medium</option>
                      <option value="Low">Low</option>
                    </select>

                    <select
                      value={statusFilter}
                      onChange={(e) => setStatusFilter(e.target.value)}
                    >
                      <option value="All">All Statuses</option>
                      <option value="Open">Open</option>
                      <option value="In Progress">In Progress</option>
                      <option value="Closed">Closed</option>
                    </select>
                  </div>
                  <button
                    type="button"
                    className="download-excel-btn"
                    onClick={downloadInspectionExcel}
                    disabled={!inspectionData?.findings?.length}
                  >
                    Download Excel
                  </button>
                {inspectionData.findings.length === 0 ? (
                  <div className="inspection-empty-state">
                    <div className="inspection-empty-icon">▤</div>
                    <h4>No inspection findings yet</h4>
                    <p>No verified inspection findings have been entered.</p>
                    <span>Verified inspection records will appear here when added.</span>
                  </div>
                ) : (
                  <table>
                    <thead>
                      <tr>
                        <th>Finding ID</th>
                        <th>Riser</th>
                        <th>Inspection Date</th>
                        <th>Method</th>
                        <th>Finding</th>
                        <th>Severity</th>
                        <th>Status</th>
                      </tr>
                    </thead>

                    <tbody>
                      {inspectionData.findings
                        .filter((item) => {
                          const searchTerm = inspectionSearch.toLowerCase().trim()

                          const matchesSearch =
                            String(item.id || '').toLowerCase().includes(searchTerm) ||
                            String(item.riser || '').toLowerCase().includes(searchTerm)

                          const matchesSeverity =
                            severityFilter === 'All' || item.severity === severityFilter

                          const matchesStatus =
                            statusFilter === 'All' || item.status === statusFilter

                          return matchesSearch && matchesSeverity && matchesStatus
                        })
                        .map((item, index) => (
                        <tr key={item.id || index}>
                          <td>{item.id}</td>
                          <td>{item.riser}</td>
                          <td>{item.inspection_date}</td>
                          <td>{item.method}</td>
                          <td>{item.description}</td>
                          <td>
                            <span className={`severity-badge severity-${item.severity.toLowerCase()}`}>
                              {item.severity}
                            </span>
                          </td>
                          <td>
                            <span className={`status-badge status-${item.status.toLowerCase().replace(/\s+/g, '-')}`}>
                              {item.status}
                            </span>
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                )}
              </div>

              <p className="warning-text">
                {inspectionData.data_note}
              </p>
            </>
          )}
        </section>


        <article className="panel" id="ai">
          <div className="section-heading">
            <div>
              <h2>AI & Digital Twin</h2>
              <p>Intelligent integrity monitoring</p>
            </div>
            <span className="coming-soon">MONITORING ACTIVE</span>
          </div>

          {monitoringData && (
            <>
              <p>
                Mode: {monitoringData.monitoring_mode} |
                Detection: {monitoringData.detection_method}
              </p>

              <h3>Sensor Indicators</h3>
              <div className="indicator-grid">
                {monitoringData.sensor_indicators.map((item, index) => (
                  <div className="indicator-card" key={index}>
                    <span className="indicator-name">{item.asset}</span>
                    <strong className="indicator-value">
                      {item.value} {item.unit}
                    </strong>
                    <span className="indicator-status">
                      {item.parameter}
                    </span>
                  </div>
                ))}
              </div>

              <h3>Integrity Alerts</h3>
              {monitoringData.alerts.map((alert, index) => (
                <div key={index} className="alert-item">
                  <strong>{alert.status}: {alert.asset}</strong>
                  <p>{alert.parameter}: {alert.value}</p>
                  <p>{alert.message}</p>
                </div>
              ))}

              <h3>Recommendations</h3>
              <ul>
                {monitoringData.recommendations.map((item, index) => (
                  <li key={index}>{item}</li>
                ))}
              </ul>

              <p className="warning-text">
                {monitoringData.engineering_note}
              </p>
            </>
          )}
        </article>

        
        {reportsData && (
          <section className="section reports-section" id="reports">
           <div className="section-heading">
              <div>
                <h2>Reports & KPIs</h2>
                <p>Subsea integrity performance and project overview</p>
              </div>

              <div className="reports-actions">
                <span className="muted-tag">BACKEND CONNECTED</span>

                <div className="report-download-buttons">
                  <button
                    className="download-report-btn"
                    onClick={downloadReport}
                    disabled={!reportsData}
                  >
                    Download Excel
                  </button>

                  <button
                    className="download-pdf-btn"
                    onClick={downloadPdfReport}
                    disabled={!reportsData}
                  >
                    Download PDF
                  </button>
                </div>
              </div>
            </div>
            <div className="reports-kpi-grid">
              <article className="reports-kpi-card">
                <span>Riser Fatigue Damage</span>
                <strong>{reportsData.integrity_summary.riser_fatigue_damage.toFixed(2)}</strong>
                <small>Projected damage index</small>
              </article>

              <article className="reports-kpi-card">
                <span>Mooring Utilisation</span>
                <strong>{reportsData.integrity_summary.mooring_utilisation_percent.toFixed(2)}%</strong>
                <small>Maximum tension utilisation</small>
              </article>

              <article className="reports-kpi-card">
                <span>Pipeline VIV Frequency</span>
                <strong>{reportsData.integrity_summary.pipeline_viv_frequency_hz.toFixed(3)} Hz</strong>
                <small>Preliminary screening result</small>
              </article>

              <article className="reports-kpi-card">
                <span>Inspection Completion</span>
                <strong>{reportsData.maintenance_summary.completion_rate.toFixed(2)}%</strong>
                <small>Inspection performance</small>
              </article>
            </div>

            <div className="reports-overview">
              <div className="reports-overview-header">
                <div>
                  <h3>Project Overview</h3>
                  <p>Asset configuration and operating information</p>
                </div>
                <span>GULF OF MEXICO</span>
              </div>

              <div className="reports-details-grid">
                <div>
                  <small>Company</small>
                  <strong>{reportsData.project.company}</strong>
                </div>
                <div>
                  <small>Water Depth</small>
                  <strong>{reportsData.project.water_depth_m.toLocaleString()} m</strong>
                </div>
                <div>
                  <small>Facility</small>
                  <strong>{reportsData.project.facility}</strong>
                </div>
                <div>
                  <small>Operating History</small>
                  <strong>{reportsData.project.operating_history_years} years</strong>
                </div>
                <div>
                  <small>Production Wells</small>
                  <strong>{reportsData.asset_summary.total_wells}</strong>
                </div>
                <div>
                  <small>Steel Catenary Risers</small>
                  <strong>{reportsData.asset_summary.total_risers}</strong>
                </div>
                <div>
                  <small>Mooring Lines</small>
                  <strong>{reportsData.asset_summary.total_mooring_lines}</strong>
                </div>
                <div>
                  <small>Flowline Network</small>
                  <strong>{reportsData.asset_summary.flowline_network_km} km</strong>
                </div>
              </div>
            </div>

            <div className="reports-maintenance">
              <div>
                <h3>Maintenance Performance</h3>
                <p>Inspection and corrective action summary</p>
              </div>

              <div className="reports-maintenance-stats">
                <div>
                  <strong>{reportsData.maintenance_summary.planned_inspections}</strong>
                  <span>Planned</span>
                </div>
                <div>
                  <strong>{reportsData.maintenance_summary.completed_inspections}</strong>
                  <span>Completed</span>
                </div>
                <div>
                  <strong>{reportsData.maintenance_summary.open_corrective_actions}</strong>
                  <span>Open Actions</span>
                </div>
              </div>
            </div>

            <div className="reports-note">
              <strong>Engineering Review Required</strong>
              <p>{reportsData.data_note}</p>
            </div>
          </section>
        )}




        <footer>
          Group 3 Subsea Integrity Platform · Academic project prototype · Not for operational safety decisions
        </footer>
      </main>
    </div>
  )
}

export default App
