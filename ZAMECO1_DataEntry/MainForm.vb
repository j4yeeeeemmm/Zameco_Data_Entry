Imports System
Imports System.Windows.Forms
Imports System.Drawing
Imports System.IO
Imports System.Reflection
Imports System.Data
Imports OfficeOpenXml
Imports OfficeOpenXml.Style

Public Class MainForm
    Inherits Form

    ' ─── Controls ───────────────────────────────────────────────
    Private WithEvents btnSave        As Button
    Private WithEvents btnExportCSV   As Button
    Private WithEvents btnClear       As Button
    Private WithEvents btnViewRecords As Button
    Private WithEvents btnExportXLSX  As Button
    Private lblTitle                  As Label
    Private lblMonth                  As Label
    Private pnlHeader                 As Panel
    Private pnlFooter                 As Panel
    Private dgvRecords                As DataGridView
    Private tabControl                As TabControl
    Private tabEntry                  As TabPage
    Private tabRecords                As TabPage
    Private statusStrip               As StatusStrip
    Private statusLabel               As ToolStripStatusLabel

    ' Charge input controls
    Private txtAccountNo              As TextBox
    Private txtConsumerName           As TextBox
    Private cmbMonth                  As ComboBox
    Private cmbYear                   As ComboBox
    Private txtKwh                    As TextBox
    Private txtGenCharge              As TextBox
    Private txtTransmission           As TextBox
    Private txtDistribution           As TextBox
    Private txtLifeline               As TextBox
    Private txtSeniorCitizen          As TextBox
    Private txtEvatGeneration         As TextBox
    Private txtEvatTrans              As TextBox
    Private txtEvatSir                As TextBox
    Private lblTotal                  As Label

    ' Data storage
    Private dtRecords As DataTable

    ' ─── Constructor ────────────────────────────────────────────
    Public Sub New()
        InitializeData()
        InitializeComponent()
        SetLicense()
    End Sub

    Private Sub SetLicense()
        ExcelPackage.LicenseContext = LicenseContext.NonCommercial
    End Sub

    ' ─── DataTable Setup ────────────────────────────────────────
    Private Sub InitializeData()
        dtRecords = New DataTable()
        dtRecords.Columns.Add("Account No.",        GetType(String))
        dtRecords.Columns.Add("Consumer Name",      GetType(String))
        dtRecords.Columns.Add("Billing Period",     GetType(String))
        dtRecords.Columns.Add("kWh",                GetType(Double))
        dtRecords.Columns.Add("Gen Charge",         GetType(Double))
        dtRecords.Columns.Add("Transmission",       GetType(Double))
        dtRecords.Columns.Add("Distribution",       GetType(Double))
        dtRecords.Columns.Add("Lifeline",           GetType(Double))
        dtRecords.Columns.Add("Senior Citizen",     GetType(Double))
        dtRecords.Columns.Add("eVAT Generation",    GetType(Double))
        dtRecords.Columns.Add("eVAT Trans",         GetType(Double))
        dtRecords.Columns.Add("eVAT SIR",           GetType(Double))
        dtRecords.Columns.Add("TOTAL",              GetType(Double))
    End Sub

    ' ─── UI Construction ────────────────────────────────────────
    Private Sub InitializeComponent()
        Me.Text            = "ZAMECO I — Electric Data Entry System"
        Me.Size            = New Size(1100, 750)
        Me.StartPosition   = FormStartPosition.CenterScreen
        Me.FormBorderStyle = FormBorderStyle.FixedSingle
        Me.MaximizeBox     = False
        Me.BackColor       = Color.FromArgb(240, 244, 248)
        Me.Font            = New Font("Segoe UI", 9)

        ' ── Header ──────────────────────────────────────────────
        pnlHeader              = New Panel()
        pnlHeader.Dock         = DockStyle.Top
        pnlHeader.Height       = 70
        pnlHeader.BackColor    = Color.FromArgb(0, 82, 155)

        lblTitle               = New Label()
        lblTitle.Text          = "⚡  ZAMECO I   |   Electric Billing Data Entry"
        lblTitle.Font          = New Font("Segoe UI", 15, FontStyle.Bold)
        lblTitle.ForeColor     = Color.White
        lblTitle.AutoSize      = True
        lblTitle.Location      = New Point(20, 20)

        lblMonth               = New Label()
        lblMonth.Text          = "Today: " & DateTime.Now.ToString("MMMM dd, yyyy")
        lblMonth.Font          = New Font("Segoe UI", 9)
        lblMonth.ForeColor     = Color.FromArgb(180, 210, 255)
        lblMonth.AutoSize      = True
        lblMonth.Location      = New Point(22, 48)

        pnlHeader.Controls.Add(lblTitle)
        pnlHeader.Controls.Add(lblMonth)

        ' ── Tab Control ─────────────────────────────────────────
        tabControl             = New TabControl()
        tabControl.Location    = New Point(10, 80)
        tabControl.Size        = New Size(1070, 590)
        tabControl.Font        = New Font("Segoe UI", 9, FontStyle.Bold)

        tabEntry               = New TabPage("📝  Data Entry")
        tabEntry.BackColor     = Color.FromArgb(240, 244, 248)
        tabRecords             = New TabPage("📋  Records Viewer")
        tabRecords.BackColor   = Color.White

        BuildEntryTab()
        BuildRecordsTab()

        tabControl.TabPages.Add(tabEntry)
        tabControl.TabPages.Add(tabRecords)

        ' ── Status Strip ────────────────────────────────────────
        statusStrip            = New StatusStrip()
        statusStrip.BackColor  = Color.FromArgb(0, 82, 155)
        statusLabel            = New ToolStripStatusLabel("Ready — ZAMECO I Data Entry System v1.0")
        statusLabel.ForeColor  = Color.White
        statusStrip.Items.Add(statusLabel)

        Me.Controls.Add(pnlHeader)
        Me.Controls.Add(tabControl)
        Me.Controls.Add(statusStrip)
    End Sub

    ' ─── Entry Tab ──────────────────────────────────────────────
    Private Sub BuildEntryTab()
        Dim y As Integer = 20

        ' Consumer Info Group
        Dim grpConsumer        = MakeGroup("Consumer Information", 10, y, 500, 110)
        AddLabelField(grpConsumer, "Account No.:",    10,  30, txtAccountNo)
        AddLabelField(grpConsumer, "Consumer Name:",  10,  70, txtConsumerName)

        ' Billing Period Group
        Dim grpPeriod          = MakeGroup("Billing Period", 530, y, 500, 110)
        Dim lblMo              = New Label() : lblMo.Text = "Month:" : lblMo.Location = New Point(10, 35) : lblMo.AutoSize = True : grpPeriod.Controls.Add(lblMo)
        cmbMonth               = New ComboBox()
        cmbMonth.Location      = New Point(80, 32)
        cmbMonth.Width         = 130
        cmbMonth.DropDownStyle = ComboBoxStyle.DropDownList
        cmbMonth.Items.AddRange(New Object() {"January","February","March","April","May","June","July","August","September","October","November","December"})
        cmbMonth.SelectedIndex = DateTime.Now.Month - 1
        grpPeriod.Controls.Add(cmbMonth)

        Dim lblYr              = New Label() : lblYr.Text = "Year:" : lblYr.Location = New Point(10, 75) : lblYr.AutoSize = True : grpPeriod.Controls.Add(lblYr)
        cmbYear                = New ComboBox()
        cmbYear.Location       = New Point(80, 72)
        cmbYear.Width          = 100
        cmbYear.DropDownStyle  = ComboBoxStyle.DropDownList
        For yr As Integer = 2020 To DateTime.Now.Year + 2
            cmbYear.Items.Add(yr.ToString())
        Next
        cmbYear.SelectedItem   = DateTime.Now.Year.ToString()
        grpPeriod.Controls.Add(cmbYear)

        y += 130

        ' Charges Group
        Dim grpCharges         = MakeGroup("Billing Charges (PHP)", 10, y, 1030, 250)
        Dim col1x As Integer = 10
        Dim col2x As Integer = 350
        Dim col3x As Integer = 680
        AddChargeField(grpCharges, "kWh Consumed:",         col1x, 30,  txtKwh)
        AddChargeField(grpCharges, "Generation Charge:",    col1x, 75,  txtGenCharge)
        AddChargeField(grpCharges, "Transmission:",         col1x, 120, txtTransmission)
        AddChargeField(grpCharges, "Distribution:",         col1x, 165, txtDistribution)
        AddChargeField(grpCharges, "Lifeline Subsidy:",     col2x, 30,  txtLifeline)
        AddChargeField(grpCharges, "Senior Citizen Disc.:", col2x, 75,  txtSeniorCitizen)
        AddChargeField(grpCharges, "eVAT Generation:",      col2x, 120, txtEvatGeneration)
        AddChargeField(grpCharges, "eVAT Transmission:",    col3x, 30,  txtEvatTrans)
        AddChargeField(grpCharges, "eVAT SIR:",             col3x, 75,  txtEvatSir)

        ' Total Display
        lblTotal               = New Label()
        lblTotal.Text          = "TOTAL:  ₱ 0.00"
        lblTotal.Font          = New Font("Segoe UI", 13, FontStyle.Bold)
        lblTotal.ForeColor     = Color.FromArgb(0, 82, 155)
        lblTotal.AutoSize      = True
        lblTotal.Location      = New Point(col3x, 140)
        grpCharges.Controls.Add(lblTotal)

        y += 270

        ' Action Buttons
        btnSave        = MakeButton("💾  Save Record",    10,  y, Color.FromArgb(0, 122, 204), Color.White)
        btnClear       = MakeButton("🗑  Clear Fields",   200, y, Color.FromArgb(108, 117, 125), Color.White)
        btnExportXLSX  = MakeButton("📊  Export .XLSX",  390, y, Color.FromArgb(33, 136, 56), Color.White)
        btnExportCSV   = MakeButton("📄  Export .CSV",   580, y, Color.FromArgb(23, 162, 184), Color.White)

        tabEntry.Controls.Add(grpConsumer)
        tabEntry.Controls.Add(grpPeriod)
        tabEntry.Controls.Add(grpCharges)
        tabEntry.Controls.Add(btnSave)
        tabEntry.Controls.Add(btnClear)
        tabEntry.Controls.Add(btnExportXLSX)
        tabEntry.Controls.Add(btnExportCSV)

        ' Wire up auto-total on text change
        For Each tb As TextBox In {txtGenCharge, txtTransmission, txtDistribution, txtLifeline, txtSeniorCitizen, txtEvatGeneration, txtEvatTrans, txtEvatSir}
            AddHandler tb.TextChanged, AddressOf RecalcTotal
        Next
    End Sub

    ' ─── Records Tab ────────────────────────────────────────────
    Private Sub BuildRecordsTab()
        dgvRecords                      = New DataGridView()
        dgvRecords.Dock                 = DockStyle.Fill
        dgvRecords.AutoSizeColumnsMode  = DataGridViewAutoSizeColumnsMode.AllCells
        dgvRecords.ReadOnly             = True
        dgvRecords.AllowUserToAddRows   = False
        dgvRecords.BackgroundColor      = Color.White
        dgvRecords.BorderStyle          = BorderStyle.None
        dgvRecords.RowHeadersVisible    = False
        dgvRecords.SelectionMode        = DataGridViewSelectionMode.FullRowSelect
        dgvRecords.AlternatingRowsDefaultCellStyle.BackColor = Color.FromArgb(235, 243, 255)
        dgvRecords.ColumnHeadersDefaultCellStyle.BackColor   = Color.FromArgb(0, 82, 155)
        dgvRecords.ColumnHeadersDefaultCellStyle.ForeColor   = Color.White
        dgvRecords.ColumnHeadersDefaultCellStyle.Font        = New Font("Segoe UI", 9, FontStyle.Bold)
        dgvRecords.EnableHeadersVisualStyles                 = False
        dgvRecords.DataSource            = dtRecords
        tabRecords.Controls.Add(dgvRecords)
    End Sub

    ' ─── Helpers ────────────────────────────────────────────────
    Private Function MakeGroup(title As String, x As Integer, y As Integer, w As Integer, h As Integer) As GroupBox
        Dim g       = New GroupBox()
        g.Text      = title
        g.Font      = New Font("Segoe UI", 9, FontStyle.Bold)
        g.ForeColor = Color.FromArgb(0, 82, 155)
        g.Location  = New Point(x, y)
        g.Size      = New Size(w, h)
        g.BackColor = Color.White
        Return g
    End Function

    Private Sub AddLabelField(parent As Control, labelText As String, x As Integer, y As Integer, ByRef tb As TextBox)
        Dim lbl       = New Label()
        lbl.Text      = labelText
        lbl.Location  = New Point(x, y + 3)
        lbl.AutoSize  = True
        tb            = New TextBox()
        tb.Location   = New Point(x + 130, y)
        tb.Width      = 340
        tb.Font       = New Font("Segoe UI", 9)
        parent.Controls.Add(lbl)
        parent.Controls.Add(tb)
    End Sub

    Private Sub AddChargeField(parent As Control, labelText As String, x As Integer, y As Integer, ByRef tb As TextBox)
        Dim lbl       = New Label()
        lbl.Text      = labelText
        lbl.Location  = New Point(x, y + 3)
        lbl.AutoSize  = True
        lbl.Width     = 170
        tb            = New TextBox()
        tb.Location   = New Point(x + 180, y)
        tb.Width      = 120
        tb.Font       = New Font("Segoe UI", 9)
        tb.TextAlign  = HorizontalAlignment.Right
        tb.Text       = "0.00"
        parent.Controls.Add(lbl)
        parent.Controls.Add(tb)
    End Sub

    Private Function MakeButton(text As String, x As Integer, y As Integer, bg As Color, fg As Color) As Button
        Dim btn         = New Button()
        btn.Text        = text
        btn.Location    = New Point(x, y)
        btn.Size        = New Size(170, 42)
        btn.BackColor   = bg
        btn.ForeColor   = fg
        btn.FlatStyle   = FlatStyle.Flat
        btn.FlatAppearance.BorderSize = 0
        btn.Font        = New Font("Segoe UI", 9, FontStyle.Bold)
        btn.Cursor      = Cursors.Hand
        Return btn
    End Function

    ' ─── Auto-Total ─────────────────────────────────────────────
    Private Sub RecalcTotal(sender As Object, e As EventArgs)
        Dim total As Double = 0
        For Each tb As TextBox In {txtGenCharge, txtTransmission, txtDistribution, txtLifeline, txtSeniorCitizen, txtEvatGeneration, txtEvatTrans, txtEvatSir}
            Dim v As Double
            If Double.TryParse(tb.Text, v) Then total += v
        Next
        lblTotal.Text = "TOTAL:  ₱ " & total.ToString("N2")
    End Sub

    ' ─── Validate ───────────────────────────────────────────────
    Private Function ValidateInputs() As Boolean
        If String.IsNullOrWhiteSpace(txtAccountNo.Text) Then
            MsgBox("Account No. is required.", MsgBoxStyle.Exclamation) : Return False
        End If
        If String.IsNullOrWhiteSpace(txtConsumerName.Text) Then
            MsgBox("Consumer Name is required.", MsgBoxStyle.Exclamation) : Return False
        End If
        Return True
    End Function

    Private Function ParseDbl(tb As TextBox) As Double
        Dim v As Double
        Double.TryParse(tb.Text, v)
        Return v
    End Function

    ' ─── Save Button ────────────────────────────────────────────
    Private Sub btnSave_Click(sender As Object, e As EventArgs) Handles btnSave.Click
        If Not ValidateInputs() Then Return
        Dim period As String = cmbMonth.SelectedItem.ToString() & " " & cmbYear.SelectedItem.ToString()
        Dim total As Double = ParseDbl(txtGenCharge) + ParseDbl(txtTransmission) + ParseDbl(txtDistribution) +
                              ParseDbl(txtLifeline) + ParseDbl(txtSeniorCitizen) + ParseDbl(txtEvatGeneration) +
                              ParseDbl(txtEvatTrans) + ParseDbl(txtEvatSir)
        dtRecords.Rows.Add(
            txtAccountNo.Text.Trim(),
            txtConsumerName.Text.Trim(),
            period,
            ParseDbl(txtKwh),
            ParseDbl(txtGenCharge),
            ParseDbl(txtTransmission),
            ParseDbl(txtDistribution),
            ParseDbl(txtLifeline),
            ParseDbl(txtSeniorCitizen),
            ParseDbl(txtEvatGeneration),
            ParseDbl(txtEvatTrans),
            ParseDbl(txtEvatSir),
            total
        )
        statusLabel.Text = "✔  Record saved for " & txtConsumerName.Text & " — " & period
        tabControl.SelectedTab = tabRecords
    End Sub

    ' ─── Clear Button ───────────────────────────────────────────
    Private Sub btnClear_Click(sender As Object, e As EventArgs) Handles btnClear.Click
        txtAccountNo.Clear() : txtConsumerName.Clear() : txtKwh.Clear()
        For Each tb As TextBox In {txtGenCharge, txtTransmission, txtDistribution, txtLifeline, txtSeniorCitizen, txtEvatGeneration, txtEvatTrans, txtEvatSir}
            tb.Text = "0.00"
        Next
        lblTotal.Text = "TOTAL:  ₱ 0.00"
        statusLabel.Text = "Fields cleared."
    End Sub

    ' ─── Export XLSX ────────────────────────────────────────────
    Private Sub btnExportXLSX_Click(sender As Object, e As EventArgs) Handles btnExportXLSX.Click
        If dtRecords.Rows.Count = 0 Then MsgBox("No records to export.", MsgBoxStyle.Information) : Return
        Dim dlg As New SaveFileDialog()
        dlg.Filter   = "Excel Files (*.xlsx)|*.xlsx"
        dlg.FileName = "ZAMECO1_Billing_" & DateTime.Now.ToString("yyyyMMdd")
        If dlg.ShowDialog() <> DialogResult.OK Then Return

        Using pkg As New ExcelPackage()
            Dim ws = pkg.Workbook.Worksheets.Add("ZAMECO I Billing")

            ' Title
            ws.Cells("A1:M1").Merge = True
            ws.Cells("A1").Value = "ZAMBALES I ELECTRIC COOPERATIVE (ZAMECO I) — BILLING DATA"
            ws.Cells("A1").Style.Font.Bold = True
            ws.Cells("A1").Style.Font.Size = 13
            ws.Cells("A1").Style.HorizontalAlignment = ExcelHorizontalAlignment.Center
            ws.Cells("A1").Style.Font.Color.SetColor(Color.FromArgb(0, 82, 155))

            ws.Cells("A2:M2").Merge = True
            ws.Cells("A2").Value = "Generated: " & DateTime.Now.ToString("MMMM dd, yyyy hh:mm tt")
            ws.Cells("A2").Style.HorizontalAlignment = ExcelHorizontalAlignment.Center
            ws.Cells("A2").Style.Font.Italic = True

            ' Headers
            Dim headers() As String = {"Account No.", "Consumer Name", "Billing Period", "kWh", "Gen Charge", "Transmission", "Distribution", "Lifeline", "Senior Citizen", "eVAT Gen", "eVAT Trans", "eVAT SIR", "TOTAL"}
            For i As Integer = 0 To headers.Length - 1
                Dim cell = ws.Cells(4, i + 1)
                cell.Value = headers(i)
                cell.Style.Font.Bold = True
                cell.Style.Fill.PatternType = ExcelFillStyle.Solid
                cell.Style.Fill.BackgroundColor.SetColor(Color.FromArgb(0, 82, 155))
                cell.Style.Font.Color.SetColor(Color.White)
                cell.Style.HorizontalAlignment = ExcelHorizontalAlignment.Center
                cell.Style.Border.BorderAround(ExcelBorderStyle.Thin)
            Next

            ' Data rows
            For r As Integer = 0 To dtRecords.Rows.Count - 1
                Dim dr = dtRecords.Rows(r)
                For c As Integer = 0 To 12
                    Dim cell = ws.Cells(r + 5, c + 1)
                    cell.Value = dr(c)
                    If c >= 3 Then cell.Style.Numberformat.Format = "#,##0.00"
                    If r Mod 2 = 0 Then
                        cell.Style.Fill.PatternType = ExcelFillStyle.Solid
                        cell.Style.Fill.BackgroundColor.SetColor(Color.FromArgb(235, 243, 255))
                    End If
                    cell.Style.Border.BorderAround(ExcelBorderStyle.Hair)
                Next
                ' Highlight TOTAL column
                ws.Cells(r + 5, 13).Style.Font.Bold = True
                ws.Cells(r + 5, 13).Style.Font.Color.SetColor(Color.FromArgb(0, 82, 155))
            Next

            ' Grand Total Row
            Dim lastRow As Integer = dtRecords.Rows.Count + 5
            ws.Cells(lastRow, 1, lastRow, 3).Merge = True
            ws.Cells(lastRow, 1).Value = "GRAND TOTAL"
            ws.Cells(lastRow, 1).Style.Font.Bold = True
            For c As Integer = 4 To 13
                Dim col As String = ChrW(64 + c).ToString()
                ws.Cells(lastRow, c).Formula = $"=SUM({col}5:{col}{lastRow - 1})"
                ws.Cells(lastRow, c).Style.Font.Bold = True
                ws.Cells(lastRow, c).Style.Numberformat.Format = "#,##0.00"
                ws.Cells(lastRow, c).Style.Fill.PatternType = ExcelFillStyle.Solid
                ws.Cells(lastRow, c).Style.Fill.BackgroundColor.SetColor(Color.FromArgb(255, 230, 153))
            Next

            ws.Cells(ws.Dimension.Address).AutoFitColumns()
            pkg.SaveAs(New IO.FileInfo(dlg.FileName))
        End Using

        MsgBox("XLSX exported successfully!", MsgBoxStyle.Information)
        statusLabel.Text = "✔  Exported XLSX → " & dlg.FileName
    End Sub

    ' ─── Export CSV ─────────────────────────────────────────────
    Private Sub btnExportCSV_Click(sender As Object, e As EventArgs) Handles btnExportCSV.Click
        If dtRecords.Rows.Count = 0 Then MsgBox("No records to export.", MsgBoxStyle.Information) : Return
        Dim dlg As New SaveFileDialog()
        dlg.Filter   = "CSV Files (*.csv)|*.csv"
        dlg.FileName = "ZAMECO1_Billing_" & DateTime.Now.ToString("yyyyMMdd")
        If dlg.ShowDialog() <> DialogResult.OK Then Return

        Dim sb As New System.Text.StringBuilder()
        Dim headers() As String = {"Account No.","Consumer Name","Billing Period","kWh","Gen Charge","Transmission","Distribution","Lifeline","Senior Citizen","eVAT Gen","eVAT Trans","eVAT SIR","TOTAL"}
        sb.AppendLine(String.Join(",", headers))
        For Each row As DataRow In dtRecords.Rows
            Dim vals = row.ItemArray.Select(Function(v) If(TypeOf v Is String, """" & v.ToString() & """", v.ToString())).ToArray()
            sb.AppendLine(String.Join(",", vals))
        Next
        File.WriteAllText(dlg.FileName, sb.ToString())
        MsgBox("CSV exported successfully!", MsgBoxStyle.Information)
        statusLabel.Text = "✔  Exported CSV → " & dlg.FileName
    End Sub

End Class

Module Program
    <STAThread>
    Sub Main()
        Application.EnableVisualStyles()
        Application.SetCompatibleTextRenderingDefault(False)
        Application.Run(New MainForm())
    End Sub
End Module
