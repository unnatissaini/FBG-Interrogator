

Imports System
Imports System.IO
Imports System.IO.Ports
Imports System.Reflection
Imports System.Windows.Forms
Imports ClosedXML.Excel
Imports ScottPlot
Imports ScottPlot.WinForms
Imports SC = ScottPlot.Color
Public Class Form1
    Inherits Form
    Private autoScrollEnabled As Boolean = True

    ' --- reduce flicker for all controls ---
    Protected Overrides ReadOnly Property CreateParams As CreateParams
        Get
            Dim cp = MyBase.CreateParams
            cp.ExStyle = cp.ExStyle Or &H2000000 ' WS_EX_COMPOSITED
            Return cp
        End Get
    End Property
    Private serialBuffer As String = ""
    ' --- Smooth table scroll support ---
    Private WithEvents TimerTableScroll As New Timer() With {.Interval = 16} ' ~60 FPS
    Private pendingScrollIndex() As Integer

    ''
    Private tableBuffer As New List(Of FbgData)()
    Private processQueue As New Queue(Of Long()) ' holds numeric values for processing

    ' UI - top controls
    Private comboBoxPorts As New ComboBox()
    Private btnConnect As New Button()
    Private btnSave As New Button()
    Private btnSendL As New Button()
    Private btnSendG As New Button()
    Private btnSendS As New Button()
    Private btnReset As New Button()
    Private txtCommand As New TextBox()

    ' Layout containers
    Private mainTable As New TableLayoutPanel()
    Private topFlow As New FlowLayoutPanel()
    Private middleSplit As New SplitContainer()
    Private rightTablesLayout As New TableLayoutPanel()
    Private formsPlot1 As New FormsPlot()
    Private textBoxLog As New TextBox()

    ' DataGridViews (one per channel)

    Private dgvCh() As DataGridView


    ' Serial & data
    Private serialPort As SerialPort
    Private readQueue As New Queue(Of String)
    Private dataList As New List(Of FbgData)                         ' final rows saved into CSV
    Private continuousList As New List(Of String)                    ' raw bracket strings
    Private currentIndex As Integer = 1

    ' Config
    'Private ReadOnly DefaultChannels As Integer = 4
    'Private ReadOnly MaxPlotPoints As Integer = 2000                'Changed this 2000 to 256 in next line!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
    Private ReadOnly MaxPlotPoints As Integer = 200


    Private baselineReady As Boolean = False
    Private waitingForBaseline As Boolean = False
    Private baselineCollectCount As Integer = 0
    Private baselineSet As Boolean = False


    ' Temp snapshot builder (holds latest values until we store)
    Private tempData As New FbgData()

    ' Timer for UI update
    Private timerPlot As New Timer() With {.Interval = 5}

    ' Disturbance detection threshold (adjustable)
    Private disturbanceThreshold As Integer = 50                     'changed threshold from 100 to 50!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!

    Private ReadOnly MaxSensors As Integer = 8          ' Maximum sensors supported
    Private ActiveChannels As Integer = 4               ' Will be updated dynamically after calibration
    Private plotData(MaxSensors - 1)() As Double
    Private plotFlags(MaxSensors - 1)() As Boolean
    Private baseline(MaxSensors - 1) As Integer
    Private chInDisturbance(MaxSensors - 1) As Boolean
    Private chWidthCounter(MaxSensors - 1) As Integer
    Private chFromLastCounter(MaxSensors - 1) As Integer
    Private chLastDisturbanceIndex(MaxSensors - 1) As Integer

    Private nudThreshold As NumericUpDown

    Public Sub New()
        Text = "FBG Interrogator"
        WindowState = FormWindowState.Maximized

        ' 1. ALLOCATE BUFFERS FIRST 
        For i As Integer = 0 To ActiveChannels - 1
            plotData(i) = New Double(MaxPlotPoints - 1) {}
            plotFlags(i) = New Boolean(MaxPlotPoints - 1) {}
        Next

        ' 2. Setup overall layout and controls (calls SetupPlot, which references the initialized buffers)
        SetupLayout()

        ' 3. Call SetupPlot AFTER the buffers are allocated
        SetupPlot()
        ' --- 💡 Initialize smooth scroll system for DataGridViews ---
        ReDim pendingScrollIndex(ActiveChannels - 1)
        For i As Integer = 0 To ActiveChannels - 1
            pendingScrollIndex(i) = -1
        Next

        TimerTableScroll.Start() ' Start smooth table scroll animation

        ' --- (Optional but recommended) style DataGridViews ---
        StyleTables()

        RefreshComPorts()
        AddHandler timerPlot.Tick, AddressOf TimerPlot_Tick
        timerPlot.Start()
        AddHandler Me.FormClosing, AddressOf Form1_FormClosing
    End Sub

    Private Sub SetupLayout()
        ' Main table: 3 rows (top controls, middle split, bottom plot)
        mainTable.Dock = DockStyle.Fill
        mainTable.ColumnCount = 1
        mainTable.RowCount = 3
        mainTable.RowStyles.Add(New RowStyle(SizeType.AutoSize))                    ' top
        mainTable.RowStyles.Add(New RowStyle(SizeType.Percent, 50.0F))              ' middle (upper half)
        mainTable.RowStyles.Add(New RowStyle(SizeType.Percent, 50.0F))              ' bottom (lower half)
        Controls.Add(mainTable)

        ' --- Top flow (controls) ---
        topFlow.Dock = DockStyle.Fill
        topFlow.AutoSize = True
        topFlow.FlowDirection = FlowDirection.LeftToRight
        topFlow.Padding = New Padding(6)
        mainTable.Controls.Add(topFlow, 0, 0)

        ' Ports combo
        comboBoxPorts.Width = 120
        topFlow.Controls.Add(comboBoxPorts)

        ' connect
        btnConnect.Text = "Connect"
        AddHandler btnConnect.Click, AddressOf btnConnect_Click
        topFlow.Controls.Add(btnConnect)

        ' Save
        btnSave.Text = "Save"
        AddHandler btnSave.Click, AddressOf btnSave_Click
        topFlow.Controls.Add(btnSave)

        ' Send L
        btnSendL.Text = "Send 'L'"
        AddHandler btnSendL.Click, Sub() SendCommand("L")
        topFlow.Controls.Add(btnSendL)

        ' Send G
        btnSendG.Text = "Send 'G'"
        AddHandler btnSendG.Click, Sub()
                                       SendCommand("G")
                                       ' begin baseline capture
                                       waitingForBaseline = True
                                       baselineCollectCount = 0
                                       baselineReady = False
                                       'Log("Waiting for baseline values from Arduino...")
                                       autoScrollEnabled = True
                                   End Sub
        topFlow.Controls.Add(btnSendG)

        ' Send S
        btnSendS.Text = "Send 'S'"
        AddHandler btnSendS.Click, Sub()
                                       ' Send the command
                                       SendCommand("S")

                                       ' Clear the table buffer so user can scroll manually
                                       SyncLock tableBuffer
                                           tableBuffer.Clear()
                                       End SyncLock

                                       ' Disable auto-scroll
                                       autoScrollEnabled = False

                                       Log("Data capture stopped. You can now scroll manually.")
                                   End Sub

        topFlow.Controls.Add(btnSendS)


        ' Reset Arduino
        btnReset.Text = "Reset Arduino"
        AddHandler btnReset.Click, Sub() ResetArduino()
        topFlow.Controls.Add(btnReset)


        ' Command text
        txtCommand.Width = 180
        AddHandler txtCommand.KeyDown, AddressOf txtCommand_KeyDown
        topFlow.Controls.Add(txtCommand)

        ' --- Disturbance threshold NumericUpDown ---
        nudThreshold = New System.Windows.Forms.NumericUpDown()
        nudThreshold.Minimum = 1           ' 1%
        nudThreshold.Maximum = 100         ' 100%
        nudThreshold.Value = My.Settings.LastThreshold          ' Load saved value
        nudThreshold.DecimalPlaces = 1
        nudThreshold.Increment = 0.5D
        nudThreshold.Width = 80
        nudThreshold.TextAlign = System.Windows.Forms.HorizontalAlignment.Right

        Dim lblThreshold As New System.Windows.Forms.Label()
        lblThreshold.Text = "Disturbance %:"
        lblThreshold.AutoSize = True
        lblThreshold.TextAlign = System.Drawing.ContentAlignment.MiddleCenter
        lblThreshold.Padding = New Padding(5, 8, 0, 0)

        topFlow.Controls.Add(lblThreshold)
        topFlow.Controls.Add(nudThreshold)



        ' --- Middle split (log left, 4 DGVs right) ---
        middleSplit.Dock = DockStyle.Fill
        middleSplit.Orientation = System.Windows.Forms.Orientation.Vertical
        middleSplit.SplitterDistance = CInt(Me.Width * 0.6) ' default, will adjust on resize

        ' Left: log
        Dim leftPanel As New Panel()
        leftPanel.Dock = DockStyle.Fill
        textBoxLog.Dock = DockStyle.Fill
        textBoxLog.Multiline = True
        textBoxLog.ScrollBars = ScrollBars.Vertical
        textBoxLog.ReadOnly = True
        leftPanel.Controls.Add(textBoxLog)
        middleSplit.Panel1.Controls.Add(leftPanel)

        ReDim dgvCh(MaxSensors - 1)


        ' Right: four DataGridViews horizontally
        rightTablesLayout.Dock = DockStyle.Fill
        rightTablesLayout.ColumnCount = ActiveChannels
        rightTablesLayout.RowCount = 1
        For i As Integer = 0 To ActiveChannels - 1
            rightTablesLayout.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 100.0F / ActiveChannels))
        Next

        ' Create DataGridViews
        For ch As Integer = 0 To ActiveChannels - 1
            Dim dgv As New DataGridView()
            dgv.Dock = DockStyle.Fill
            dgv.ReadOnly = True
            dgv.AllowUserToAddRows = False
            dgv.AllowUserToDeleteRows = False

            dgv.RowHeadersVisible = False
            dgv.SelectionMode = DataGridViewSelectionMode.FullRowSelect
            dgv.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill
            dgv.ColumnCount = 5
            dgv.Columns(0).Name = "Index"
            dgv.Columns(1).Name = "Value"
            dgv.Columns(2).Name = "Delta"
            dgv.Columns(3).Name = "Width"
            dgv.Columns(4).Name = "FromLast"

            ' header text like "CH0"
            dgv.TopLeftHeaderCell.Value = $"CH{ch}"

            ' style header background color to match channel color
            Dim headerStyle As New DataGridViewCellStyle()
            Select Case ch
                Case 0
                    headerStyle.BackColor = System.Drawing.Color.FromArgb(255, 200, 200)
                Case 1
                    headerStyle.BackColor = System.Drawing.Color.FromArgb(200, 255, 200)
                Case 2
                    headerStyle.BackColor = System.Drawing.Color.FromArgb(200, 200, 255)
                Case 3
                    headerStyle.BackColor = System.Drawing.Color.FromArgb(255, 230, 180)
            End Select
            dgv.ColumnHeadersDefaultCellStyle = headerStyle

            dgvCh(ch) = dgv
            rightTablesLayout.Controls.Add(dgv, ch, 0)
        Next
        For Each dgv In dgvCh
            If dgv IsNot Nothing Then
                dgv.DoubleBuffered(True)
                dgv.EnableHeadersVisualStyles = False
                dgv.SuspendLayout()
            End If
        Next

        For ch As Integer = 0 To ActiveChannels - 1
            Dim dgv = dgvCh(ch)
            If dgv IsNot Nothing Then
                AddHandler dgv.Scroll, AddressOf Dgv_Scroll
            End If
        Next

        middleSplit.Panel2.Controls.Add(rightTablesLayout)
        mainTable.Controls.Add(middleSplit, 0, 1)

        ' --- Bottom: plot ---
        formsPlot1.Dock = DockStyle.Fill
        mainTable.Controls.Add(formsPlot1, 0, 2)

        ' handle resize so splitter uses percent width
        AddHandler Me.Resize, Sub(sender, e)
                                  If Not Me.ClientSize.Width = 0 Then
                                      middleSplit.SplitterDistance = CInt(Me.ClientSize.Width * 0.6)
                                  End If
                              End Sub
    End Sub
    Private Sub Dgv_Scroll(sender As Object, e As ScrollEventArgs)
        ' If the user scrolls, stop auto-scrolling
        If e.Type = ScrollEventType.ThumbTrack OrElse e.Type = ScrollEventType.EndScroll Then
            autoScrollEnabled = False
        End If
    End Sub


    ' Keep one persistent signal per channel to avoid flicker
    Private plotSignals(MaxSensors - 1) As ScottPlot.Plottables.Signal


    Private Sub SetupPlot()
        If formsPlot1 Is Nothing Then Return

        formsPlot1.Plot.Clear() ' Remove old signals

        ' Recreate plotSignals array for exactly ActiveChannels
        ReDim plotSignals(ActiveChannels - 1)

        ' Ensure plotData arrays exist
        For ch As Integer = 0 To ActiveChannels - 1
            If plotData(ch) Is Nothing OrElse plotData(ch).Length <> MaxPlotPoints Then
                plotData(ch) = New Double(MaxPlotPoints - 1) {}
            End If
        Next

        ' Define colors for channels
        Dim colors() As SC = {
        SC.FromHex("#FF0000"), SC.FromHex("#008000"),
        SC.FromHex("#0000FF"), SC.FromHex("#FFA500"),
        SC.FromHex("#800080"), SC.FromHex("#00FFFF"),
        SC.FromHex("#FFC0CB"), SC.FromHex("#A52A2A")
    }

        ' Add signals for active channels only
        For ch As Integer = 0 To ActiveChannels - 1
            plotSignals(ch) = formsPlot1.Plot.Add.Signal(plotData(ch))
            plotSignals(ch).LegendText = $"Ch{ch}"
            plotSignals(ch).Color = colors(ch)
            plotSignals(ch).MaxRenderIndex = MaxPlotPoints - 1
        Next

        formsPlot1.Plot.Legend.IsVisible = True
        formsPlot1.Refresh()
    End Sub



    Private Sub RefreshComPorts()
        comboBoxPorts.Items.Clear()
        comboBoxPorts.Items.AddRange(SerialPort.GetPortNames())
        If comboBoxPorts.Items.Count > 0 Then comboBoxPorts.SelectedIndex = 0
    End Sub

    ' ---------- Serial connect / receive ----------
    Private Sub btnConnect_Click(sender As Object, e As EventArgs)
        If comboBoxPorts.SelectedItem Is Nothing Then
            MessageBox.Show("Select COM port first.")
            Return
        End If
        ConnectSerial(comboBoxPorts.SelectedItem.ToString())
    End Sub

    Private Sub ConnectSerial(portName As String, Optional baudRate As Integer = 74880)
        Try
            If serialPort IsNot Nothing AndAlso serialPort.IsOpen Then
                serialPort.Close()
            End If
            serialPort = New SerialPort(portName, baudRate)
            serialPort.NewLine = vbLf
            AddHandler serialPort.DataReceived, AddressOf SerialPort_DataReceived
            ' --- Toggle DTR to reset Arduino automatically ---
            serialPort.DtrEnable = True
            serialPort.Open()
            serialPort.DtrEnable = False          ' Briefly low
            Threading.Thread.Sleep(120)           ' Wait for Arduino to reset
            serialPort.DtrEnable = True           ' High again

            Log($"Connected and Arduino set on {portName}")
        Catch ex As Exception
            MessageBox.Show("Open port failed: " & ex.Message)
        End Try
    End Sub

    Private Sub SerialPort_DataReceived(sender As Object, e As SerialDataReceivedEventArgs)
        Try
            Dim incoming As String = serialPort.ReadExisting()
            serialBuffer &= incoming

            ' Split into lines
            Dim lines() As String = serialBuffer.Split({vbLf}, StringSplitOptions.None)

            ' Keep the last incomplete line in buffer
            serialBuffer = lines.Last()

            ' Process all complete lines
            For i As Integer = 0 To lines.Length - 2
                Dim line = lines(i).Trim()
                If line.Length > 0 Then
                    SyncLock readQueue
                        readQueue.Enqueue(line)
                    End SyncLock
                End If
            Next

        Catch ex As Exception
            ' ignore read errors
            Log($"Data recieved error in reading:" & ex.Message)
        End Try
    End Sub




    Private Sub ProcessData()
        If processQueue.Count = 0 Then Exit Sub

        SyncLock processQueue
            While processQueue.Count > 0
                Dim parts = processQueue.Dequeue()

                If parts.Length < ActiveChannels Then Continue While

                tempData.Index = currentIndex
                currentIndex += 1

                'Dim thresholdPercent As Double = 0.05
                ' Use the user-selected threshold from NumericUpDown
                Dim thresholdPercent As Double = nudThreshold.Value / 100D


                For ch As Integer = 0 To ActiveChannels - 1
                    Dim currentVal = parts(ch)
                    If Not baselineSet Then baseline(ch) = currentVal
                    Dim delta = currentVal - baseline(ch)
                    Dim deltaPercent As Double = Math.Abs(delta) / baseline(ch)

                    ' --- Disturbance logic ---
                    If deltaPercent >= thresholdPercent Then
                        chInDisturbance(ch) = True
                        chWidthCounter(ch) += 1
                        chFromLastCounter(ch) = 0
                    Else
                        If chInDisturbance(ch) Then
                            chInDisturbance(ch) = False
                            chWidthCounter(ch) = 0
                            chFromLastCounter(ch) = 1
                        Else
                            If chFromLastCounter(ch) > 0 Then chFromLastCounter(ch) += 1
                        End If
                    End If

                    ' --- Fill tempData ---
                    Select Case ch
                        Case 0
                            tempData.Ch0_Val = currentVal
                            tempData.Ch0_Delta = delta
                            tempData.Ch0_Width = If(chWidthCounter(ch) > 0, chWidthCounter(ch), Nothing)
                            tempData.Ch0_FromLast = If(chFromLastCounter(ch) > 0, chFromLastCounter(ch), Nothing)
                        Case 1
                            tempData.Ch1_Val = currentVal
                            tempData.Ch1_Delta = delta
                            tempData.Ch1_Width = If(chWidthCounter(ch) > 0, chWidthCounter(ch), Nothing)
                            tempData.Ch1_FromLast = If(chFromLastCounter(ch) > 0, chFromLastCounter(ch), Nothing)
                        Case 2
                            tempData.Ch2_Val = currentVal
                            tempData.Ch2_Delta = delta
                            tempData.Ch2_Width = If(chWidthCounter(ch) > 0, chWidthCounter(ch), Nothing)
                            tempData.Ch2_FromLast = If(chFromLastCounter(ch) > 0, chFromLastCounter(ch), Nothing)
                        Case 3
                            tempData.Ch3_Val = currentVal
                            tempData.Ch3_Delta = delta
                            tempData.Ch3_Width = If(chWidthCounter(ch) > 0, chWidthCounter(ch), Nothing)
                            tempData.Ch3_FromLast = If(chFromLastCounter(ch) > 0, chFromLastCounter(ch), Nothing)
                    End Select

                    ' --- Update plot buffer ---
                    Array.Copy(plotData(ch), 1, plotData(ch), 0, MaxPlotPoints - 1)
                    plotData(ch)(MaxPlotPoints - 1) = currentVal
                Next

                ' Add snapshot to table buffer
                SyncLock tableBuffer
                    tableBuffer.Add(tempData.Clone())
                End SyncLock
            End While
        End SyncLock
    End Sub


    ' ---------- Commands ----------
    Private Sub SendCommand(cmd As String)
        If serialPort IsNot Nothing AndAlso serialPort.IsOpen Then
            If cmd = "RESET" Then
                ResetArduino()
            Else
                Try
                    serialPort.WriteLine(cmd)
                    Log($"Sent command: {cmd}")
                Catch ex As Exception
                    Log($"Send failed: {ex.Message}")
                End Try
            End If
        Else
            Log("Serial port not connected. Cannot send command.")
        End If
    End Sub

    Private Sub ResetArduino()
        ' Ask user first
        Dim result = MessageBox.Show("Do you want to clear the whole screen and reset Arduino?",
                                 "Confirm Reset", MessageBoxButtons.YesNo, MessageBoxIcon.Warning)
        If result <> DialogResult.Yes Then Return ' Cancel if user selects No

        ' --- Clear DataGridViews ---
        For Each dgv In dgvCh
            If dgv IsNot Nothing Then dgv.Rows.Clear()
        Next

        ' --- Clear plot ---
        If formsPlot1 IsNot Nothing Then
            formsPlot1.Plot.Clear()
        End If

        ' --- Clear log ---
        If textBoxLog IsNot Nothing Then
            textBoxLog.Clear()
        End If

        ' --- Reset internal variables ---
        currentIndex = 1
        dataList.Clear()
        tableBuffer.Clear()
        baselineReady = False
        waitingForBaseline = False
        baselineCollectCount = 0
        baselineSet = False

        For ch As Integer = 0 To MaxSensors - 1
            plotData(ch) = New Double(MaxPlotPoints - 1) {}
            plotFlags(ch) = New Boolean(MaxPlotPoints - 1) {}
            chInDisturbance(ch) = False
            chWidthCounter(ch) = 0
            chFromLastCounter(ch) = 0
            chLastDisturbanceIndex(ch) = 0
            baseline(ch) = 0
        Next

        ' --- Recreate plot signals ---
        SetupPlot()

        ' --- Reset Arduino hardware ---
        If serialPort IsNot Nothing AndAlso serialPort.IsOpen Then
            Try
                serialPort.DtrEnable = False
                Threading.Thread.Sleep(120)
                serialPort.DtrEnable = True
                Log("Arduino reset (DTR toggle)")
            Catch ex As Exception
                Log("Reset failed: " & ex.Message)
            End Try
        End If
    End Sub


    Private Sub txtCommand_KeyDown(sender As Object, e As KeyEventArgs)
        If e.KeyCode = Keys.Enter Then
            e.SuppressKeyPress = True
            Dim cmd = txtCommand.Text.Trim().ToUpper()
            txtCommand.Clear()
            txtCommand.Focus()
            If cmd.Length > 0 Then
                SendCommand(cmd)
                If cmd = "G" Then
                    waitingForBaseline = True
                    baselineCollectCount = 0
                    baselineReady = False
                    Log("Waiting for baseline values from Arduino...")
                End If
            End If
        End If
    End Sub

    ' ---------- Processing queue (UI thread) ----------
    Private frameCounter As Integer = 0

    Private Sub TimerPlot_Tick(sender As Object, e As EventArgs)
        ' Process all lines from the queue
        SyncLock readQueue
            While readQueue.Count > 0
                Dim line = readQueue.Dequeue()
                ParseLine(line)
            End While
        End SyncLock

        ' Update the plot
        UpdatePlot()

        ' Update tables every 5 ticks
        frameCounter += 1
        If frameCounter Mod 5 = 0 Then
            UpdateTables()
        End If
    End Sub



    ' --- Smoothly update DataGridViews ---
    Private Sub UpdateTables()
        If Me.InvokeRequired Then
            Me.Invoke(Sub() UpdateTables())
            Return
        End If

        SyncLock tableBuffer
            ' Prepare new rows for each channel
            For ch As Integer = 0 To ActiveChannels - 1
                Dim dgv = dgvCh(ch)
                If dgv Is Nothing Then Continue For
                If tableBuffer.Count = 0 Then Continue For

                dgv.SuspendLayout() ' suspend layout to reduce flicker

                ' Build all new rows for this channel
                Dim newRows As New List(Of Object())
                For Each row In tableBuffer
                    Dim valList As Object()
                    Select Case ch
                        Case 0
                            valList = {row.Index, row.Ch0_Val, row.Ch0_Delta,
                                   If(row.Ch0_Width > 0, row.Ch0_Width, "-"),
                                   If(row.Ch0_FromLast > 0, row.Ch0_FromLast, "-")}
                        Case 1
                            valList = {row.Index, row.Ch1_Val, row.Ch1_Delta,
                                   If(row.Ch1_Width > 0, row.Ch1_Width, "-"),
                                   If(row.Ch1_FromLast > 0, row.Ch1_FromLast, "-")}
                        Case 2
                            valList = {row.Index, row.Ch2_Val, row.Ch2_Delta,
                                   If(row.Ch2_Width > 0, row.Ch2_Width, "-"),
                                   If(row.Ch2_FromLast > 0, row.Ch2_FromLast, "-")}
                        Case 3
                            valList = {row.Index, row.Ch3_Val, row.Ch3_Delta,
                                   If(row.Ch3_Width > 0, row.Ch3_Width, "-"),
                                   If(row.Ch3_FromLast > 0, row.Ch3_FromLast, "-")}
                        Case Else
                            Continue For
                    End Select
                    newRows.Add(valList)
                Next

                ' Add all rows at once
                For Each r In newRows
                    dgv.Rows.Add(r)
                Next

                ' Keep only last MaxPlotPoints rows
                While dgv.Rows.Count > MaxPlotPoints
                    dgv.Rows.RemoveAt(0)
                End While

                ' Schedule smooth scroll
                pendingScrollIndex(ch) = dgv.Rows.Count - 1

                dgv.ResumeLayout(False) ' resume layout
            Next

            tableBuffer.Clear()
        End SyncLock
    End Sub

    ' --- Smooth scrolling timer ---
    Private Sub TimerTableScroll_Tick(sender As Object, e As EventArgs) Handles TimerTableScroll.Tick
        If Not autoScrollEnabled Then Return ' skip auto-scroll if user scrolled manually

        Const maxStep As Integer = 4
        Const minStep As Integer = 1
        Const minInterval As Integer = 16
        Const maxInterval As Integer = 100

        For ch As Integer = 0 To ActiveChannels - 1
            Dim dgv = dgvCh(ch)
            If dgv Is Nothing OrElse dgv.Rows.Count = 0 Then Continue For

            Dim target = pendingScrollIndex(ch)
            If target = -1 Then Continue For

            Try
                Dim current = dgv.FirstDisplayedScrollingRowIndex
                If current < 0 Then current = 0

                Dim distance As Integer = Math.Abs(target - current)

                Dim stepSize As Integer
                If distance >= 10 Then
                    stepSize = maxStep
                ElseIf distance >= 3 Then
                    stepSize = 2
                Else
                    stepSize = minStep
                End If

                If target > current Then
                    dgv.FirstDisplayedScrollingRowIndex = Math.Min(current + stepSize, target)
                ElseIf target < current Then
                    dgv.FirstDisplayedScrollingRowIndex = Math.Max(current - stepSize, target)
                Else
                    pendingScrollIndex(ch) = -1
                End If

                ' Optional: slow down timer if very close
                Dim newInterval As Integer = minInterval + (distance * 5)
                TimerTableScroll.Interval = Math.Min(maxInterval, Math.Max(minInterval, newInterval))

            Catch
            End Try
        Next
    End Sub


    Private Sub StyleTables()
        For Each dgv In dgvCh
            If dgv Is Nothing Then Continue For
            dgv.EnableHeadersVisualStyles = False
            dgv.RowHeadersVisible = False
            dgv.DefaultCellStyle.SelectionBackColor = dgv.DefaultCellStyle.BackColor
            dgv.DefaultCellStyle.SelectionForeColor = dgv.DefaultCellStyle.ForeColor
            dgv.DefaultCellStyle.Font = New Font("Segoe UI", 9)
            'dgv.GridColor = Color.FromARGB(255, 220, 220, 220)
            dgv.DoubleBuffered(True)
        Next
    End Sub




    ' ---------- Main parsing ----------
    Private Sub ParseLine(line As String)
        Try
            line = line.Trim()

            ' --- Optional: log non-bracket lines only ---
            If Not (line.StartsWith("[") AndAlso line.EndsWith("]")) Then
                ' Only log lines like "Total peaks found" or "Calibration complete"
                Log(line)
            End If

            ' --- Detect number of active sensors ---
            If line.Contains("Total peaks found:") Then
                Dim parts = line.Split(":"c)
                Dim found As Integer
                If Integer.TryParse(parts(1).Trim(), found) Then
                    Dim newActiveChannels = Math.Min(found, MaxSensors)

                    ' 💥 CRITICAL CHECK: Did the channel count actually change? 💥
                    If newActiveChannels <> ActiveChannels Then
                        ActiveChannels = newActiveChannels
                        Log($"Detected active sensors: {ActiveChannels}. Reconfiguring plot and tables...")

                        ' Clear old plot & table data and re-setup
                        For ch As Integer = 0 To MaxSensors - 1
                            plotData(ch) = New Double(MaxPlotPoints - 1) {}
                            plotFlags(ch) = New Boolean(MaxPlotPoints - 1) {}
                            If dgvCh(ch) IsNot Nothing Then dgvCh(ch).Rows.Clear()
                        Next

                        SetupPlot() ' ADDED: Re-run SetupPlot to link new Signal objects

                        ' Re-configure the DGV layout on the UI thread (if ActiveChannels changes)
                        'SetupLayout() '  Re-run the layout logic                   

                        ' --- Safely update DataGridView visibility and clear extra rows if any ---
                        For ch As Integer = 0 To MaxSensors - 1
                            If ch < ActiveChannels Then
                                If dgvCh(ch) Is Nothing Then
                                    ' create the missing dgv (rare if you properly ReDim earlier)
                                    Dim dgv As New DataGridView()
                                    ' set common properties used elsewhere:
                                    dgv.Dock = DockStyle.Fill
                                    dgv.ReadOnly = True
                                    dgv.AllowUserToAddRows = False
                                    dgv.AllowUserToDeleteRows = False
                                    dgv.RowHeadersVisible = False
                                    dgv.SelectionMode = DataGridViewSelectionMode.FullRowSelect
                                    dgv.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill
                                    dgv.ColumnCount = 5
                                    dgv.Columns(0).Name = "Index"
                                    dgv.Columns(1).Name = "Value"
                                    dgv.Columns(2).Name = "Delta"
                                    dgv.Columns(3).Name = "Width"
                                    dgv.Columns(4).Name = "FromLast"
                                    dgvCh(ch) = dgv
                                    rightTablesLayout.Controls.Add(dgv, ch, 0)
                                    AddHandler dgv.Scroll, AddressOf Dgv_Scroll
                                    dgv.DoubleBuffered(True)
                                End If

                                dgvCh(ch).Rows.Clear()
                                dgvCh(ch).Visible = True
                            Else
                                If dgvCh(ch) IsNot Nothing Then
                                    dgvCh(ch).Visible = False
                                    dgvCh(ch).Rows.Clear()
                                End If
                            End If
                        Next


                    End If

                    ' Visibility logic can run after SetupPlot/Layout in the original block
                    For ch As Integer = 0 To MaxSensors - 1
                        If ch < ActiveChannels Then
                            If dgvCh(ch) IsNot Nothing Then dgvCh(ch).Visible = True
                        Else
                            If dgvCh(ch) IsNot Nothing Then dgvCh(ch).Visible = False
                        End If
                    Next

                    Return
                End If
            End If

            ' --- Detect calibration complete ---
            If line.Contains("Calibration complete") Then
                baselineSet = True
                Log("Baseline calibration finished.")
                Return
            End If

            ' --- Capture baseline values ---
            If waitingForBaseline Then
                Dim val As Long
                If Long.TryParse(line.Trim(), val) Then
                    If baselineCollectCount < ActiveChannels Then
                        baseline(baselineCollectCount) = val
                        Log($"Baseline[{baselineCollectCount}] = {val}")
                        baselineCollectCount += 1
                    End If

                    If baselineCollectCount >= ActiveChannels Then
                        baselineReady = True
                        waitingForBaseline = False
                        baselineSet = True
                        Log("Baseline fully captured for active sensors.")
                    End If
                    Return
                End If
            End If


            ' --- Process continuous bracketed data lines ---
            If line.StartsWith("[") AndAlso line.EndsWith("]") AndAlso line.Length > 2 Then
                Dim raw = line.Trim("["c, "]"c)
                Dim rawParts = raw.Split(","c).Select(Function(v) v.Trim()).ToArray()

                If rawParts.All(Function(v) Long.TryParse(v, Nothing)) Then
                    Dim parts = rawParts.Select(Function(v) Long.Parse(v)).ToArray()

                    If parts.Length >= ActiveChannels Then
                        tempData.Index = currentIndex
                        currentIndex += 1
                        'Dim thresholdPercent As Double = 0.05 ' 5% disturbance threshold
                        Dim thresholdPercent As Double = nudThreshold.Value / 100D


                        For ch As Integer = 0 To ActiveChannels - 1
                            Dim currentVal = parts(ch)
                            If Not baselineSet Then baseline(ch) = currentVal
                            Dim delta = currentVal - baseline(ch)

                            ' --- Disturbance logic ---
                            If Math.Abs(delta) / baseline(ch) >= thresholdPercent Then
                                chInDisturbance(ch) = True
                                chWidthCounter(ch) += 1
                                chFromLastCounter(ch) = 0
                            Else
                                If chInDisturbance(ch) Then
                                    chInDisturbance(ch) = False
                                    chWidthCounter(ch) = 0
                                    chFromLastCounter(ch) = 1
                                ElseIf chFromLastCounter(ch) > 0 Then
                                    chFromLastCounter(ch) += 1
                                End If
                            End If

                            ' --- Fill tempData ---
                            Select Case ch
                                Case 0
                                    tempData.Ch0_Val = currentVal
                                    tempData.Ch0_Delta = delta
                                    tempData.Ch0_Width = If(chWidthCounter(ch) > 0, chWidthCounter(ch), Nothing)
                                    tempData.Ch0_FromLast = If(chFromLastCounter(ch) > 0, chFromLastCounter(ch), Nothing)
                                Case 1
                                    tempData.Ch1_Val = currentVal
                                    tempData.Ch1_Delta = delta
                                    tempData.Ch1_Width = If(chWidthCounter(ch) > 0, chWidthCounter(ch), Nothing)
                                    tempData.Ch1_FromLast = If(chFromLastCounter(ch) > 0, chFromLastCounter(ch), Nothing)
                                Case 2
                                    tempData.Ch2_Val = currentVal
                                    tempData.Ch2_Delta = delta
                                    tempData.Ch2_Width = If(chWidthCounter(ch) > 0, chWidthCounter(ch), Nothing)
                                    tempData.Ch2_FromLast = If(chFromLastCounter(ch) > 0, chFromLastCounter(ch), Nothing)
                                Case 3
                                    tempData.Ch3_Val = currentVal
                                    tempData.Ch3_Delta = delta
                                    tempData.Ch3_Width = If(chWidthCounter(ch) > 0, chWidthCounter(ch), Nothing)
                                    tempData.Ch3_FromLast = If(chFromLastCounter(ch) > 0, chFromLastCounter(ch), Nothing)
                            End Select

                            ' --- Update plot buffer ---
                            Array.Copy(plotData(ch), 1, plotData(ch), 0, MaxPlotPoints - 1)
                            plotData(ch)(MaxPlotPoints - 1) = currentVal
                        Next

                        ' --- Clone tempData for Excel / table ---
                        dataList.Add(tempData.Clone())

                        ' --- Append to buffer for UI update ---
                        SyncLock tableBuffer
                            tableBuffer.Add(tempData.Clone())
                        End SyncLock
                    End If
                Else
                    ' Ignore malformed numeric data
                    'Log($"Ignored non-numeric bracket string: {line}")
                End If
            End If

        Catch ex As Exception
            Log("Parse error: " & ex.Message)
        End Try
    End Sub



    Private Sub AppendRowToChannelTables(row As FbgData)
        SyncLock tableBuffer
            tableBuffer.Add(row)
        End SyncLock
    End Sub

    ' ---------- Plot ---------- 
    Private Sub UpdatePlot()
        If plotSignals Is Nothing OrElse plotSignals.Length = 0 Then Exit Sub

        ' Thread-safe copy of current index
        Dim localCurrentIndex As Integer
        SyncLock Me
            localCurrentIndex = currentIndex
        End SyncLock

        Dim xMin As Double = Math.Max(0, localCurrentIndex - MaxPlotPoints)
        Dim xMax As Double = localCurrentIndex - 1

        ' Update only active channels
        For ch As Integer = 0 To ActiveChannels - 1
            If plotSignals(ch) IsNot Nothing Then
                plotSignals(ch).MaxRenderIndex = MaxPlotPoints - 1
                plotSignals(ch).Data.XOffset = xMin
            End If
        Next

        ' Compute Y range across active channels
        Dim globalMin As Double = Double.PositiveInfinity
        Dim globalMax As Double = Double.NegativeInfinity

        For ch As Integer = 0 To ActiveChannels - 1
            Dim arr = plotData(ch)
            If arr IsNot Nothing AndAlso arr.Length > 0 Then
                globalMin = Math.Min(globalMin, arr.Min())
                globalMax = Math.Max(globalMax, arr.Max())
            End If
        Next

        If globalMin < globalMax Then
            Dim ySpan = globalMax - globalMin
            Dim thresholdPercent As Double = nudThreshold.Value / 100D
            formsPlot1.Plot.Axes.SetLimits(xMin, xMax, globalMin - ySpan * thresholdPercent, globalMax + ySpan * thresholdPercent)
        ElseIf globalMin <> Double.PositiveInfinity Then
            formsPlot1.Plot.Axes.SetLimits(xMin, xMax, globalMin - 10, globalMax + 10)
        End If

        formsPlot1.Refresh()
    End Sub


    ' ---------- Save Excel ----------
    Private Sub btnSave_Click(sender As Object, e As EventArgs)
        If dataList Is Nothing Then
            Log("No data to save.")
            Return
        End If
        If dataList.Count = 0 Then
            Log("No data to save.")
            Return
        End If
        Using sfd As New SaveFileDialog()
            sfd.Filter = "CSV Files (*.csv)|*.csv|Excel Files (*.xlsx)|*.xlsx"

            Dim timestamp As String = DateTime.Now.ToString("yyyy-MM-dd_HH-mm-ss")

            sfd.FileName = $"FBG_Data({timestamp})"

            sfd.Title = "Save FBG Data"

            If sfd.ShowDialog() = DialogResult.OK Then
                Select Case sfd.FilterIndex
                    Case 1  ' CSV
                        SaveToCsv(sfd.FileName)

                    Case 2  ' Excel
                        SaveToExcel(sfd.FileName)
                End Select
            End If
        End Using
    End Sub

    Private Sub SaveToCsv(filename As String)
        Using sw As New StreamWriter(filename)
            ' --- Build header dynamically ---
            Dim header As New List(Of String)
            header.Add("Index")
            For ch As Integer = 0 To ActiveChannels - 1
                header.Add($"Ch{ch}_Val")
                header.Add($"Ch{ch}_Delta")
                header.Add($"Ch{ch}_Width")
                header.Add($"Ch{ch}_FromLast")
            Next
            sw.WriteLine(String.Join(",", header))

            ' --- Write data rows dynamically ---
            For Each row In dataList
                Dim values As New List(Of String)
                values.Add(row.Index.ToString())
                For ch As Integer = 0 To ActiveChannels - 1
                    Select Case ch
                        Case 0
                            values.Add(row.Ch0_Val.ToString())
                            values.Add(row.Ch0_Delta.ToString())
                            values.Add(row.Ch0_Width.ToString())
                            values.Add(row.Ch0_FromLast.ToString())
                        Case 1
                            values.Add(row.Ch1_Val.ToString())
                            values.Add(row.Ch1_Delta.ToString())
                            values.Add(row.Ch1_Width.ToString())
                            values.Add(row.Ch1_FromLast.ToString())
                        Case 2
                            values.Add(row.Ch2_Val.ToString())
                            values.Add(row.Ch2_Delta.ToString())
                            values.Add(row.Ch2_Width.ToString())
                            values.Add(row.Ch2_FromLast.ToString())
                        Case 3
                            values.Add(row.Ch3_Val.ToString())
                            values.Add(row.Ch3_Delta.ToString())
                            values.Add(row.Ch3_Width.ToString())
                            values.Add(row.Ch3_FromLast.ToString())
                        Case 4
                            values.Add(row.Ch4_Val.ToString())
                            values.Add(row.Ch4_Delta.ToString())
                            values.Add(row.Ch4_Width.ToString())
                            values.Add(row.Ch4_FromLast.ToString())
                        Case 5
                            values.Add(row.Ch5_Val.ToString())
                            values.Add(row.Ch5_Delta.ToString())
                            values.Add(row.Ch5_Width.ToString())
                            values.Add(row.Ch5_FromLast.ToString())
                        Case 6
                            values.Add(row.Ch6_Val.ToString())
                            values.Add(row.Ch6_Delta.ToString())
                            values.Add(row.Ch6_Width.ToString())
                            values.Add(row.Ch6_FromLast.ToString())
                        Case 7
                            values.Add(row.Ch7_Val.ToString())
                            values.Add(row.Ch7_Delta.ToString())
                            values.Add(row.Ch7_Width.ToString())
                            values.Add(row.Ch7_FromLast.ToString())
                    End Select
                Next
                sw.WriteLine(String.Join(",", values))
            Next
        End Using
        Log($"Data saved to {filename}")
    End Sub

    Private Sub SaveToExcel(filename As String)
        Try
            ' --- Delete file if it already exists ---
            If IO.File.Exists(filename) Then
                IO.File.Delete(filename)
            End If

            ' --- Define your channel colors here ---
            Dim channelColors As New List(Of XLColor) From {
            XLColor.FromColor(System.Drawing.Color.FromArgb(255, 200, 200)), ' Ch 0
            XLColor.FromColor(System.Drawing.Color.FromArgb(200, 255, 200)), ' Ch 1
            XLColor.FromColor(System.Drawing.Color.FromArgb(200, 200, 255)), ' Ch 2
            XLColor.FromColor(System.Drawing.Color.FromArgb(255, 230, 180)), ' Ch 3
            XLColor.FromColor(System.Drawing.Color.FromArgb(200, 255, 255)), ' Ch 4
            XLColor.FromColor(System.Drawing.Color.FromArgb(255, 200, 255)), ' Ch 5
            XLColor.FromColor(System.Drawing.Color.FromArgb(255, 255, 200)), ' Ch 6
            XLColor.FromColor(System.Drawing.Color.FromArgb(220, 220, 220))  ' Ch 7
        }

            Using wb As New XLWorkbook()
                Dim ws As IXLWorksheet = wb.Worksheets.Add("Data")

                ' --- 💡 ADDED: Add Threshold and Baseline Info ---
                ws.Cell("A1").Value = "Disturbance Threshold (%):"
                ws.Cell("B1").Value = nudThreshold.Value

                ' 💡--- FIX: Use ws.Range() for multi-cell ranges ---
                ws.Range("A1:B1").Style.Font.Bold = True

                ws.Cell("A1").Style.Fill.BackgroundColor = XLColor.LightGray

                ws.Cell("A3").Value = "Baseline Values:"
                ws.Cell("A3").Style.Font.Bold = True
                ws.Cell("A3").Style.Fill.BackgroundColor = XLColor.LightGray

                ' Add baseline headers (Ch0, Ch1, ...) and values
                For ch As Integer = 0 To ActiveChannels - 1
                    ws.Cell(4, ch + 1).Value = $"Ch{ch}"
                    ws.Cell(5, ch + 1).Value = baseline(ch)
                Next

                ' 💡--- FIX: Use ws.Range() for multi-cell ranges ---
                If ActiveChannels > 0 Then
                    ws.Range(4, 1, 4, ActiveChannels).Style.Font.Bold = True
                End If
                ' --- 💡 END: End of new info ---


                ' --- Build header dynamically (shifted down) ---
                Dim dataHeaderRow As Integer = 7 ' Start header on row 7
                Dim colIndex As Integer = 1
                ws.Cell(dataHeaderRow, colIndex).Value = "Index"
                colIndex += 1
                For ch As Integer = 0 To ActiveChannels - 1
                    ws.Cell(dataHeaderRow, colIndex).Value = $"Ch{ch}_Val" : colIndex += 1
                    ws.Cell(dataHeaderRow, colIndex).Value = $"Ch{ch}_Delta" : colIndex += 1
                    ws.Cell(dataHeaderRow, colIndex).Value = $"Ch{ch}_Width" : colIndex += 1
                    ws.Cell(dataHeaderRow, colIndex).Value = $"Ch{ch}_FromLast" : colIndex += 1
                Next
                ws.Row(dataHeaderRow).Style.Font.Bold = True

                ' --- Write data rows (shifted down) ---
                Dim rowIndex As Integer = dataHeaderRow + 1 ' Start data on row 8

                ' Get the threshold from UI (e.g., 5.0) and convert to a decimal (e.g., 0.05)
                Dim thresholdPercent As Double = CType(nudThreshold.Value, Double) / 100.0

                For Each row In dataList
                    colIndex = 1
                    ws.Cell(rowIndex, colIndex).Value = row.Index
                    colIndex += 1

                    For ch As Integer = 0 To ActiveChannels - 1
                        Dim val As Double = 0
                        Dim delta As Double = 0
                        Dim width As Integer? = Nothing
                        Dim fromLast As Integer? = Nothing

                        ' --- Get values for this channel ---
                        Select Case ch
                            Case 0
                                val = row.Ch0_Val
                                delta = row.Ch0_Delta
                                width = row.Ch0_Width
                                fromLast = row.Ch0_FromLast
                            Case 1
                                val = row.Ch1_Val
                                delta = row.Ch1_Delta
                                width = row.Ch1_Width
                                fromLast = row.Ch1_FromLast
                            Case 2
                                val = row.Ch2_Val
                                delta = row.Ch2_Delta
                                width = row.Ch2_Width
                                fromLast = row.Ch2_FromLast
                            Case 3
                                val = row.Ch3_Val
                                delta = row.Ch3_Delta
                                width = row.Ch3_Width
                                fromLast = row.Ch3_FromLast
                            Case 4
                                val = row.Ch4_Val
                                delta = row.Ch4_Delta
                                width = row.Ch4_Width
                                fromLast = row.Ch4_FromLast
                            Case 5
                                val = row.Ch5_Val
                                delta = row.Ch5_Delta
                                width = row.Ch5_Width
                                fromLast = row.Ch5_FromLast
                            Case 6
                                val = row.Ch6_Val
                                delta = row.Ch6_Delta
                                width = row.Ch6_Width
                                fromLast = row.Ch6_FromLast
                            Case 7
                                val = row.Ch7_Val
                                delta = row.Ch7_Delta
                                width = row.Ch7_Width
                                fromLast = row.Ch7_FromLast
                        End Select

                        ' Calculate the percentage change and highlight
                        Dim cellColor As XLColor = XLColor.White
                        Dim baseVal As Double = val - delta ' The original baseline value
                        Dim percentChange As Double = 0.0

                        If baseVal <> 0 Then
                            ' Math.Abs() handles both positive (+5%) and negative (-5%) deltas
                            percentChange = Math.Abs(delta / baseVal)
                        ElseIf delta <> 0 Then
                            percentChange = Double.PositiveInfinity ' Any change from 0 is infinite %
                        End If

                        ' Compare the calculated percentage to the threshold percentage
                        If percentChange >= thresholdPercent Then
                            cellColor = channelColors(ch Mod channelColors.Count)
                        End If

                        ' --- Write values to Excel ---
                        Dim startCol As Integer = colIndex
                        ws.Cell(rowIndex, colIndex).Value = val
                        colIndex += 1
                        ws.Cell(rowIndex, colIndex).Value = delta
                        colIndex += 1

                        If width.HasValue AndAlso width.Value > 0 Then
                            ws.Cell(rowIndex, colIndex).Value = width.Value
                        Else
                            ws.Cell(rowIndex, colIndex).Value = "-"
                        End If
                        colIndex += 1

                        If fromLast.HasValue AndAlso fromLast.Value > 0 Then
                            ws.Cell(rowIndex, colIndex).Value = fromLast.Value
                        Else
                            ws.Cell(rowIndex, colIndex).Value = "-"
                        End If
                        colIndex += 1

                        ' --- Apply background color ---
                        If cellColor <> XLColor.White Then
                            ws.Range(rowIndex, startCol, rowIndex, startCol + 3).Style.Fill.BackgroundColor = cellColor
                        End If
                    Next ' --- End of dynamic channel loop ---

                    rowIndex += 1
                Next ' --- End of row loop ---

                ws.Columns().AdjustToContents()
                wb.SaveAs(filename)
                Log($"Data saved to {filename}")
            End Using
        Catch ex As Exception
            Log($"Error saving Excel file: {ex.Message}")
        End Try
    End Sub


    Private Sub Form1_FormClosing(sender As Object, e As FormClosingEventArgs)
        ' Save the current threshold value
        My.Settings.LastThreshold = nudThreshold.Value
        My.Settings.Save()
    End Sub
    ' ---------- Logging ----------
    Private Sub Log(msg As String)
        If textBoxLog.InvokeRequired Then
            textBoxLog.Invoke(Sub() textBoxLog.AppendText(msg & Environment.NewLine))
        Else
            textBoxLog.AppendText(msg & Environment.NewLine)
        End If
    End Sub
End Class

' ---------- FbgData ----------
Public Class FbgData
    Public Property Index As Integer

    ' Channel 0
    Public Property Ch0_Val As Integer
    Public Property Ch0_Delta As Integer
    Public Property Ch0_Width As Integer?
    Public Property Ch0_FromLast As Integer?

    ' Channel 1
    Public Property Ch1_Val As Integer
    Public Property Ch1_Delta As Integer
    Public Property Ch1_Width As Integer?
    Public Property Ch1_FromLast As Integer?

    ' Channel 2
    Public Property Ch2_Val As Integer
    Public Property Ch2_Delta As Integer
    Public Property Ch2_Width As Integer?
    Public Property Ch2_FromLast As Integer?

    ' Channel 3
    Public Property Ch3_Val As Integer
    Public Property Ch3_Delta As Integer
    Public Property Ch3_Width As Integer?
    Public Property Ch3_FromLast As Integer?

    ' Channel 4
    Public Property Ch4_Val As Integer
    Public Property Ch4_Delta As Integer
    Public Property Ch4_Width As Integer?
    Public Property Ch4_FromLast As Integer?

    ' Channel 5
    Public Property Ch5_Val As Integer
    Public Property Ch5_Delta As Integer
    Public Property Ch5_Width As Integer?
    Public Property Ch5_FromLast As Integer?

    ' Channel 6
    Public Property Ch6_Val As Integer
    Public Property Ch6_Delta As Integer
    Public Property Ch6_Width As Integer?
    Public Property Ch6_FromLast As Integer?

    ' Channel 7
    Public Property Ch7_Val As Integer
    Public Property Ch7_Delta As Integer
    Public Property Ch7_Width As Integer?
    Public Property Ch7_FromLast As Integer?

    ' Clone method
    Public Function Clone() As FbgData
        Return DirectCast(Me.MemberwiseClone(), FbgData)
    End Function
End Class


Module DataGridViewExtensions
    <System.Runtime.CompilerServices.Extension()>
    Public Sub DoubleBuffered(dgv As DataGridView, setting As Boolean)
        Dim dgvType As Type = dgv.GetType()
        Dim pi = dgvType.GetProperty("DoubleBuffered", Reflection.BindingFlags.Instance Or Reflection.BindingFlags.NonPublic)
        pi.SetValue(dgv, setting, Nothing)
    End Sub

End Module
