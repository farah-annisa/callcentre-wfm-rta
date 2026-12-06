Attribute VB_Name = "modDailyReport"
'==============================================================================
' modDailyReport: builds the Daily Report sheet for one date
'------------------------------------------------------------------------------
' How a real-time analyst uses it:
'   1. Paste the day's ACD call log into the Data sheet (the same 10 columns as
'      the PwC file) and keep the published forecast in the Plan sheet.
'   2. Pick a date on the Control sheet and click "Build Daily Report".
'
' The macro rebuilds four blocks on the Daily Report sheet:
'   KPI summary    plan vs actual: volume, AHT, service level, abandon rate,
'                  ASA and Erlang C staffing
'   Interval view  every 30-minute interval (all skills pooled) with the agents
'                  Erlang C says were needed for the SLA, on the plan and on
'                  what actually arrived, plus a staffing flag
'   Skill view     each topic treated as a skill with its own queue
'   Pooling check  agents for separate skill queues vs one shared queue
'
' The Python pipeline (wfm/report.py) builds the same tables. The project's
' tests run this macro in LibreOffice and compare the two cell by cell.
'==============================================================================
Option Explicit

' ---- Sheets and input cell ----------------------------------------------------
Private Const SH_CONTROL As String = "Control"
Private Const SH_REPORT As String = "Daily Report"
Private Const SH_DATA As String = "Data"
Private Const SH_PLAN As String = "Plan"
Private Const SH_CONFIG As String = "Config"
Private Const DATE_CELL As String = "C4"

' ---- Report layout (same arithmetic as Layout in wfm/report.py) ---------------
Private Const ROW_DATE As Long = 2
Private Const ROW_PLAN As Long = 3
Private Const ROW_BUILT As Long = 4
Private Const ROW_KPI As Long = 7
Private Const N_KPI As Long = 8
Private Const ROW_IV As Long = 18
Private Const IV_COLS As Long = 18
Private Const SK_COLS As Long = 14
Private Const MAX_SKILL_ROWS As Long = 12
Private Const COL_TARGET As Long = 20

' ---- Error number for messages raised by this module ---------------------------
Private Const ERR_REPORT As Long = 31001

' ---- Status colours (cell fill / font) ----------------------------------------
Private Const ST_NONE As Long = 0
Private Const ST_GOOD As Long = 1
Private Const ST_WARN As Long = 2
Private Const ST_BAD As Long = 3
Private Const ST_GREY As Long = 4

' ---- Settings from the Config sheet -------------------------------------------
Private slTarget As Double, slSec As Double, abTarget As Double
Private acwSec As Double, shrink As Double, maxOcc As Double, tol As Double
Private openSec As Double, ivSec As Double, ivHours As Double, nIv As Long

' ---- Skills and agents found in the Data sheet --------------------------------
Private skillNames() As String, nSk As Long
Private agentNames() As String, nAg As Long

' ---- Interval aggregates (1 To nIv, 0 To nSk); skill 0 = all skills pooled ----
Private offered() As Double, answered() As Double, inSL() As Double
Private speedSum() As Double, talkSum() As Double
Private planCalls() As Double, planWork() As Double, planAhtRow() As Double
Private planAhtSum() As Double, planRows() As Long
Private reqPlan() As Long, reqAct() As Long
Private agentSeen() As Boolean          ' (1 To nIv, 1 To nAg)
Private dayAgentSeen() As Boolean       ' (0 To nSk, 1 To nAg)
Private planPublished As Long, planFirst As Long, planLast As Long

'==============================================================================
' Buttons
'==============================================================================

' Control sheet > "Build Daily Report"
Public Sub BuildDailyReport()
    Dim summary As String
    On Error GoTo Failed
    Application.ScreenUpdating = False
    summary = BuildReport(ReportDateFromControl())
    Application.ScreenUpdating = True
    ThisWorkbook.Worksheets(SH_REPORT).Activate
    MsgBox summary, vbInformation, "Daily report"
    Exit Sub
Failed:
    Application.ScreenUpdating = True
    MsgBox "The report could not be built." & vbCrLf & vbCrLf & Err.Description, vbExclamation, "Daily report"
End Sub

' Same as the button but without dialogs, for scheduled runs and automated tests.
Public Sub BuildDailyReportQuiet()
    BuildReport ReportDateFromControl()
End Sub

' Control sheet > "Export PDF". Rebuilds first so the PDF always matches the date.
Public Sub ExportDailyReportPDF()
    Dim reportDay As Long, target As Variant
    On Error GoTo Failed
    reportDay = ReportDateFromControl()
    Application.ScreenUpdating = False
    BuildReport reportDay
    Application.ScreenUpdating = True
    target = Application.GetSaveAsFilename( _
        InitialFileName:="Daily_Report_" & IsoDate(reportDay) & ".pdf", _
        FileFilter:="PDF files (*.pdf), *.pdf", Title:="Save the daily report as PDF")
    If VarType(target) = vbBoolean Then Exit Sub    ' cancelled
    ' Type 0 = xlTypePDF, Quality 0 = xlQualityStandard
    ThisWorkbook.Worksheets(SH_REPORT).ExportAsFixedFormat Type:=0, Filename:=CStr(target), _
        Quality:=0, IncludeDocProperties:=True, IgnorePrintAreas:=False, OpenAfterPublish:=True
    Exit Sub
Failed:
    Application.ScreenUpdating = True
    MsgBox "The PDF could not be saved." & vbCrLf & vbCrLf & Err.Description, vbExclamation, "Daily report"
End Sub

'==============================================================================
' Build
'==============================================================================

' Builds the report for one day (an Excel date serial) and returns a summary line.
Public Function BuildReport(ByVal reportDay As Long) As String
    Dim callsFound As Long
    LoadSettings
    callsFound = LoadActuals(reportDay)
    If callsFound = 0 Then
        Err.Raise ERR_REPORT, "BuildReport", "No calls found on " & LongDate(reportDay) & " in the Data sheet."
    End If
    LoadPlan reportDay
    SizeStaffing
    BuildReport = WriteReport(reportDay, callsFound)
End Function

Private Function ReportDateFromControl() As Long
    Dim ok As Boolean, d As Long
    d = DayKey(ThisWorkbook.Worksheets(SH_CONTROL).Range(DATE_CELL).Value, ok)
    If Not ok Then
        Err.Raise ERR_REPORT, "Control", "Pick a report date in cell " & DATE_CELL & " of the Control sheet."
    End If
    ReportDateFromControl = d
End Function

Private Sub LoadSettings()
    Dim ok As Boolean
    slTarget = Param("SL target")
    slSec = Param("SL threshold (s)")
    abTarget = Param("Abandon target")
    acwSec = Param("ACW (s)")
    shrink = Param("Shrinkage")
    maxOcc = Param("Max occupancy")
    tol = Param("Variance tolerance")
    openSec = TimeSecondsOf(ParamValue("Open time"), ok)
    If Not ok Then Err.Raise ERR_REPORT, "Config", "Open time on the Config sheet must be a time such as 09:00."
    ivSec = Param("Interval (minutes)") * 60
    ivHours = ivSec / 3600
    nIv = CLng(Param("Intervals per day"))
    If slTarget <= 0 Or slTarget >= 1 Then Err.Raise ERR_REPORT, "Config", "SL target must be between 0 and 1."
    If shrink < 0 Or shrink >= 1 Then Err.Raise ERR_REPORT, "Config", "Shrinkage must be at least 0 and below 1."
    If maxOcc <= 0 Or maxOcc > 1 Then Err.Raise ERR_REPORT, "Config", "Max occupancy must be above 0 and at most 1."
    If nIv < 1 Or ivSec <= 0 Then Err.Raise ERR_REPORT, "Config", "Interval settings on the Config sheet are invalid."
End Sub

' Reads the call log. Pass 1 lists every skill and agent; pass 2 sums the report day.
Private Function LoadActuals(ByVal reportDay As Long) As Long
    Dim ws As Worksheet, v As Variant, r As Long
    Dim cAgent As Long, cDate As Long, cTime As Long, cTopic As Long
    Dim cAns As Long, cSpeed As Long, cTalk As Long
    Dim ok As Boolean, okValue As Boolean, iv As Long, s As Long, a As Long
    Dim t As Double, x As Double, found As Long, topic As String

    Set ws = ThisWorkbook.Worksheets(SH_DATA)
    v = SheetBlock(ws)
    If UBound(v, 1) < 2 Then Err.Raise ERR_REPORT, "Data", "The Data sheet has no calls."

    cAgent = HeaderCol(v, "Agent")
    cDate = HeaderCol(v, "Date")
    cTime = HeaderCol(v, "Time")
    cTopic = HeaderCol(v, "Topic")
    cAns = HeaderCol(v, "Answered")
    cSpeed = HeaderCol(v, "Speed of answer")
    cTalk = HeaderCol(v, "AvgTalkDuration")

    nSk = 0
    nAg = 0
    ReDim skillNames(1 To UBound(v, 1))     ' sized for the worst case: never resized
    ReDim agentNames(1 To UBound(v, 1))
    For r = 2 To UBound(v, 1)
        topic = Trim$(CStr(v(r, cTopic)))
        If Len(topic) > 0 Then
            AddName skillNames, nSk, topic
            AddName agentNames, nAg, Trim$(CStr(v(r, cAgent)))
        End If
    Next r
    If nSk = 0 Then Err.Raise ERR_REPORT, "Data", "No topics (skills) found in the Data sheet."
    If nSk > MAX_SKILL_ROWS - 1 Then
        Err.Raise ERR_REPORT, "Data", "The report layout holds " & (MAX_SKILL_ROWS - 1) & " skills; the data has " & nSk & "."
    End If
    SortNames skillNames, nSk

    ReDim offered(1 To nIv, 0 To nSk)
    ReDim answered(1 To nIv, 0 To nSk)
    ReDim inSL(1 To nIv, 0 To nSk)
    ReDim speedSum(1 To nIv, 0 To nSk)
    ReDim talkSum(1 To nIv, 0 To nSk)
    ReDim agentSeen(1 To nIv, 1 To nAg)
    ReDim dayAgentSeen(0 To nSk, 1 To nAg)

    For r = 2 To UBound(v, 1)
        If DayKey(v(r, cDate), ok) = reportDay And ok Then
            t = TimeSecondsOf(v(r, cTime), ok)
            s = NameIndex(skillNames, nSk, Trim$(CStr(v(r, cTopic))))
            If ok And s > 0 Then
                found = found + 1
                iv = IntervalIndex(t)
                a = NameIndex(agentNames, nAg, Trim$(CStr(v(r, cAgent))))
                offered(iv, s) = offered(iv, s) + 1
                offered(iv, 0) = offered(iv, 0) + 1
                If IsYes(v(r, cAns)) Then
                    answered(iv, s) = answered(iv, s) + 1
                    answered(iv, 0) = answered(iv, 0) + 1
                    x = NumberOf(v(r, cSpeed), okValue)
                    If okValue Then
                        speedSum(iv, s) = speedSum(iv, s) + x
                        speedSum(iv, 0) = speedSum(iv, 0) + x
                        If x <= slSec Then
                            inSL(iv, s) = inSL(iv, s) + 1
                            inSL(iv, 0) = inSL(iv, 0) + 1
                        End If
                    End If
                    x = DurationSecondsOf(v(r, cTalk), okValue)
                    If okValue Then
                        talkSum(iv, s) = talkSum(iv, s) + x
                        talkSum(iv, 0) = talkSum(iv, 0) + x
                    End If
                End If
                If a > 0 Then
                    agentSeen(iv, a) = True
                    dayAgentSeen(s, a) = True
                    dayAgentSeen(0, a) = True
                End If
            End If
        End If
    Next r
    LoadActuals = found
End Function

' Reads the published plan for the report day (interval x skill forecast).
Private Sub LoadPlan(ByVal reportDay As Long)
    Dim ws As Worksheet, v As Variant, r As Long
    Dim cDate As Long, cIv As Long, cSkill As Long, cCalls As Long, cAht As Long, cPub As Long
    Dim d As Long, ok As Boolean, okT As Boolean, iv As Long, s As Long
    Dim calls As Double, aht As Double, t As Double

    ReDim planCalls(1 To nIv, 0 To nSk)
    ReDim planWork(1 To nIv, 0 To nSk)
    ReDim planAhtRow(1 To nIv, 0 To nSk)
    ReDim planAhtSum(1 To nIv, 0 To nSk)
    ReDim planRows(1 To nIv, 0 To nSk)
    planPublished = 0
    planFirst = 0
    planLast = 0

    Set ws = ThisWorkbook.Worksheets(SH_PLAN)
    v = SheetBlock(ws)
    If UBound(v, 1) < 2 Then Exit Sub
    cDate = HeaderCol(v, "Date")
    cIv = HeaderCol(v, "Interval")
    cSkill = HeaderCol(v, "Skill")
    cCalls = HeaderCol(v, "Plan calls")
    cAht = HeaderCol(v, "Plan AHT")
    cPub = HeaderCol(v, "Published")

    For r = 2 To UBound(v, 1)
        d = DayKey(v(r, cDate), ok)
        If ok Then
            If planFirst = 0 Or d < planFirst Then planFirst = d
            If d > planLast Then planLast = d
            If d = reportDay Then
                t = TimeSecondsOf(v(r, cIv), okT)
                s = NameIndex(skillNames, nSk, Trim$(CStr(v(r, cSkill))))
                If okT And s > 0 Then
                    iv = IntervalIndex(t)
                    calls = CDbl(v(r, cCalls))
                    aht = CDbl(v(r, cAht))
                    planCalls(iv, s) = planCalls(iv, s) + calls
                    planWork(iv, s) = planWork(iv, s) + calls * aht
                    planAhtRow(iv, s) = aht
                    planRows(iv, s) = planRows(iv, s) + 1
                    planCalls(iv, 0) = planCalls(iv, 0) + calls
                    planWork(iv, 0) = planWork(iv, 0) + calls * aht
                    planAhtSum(iv, 0) = planAhtSum(iv, 0) + aht
                    planRows(iv, 0) = planRows(iv, 0) + 1
                    If planPublished = 0 Then planPublished = DayKey(v(r, cPub), ok)
                End If
            End If
        End If
    Next r
End Sub

' Erlang C agents per interval and skill: on the plan, and on the actual workload.
Private Sub SizeStaffing()
    Dim iv As Long, s As Long
    ReDim reqPlan(1 To nIv, 0 To nSk)
    ReDim reqAct(1 To nIv, 0 To nSk)
    For iv = 1 To nIv
        For s = 0 To nSk
            If planRows(iv, s) > 0 Then
                reqPlan(iv, s) = ErlangCAgents(planCalls(iv, s), PlanAhtTalk(iv, s) + acwSec, _
                                               slTarget, slSec, ivSec, maxOcc)
            End If
            reqAct(iv, s) = ErlangCAgents(offered(iv, s), StaffingAht(iv, s), slTarget, slSec, ivSec, maxOcc)
        Next s
    Next iv
End Sub

' Plan talk time: the skill's value, or the call-weighted mean when pooled.
Private Function PlanAhtTalk(ByVal iv As Long, ByVal s As Long) As Double
    If s > 0 Then
        PlanAhtTalk = planAhtRow(iv, s)
    ElseIf planCalls(iv, 0) > 0 Then
        PlanAhtTalk = planWork(iv, 0) / planCalls(iv, 0)
    ElseIf planRows(iv, 0) > 0 Then
        PlanAhtTalk = planAhtSum(iv, 0) / planRows(iv, 0)
    End If
End Function

' AHT for sizing the actual workload. If nobody answered in the interval, use the
' skill's AHT for the day, then the whole centre's AHT for the day.
Private Function StaffingAht(ByVal iv As Long, ByVal s As Long) As Double
    Dim k As Long, dayTalk As Double, dayAns As Double
    If answered(iv, s) > 0 Then
        StaffingAht = talkSum(iv, s) / answered(iv, s) + acwSec
        Exit Function
    End If
    For k = 1 To nIv
        dayTalk = dayTalk + talkSum(k, s)
        dayAns = dayAns + answered(k, s)
    Next k
    If dayAns > 0 Then
        StaffingAht = dayTalk / dayAns + acwSec
        Exit Function
    End If
    dayTalk = 0
    dayAns = 0
    For k = 1 To nIv
        dayTalk = dayTalk + talkSum(k, 0)
        dayAns = dayAns + answered(k, 0)
    Next k
    If dayAns > 0 Then StaffingAht = dayTalk / dayAns + acwSec
End Function

'==============================================================================
' Write the report
'==============================================================================

Private Function WriteReport(ByVal reportDay As Long, ByVal callsFound As Long) As String
    Dim ws As Worksheet, iv As Long, s As Long, i As Long, a As Long, k As Long
    Dim rowDay As Long, rowSk As Long, rowPoolHdr As Long, rowPool As Long
    Dim hasPlan As Boolean, hasIv As Boolean, n As Long
    Dim kpi() As Variant, ivArr() As Variant, skArr() As Variant, poolArr() As Variant
    Dim dOff() As Double, dAns() As Double, dSL() As Double, dSpeed() As Double, dTalk() As Double
    Dim dPlan() As Double, dPlanWork() As Double, dPlanIv() As Long
    Dim dReqPlan() As Double, dReqAct() As Double, dPeakPlan() As Long, dPeakAct() As Long, dAgents() As Long
    Dim planDay As Variant, planAhtDay As Variant, ahtDay As Variant, sl As Variant, ab As Variant
    Dim hoursPlan As Variant, hoursAct As Variant, peakPlan As Variant, schedPlan As Variant
    Dim planAhtS As Double, sPlan As Variant, sPlanAht As Variant, sAht As Variant
    Dim silIv As Double, poolIv As Double, silHours As Double, poolHours As Double
    Dim silPeak As Double, poolPeak As Double, nUnder As Long, nOver As Long, nOn As Long

    Set ws = ThisWorkbook.Worksheets(SH_REPORT)
    rowDay = ROW_IV + nIv
    rowSk = rowDay + 5
    rowPoolHdr = rowSk + MAX_SKILL_ROWS + 1
    rowPool = rowPoolHdr + 1

    ' ---- Day totals per skill (index 0 = pooled) ----
    ReDim dOff(0 To nSk): ReDim dAns(0 To nSk): ReDim dSL(0 To nSk)
    ReDim dSpeed(0 To nSk): ReDim dTalk(0 To nSk)
    ReDim dPlan(0 To nSk): ReDim dPlanWork(0 To nSk): ReDim dPlanIv(0 To nSk)
    ReDim dReqPlan(0 To nSk): ReDim dReqAct(0 To nSk)
    ReDim dPeakPlan(0 To nSk): ReDim dPeakAct(0 To nSk): ReDim dAgents(0 To nSk)
    For s = 0 To nSk
        For iv = 1 To nIv
            dOff(s) = dOff(s) + offered(iv, s)
            dAns(s) = dAns(s) + answered(iv, s)
            dSL(s) = dSL(s) + inSL(iv, s)
            dSpeed(s) = dSpeed(s) + speedSum(iv, s)
            dTalk(s) = dTalk(s) + talkSum(iv, s)
            If planRows(iv, s) > 0 Then
                dPlan(s) = dPlan(s) + planCalls(iv, s)
                dPlanWork(s) = dPlanWork(s) + planCalls(iv, s) * PlanAhtTalk(iv, s)
                dPlanIv(s) = dPlanIv(s) + 1
                dReqPlan(s) = dReqPlan(s) + reqPlan(iv, s)
                If reqPlan(iv, s) > dPeakPlan(s) Then dPeakPlan(s) = reqPlan(iv, s)
            End If
            dReqAct(s) = dReqAct(s) + reqAct(iv, s)
            If reqAct(iv, s) > dPeakAct(s) Then dPeakAct(s) = reqAct(iv, s)
        Next iv
        For a = 1 To nAg
            If dayAgentSeen(s, a) Then dAgents(s) = dAgents(s) + 1
        Next a
    Next s
    hasPlan = (dPlanIv(0) > 0)

    ' ---- KPI summary ----
    If hasPlan Then
        planDay = dPlan(0)
        If dPlan(0) > 0 Then planAhtDay = dPlanWork(0) / dPlan(0) + acwSec
        hoursPlan = dReqPlan(0) * ivHours
        peakPlan = dPeakPlan(0)
        schedPlan = ScheduledAgents(dPeakPlan(0), shrink)
    End If
    If dAns(0) > 0 Then ahtDay = dTalk(0) / dAns(0) + acwSec
    sl = VDiv(dSL(0), dOff(0))
    ab = VDiv(dOff(0) - dAns(0), dOff(0))
    hoursAct = dReqAct(0) * ivHours

    ReDim kpi(1 To N_KPI, 1 To 6)
    KpiRow kpi, 1, "Calls offered", planDay, dOff(0), True, hasPlan
    KpiRow kpi, 2, "AHT (s)", planAhtDay, ahtDay, True, hasPlan
    kpi(3, 1) = "Service level (answered within " & NumText(slSec) & " s)"
    kpi(3, 2) = slTarget
    kpi(3, 3) = sl
    kpi(3, 4) = VDiff(sl, slTarget)
    If Not IsEmpty(sl) Then kpi(3, 6) = MetText(sl >= slTarget)
    kpi(4, 1) = "Abandon rate"
    kpi(4, 2) = abTarget
    kpi(4, 3) = ab
    kpi(4, 4) = VDiff(ab, abTarget)
    If Not IsEmpty(ab) Then kpi(4, 6) = MetText(ab <= abTarget)
    kpi(5, 1) = "ASA (s)"
    kpi(5, 3) = VDiv(dSpeed(0), dAns(0))
    KpiRow kpi, 6, "Agent-hours required (Erlang C)", hoursPlan, hoursAct, True, hasPlan
    KpiRow kpi, 7, "Peak agents required", peakPlan, CDbl(dPeakAct(0)), False, hasPlan
    KpiRow kpi, 8, "Peak agents to schedule (incl. " & NumText(shrink * 100) & "% shrinkage)", _
           schedPlan, CDbl(ScheduledAgents(dPeakAct(0), shrink)), False, hasPlan

    ' ---- Interval view (all skills pooled) ----
    ReDim ivArr(1 To nIv + 1, 1 To IV_COLS)
    For iv = 1 To nIv
        hasIv = (planRows(iv, 0) > 0)
        ivArr(iv, 1) = (openSec + (iv - 1) * ivSec) / 86400
        ivArr(iv, 3) = offered(iv, 0)
        If hasIv Then
            planAhtS = PlanAhtTalk(iv, 0) + acwSec
            ivArr(iv, 2) = planCalls(iv, 0)
            ivArr(iv, 4) = offered(iv, 0) - planCalls(iv, 0)
            ivArr(iv, 5) = VDiv(offered(iv, 0) - planCalls(iv, 0), planCalls(iv, 0))
            ivArr(iv, 6) = planAhtS
        End If
        If answered(iv, 0) > 0 Then
            ivArr(iv, 7) = talkSum(iv, 0) / answered(iv, 0) + acwSec
            If hasIv Then ivArr(iv, 8) = VDiv(ivArr(iv, 7) - planAhtS, planAhtS)
        End If
        ivArr(iv, 9) = answered(iv, 0)
        ivArr(iv, 10) = offered(iv, 0) - answered(iv, 0)
        ivArr(iv, 11) = VDiv(inSL(iv, 0), offered(iv, 0))
        ivArr(iv, 12) = VDiv(offered(iv, 0) - answered(iv, 0), offered(iv, 0))
        ivArr(iv, 13) = VDiv(speedSum(iv, 0), answered(iv, 0))
        If hasIv Then
            ivArr(iv, 14) = reqPlan(iv, 0)
            ivArr(iv, 16) = reqAct(iv, 0) - reqPlan(iv, 0)
        End If
        ivArr(iv, 15) = reqAct(iv, 0)
        n = 0
        For a = 1 To nAg
            If agentSeen(iv, a) Then n = n + 1
        Next a
        ivArr(iv, 17) = n
        ivArr(iv, 18) = FlagText(hasIv, reqAct(iv, 0) - reqPlan(iv, 0))
        If hasIv Then
            If reqAct(iv, 0) > reqPlan(iv, 0) Then nUnder = nUnder + 1
            If reqAct(iv, 0) < reqPlan(iv, 0) Then nOver = nOver + 1
            If reqAct(iv, 0) = reqPlan(iv, 0) Then nOn = nOn + 1
        End If
    Next iv
    k = nIv + 1
    ivArr(k, 1) = "Day"
    ivArr(k, 2) = planDay
    ivArr(k, 3) = dOff(0)
    ivArr(k, 4) = VDiff(dOff(0), planDay)
    ivArr(k, 5) = VPct(ivArr(k, 4), planDay)
    ivArr(k, 6) = planAhtDay
    ivArr(k, 7) = ahtDay
    ivArr(k, 8) = VPct(VDiff(ahtDay, planAhtDay), planAhtDay)
    ivArr(k, 9) = dAns(0)
    ivArr(k, 10) = dOff(0) - dAns(0)
    ivArr(k, 11) = sl
    ivArr(k, 12) = ab
    ivArr(k, 13) = VDiv(dSpeed(0), dAns(0))
    ivArr(k, 14) = peakPlan
    ivArr(k, 15) = dPeakAct(0)
    ivArr(k, 17) = dAgents(0)

    ' ---- Skill view (skills A-Z, then the pooled row) ----
    ReDim skArr(1 To nSk + 1, 1 To SK_COLS)
    For i = 1 To nSk + 1
        If i <= nSk Then s = i Else s = 0
        If s = 0 Then skArr(i, 1) = "All skills (pooled)" Else skArr(i, 1) = skillNames(s)
        sPlan = Empty
        sPlanAht = Empty
        sAht = Empty
        If hasPlan Then
            sPlan = dPlan(s)
            If dPlan(s) > 0 Then sPlanAht = dPlanWork(s) / dPlan(s) + acwSec
        End If
        If dAns(s) > 0 Then sAht = dTalk(s) / dAns(s) + acwSec
        skArr(i, 2) = sPlan
        skArr(i, 3) = dOff(s)
        skArr(i, 4) = VPct(VDiff(dOff(s), sPlan), sPlan)
        skArr(i, 5) = sPlanAht
        skArr(i, 6) = sAht
        skArr(i, 7) = VPct(VDiff(sAht, sPlanAht), sPlanAht)
        skArr(i, 8) = VDiv(dSL(s), dOff(s))
        skArr(i, 9) = VDiv(dOff(s) - dAns(s), dOff(s))
        skArr(i, 10) = VDiv(dSpeed(s), dAns(s))
        If hasPlan Then
            skArr(i, 11) = dPeakPlan(s)
            skArr(i, 13) = dReqPlan(s) * ivHours
        End If
        skArr(i, 12) = dPeakAct(s)
        skArr(i, 14) = dReqAct(s) * ivHours
    Next i

    ' ---- Pooling check: separate queue per skill vs one shared queue ----
    For iv = 1 To nIv
        silIv = 0
        For s = 1 To nSk
            If hasPlan Then silIv = silIv + reqPlan(iv, s) Else silIv = silIv + reqAct(iv, s)
        Next s
        If hasPlan Then poolIv = reqPlan(iv, 0) Else poolIv = reqAct(iv, 0)
        silHours = silHours + silIv * ivHours
        poolHours = poolHours + poolIv * ivHours
        If silIv > silPeak Then silPeak = silIv
        If poolIv > poolPeak Then poolPeak = poolIv
    Next iv
    ReDim poolArr(1 To 3, 1 To 3)
    poolArr(1, 1) = "Separate queue per skill (siloed)"
    poolArr(1, 2) = silHours
    poolArr(1, 3) = silPeak
    poolArr(2, 1) = "One cross-skilled queue (pooled)"
    poolArr(2, 2) = poolHours
    poolArr(2, 3) = poolPeak
    poolArr(3, 1) = "Saving from pooling"
    If silHours > 0 Then poolArr(3, 2) = 1 - poolHours / silHours
    If silPeak > 0 Then poolArr(3, 3) = 1 - poolPeak / silPeak

    ' ---- Write values (clear first: some apps keep old values where the array is Empty) ----
    ws.Range(ws.Cells(ROW_KPI, 1), ws.Cells(ROW_KPI + N_KPI - 1, 6)).ClearContents
    ws.Range(ws.Cells(ROW_IV, 1), ws.Cells(rowDay, IV_COLS)).ClearContents
    ws.Range(ws.Cells(rowPool, 1), ws.Cells(rowPool + 2, 3)).ClearContents
    ws.Cells(ROW_DATE, 1).Value = "Report date: " & LongDate(reportDay)
    ws.Cells(ROW_PLAN, 1).Value = PlanLine(hasPlan)
    ws.Cells(ROW_BUILT, 1).Value = "Built " & Stamp() & " by the BuildDailyReport macro from " & _
        callsFound & " calls in the Data sheet"
    ws.Range(ws.Cells(ROW_KPI, 1), ws.Cells(ROW_KPI + N_KPI - 1, 6)).Value = kpi
    ws.Range(ws.Cells(ROW_IV, 1), ws.Cells(rowDay, IV_COLS)).Value = ivArr
    For iv = 1 To nIv
        ws.Cells(ROW_IV + iv - 1, COL_TARGET).Value = slTarget
    Next iv
    ws.Range(ws.Cells(rowSk, 1), ws.Cells(rowSk + MAX_SKILL_ROWS - 1, SK_COLS)).ClearContents
    ws.Range(ws.Cells(rowSk, 1), ws.Cells(rowSk + nSk, SK_COLS)).Value = skArr
    If hasPlan Then
        ws.Cells(rowPoolHdr, 1).Value = "Pooling check (Erlang C on plan volumes)"
    Else
        ws.Cells(rowPoolHdr, 1).Value = "Pooling check (Erlang C on actual volumes)"
    End If
    ws.Range(ws.Cells(rowPool, 1), ws.Cells(rowPool + 2, 3)).Value = poolArr

    FormatReport ws, kpi, ivArr, skArr, rowDay, rowSk, rowPool

    WriteReport = LongDate(reportDay) & ": " & dOff(0) & " calls, service level " & PctText(sl) & _
        " (target " & PctText(slTarget) & "), abandon rate " & PctText(ab) & "." & vbCrLf & _
        "Interval staffing flags: " & nUnder & " UNDER, " & nOver & " OVER, " & nOn & " ON PLAN."
End Function

' One KPI row: plan, actual, variance, variance % (optional) and status.
Private Sub KpiRow(ByRef kpi() As Variant, ByVal r As Long, ByVal label As String, ByVal planV As Variant, _
                   ByVal actualV As Variant, ByVal withPct As Boolean, ByVal hasPlan As Boolean)
    kpi(r, 1) = label
    kpi(r, 2) = planV
    kpi(r, 3) = actualV
    kpi(r, 4) = VDiff(actualV, planV)
    If withPct Then
        kpi(r, 5) = VPct(kpi(r, 4), planV)
        kpi(r, 6) = TolStatus(hasPlan, kpi(r, 5))
    ElseIf Not hasPlan Or IsEmpty(planV) Then
        kpi(r, 6) = "No plan"
    ElseIf actualV > planV Then
        kpi(r, 6) = "Above plan"
    Else
        kpi(r, 6) = "Within plan"
    End If
End Sub

Private Sub FormatReport(ByVal ws As Worksheet, ByRef kpi() As Variant, ByRef ivArr() As Variant, _
                         ByRef skArr() As Variant, ByVal rowDay As Long, ByVal rowSk As Long, ByVal rowPool As Long)
    Dim r As Long, c As Long, iv As Long, i As Long, offeredIv As Double
    Dim ivFormats As Variant, skFormats As Variant, f As Variant

    ' Number formats (rewritten every run so a pasted value can't break them)
    For r = 1 To N_KPI
        f = Split(KpiFormat(r), "|")
        For c = 0 To 3
            ws.Cells(ROW_KPI + r - 1, c + 2).NumberFormat = f(c)
        Next c
    Next r
    ivFormats = Split("hh:mm|0.0|0|+0.0;-0.0;0.0|+0%;-0%;0%|0|0|+0%;-0%;0%|0|0|0%|0%|0|0|0|+0;-0;0|0|General", "|")
    For c = 1 To IV_COLS
        ws.Range(ws.Cells(ROW_IV, c), ws.Cells(rowDay, c)).NumberFormat = ivFormats(c - 1)
    Next c
    skFormats = Split("General|0.0|0|+0.0%;-0.0%;0.0%|0.0|0.0|+0.0%;-0.0%;0.0%|0.0%|0.0%|0.0|0|0|0.0|0.0", "|")
    For c = 1 To SK_COLS
        ws.Range(ws.Cells(rowSk, c), ws.Cells(rowSk + MAX_SKILL_ROWS - 1, c)).NumberFormat = skFormats(c - 1)
    Next c
    ws.Range(ws.Cells(rowPool, 2), ws.Cells(rowPool + 1, 2)).NumberFormat = "0.0"
    ws.Range(ws.Cells(rowPool, 3), ws.Cells(rowPool + 1, 3)).NumberFormat = "0"
    ws.Range(ws.Cells(rowPool + 2, 2), ws.Cells(rowPool + 2, 3)).NumberFormat = "0%"

    ' Reset colours, then flag cells
    Paint ws.Range(ws.Cells(ROW_KPI, 2), ws.Cells(ROW_KPI + N_KPI - 1, 6)), ST_NONE
    Paint ws.Range(ws.Cells(ROW_IV, 1), ws.Cells(rowDay, IV_COLS)), ST_NONE
    Paint ws.Range(ws.Cells(rowSk, 1), ws.Cells(rowSk + MAX_SKILL_ROWS - 1, SK_COLS)), ST_NONE

    For r = 1 To N_KPI
        Paint ws.Cells(ROW_KPI + r - 1, 6), StatusOf(kpi(r, 6))
    Next r
    For iv = 1 To UBound(ivArr, 1)
        r = ROW_IV + iv - 1
        offeredIv = ivArr(iv, 3)
        Paint ws.Cells(r, 5), TolOf(ivArr(iv, 5))
        Paint ws.Cells(r, 8), TolOf(ivArr(iv, 8))
        If offeredIv > 0 Then
            Paint ws.Cells(r, 11), MetOf(ivArr(iv, 11) >= slTarget)
            Paint ws.Cells(r, 12), MetOf(ivArr(iv, 12) <= abTarget)
        End If
        If iv <= nIv Then
            Paint ws.Cells(r, 16), StatusOf(ivArr(iv, 18))
            Paint ws.Cells(r, 18), StatusOf(ivArr(iv, 18))
        End If
    Next iv
    For i = 1 To UBound(skArr, 1)
        r = rowSk + i - 1
        Paint ws.Cells(r, 4), TolOf(skArr(i, 4))
        Paint ws.Cells(r, 7), TolOf(skArr(i, 7))
        If skArr(i, 3) > 0 Then
            Paint ws.Cells(r, 8), MetOf(skArr(i, 8) >= slTarget)
            Paint ws.Cells(r, 9), MetOf(skArr(i, 9) <= abTarget)
        End If
    Next i
End Sub

Private Function KpiFormat(ByVal r As Long) As String
    Select Case r
        Case 1: KpiFormat = "0.0|0|+0.0;-0.0;0.0|+0.0%;-0.0%;0.0%"
        Case 2: KpiFormat = "0.0|0.0|+0.0;-0.0;0.0|+0.0%;-0.0%;0.0%"
        Case 3, 4: KpiFormat = "0%|0.0%|+0.0%;-0.0%;0.0%|0.0%"
        Case 5: KpiFormat = "0|0.0|0.0|0.0%"
        Case 6: KpiFormat = "0.0|0.0|+0.0;-0.0;0.0|+0.0%;-0.0%;0.0%"
        Case Else: KpiFormat = "0|0|+0;-0;0|0%"
    End Select
End Function

Private Sub Paint(ByVal rng As Range, ByVal status As Long)
    Select Case status
        Case ST_GOOD
            rng.Interior.Color = RGB(223, 245, 226)
            rng.Font.Color = RGB(0, 108, 16)
        Case ST_WARN
            rng.Interior.Color = RGB(254, 243, 214)
            rng.Font.Color = RGB(122, 81, 0)
        Case ST_BAD
            rng.Interior.Color = RGB(252, 226, 226)
            rng.Font.Color = RGB(165, 30, 31)
        Case ST_GREY
            rng.Interior.Color = RGB(240, 240, 240)
            rng.Font.Color = RGB(102, 102, 102)
        Case Else
            rng.Interior.Color = RGB(255, 255, 255)
            rng.Font.Color = RGB(25, 25, 25)
    End Select
End Sub

Private Function StatusOf(ByVal text As Variant) As Long
    Dim t As String
    If IsEmpty(text) Then Exit Function
    t = CStr(text)
    If t = "Met" Or t = "Within tolerance" Or t = "Within plan" Or t = "ON PLAN" Then
        StatusOf = ST_GOOD
    ElseIf t = "Missed" Or Left$(t, 5) = "UNDER" Then
        StatusOf = ST_BAD
    ElseIf t = "Above plan" Or t = "Below plan" Or Left$(t, 4) = "OVER" Then
        StatusOf = ST_WARN
    ElseIf t = "No plan" Or t = "NO PLAN" Then
        StatusOf = ST_GREY
    End If
End Function

Private Function TolOf(ByVal pct As Variant) As Long
    If IsEmpty(pct) Then Exit Function
    If Abs(pct) > tol Then TolOf = ST_WARN
End Function

Private Function MetOf(ByVal met As Boolean) As Long
    If met Then MetOf = ST_GOOD Else MetOf = ST_BAD
End Function

Private Function TolStatus(ByVal hasPlan As Boolean, ByVal pct As Variant) As String
    If Not hasPlan Then
        TolStatus = "No plan"
    ElseIf IsEmpty(pct) Then
        TolStatus = "No plan"
    ElseIf Abs(pct) <= tol Then
        TolStatus = "Within tolerance"
    ElseIf pct > 0 Then
        TolStatus = "Above plan"
    Else
        TolStatus = "Below plan"
    End If
End Function

Private Function FlagText(ByVal hasIv As Boolean, ByVal impact As Long) As String
    If Not hasIv Then
        FlagText = "NO PLAN"
    ElseIf impact > 0 Then
        FlagText = "UNDER by " & impact
    ElseIf impact < 0 Then
        FlagText = "OVER by " & (-impact)
    Else
        FlagText = "ON PLAN"
    End If
End Function

Private Function MetText(ByVal met As Boolean) As String
    If met Then MetText = "Met" Else MetText = "Missed"
End Function

Private Function PlanLine(ByVal hasPlan As Boolean) As String
    If hasPlan Then
        PlanLine = "Plan: weekly forecast published " & LongDate(planPublished)
    ElseIf planFirst > 0 Then
        PlanLine = "No plan for this date: the plan covers " & LongDate(planFirst) & " to " & LongDate(planLast)
    Else
        PlanLine = "No plan loaded: the Plan sheet is empty"
    End If
End Function

'==============================================================================
' Small helpers
'==============================================================================

Private Function VDiv(ByVal num As Double, ByVal den As Double) As Variant
    If den > 0 Then VDiv = num / den Else VDiv = Empty
End Function

Private Function VDiff(ByVal a As Variant, ByVal b As Variant) As Variant
    If IsEmpty(a) Or IsEmpty(b) Then VDiff = Empty Else VDiff = a - b
End Function

Private Function VPct(ByVal delta As Variant, ByVal planValue As Variant) As Variant
    If IsEmpty(delta) Or IsEmpty(planValue) Then
        VPct = Empty
    ElseIf planValue <= 0 Then
        VPct = Empty
    Else
        VPct = delta / planValue
    End If
End Function

Private Function Param(ByVal label As String) As Double
    Dim v As Variant
    v = ParamValue(label)
    If IsEmpty(v) Or Not IsNumeric(v) Then
        Err.Raise ERR_REPORT, "Config", "Setting '" & label & "' on the Config sheet must be a number."
    End If
    Param = CDbl(v)
End Function

Private Function ParamValue(ByVal label As String) As Variant
    Dim v As Variant, r As Long
    v = SheetBlock(ThisWorkbook.Worksheets(SH_CONFIG))
    For r = 1 To UBound(v, 1)
        If LCase$(Trim$(CStr(v(r, 1)))) = LCase$(label) Then
            ParamValue = v(r, 2)
            Exit Function
        End If
    Next r
    Err.Raise ERR_REPORT, "Config", "Setting '" & label & "' is missing from the Config sheet."
End Function

' Values from A1 to the end of the sheet's used area, as a 2-D array. (UsedRange
' rather than End(xlUp), which needs a visible window in some spreadsheet apps.)
Private Function SheetBlock(ByVal ws As Worksheet) As Variant
    Dim used As Range, lastRow As Long, lastCol As Long
    Set used = ws.UsedRange
    lastRow = used.Row + used.Rows.Count - 1
    lastCol = used.Column + used.Columns.Count - 1
    If lastRow < 2 Then lastRow = 2
    If lastCol < 2 Then lastCol = 2
    SheetBlock = ws.Range(ws.Cells(1, 1), ws.Cells(lastRow, lastCol)).Value
End Function

Private Function HeaderCol(ByRef v As Variant, ByVal header As String) As Long
    Dim c As Long, h As String, want As String
    want = LCase$(header)
    For c = LBound(v, 2) To UBound(v, 2)
        If LCase$(Trim$(CStr(v(1, c)))) = want Then
            HeaderCol = c
            Exit Function
        End If
    Next c
    For c = LBound(v, 2) To UBound(v, 2)
        h = LCase$(Trim$(CStr(v(1, c))))
        If Left$(h, Len(want)) = want Then
            HeaderCol = c
            Exit Function
        End If
    Next c
    Err.Raise ERR_REPORT, "HeaderCol", "Column '" & header & "' was not found in row 1."
End Function

' Appends nm if it is new. The caller sizes the array, so it never has to grow here.
Private Sub AddName(ByRef names() As String, ByRef n As Long, ByVal nm As String)
    If NameIndex(names, n, nm) > 0 Then Exit Sub
    n = n + 1
    names(n) = nm
End Sub

Private Function NameIndex(ByRef names() As String, ByVal n As Long, ByVal nm As String) As Long
    Dim i As Long
    For i = 1 To n
        If names(i) = nm Then
            NameIndex = i
            Exit Function
        End If
    Next i
End Function

' Insertion sort in binary (code point) order, the same order Python's sorted() uses.
Private Sub SortNames(ByRef names() As String, ByVal n As Long)
    Dim i As Long, j As Long, tmp As String
    For i = 2 To n
        tmp = names(i)
        j = i - 1
        Do While j >= 1
            If StrComp(names(j), tmp, vbBinaryCompare) <= 0 Then Exit Do
            names(j + 1) = names(j)
            j = j - 1
        Loop
        names(j + 1) = tmp
    Next i
End Sub

Private Function IntervalIndex(ByVal tSec As Double) As Long
    Dim iv As Long
    iv = Int((tSec - openSec) / ivSec) + 1
    If iv < 1 Then iv = 1
    If iv > nIv Then iv = nIv          ' calls stamped at closing time join the last interval
    IntervalIndex = iv
End Function

' Excel date serial from a date cell or yyyy-mm-dd text (the PwC file stores text).
Private Function DayKey(ByVal v As Variant, ByRef ok As Boolean) As Long
    Dim s As String
    ok = False
    If IsEmpty(v) Then Exit Function
    If VarType(v) = vbString Then
        s = Trim$(v)
        If Len(s) >= 10 And Mid$(s, 5, 1) = "-" And Mid$(s, 8, 1) = "-" Then
            DayKey = CLng(DateSerial(CInt(Left$(s, 4)), CInt(Mid$(s, 6, 2)), CInt(Mid$(s, 9, 2))))
            ok = True
        ElseIf IsDate(s) Then
            DayKey = CLng(Int(CDbl(CDate(s))))
            ok = True
        End If
    ElseIf IsNumeric(v) Or IsDate(v) Then
        If CDbl(v) >= 1 Then
            DayKey = CLng(Int(CDbl(v)))
            ok = True
        End If
    End If
End Function

' Seconds after midnight from a time cell or hh:mm:ss text.
Private Function TimeSecondsOf(ByVal v As Variant, ByRef ok As Boolean) As Double
    Dim x As Double
    ok = False
    If IsEmpty(v) Then Exit Function
    If VarType(v) = vbString Then
        If Len(Trim$(v)) = 0 Then Exit Function
        TimeSecondsOf = HmsSeconds(CStr(v))
        ok = True
    ElseIf IsNumeric(v) Or IsDate(v) Then
        x = CDbl(v)
        x = x - Int(x)
        TimeSecondsOf = CDbl(CLng(x * 86400))
        ok = True
    End If
End Function

' Duration in seconds: a time cell (h:mm:ss), hh:mm:ss text, or a number of seconds.
Private Function DurationSecondsOf(ByVal v As Variant, ByRef ok As Boolean) As Double
    Dim x As Double
    ok = False
    If IsEmpty(v) Then Exit Function
    If VarType(v) = vbString Then
        If Len(Trim$(v)) = 0 Then Exit Function
        DurationSecondsOf = HmsSeconds(CStr(v))
        ok = True
    ElseIf IsNumeric(v) Or IsDate(v) Then
        x = CDbl(v)
        If x < 1 Then DurationSecondsOf = CDbl(CLng(x * 86400)) Else DurationSecondsOf = x
        ok = True
    End If
End Function

Private Function HmsSeconds(ByVal s As String) As Double
    Dim parts() As String, i As Long, total As Double
    parts = Split(Trim$(s), ":")
    For i = LBound(parts) To UBound(parts)
        total = total * 60 + Val(parts(i))
    Next i
    HmsSeconds = total
End Function

Private Function NumberOf(ByVal v As Variant, ByRef ok As Boolean) As Double
    ok = False
    If IsEmpty(v) Then Exit Function
    If VarType(v) = vbString Then
        If Len(Trim$(v)) = 0 Then Exit Function
    End If
    If IsNumeric(v) Then
        NumberOf = CDbl(v)
        ok = True
    End If
End Function

Private Function IsYes(ByVal v As Variant) As Boolean
    If IsEmpty(v) Then Exit Function
    IsYes = (UCase$(Left$(Trim$(CStr(v)), 1)) = "Y")
End Function

Private Function NumText(ByVal x As Double) As String
    x = Int(x * 1000000 + 0.5) / 1000000       ' drop float dust such as 30.000000000000004
    If x = Int(x) Then NumText = CStr(CLng(x)) Else NumText = CStr(x)
End Function

Private Function PctText(ByVal x As Variant) As String
    If IsEmpty(x) Then
        PctText = "n/a"
    Else
        PctText = CStr(Int(x * 1000 + 0.5) / 10) & "%"
    End If
End Function

Private Function LongDate(ByVal dayKeyValue As Long) As String
    Dim d As Date, wd() As String, mo() As String
    d = CDate(dayKeyValue)
    wd = Split("Sun Mon Tue Wed Thu Fri Sat", " ")
    mo = Split("Jan Feb Mar Apr May Jun Jul Aug Sep Oct Nov Dec", " ")
    LongDate = wd(Weekday(d) - 1) & " " & Day(d) & " " & mo(Month(d) - 1) & " " & Year(d)
End Function

Private Function IsoDate(ByVal dayKeyValue As Long) As String
    Dim d As Date
    d = CDate(dayKeyValue)
    IsoDate = Year(d) & "-" & Right$("0" & Month(d), 2) & "-" & Right$("0" & Day(d), 2)
End Function

Private Function Stamp() As String
    Dim t As Date
    t = Now
    Stamp = Year(t) & "-" & Right$("0" & Month(t), 2) & "-" & Right$("0" & Day(t), 2) & " " & _
            Right$("0" & Hour(t), 2) & ":" & Right$("0" & Minute(t), 2)
End Function
