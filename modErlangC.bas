Attribute VB_Name = "modErlangC"
'==============================================================================
' modErlangC: Erlang C staffing functions
'------------------------------------------------------------------------------
' Use them from VBA or straight in a cell, for example
'     =ErlangCAgents(12, 225, 0.8, 20, 1800, 0.85)
' returns the agents needed to answer 80% of 12 calls per 30 minutes within
' 20 seconds when each call takes 225 seconds, with occupancy capped at 85%.
'
' Traffic A (Erlangs) = calls x AHT / interval length. The probability that a
' call waits uses the numerically stable Erlang B recursion:
'     B(0) = 1,  B(k) = A * B(k-1) / (k + A * B(k-1))
'     C(N) = N * B(N) / (N - A * (1 - B(N)))
'     Service level = 1 - C(N) * Exp(-(N - A) * target / AHT)
'     ASA           = C(N) * AHT / (N - A)
' wfm/erlang.py implements the same formulas in Python.
'==============================================================================
Option Explicit

' Probability that an arriving call has to wait.
Public Function ErlangC(ByVal agents As Long, ByVal traffic As Double) As Double
    Dim b As Double, k As Long
    If traffic <= 0 Then
        ErlangC = 0
        Exit Function
    End If
    If agents <= traffic Then
        ErlangC = 1
        Exit Function
    End If
    b = 1
    For k = 1 To agents
        b = traffic * b / (k + traffic * b)
    Next k
    ErlangC = agents * b / (agents - traffic * (1 - b))
End Function

' Share of calls answered within targetSec seconds.
Public Function ErlangCServiceLevel(ByVal agents As Long, ByVal traffic As Double, _
                                    ByVal ahtSec As Double, ByVal targetSec As Double) As Double
    If traffic <= 0 Then
        ErlangCServiceLevel = 1
        Exit Function
    End If
    If agents <= traffic Then
        ErlangCServiceLevel = 0
        Exit Function
    End If
    ErlangCServiceLevel = 1 - ErlangC(agents, traffic) * Exp(-(agents - traffic) * targetSec / ahtSec)
End Function

' Average speed of answer in seconds (-1 when the queue is unstable).
Public Function ErlangCASA(ByVal agents As Long, ByVal traffic As Double, ByVal ahtSec As Double) As Double
    If traffic <= 0 Then
        ErlangCASA = 0
        Exit Function
    End If
    If agents <= traffic Then
        ErlangCASA = -1
        Exit Function
    End If
    ErlangCASA = ErlangC(agents, traffic) * ahtSec / (agents - traffic)
End Function

' Fewest agents that meet the service level and keep occupancy at or below maxOccupancy.
Public Function ErlangCAgents(ByVal calls As Double, ByVal ahtSec As Double, _
                              Optional ByVal slTarget As Double = 0.8, _
                              Optional ByVal targetSec As Double = 20, _
                              Optional ByVal intervalSec As Double = 1800, _
                              Optional ByVal maxOccupancy As Double = 1) As Long
    Dim traffic As Double, n As Long
    If calls <= 0 Or ahtSec <= 0 Then
        ErlangCAgents = 0
        Exit Function
    End If
    traffic = calls * ahtSec / intervalSec
    n = Int(traffic) + 1
    Do While ErlangCServiceLevel(n, traffic, ahtSec, targetSec) < slTarget Or traffic / n > maxOccupancy
        n = n + 1
        If n > 100000 Then Exit Do
    Loop
    ErlangCAgents = n
End Function

' Heads to schedule so that `required` agents are available after shrinkage.
Public Function ScheduledAgents(ByVal required As Long, ByVal shrinkage As Double) As Long
    Dim heads As Double, whole As Long
    If required <= 0 Then
        ScheduledAgents = 0
        Exit Function
    End If
    heads = required / (1 - shrinkage)
    whole = Int(heads)
    If heads - whole > 0.000000001 Then whole = whole + 1
    ScheduledAgents = whole
End Function
