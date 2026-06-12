Attribute VB_Name = "WorkshopZuordnung"
Option Explicit

' Excel/VBA implementation of the workshop assignment workflow.
' Import this .bas file in the VBA editor and run WorkshopZuordnungStarten.

Private Type RoomInfo
    Id As String
    Name As String
    Capacity As Long
End Type

Private Type WorkshopInfo
    Id As String
    Title As String
    LeaderIds As String
    Leaders() As Long
    FixedTrack As String
    FixedRoom As String
End Type

Private Type ParticipantInfo
    Id As String
    Name As String
    Choices() As Long
End Type

Private gTracks() As String
Private gRooms() As RoomInfo
Private gWorkshops() As WorkshopInfo
Private gParticipants() As ParticipantInfo
Private gWeights() As Long

Private gTrackCount As Long
Private gRoomCount As Long
Private gWorkshopCount As Long
Private gParticipantCount As Long

Private gParticipantIndex As Object
Private gWorkshopIndex As Object
Private gRoomIndexById As Object
Private gRoomIndexByName As Object
Private gTrackIndexByName As Object

Private gSlotWorkshop() As Long
Private gWorkshopTrack() As Long
Private gWorkshopRoom() As Long
Private gLeaderTrackUsed() As Boolean
Private gAttend() As Long
Private gLead() As Long

Public Sub WorkshopZuordnungStarten()
    On Error GoTo Fail

    Application.ScreenUpdating = False
    Application.StatusBar = "Workshop-Daten werden gelesen..."

    LoadWorkbookData

    Application.StatusBar = "Workshops werden auf Schienen und Raeume verteilt..."
    BuildWorkshopSchedule

    Application.StatusBar = "Teilnehmende werden zugeordnet..."
    AssignParticipants

    Application.StatusBar = "Ergebnisblaetter werden geschrieben..."
    WriteResults

    Application.StatusBar = False
    Application.ScreenUpdating = True
    MsgBox "Workshop-Zuordnung abgeschlossen.", vbInformation
    Exit Sub

Fail:
    Application.StatusBar = False
    Application.ScreenUpdating = True
    MsgBox "Workshop-Zuordnung abgebrochen:" & vbCrLf & Err.Description, vbCritical
End Sub

Private Sub LoadWorkbookData()
    Set gParticipantIndex = CreateObject("Scripting.Dictionary")
    Set gWorkshopIndex = CreateObject("Scripting.Dictionary")
    Set gRoomIndexById = CreateObject("Scripting.Dictionary")
    Set gRoomIndexByName = CreateObject("Scripting.Dictionary")
    Set gTrackIndexByName = CreateObject("Scripting.Dictionary")

    LoadSettings
    LoadTracks
    LoadRooms
    LoadParticipants
    LoadWorkshops
    ResolveWorkshopLeaders
    ValidateInputData
End Sub

Private Sub LoadSettings()
    Dim defaults As Variant
    defaults = Array(100, 70, 45, 25, 10, 5)

    Dim i As Long
    ReDim gWeights(1 To UBound(defaults) + 1)
    For i = 1 To UBound(defaults) + 1
        gWeights(i) = CLng(defaults(i - 1))
    Next i

    If Not SheetExists("Settings") Then Exit Sub

    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets("Settings")

    Dim headers As Object
    Set headers = HeaderMap(ws)
    If Not headers.Exists("key") Or Not headers.Exists("value") Then
        Err.Raise vbObjectError + 101, , "Blatt 'Settings' braucht die Spalten 'key' und 'value'."
    End If

    Dim lastRow As Long
    lastRow = LastUsedRow(ws)

    Dim r As Long
    For r = 2 To lastRow
        If LCase$(CellText(ws, r, headers("key"))) = "preference_weights" Then
            Dim parts As Variant
            parts = Split(CellText(ws, r, headers("value")), ",")
            If UBound(parts) >= 0 And Trim$(CStr(parts(0))) <> "" Then
                ReDim gWeights(1 To UBound(parts) + 1)
                For i = 0 To UBound(parts)
                    gWeights(i + 1) = CLng(Val(Trim$(CStr(parts(i)))))
                Next i
            End If
        End If
    Next r
End Sub

Private Sub LoadTracks()
    If Not SheetExists("Tracks") Then
        gTrackCount = 4
        ReDim gTracks(1 To gTrackCount)
        Dim d As Long
        For d = 1 To gTrackCount
            gTracks(d) = "Schiene " & d
            gTrackIndexByName(gTracks(d)) = d
        Next d
        Exit Sub
    End If

    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets("Tracks")

    Dim headers As Object
    Set headers = HeaderMap(ws)
    If Not headers.Exists("track_name") Then
        Err.Raise vbObjectError + 102, , "Blatt 'Tracks' braucht die Spalte 'track_name'."
    End If

    Dim r As Long, nameValue As String
    For r = 2 To LastUsedRow(ws)
        nameValue = CellText(ws, r, headers("track_name"))
        If nameValue <> "" Then
            gTrackCount = gTrackCount + 1
            ReDim Preserve gTracks(1 To gTrackCount)
            gTracks(gTrackCount) = nameValue
            gTrackIndexByName(nameValue) = gTrackCount
        End If
    Next r

    If gTrackCount = 0 Then
        gTrackCount = 4
        ReDim gTracks(1 To gTrackCount)
        For r = 1 To gTrackCount
            gTracks(r) = "Schiene " & r
            gTrackIndexByName(gTracks(r)) = r
        Next r
    End If
End Sub

Private Sub LoadRooms()
    Dim ws As Worksheet
    Set ws = RequiredSheet("Rooms")

    Dim headers As Object
    Set headers = HeaderMap(ws)
    RequireHeader headers, "Rooms", "id"
    RequireHeader headers, "Rooms", "name"
    RequireHeader headers, "Rooms", "capacity"

    Dim r As Long, idValue As String, nameValue As String, capacityValue As String
    For r = 2 To LastUsedRow(ws)
        idValue = CellText(ws, r, headers("id"))
        nameValue = CellText(ws, r, headers("name"))
        capacityValue = CellText(ws, r, headers("capacity"))
        If idValue <> "" Or nameValue <> "" Or capacityValue <> "" Then
            If idValue = "" Or nameValue = "" Or capacityValue = "" Then
                Err.Raise vbObjectError + 103, , "Jede Raumzeile braucht id, name und capacity."
            End If
            gRoomCount = gRoomCount + 1
            ReDim Preserve gRooms(1 To gRoomCount)
            gRooms(gRoomCount).Id = idValue
            gRooms(gRoomCount).Name = nameValue
            gRooms(gRoomCount).Capacity = CLng(Val(capacityValue))
            gRoomIndexById(idValue) = gRoomCount
            gRoomIndexByName(nameValue) = gRoomCount
        End If
    Next r
End Sub

Private Sub LoadParticipants()
    Dim ws As Worksheet
    Set ws = RequiredSheet("Participants")

    Dim headers As Object
    Set headers = HeaderMap(ws)
    RequireHeader headers, "Participants", "participant_id"
    RequireHeader headers, "Participants", "name"

    Dim choiceHeaders As Object
    Set choiceHeaders = SortedChoiceHeaders(headers)

    Dim r As Long, idValue As String, nameValue As String
    For r = 2 To LastUsedRow(ws)
        idValue = CellText(ws, r, headers("participant_id"))
        nameValue = CellText(ws, r, headers("name"))
        If idValue <> "" Or nameValue <> "" Then
            If idValue = "" Or nameValue = "" Then
                Err.Raise vbObjectError + 104, , "Jede Personenzeile braucht participant_id und name."
            End If
            gParticipantCount = gParticipantCount + 1
            ReDim Preserve gParticipants(1 To gParticipantCount)
            gParticipants(gParticipantCount).Id = idValue
            gParticipants(gParticipantCount).Name = nameValue
            ReDim gParticipants(gParticipantCount).Choices(1 To MaxLong(1, choiceHeaders.Count))
            gParticipantIndex(idValue) = gParticipantCount
        End If
    Next r

    Dim p As Long, choicePosition As Long, workshopId As String
    p = 0
    For r = 2 To LastUsedRow(ws)
        idValue = CellText(ws, r, headers("participant_id"))
        nameValue = CellText(ws, r, headers("name"))
        If idValue <> "" Or nameValue <> "" Then
            p = p + 1
            choicePosition = 0
            Dim k As Variant
            For Each k In choiceHeaders.Keys
                workshopId = CellText(ws, r, CLng(choiceHeaders(k)))
                If workshopId <> "" Then
                    choicePosition = choicePosition + 1
                    If choicePosition > UBound(gParticipants(p).Choices) Then
                        ReDim Preserve gParticipants(p).Choices(1 To choicePosition)
                    End If
                    gParticipants(p).Choices(choicePosition) = -1
                End If
            Next k
        End If
    Next r
End Sub

Private Sub LoadWorkshops()
    Dim ws As Worksheet
    Set ws = RequiredSheet("Workshops")

    Dim headers As Object
    Set headers = HeaderMap(ws)
    RequireHeader headers, "Workshops", "workshop_id"
    RequireHeader headers, "Workshops", "title"

    Dim r As Long, idValue As String, titleValue As String
    For r = 2 To LastUsedRow(ws)
        idValue = CellText(ws, r, headers("workshop_id"))
        titleValue = CellText(ws, r, headers("title"))
        If idValue <> "" Or titleValue <> "" Then
            If idValue = "" Or titleValue = "" Then
                Err.Raise vbObjectError + 105, , "Jede Workshopzeile braucht workshop_id und title."
            End If
            gWorkshopCount = gWorkshopCount + 1
            ReDim Preserve gWorkshops(1 To gWorkshopCount)
            gWorkshops(gWorkshopCount).Id = idValue
            gWorkshops(gWorkshopCount).Title = titleValue
            gWorkshops(gWorkshopCount).LeaderIds = ReadLeaderIds(ws, headers, r)
            If headers.Exists("fixed_track") Then gWorkshops(gWorkshopCount).FixedTrack = CellText(ws, r, headers("fixed_track"))
            If headers.Exists("fixed_room") Then gWorkshops(gWorkshopCount).FixedRoom = CellText(ws, r, headers("fixed_room"))
            gWorkshopIndex(idValue) = gWorkshopCount
        End If
    Next r

    ResolveParticipantChoices
End Sub

Private Sub ResolveParticipantChoices()
    Dim ws As Worksheet
    Set ws = RequiredSheet("Participants")

    Dim headers As Object
    Set headers = HeaderMap(ws)
    Dim choiceHeaders As Object
    Set choiceHeaders = SortedChoiceHeaders(headers)

    Dim r As Long, p As Long, choicePosition As Long, workshopId As String
    p = 0
    For r = 2 To LastUsedRow(ws)
        If CellText(ws, r, headers("participant_id")) <> "" Or CellText(ws, r, headers("name")) <> "" Then
            p = p + 1
            choicePosition = 0
            Dim k As Variant
            For Each k In choiceHeaders.Keys
                workshopId = CellText(ws, r, CLng(choiceHeaders(k)))
                If workshopId <> "" Then
                    If Not gWorkshopIndex.Exists(workshopId) Then
                        Err.Raise vbObjectError + 106, , "Person '" & gParticipants(p).Id & "' verweist auf unbekannten Workshop '" & workshopId & "'."
                    End If
                    choicePosition = choicePosition + 1
                    gParticipants(p).Choices(choicePosition) = CLng(gWorkshopIndex(workshopId))
                End If
            Next k
            If choicePosition = 0 Then
                ReDim gParticipants(p).Choices(1 To 1)
                gParticipants(p).Choices(1) = 0
            Else
                ReDim Preserve gParticipants(p).Choices(1 To choicePosition)
            End If
        End If
    Next r
End Sub

Private Sub ResolveWorkshopLeaders()
    Dim w As Long, parts As Variant, i As Long, leaderId As String
    For w = 1 To gWorkshopCount
        parts = Split(gWorkshops(w).LeaderIds, ",")
        ReDim gWorkshops(w).Leaders(1 To MaxLong(1, UBound(parts) + 1))
        Dim leaderCount As Long
        leaderCount = 0
        For i = 0 To UBound(parts)
            leaderId = Trim$(CStr(parts(i)))
            If leaderId <> "" Then
                If Not gParticipantIndex.Exists(leaderId) Then
                    Err.Raise vbObjectError + 107, , "Workshop '" & gWorkshops(w).Id & "' hat unbekannte Leitung '" & leaderId & "'."
                End If
                leaderCount = leaderCount + 1
                gWorkshops(w).Leaders(leaderCount) = CLng(gParticipantIndex(leaderId))
            End If
        Next i
        If leaderCount = 0 Then
            Err.Raise vbObjectError + 108, , "Workshop '" & gWorkshops(w).Id & "' braucht mindestens eine Leitung."
        End If
        ReDim Preserve gWorkshops(w).Leaders(1 To leaderCount)
    Next w
End Sub

Private Sub ValidateInputData()
    If gRoomCount = 0 Then Err.Raise vbObjectError + 109, , "Es muss mindestens einen Raum geben."
    If gWorkshopCount = 0 Then Err.Raise vbObjectError + 110, , "Es muss mindestens einen Workshop geben."
    If gParticipantCount = 0 Then Err.Raise vbObjectError + 111, , "Es muss mindestens eine Person geben."
    If gWorkshopCount > gTrackCount * gRoomCount Then
        Err.Raise vbObjectError + 112, , "Mehr Workshops als verfuegbare Raum/Schienen-Slots."
    End If

    Dim totalCapacity As Long, r As Long
    For r = 1 To gRoomCount
        If gRooms(r).Capacity <= 0 Then Err.Raise vbObjectError + 113, , "Raum '" & gRooms(r).Id & "' hat keine positive Kapazitaet."
        totalCapacity = totalCapacity + gRooms(r).Capacity
    Next r
    If totalCapacity < gParticipantCount Then
        Err.Raise vbObjectError + 114, , "Die Summe der Raumkapazitaeten ist kleiner als die Personenanzahl."
    End If
End Sub

Private Sub BuildWorkshopSchedule()
    ReDim gSlotWorkshop(1 To gTrackCount, 1 To gRoomCount)
    ReDim gWorkshopTrack(1 To gWorkshopCount)
    ReDim gWorkshopRoom(1 To gWorkshopCount)
    ReDim gLeaderTrackUsed(1 To gParticipantCount, 1 To gTrackCount)

    Dim order() As Long
    order = WorkshopOrder()

    If Not PlaceWorkshopRecursive(order, 1) Then
        Err.Raise vbObjectError + 201, , "Keine gueltige Workshop-Verteilung auf Schienen/Raeume gefunden."
    End If
End Sub

Private Function PlaceWorkshopRecursive(ByRef order() As Long, ByVal position As Long) As Boolean
    If position > gWorkshopCount Then
        PlaceWorkshopRecursive = True
        Exit Function
    End If

    Dim w As Long
    w = order(position)

    Dim t As Long, r As Long
    For t = 1 To gTrackCount
        If WorkshopAllowsTrack(w, t) Then
            For r = 1 To gRoomCount
                If WorkshopAllowsRoom(w, r) Then
                    If CanPlaceWorkshop(w, t, r) Then
                        PlaceWorkshop w, t, r, True
                        If PlaceWorkshopRecursive(order, position + 1) Then
                            PlaceWorkshopRecursive = True
                            Exit Function
                        End If
                        PlaceWorkshop w, t, r, False
                    End If
                End If
            Next r
        End If
    Next t
End Function

Private Function CanPlaceWorkshop(ByVal w As Long, ByVal t As Long, ByVal r As Long) As Boolean
    If gSlotWorkshop(t, r) <> 0 Then Exit Function
    If gRooms(r).Capacity < LeaderCount(w) Then Exit Function

    Dim i As Long, leader As Long
    For i = LBound(gWorkshops(w).Leaders) To UBound(gWorkshops(w).Leaders)
        leader = gWorkshops(w).Leaders(i)
        If gLeaderTrackUsed(leader, t) Then Exit Function
    Next i

    CanPlaceWorkshop = True
End Function

Private Sub PlaceWorkshop(ByVal w As Long, ByVal t As Long, ByVal r As Long, ByVal isPlaced As Boolean)
    Dim i As Long, leader As Long
    If isPlaced Then
        gSlotWorkshop(t, r) = w
        gWorkshopTrack(w) = t
        gWorkshopRoom(w) = r
        For i = LBound(gWorkshops(w).Leaders) To UBound(gWorkshops(w).Leaders)
            leader = gWorkshops(w).Leaders(i)
            gLeaderTrackUsed(leader, t) = True
        Next i
    Else
        gSlotWorkshop(t, r) = 0
        gWorkshopTrack(w) = 0
        gWorkshopRoom(w) = 0
        For i = LBound(gWorkshops(w).Leaders) To UBound(gWorkshops(w).Leaders)
            leader = gWorkshops(w).Leaders(i)
            gLeaderTrackUsed(leader, t) = False
        Next i
    End If
End Sub

Private Sub AssignParticipants()
    ReDim gAttend(1 To gParticipantCount, 1 To gTrackCount)
    ReDim gLead(1 To gParticipantCount, 1 To gTrackCount)

    Dim t As Long, w As Long, p As Long, i As Long, leader As Long
    For w = 1 To gWorkshopCount
        t = gWorkshopTrack(w)
        For i = LBound(gWorkshops(w).Leaders) To UBound(gWorkshops(w).Leaders)
            leader = gWorkshops(w).Leaders(i)
            gLead(leader, t) = w
        Next i
    Next w

    For t = 1 To gTrackCount
        AssignParticipantsInTrack t
        For p = 1 To gParticipantCount
            If gLead(p, t) = 0 And gAttend(p, t) = 0 Then
                Err.Raise vbObjectError + 301, , "Person '" & gParticipants(p).Name & "' konnte in " & gTracks(t) & " nicht zugeordnet werden."
            End If
        Next p
    Next t
End Sub

Private Sub AssignParticipantsInTrack(ByVal t As Long)
    Dim capacityLeft() As Long
    ReDim capacityLeft(1 To gWorkshopCount)

    Dim w As Long
    For w = 1 To gWorkshopCount
        If gWorkshopTrack(w) = t Then
            capacityLeft(w) = gRooms(gWorkshopRoom(w)).Capacity - LeaderCount(w)
        End If
    Next w

    Dim maxChoice As Long, p As Long
    For p = 1 To gParticipantCount
        If UBound(gParticipants(p).Choices) > maxChoice Then maxChoice = UBound(gParticipants(p).Choices)
    Next p

    Dim rank As Long, desiredWorkshop As Long
    For rank = 1 To maxChoice
        For p = 1 To gParticipantCount
            If gLead(p, t) = 0 And gAttend(p, t) = 0 Then
                desiredWorkshop = ChoiceAtRank(p, rank)
                If desiredWorkshop > 0 Then
                    If gWorkshopTrack(desiredWorkshop) = t Then
                        If capacityLeft(desiredWorkshop) > 0 Then
                            If Not IsLeaderOfWorkshop(p, desiredWorkshop) Then
                                gAttend(p, t) = desiredWorkshop
                                capacityLeft(desiredWorkshop) = capacityLeft(desiredWorkshop) - 1
                            End If
                        End If
                    End If
                End If
            End If
        Next p
    Next rank

    For p = 1 To gParticipantCount
        If gLead(p, t) = 0 And gAttend(p, t) = 0 Then
            w = BestFallbackWorkshop(p, t, capacityLeft)
            If w > 0 Then
                gAttend(p, t) = w
                capacityLeft(w) = capacityLeft(w) - 1
            End If
        End If
    Next p
End Sub

Private Function BestFallbackWorkshop(ByVal p As Long, ByVal t As Long, ByRef capacityLeft() As Long) As Long
    Dim bestWorkshop As Long, bestCapacity As Long
    Dim w As Long
    bestCapacity = -1
    For w = 1 To gWorkshopCount
        If gWorkshopTrack(w) = t And capacityLeft(w) > 0 Then
            If Not IsLeaderOfWorkshop(p, w) Then
                If capacityLeft(w) > bestCapacity Then
                    bestCapacity = capacityLeft(w)
                    bestWorkshop = w
                End If
            End If
        End If
    Next w
    BestFallbackWorkshop = bestWorkshop
End Function

Private Sub WriteResults()
    Dim scheduleSheet As Worksheet, participantSheet As Worksheet, statsSheet As Worksheet
    Set scheduleSheet = AddOrClearSheet("Result_Schedule")
    Set participantSheet = AddOrClearSheet("Result_Participants")
    Set statsSheet = AddOrClearSheet("Result_Stats")

    WriteScheduleSheet scheduleSheet
    WriteParticipantSheet participantSheet
    WriteStatsSheet statsSheet
End Sub

Private Sub WriteScheduleSheet(ByVal ws As Worksheet)
    ws.Range("A1:J1").Value = Array("track", "room_id", "room", "capacity", "workshop_id", "title", "leaders", "attendees", "occupancy", "free")

    Dim row As Long, t As Long, r As Long, w As Long
    row = 2
    For t = 1 To gTrackCount
        For r = 1 To gRoomCount
            w = gSlotWorkshop(t, r)
            ws.Cells(row, 1).Value = gTracks(t)
            ws.Cells(row, 2).Value = gRooms(r).Id
            ws.Cells(row, 3).Value = gRooms(r).Name
            ws.Cells(row, 4).Value = gRooms(r).Capacity
            If w > 0 Then
                ws.Cells(row, 5).Value = gWorkshops(w).Id
                ws.Cells(row, 6).Value = gWorkshops(w).Title
                ws.Cells(row, 7).Value = LeaderNames(w)
                ws.Cells(row, 8).Value = AttendeeCount(w, t)
                ws.Cells(row, 9).Value = AttendeeCount(w, t) + LeaderCount(w)
                ws.Cells(row, 10).Value = gRooms(r).Capacity - (AttendeeCount(w, t) + LeaderCount(w))
            End If
            row = row + 1
        Next r
    Next t
    ws.Columns.AutoFit
End Sub

Private Sub WriteParticipantSheet(ByVal ws As Worksheet)
    ws.Cells(1, 1).Value = "participant_id"
    ws.Cells(1, 2).Value = "name"

    Dim t As Long
    For t = 1 To gTrackCount
        ws.Cells(1, 2 + t).Value = gTracks(t)
    Next t

    Dim p As Long, w As Long, rank As Long
    For p = 1 To gParticipantCount
        ws.Cells(p + 1, 1).Value = gParticipants(p).Id
        ws.Cells(p + 1, 2).Value = gParticipants(p).Name
        For t = 1 To gTrackCount
            If gLead(p, t) > 0 Then
                w = gLead(p, t)
                ws.Cells(p + 1, 2 + t).Value = "LEITET: " & gWorkshops(w).Title & " (" & gRooms(gWorkshopRoom(w)).Name & ")"
            Else
                w = gAttend(p, t)
                rank = PreferenceRank(p, w)
                If rank > 0 Then
                    ws.Cells(p + 1, 2 + t).Value = gWorkshops(w).Title & " (" & gRooms(gWorkshopRoom(w)).Name & ", Rang " & rank & ")"
                Else
                    ws.Cells(p + 1, 2 + t).Value = gWorkshops(w).Title & " (" & gRooms(gWorkshopRoom(w)).Name & ", ohne Wunsch)"
                End If
            End If
        Next t
    Next p
    ws.Columns.AutoFit
End Sub

Private Sub WriteStatsSheet(ByVal ws As Worksheet)
    ws.Range("A1:B1").Value = Array("metric", "value")

    Dim rankHits() As Long
    ReDim rankHits(1 To UBound(gWeights))

    Dim unchosen As Long, totalScore As Long
    Dim p As Long, t As Long, w As Long, rank As Long
    For p = 1 To gParticipantCount
        For t = 1 To gTrackCount
            w = gAttend(p, t)
            If w > 0 Then
                rank = PreferenceRank(p, w)
                If rank > 0 Then
                    If rank <= UBound(rankHits) Then rankHits(rank) = rankHits(rank) + 1
                    totalScore = totalScore + PreferenceScore(rank)
                Else
                    unchosen = unchosen + 1
                End If
            End If
        Next t
    Next p

    ws.Cells(2, 1).Value = "objective_value_heuristic"
    ws.Cells(2, 2).Value = totalScore

    Dim row As Long, i As Long
    row = 3
    For i = 1 To UBound(rankHits)
        ws.Cells(row, 1).Value = "rank_" & i
        ws.Cells(row, 2).Value = rankHits(i)
        row = row + 1
    Next i
    ws.Cells(row, 1).Value = "unchosen_fallback_assignments"
    ws.Cells(row, 2).Value = unchosen
    ws.Columns.AutoFit
End Sub

Private Function WorkshopOrder() As Long()
    Dim order() As Long
    ReDim order(1 To gWorkshopCount)

    Dim i As Long
    For i = 1 To gWorkshopCount
        order(i) = i
    Next i

    Dim j As Long, tmp As Long
    For i = 1 To gWorkshopCount - 1
        For j = i + 1 To gWorkshopCount
            If WorkshopDifficulty(order(j)) > WorkshopDifficulty(order(i)) Then
                tmp = order(i)
                order(i) = order(j)
                order(j) = tmp
            End If
        Next j
    Next i

    WorkshopOrder = order
End Function

Private Function WorkshopDifficulty(ByVal w As Long) As Long
    WorkshopDifficulty = LeaderCount(w) * 10
    If gWorkshops(w).FixedTrack <> "" Then WorkshopDifficulty = WorkshopDifficulty + 100
    If gWorkshops(w).FixedRoom <> "" Then WorkshopDifficulty = WorkshopDifficulty + 100
End Function

Private Function WorkshopAllowsTrack(ByVal w As Long, ByVal t As Long) As Boolean
    If gWorkshops(w).FixedTrack = "" Then
        WorkshopAllowsTrack = True
    Else
        WorkshopAllowsTrack = (gWorkshops(w).FixedTrack = gTracks(t))
    End If
End Function

Private Function WorkshopAllowsRoom(ByVal w As Long, ByVal r As Long) As Boolean
    If gWorkshops(w).FixedRoom = "" Then
        WorkshopAllowsRoom = True
    Else
        WorkshopAllowsRoom = (gWorkshops(w).FixedRoom = gRooms(r).Id Or gWorkshops(w).FixedRoom = gRooms(r).Name)
    End If
End Function

Private Function ChoiceAtRank(ByVal p As Long, ByVal rank As Long) As Long
    If rank < LBound(gParticipants(p).Choices) Or rank > UBound(gParticipants(p).Choices) Then
        ChoiceAtRank = 0
    Else
        ChoiceAtRank = gParticipants(p).Choices(rank)
    End If
End Function

Private Function PreferenceRank(ByVal p As Long, ByVal w As Long) As Long
    Dim i As Long
    For i = LBound(gParticipants(p).Choices) To UBound(gParticipants(p).Choices)
        If gParticipants(p).Choices(i) = w Then
            PreferenceRank = i
            Exit Function
        End If
    Next i
End Function

Private Function PreferenceScore(ByVal rank As Long) As Long
    If rank <= 0 Then
        PreferenceScore = 0
    ElseIf rank > UBound(gWeights) Then
        PreferenceScore = gWeights(UBound(gWeights))
    Else
        PreferenceScore = gWeights(rank)
    End If
End Function

Private Function IsLeaderOfWorkshop(ByVal p As Long, ByVal w As Long) As Boolean
    Dim i As Long
    For i = LBound(gWorkshops(w).Leaders) To UBound(gWorkshops(w).Leaders)
        If gWorkshops(w).Leaders(i) = p Then
            IsLeaderOfWorkshop = True
            Exit Function
        End If
    Next i
End Function

Private Function LeaderCount(ByVal w As Long) As Long
    LeaderCount = UBound(gWorkshops(w).Leaders) - LBound(gWorkshops(w).Leaders) + 1
End Function

Private Function LeaderNames(ByVal w As Long) As String
    Dim pieces As String, i As Long, p As Long
    For i = LBound(gWorkshops(w).Leaders) To UBound(gWorkshops(w).Leaders)
        p = gWorkshops(w).Leaders(i)
        If pieces <> "" Then pieces = pieces & ", "
        pieces = pieces & gParticipants(p).Name
    Next i
    LeaderNames = pieces
End Function

Private Function AttendeeCount(ByVal w As Long, ByVal t As Long) As Long
    Dim p As Long
    For p = 1 To gParticipantCount
        If gAttend(p, t) = w Then AttendeeCount = AttendeeCount + 1
    Next p
End Function

Private Function ReadLeaderIds(ByVal ws As Worksheet, ByVal headers As Object, ByVal row As Long) As String
    Dim result As String
    If headers.Exists("leader_ids") Then
        result = CellText(ws, row, headers("leader_ids"))
    End If

    Dim key As Variant, value As String
    For Each key In headers.Keys
        If Left$(CStr(key), 7) = "leader_" And CStr(key) <> "leader_ids" Then
            value = CellText(ws, row, CLng(headers(key)))
            If value <> "" Then
                If result <> "" Then result = result & ","
                result = result & value
            End If
        End If
    Next key

    ReadLeaderIds = result
End Function

Private Function SortedChoiceHeaders(ByVal headers As Object) As Object
    Dim result As Object
    Set result = CreateObject("Scripting.Dictionary")

    Dim i As Long, key As String
    For i = 1 To 200
        key = "choice_" & i
        If headers.Exists(key) Then result(CStr(i)) = CLng(headers(key))
    Next i

    Set SortedChoiceHeaders = result
End Function

Private Function HeaderMap(ByVal ws As Worksheet) As Object
    Dim result As Object
    Set result = CreateObject("Scripting.Dictionary")

    Dim lastCol As Long, c As Long, header As String
    lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    For c = 1 To lastCol
        header = LCase$(Trim$(CStr(ws.Cells(1, c).Value)))
        If header <> "" Then result(header) = c
    Next c

    Set HeaderMap = result
End Function

Private Sub RequireHeader(ByVal headers As Object, ByVal sheetName As String, ByVal headerName As String)
    If Not headers.Exists(headerName) Then
        Err.Raise vbObjectError + 401, , "Blatt '" & sheetName & "' braucht die Spalte '" & headerName & "'."
    End If
End Sub

Private Function CellText(ByVal ws As Worksheet, ByVal row As Long, ByVal col As Long) As String
    CellText = Trim$(CStr(ws.Cells(row, col).Value))
End Function

Private Function LastUsedRow(ByVal ws As Worksheet) As Long
    Dim lastCell As Range
    Set lastCell = ws.Cells.Find(What:="*", After:=ws.Cells(1, 1), LookIn:=xlFormulas, LookAt:=xlPart, SearchOrder:=xlByRows, SearchDirection:=xlPrevious)
    If lastCell Is Nothing Then
        LastUsedRow = 1
    Else
        LastUsedRow = lastCell.Row
    End If
End Function

Private Function SheetExists(ByVal sheetName As String) As Boolean
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(sheetName)
    SheetExists = Not ws Is Nothing
    On Error GoTo 0
End Function

Private Function RequiredSheet(ByVal sheetName As String) As Worksheet
    If Not SheetExists(sheetName) Then
        Err.Raise vbObjectError + 402, , "Blatt '" & sheetName & "' fehlt."
    End If
    Set RequiredSheet = ThisWorkbook.Worksheets(sheetName)
End Function

Private Function AddOrClearSheet(ByVal sheetName As String) As Worksheet
    If SheetExists(sheetName) Then
        Set AddOrClearSheet = ThisWorkbook.Worksheets(sheetName)
        AddOrClearSheet.Cells.Clear
    Else
        Set AddOrClearSheet = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        AddOrClearSheet.Name = sheetName
    End If
End Function

Private Function MaxLong(ByVal a As Long, ByVal b As Long) As Long
    If a > b Then
        MaxLong = a
    Else
        MaxLong = b
    End If
End Function
