Attribute VB_Name = "PosterKPBlock"
Option Explicit

' Independent VBA prototype V3; no changes to RPKTools 0.7.9.
Private Const AREA_NAME As String = "POSTER_KP_CONTENT"
Private Const OUTPUT_NAME As String = "POSTER_KP_BLOCK"
Private Const EPS_MM As Double = 0.005

Private Type Box
    X As Double
    Y As Double
    W As Double
    H As Double
End Type

Public Sub BuildKPBlock()
    Dim doc As Document, pg As Page, dst As Layer, sel As ShapeRange, hit As ShapeRange
    Dim marker As Shape, item As Shape, corners As Rectangle
    Dim original As Box, frame As Box, pageBox As Box, artArea As Box, artBox As Box
    Dim wText As Shape, hText As Shape, wLabel As Box, hLabel As Box, finished As Shape, resultBox As Box
    Dim copies As ShapeRange, result As ShapeRange, unitsPerMM As Double, tol As Double, stroke As Double
    Dim started As Boolean, wrote As Boolean, committed As Boolean, ended As Boolean, undone As Boolean
    Dim pad As Double, gap As Double, scale As Double, errText As String, i As Long
    Dim tx As Double, ty As Double, lineH As Double, lineV As Double, arrow As Double

    On Error GoTo failed
    If Application.Documents.Count = 0 Then Refuse Ru("041E 0442 043A 0440 043E 0439 0442 0435 0020 0434 043E 043A 0443 043C 0435 043D 0442 0020 0043 006F 0072 0065 006C 0044 0052 0041 0057 002E")
    Set doc = ActiveDocument
    ' Do not allow CorelDRAW transforms to create extra, unreferenced copies.
    If doc.ApplyToDuplicate Then Refuse Ru("041E 0442 043A 043B 044E 0447 0438 0442 0435 0020 00AB 041F 0440 0438 043C 0435 043D 0438 0442 044C 0020 043A 0020 043A 043E 043F 0438 0438 00BB 0020 0028 0041 0070 0070 006C 0079 0020 0074 006F 0020 0064 0075 0070 006C 0069 0063 0061 0074 0065 0029 0020 0432 0020 0043 006F 0072 0065 006C 0044 0052 0041 0057 0020 0438 0020 0437 0430 043F 0443 0441 0442 0438 0442 0435 0020 043C 0430 043A 0440 043E 0441 0020 0435 0449 0451 0020 0440 0430 0437 002E")
    If Abs(doc.WorldScale - 1#) > 0.000001 Then Refuse Ru("041E 0442 043A 0440 043E 0439 0442 0435 0020 043A 043E 043F 0438 044E 0020 043C 0430 043A 0435 0442 0430 0020 0432 0020 043C 0430 0441 0448 0442 0430 0431 0435 0020 0031 003A 0031 002E")
    Set pg = ActivePage
    Set sel = ActiveSelectionRange
    If sel.Count = 0 Then Refuse Ru("0412 044B 0434 0435 043B 0438 0442 0435 0020 043C 0430 043A 0435 0442 0020 0431 0435 0437 0020 0440 0430 043C 043A 0438 0020 0440 0430 0431 043E 0447 0435 0439 0020 043E 0431 043B 0430 0441 0442 0438 002E")
    Set dst = ActiveLayer
    If dst Is Nothing Then Refuse Ru("0412 044B 0431 0435 0440 0438 0442 0435 0020 0432 0438 0434 0438 043C 044B 0439 0020 0440 0435 0434 0430 043A 0442 0438 0440 0443 0435 043C 044B 0439 0020 0441 043B 043E 0439 0020 0441 0442 0440 0430 043D 0438 0446 044B 002E")
    If Not dst.Editable Or Not dst.Visible Or dst.Master Or dst.IsSpecialLayer Then Refuse Ru("0412 044B 0431 0435 0440 0438 0442 0435 0020 0432 0438 0434 0438 043C 044B 0439 0020 0440 0435 0434 0430 043A 0442 0438 0440 0443 0435 043C 044B 0439 0020 0441 043B 043E 0439 0020 0441 0442 0440 0430 043D 0438 0446 044B 002E")
    If dst.Page.Index <> pg.Index Then Refuse Ru("0412 044B 0431 0435 0440 0438 0442 0435 0020 0441 043B 043E 0439 0020 0442 0435 043A 0443 0449 0435 0439 0020 0441 0442 0440 0430 043D 0438 0446 044B 002E")
    If Not dst.Printable Then Refuse Ru("0412 043A 043B 044E 0447 0438 0442 0435 0020 043F 0435 0447 0430 0442 044C 0020 043D 0430 0020 0446 0435 043B 0435 0432 043E 043C 0020 0441 043B 043E 0435 0020 0438 043B 0438 0020 0432 044B 0431 0435 0440 0438 0442 0435 0020 0434 0440 0443 0433 043E 0439 002E")

    Set hit = pg.FindShapes(Name:=AREA_NAME, Recursive:=True)
    If hit.Count <> 1 Then Refuse Ru("041D 0430 0020 0442 0435 043A 0443 0449 0435 0439 0020 0441 0442 0440 0430 043D 0438 0446 0435 0020 043D 0443 0436 0435 043D 0020 0440 043E 0432 043D 043E 0020 043E 0434 0438 043D 0020 043F 0440 044F 043C 043E 0443 0433 043E 043B 044C 043D 0438 043A 0020 0050 004F 0053 0054 0045 0052 005F 004B 0050 005F 0043 004F 004E 0054 0045 004E 0054 002E")
    Set marker = hit(1)
    Set hit = pg.FindShapes(Name:=AREA_NAME, Recursive:=False)
    If hit.Count <> 1 Then Refuse Ru("0050 004F 0053 0054 0045 0052 005F 004B 0050 005F 0043 004F 004E 0054 0045 004E 0054 0020 0434 043E 043B 0436 0435 043D 0020 043B 0435 0436 0430 0442 044C 0020 043E 0442 0434 0435 043B 044C 043D 043E 002C 0020 043D 0435 0020 0432 0020 0433 0440 0443 043F 043F 0435 0020 0438 0020 043D 0435 0020 0432 043D 0443 0442 0440 0438 0020 043A 043E 043D 0442 0435 0439 043D 0435 0440 0430 002E")
    If hit(1).StaticID <> marker.StaticID Then Refuse Ru("0420 0430 043C 043A 0430 0020 0434 043E 043B 0436 043D 0430 0020 0431 044B 0442 044C 0020 043E 0442 0434 0435 043B 044C 043D 044B 043C 0020 043E 0431 044A 0435 043A 0442 043E 043C 0020 0442 0435 043A 0443 0449 0435 0439 0020 0441 0442 0440 0430 043D 0438 0446 044B 002E")
    If Not marker.ParentGroup Is Nothing Then Refuse Ru("0412 044B 043D 0435 0441 0438 0442 0435 0020 0440 0430 043C 043A 0443 0020 0050 004F 0053 0054 0045 0052 005F 004B 0050 005F 0043 004F 004E 0054 0045 004E 0054 0020 0438 0437 0020 0433 0440 0443 043F 043F 044B 002E")
    If marker.Type <> cdrRectangleShape Then Refuse Ru("0050 004F 0053 0054 0045 0052 005F 004B 0050 005F 0043 004F 004E 0054 0045 004E 0054 0020 0434 043E 043B 0436 0435 043D 0020 0431 044B 0442 044C 0020 043E 0431 044B 0447 043D 044B 043C 0020 043F 0440 044F 043C 043E 0443 0433 043E 043B 044C 043D 0438 043A 043E 043C 002E")
    Set corners = marker.Rectangle
    If corners.RadiusUpperLeft <> 0# Or corners.RadiusUpperRight <> 0# Or _
       corners.RadiusLowerLeft <> 0# Or corners.RadiusLowerRight <> 0# Then
        Refuse Ru("0423 0431 0435 0440 0438 0442 0435 0020 0441 043A 0440 0443 0433 043B 0435 043D 0438 044F 0020 0438 043B 0438 0020 0444 0430 0441 043A 0438 0020 0441 0020 0443 0433 043B 043E 0432 0020 0440 0430 043C 043A 0438 0020 0050 004F 0053 0054 0045 0052 005F 004B 0050 005F 0043 004F 004E 0054 0045 004E 0054 002E")
    End If
    If Abs(marker.RotationAngle) > 0.005 Or Abs(marker.AbsoluteSkew) > 0.005 Then Refuse Ru("0420 0430 043C 043A 0430 0020 0434 043E 043B 0436 043D 0430 0020 0431 044B 0442 044C 0020 0431 0435 0437 0020 043F 043E 0432 043E 0440 043E 0442 0430 0020 0438 0020 043F 0435 0440 0435 043A 043E 0441 0430 002E")
    If marker.Layer.Master Or marker.Layer.IsSpecialLayer Then Refuse Ru("0420 0430 0437 043C 0435 0441 0442 0438 0442 0435 0020 0440 0430 043C 043A 0443 0020 043D 0430 0020 043E 0431 044B 0447 043D 043E 043C 0020 0441 043B 043E 0435 0020 0442 0435 043A 0443 0449 0435 0439 0020 0441 0442 0440 0430 043D 0438 0446 044B 002E")
    If marker.Layer.Page.Index <> pg.Index Then Refuse Ru("0420 0430 043C 043A 0430 0020 0434 043E 043B 0436 043D 0430 0020 043D 0430 0445 043E 0434 0438 0442 044C 0441 044F 0020 043D 0430 0020 0442 0435 043A 0443 0449 0435 0439 0020 0441 0442 0440 0430 043D 0438 0446 0435 002E")
    Set hit = pg.FindShapes(Name:=OUTPUT_NAME, Recursive:=True)
    If hit.Count <> 0 Then Refuse Ru("041D 0430 0020 0441 0442 0440 0430 043D 0438 0446 0435 0020 0443 0436 0435 0020 0435 0441 0442 044C 0020 0431 043B 043E 043A 0020 0434 043B 044F 0020 041A 041F 002E 0020 0423 0431 0435 0440 0438 0442 0435 0020 043F 0440 0435 0436 043D 0438 0439 0020 0431 043B 043E 043A 0020 043F 0435 0440 0435 0434 0020 043F 043E 0432 0442 043E 0440 043E 043C 002E")
    unitsPerMM = doc.ToUnits(1#, cdrMillimeter)
    If unitsPerMM <= 0# Then Refuse Ru("041D 0435 0020 0443 0434 0430 043B 043E 0441 044C 0020 043E 043F 0440 0435 0434 0435 043B 0438 0442 044C 0020 0435 0434 0438 043D 0438 0446 044B 0020 0434 043E 043A 0443 043C 0435 043D 0442 0430 002E")
    tol = EPS_MM * unitsPerMM
    stroke = 0.22 * unitsPerMM
    BoxOfShape marker, frame, False
    pageBox.X = pg.LeftX: pageBox.Y = pg.BottomY
    pageBox.W = pg.SizeWidth: pageBox.H = pg.SizeHeight
    If Not ContainsBox(pageBox, frame, tol) Then Refuse Ru("0420 0430 043C 043A 0430 0020 0434 043E 043B 0436 043D 0430 0020 043F 043E 043B 043D 043E 0441 0442 044C 044E 0020 043F 043E 043C 0435 0449 0430 0442 044C 0441 044F 0020 0432 043D 0443 0442 0440 0438 0020 0441 0442 0440 0430 043D 0438 0446 044B 002E")
    For Each item In sel
        ValidateArt item, marker.StaticID, pg.Index, frame, pageBox, tol
    Next item
    BoxOfRange sel, original, True
    If original.W <= tol Or original.H <= tol Then Refuse Ru("0423 0020 0432 044B 0434 0435 043B 0435 043D 0438 044F 0020 043D 0435 0442 0020 0438 0437 043C 0435 0440 0438 043C 043E 0439 0020 0448 0438 0440 0438 043D 044B 0020 0438 043B 0438 0020 0432 044B 0441 043E 0442 044B 002E")
    If frame.W <= tol Or frame.H <= tol Then Refuse Ru("0420 0430 043C 043A 0430 0020 0440 0430 0431 043E 0447 0435 0439 0020 043E 0431 043B 0430 0441 0442 0438 0020 0438 043C 0435 0435 0442 0020 043D 0443 043B 0435 0432 043E 0439 0020 0440 0430 0437 043C 0435 0440 002E")
    pad = Clamp(0.04 * Smaller(frame.W, frame.H), 1.5 * unitsPerMM, 8# * unitsPerMM)
    gap = Clamp(0.025 * Smaller(frame.W, frame.H), 0.8 * unitsPerMM, 2.4 * unitsPerMM)
    If frame.W < 2# * pad + 4# * gap Or frame.H < 2# * pad + 4# * gap Then Refuse Ru("0412 0020 0440 0430 0431 043E 0447 0435 0439 0020 043E 0431 043B 0430 0441 0442 0438 0020 043D 0435 0434 043E 0441 0442 0430 0442 043E 0447 043D 043E 0020 043C 0435 0441 0442 0430 002E")

    doc.BeginCommandGroup "POSTER KP"
    started = True
    Set result = New ShapeRange

    Set wText = dst.CreateArtisticText(frame.X, frame.Y, SizeText(False, original.W / unitsPerMM), , , "Arial", 9, cdrTrue)
    wrote = True
    PrepLabel wText
    result.Add wText
    Set hText = dst.CreateArtisticText(frame.X, frame.Y, SizeText(True, original.H / unitsPerMM), , , "Arial", 9, cdrTrue)
    PrepLabel hText
    hText.Rotate 90#
    result.Add hText
    BoxOfShape wText, wLabel, True
    BoxOfShape hText, hLabel, True
    If Not ArtworkArea(frame, wLabel, hLabel, pad, gap, tol, artArea) Then Refuse Ru("0412 0020 0440 0430 0431 043E 0447 0435 0439 0020 043E 0431 043B 0430 0441 0442 0438 0020 043D 0435 0434 043E 0441 0442 0430 0442 043E 0447 043D 043E 0020 043C 0435 0441 0442 0430 0020 0434 043B 044F 0020 043F 043E 0434 043F 0438 0441 0435 0439 0020 0438 0020 0440 0438 0441 0443 043D 043A 0430 002E")

    Set copies = sel.Duplicate(0, 0)
    If copies.Count <> sel.Count Then Refuse Ru("0043 006F 0072 0065 006C 0044 0052 0041 0057 0020 043D 0435 0020 043F 043E 043B 043D 043E 0441 0442 044C 044E 0020 0441 043A 043E 043F 0438 0440 043E 0432 0430 043B 0020 0432 044B 0434 0435 043B 0435 043D 0438 0435 002E")
    copies.MoveToLayer dst
    BoxOfRange copies, artBox, True
    For i = 1 To 5
        If artBox.W <= tol Or artBox.H <= tol Then Refuse Ru("041D 0435 0020 0443 0434 0430 043B 043E 0441 044C 0020 043F 043E 043B 0443 0447 0438 0442 044C 0020 0433 0430 0431 0430 0440 0438 0442 044B 0020 043A 043E 043F 0438 0438 002E")
        scale = FitScale(artArea, artBox)
        If i > 1 And scale >= 1# Then Exit For
        copies.StretchEx artBox.X, artBox.Y, scale * 0.9999, scale * 0.9999, True
        BoxOfRange copies, artBox, True
        If artBox.W <= artArea.W And artBox.H <= artArea.H Then Exit For
    Next i
    If artBox.W > artArea.W Or artBox.H > artArea.H Or artBox.W <= tol Or artBox.H <= tol Then Refuse Ru("041A 043E 043F 0438 044F 0020 043D 0435 0020 043F 043E 043C 0435 0449 0430 0435 0442 0441 044F 0020 0431 0435 0437 0020 0432 044B 0445 043E 0434 0430 0020 0437 0430 0020 0440 0430 0431 043E 0447 0443 044E 0020 043E 0431 043B 0430 0441 0442 044C 002E")

    copies.Move artArea.X + (artArea.W - artBox.W) / 2# - artBox.X, artArea.Y + (artArea.H - artBox.H) / 2# - artBox.Y
    BoxOfRange copies, artBox, True
    If Not ContainsBox(artArea, artBox, tol) Then Refuse Ru("041D 0435 0020 0443 0434 0430 043B 043E 0441 044C 0020 0442 043E 0447 043D 043E 0020 0440 0430 0437 043C 0435 0441 0442 0438 0442 044C 0020 043A 043E 043F 0438 044E 0020 0432 0020 0440 0430 0431 043E 0447 0435 0439 0020 043E 0431 043B 0430 0441 0442 0438 002E")
    For Each item In copies
        result.Add item
    Next item

    lineH = artBox.Y + artBox.H + gap
    lineV = artBox.X + artBox.W + gap
    tx = Clamp(artBox.X + (artBox.W - wLabel.W) / 2#, artArea.X, artArea.X + artArea.W - wLabel.W)
    ty = Clamp(artBox.Y + (artBox.H - hLabel.H) / 2#, artArea.Y, artArea.Y + artArea.H - hLabel.H)
    wText.Move tx - wLabel.X, lineH + gap - wLabel.Y
    hText.Move lineV + gap - hLabel.X, ty - hLabel.Y

    KPLine dst, result, stroke, artBox.X, lineH, artBox.X + artBox.W, lineH
    KPLine dst, result, stroke, lineV, artBox.Y, lineV, artBox.Y + artBox.H
    arrow = Smaller(0.6 * gap, artBox.W / 5#)
    If arrow >= 0.12 * unitsPerMM Then
        KPArrow dst, result, stroke, artBox.X, lineH, arrow, 0#
        KPArrow dst, result, stroke, artBox.X + artBox.W, lineH, -arrow, 0#
    End If
    arrow = Smaller(0.6 * gap, artBox.H / 5#)
    If arrow >= 0.12 * unitsPerMM Then
        KPArrow dst, result, stroke, lineV, artBox.Y, 0#, arrow
        KPArrow dst, result, stroke, lineV, artBox.Y + artBox.H, 0#, -arrow
    End If

    BoxOfRange result, resultBox, True
    If Not ContainsBox(frame, resultBox, tol) Then Refuse Ru("041F 043E 0434 043F 0438 0441 0438 0020 0438 043B 0438 0020 0440 0438 0441 0443 043D 043E 043A 0020 043D 0435 0020 043F 043E 043C 0435 0449 0430 044E 0442 0441 044F 0020 0432 0020 0440 0430 043C 043A 0443 002E")
    Set finished = result.Group
    finished.Name = OUTPUT_NAME
    BoxOfShape finished, resultBox, True
    finished.Move frame.X + (frame.W - resultBox.W) / 2# - resultBox.X, frame.Y + (frame.H - resultBox.H) / 2# - resultBox.Y
    BoxOfShape finished, resultBox, True
    If Not ContainsBox(frame, resultBox, tol) Then Refuse Ru("0413 043E 0442 043E 0432 044B 0439 0020 0431 043B 043E 043A 0020 043D 0435 0020 043F 043E 043C 0435 0449 0430 0435 0442 0441 044F 0020 0432 0020 0440 0430 043C 043A 0443 002E")
    doc.EndCommandGroup
    started = False
    committed = True
    GoTo tidy

failed:
    errText = Err.Description
    Resume tidy

tidy:
    On Error Resume Next
    If started Then
        Err.Clear
        doc.EndCommandGroup
        ended = (Err.Number = 0)
        If wrote And ended Then
            Err.Clear
            doc.Undo
            undone = (Err.Number = 0)
        End If
        If wrote And Not undone Then
            ' Best effort if the host rejects Undo. Never touch source items.
            If Not finished Is Nothing Then finished.Delete
            If Not copies Is Nothing Then copies.Delete
            If Not result Is Nothing Then result.Delete
            If Not wText Is Nothing Then wText.Delete
            If Not hText Is Nothing Then hText.Delete
            If Not ended Then doc.EndCommandGroup
        End If
    End If
    If committed Then
        finished.CreateSelection
    Else
        If wrote Then
            If Not sel Is Nothing Then sel.CreateSelection
        End If
        If Len(errText) > 0 Then MsgBox errText, vbExclamation, "POSTER / KP"
    End If
End Sub

Private Sub ValidateArt(ByVal item As Shape, ByVal markerId As Long, ByVal pageIndex As Long, ByRef frame As Box, ByRef pageBox As Box, ByVal tol As Double)
    Dim child As Shape, bounds As Box
    If item.StaticID = markerId Then Refuse Ru("0421 043D 0438 043C 0438 0442 0435 0020 0432 044B 0434 0435 043B 0435 043D 0438 0435 0020 0441 0020 0440 0430 043C 043A 0438 0020 0050 004F 0053 0054 0045 0052 005F 004B 0050 005F 0043 004F 004E 0054 0045 004E 0054 002E")
    If item.Locked Or Not item.Layer.Editable Or Not item.Layer.Visible Then Refuse Ru("0412 0020 0432 044B 0434 0435 043B 0435 043D 0438 0438 0020 0435 0441 0442 044C 0020 0437 0430 0431 043B 043E 043A 0438 0440 043E 0432 0430 043D 043D 044B 0435 0020 0438 043B 0438 0020 0441 043A 0440 044B 0442 044B 0435 0020 043E 0431 044A 0435 043A 0442 044B 002E")
    If item.Layer.Master Or item.Layer.IsSpecialLayer Or item.Layer.Page.Index <> pageIndex Then Refuse Ru("0412 044B 0434 0435 043B 044F 0439 0442 0435 0020 0442 043E 043B 044C 043A 043E 0020 043E 0431 044A 0435 043A 0442 044B 0020 0441 0020 043E 0431 044B 0447 043D 044B 0445 0020 0441 043B 043E 0451 0432 0020 0442 0435 043A 0443 0449 0435 0439 0020 0441 0442 0440 0430 043D 0438 0446 044B 002E")
    ' Read-only guard. Touching an edge counts as overlap; outlines are measured.
    BoxOfShape item, bounds, True
    If TouchesBox(frame, bounds, tol) Then Refuse Ru("0418 0441 0445 043E 0434 043D 0438 043A 0020 0437 0430 0445 043E 0434 0438 0442 0020 0432 0020 0440 0430 043C 043A 0443 0020 041A 041F 002E 0020 0420 0430 0437 043C 0435 0441 0442 0438 0442 0435 0020 0435 0433 043E 0020 0437 0430 0020 0435 0451 0020 043F 0440 0435 0434 0435 043B 0430 043C 0438 002E")
    If item.Layer.Printable And TouchesBox(pageBox, bounds, tol) Then Refuse Ru("0418 0441 0445 043E 0434 043D 0438 043A 0020 043F 043E 043F 0430 0434 0451 0442 0020 0432 0020 043F 0435 0447 0430 0442 044C 002E 0020 0420 0430 0437 043C 0435 0441 0442 0438 0442 0435 0020 0435 0433 043E 0020 0437 0430 0020 0440 0430 043C 043A 043E 0439 0020 043D 0430 0020 043D 0435 043F 0435 0447 0430 0442 0430 0435 043C 043E 043C 0020 0441 043B 043E 0435 002E")
    Select Case item.Type
        Case cdrGroupShape
            For Each child In item.Shapes
                ValidateArt child, markerId, pageIndex, frame, pageBox, tol
            Next child
        Case cdrCurveShape, cdrRectangleShape, cdrEllipseShape, cdrPolygonShape, cdrTextShape, cdrBitmapShape
            ' Native artwork only. No conversion, rasterization or external read.
        Case Else
            Refuse Ru("0412 0020 0432 044B 0434 0435 043B 0435 043D 0438 0438 0020 0435 0441 0442 044C 0020 043D 0435 043F 043E 0434 0434 0435 0440 0436 0438 0432 0430 0435 043C 044B 0439 0020 0442 0438 043F 0020 043E 0431 044A 0435 043A 0442 0430 002E")
    End Select
End Sub

Private Function ArtworkArea(ByRef frame As Box, ByRef wLabel As Box, ByRef hLabel As Box, ByVal pad As Double, ByVal gap As Double, ByVal tol As Double, ByRef art As Box) As Boolean
    art.X = frame.X + pad
    art.Y = frame.Y + pad
    art.W = frame.W - 2# * pad - hLabel.W - 3# * gap
    art.H = frame.H - 2# * pad - wLabel.H - 3# * gap
    ArtworkArea = (art.W > tol And art.H > tol And wLabel.W <= art.W And hLabel.H <= art.H)
End Function

Private Function FitScale(ByRef region As Box, ByRef art As Box) As Double
    FitScale = Smaller(region.W / art.W, region.H / art.H)
End Function

Private Function ContainsBox(ByRef outer As Box, ByRef inner As Box, ByVal tol As Double) As Boolean
    ContainsBox = (inner.X >= outer.X - tol And inner.Y >= outer.Y - tol And inner.X + inner.W <= outer.X + outer.W + tol And inner.Y + inner.H <= outer.Y + outer.H + tol)
End Function

Private Function TouchesBox(ByRef a As Box, ByRef b As Box, ByVal tol As Double) As Boolean
    TouchesBox = (a.X <= b.X + b.W + tol And b.X <= a.X + a.W + tol And a.Y <= b.Y + b.H + tol And b.Y <= a.Y + a.H + tol)
End Function

Private Sub KPArrow(ByVal dst As Layer, ByVal out As ShapeRange, ByVal stroke As Double, ByVal x As Double, ByVal y As Double, ByVal dx As Double, ByVal dy As Double)
    KPLine dst, out, stroke, x, y, x + dx - 0.45 * dy, y + dy + 0.45 * dx
    KPLine dst, out, stroke, x, y, x + dx + 0.45 * dy, y + dy - 0.45 * dx
End Sub

Private Sub KPLine(ByVal dst As Layer, ByVal out As ShapeRange, ByVal stroke As Double, ByVal x0 As Double, ByVal y0 As Double, ByVal x1 As Double, ByVal y1 As Double)
    Dim seg As Shape
    Set seg = dst.CreateLineSegment(x0, y0, x1, y1)
    out.Add seg
    seg.Fill.ApplyNoFill
    seg.Outline.Width = stroke
    seg.Outline.Color.RGBAssign 182, 29, 81
End Sub

Private Sub PrepLabel(ByVal label As Shape)
    label.Outline.SetNoOutline
    label.Fill.ApplyUniformFill CreateRGBColor(34, 26, 33)
End Sub

Private Sub BoxOfRange(ByVal sr As ShapeRange, ByRef b As Box, ByVal withOutline As Boolean)
    sr.GetBoundingBox b.X, b.Y, b.W, b.H, withOutline
End Sub

Private Sub BoxOfShape(ByVal s As Shape, ByRef b As Box, ByVal withOutline As Boolean)
    s.GetBoundingBox b.X, b.Y, b.W, b.H, withOutline
End Sub

Private Function SizeText(ByVal vertical As Boolean, ByVal sizeMM As Double) As String
    Dim shown As String
    shown = Format$(sizeMM, "0.00")
    Do While Right$(shown, 1) = "0"
        shown = Left$(shown, Len(shown) - 1)
    Loop
    If Not (Right$(shown, 1) Like "#") Then shown = Left$(shown, Len(shown) - 1)
    If vertical Then
        SizeText = Ru("0412 044B 0441 043E 0442 0430 0020")
    Else
        SizeText = Ru("0428 0438 0440 0438 043D 0430 0020")
    End If
    SizeText = SizeText & shown & Ru("0020 043C 043C")
End Function

Private Function Smaller(ByVal a As Double, ByVal b As Double) As Double
    If a < b Then Smaller = a Else Smaller = b
End Function

Private Function Clamp(ByVal v As Double, ByVal lower As Double, ByVal upper As Double) As Double
    If v < lower Then v = lower
    If v > upper Then v = upper
    Clamp = v
End Function

Private Sub Refuse(ByVal message As String)
    Err.Raise vbObjectError + 725, "PosterKPBlock", message
End Sub

Private Function Ru(ByVal hexWords As String) As String
    Dim word As Variant
    For Each word In Split(hexWords, " ")
        Ru = Ru & ChrW(CLng("&H" & word))
    Next word
End Function
