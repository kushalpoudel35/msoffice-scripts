# Standardize Fonts in All the Slides:
```
Sub StandardizeFontsAllSlides()
    Dim sld As Slide
    Dim shp As Shape
    Dim updatedCount As Long
    Dim isTitleShape As Boolean
    
    If ActivePresentation Is Nothing Then
        MsgBox "No open presentation found.", vbExclamation, "Standardize Fonts"
        Exit Sub
    End If
    
    updatedCount = 0
    
    For Each sld In ActivePresentation.Slides
        For Each shp In sld.Shapes
            isTitleShape = False
            
            ' Safely check if the shape is a Title or Center Title placeholder
            If shp.Type = msoPlaceholder Then
                On Error Resume Next
                If shp.PlaceholderFormat.Type = ppPlaceholderTitle Or _
                   shp.PlaceholderFormat.Type = ppPlaceholderCenterTitle Then
                    isTitleShape = True
                End If
                On Error GoTo 0
            End If
            
            If shp.HasTable Then
                FormatTableFont shp.Table, "Arial", 20
                updatedCount = updatedCount + 1
            ElseIf shp.HasTextFrame Then
                If shp.TextFrame.HasText Then
                    If isTitleShape Then
                        ApplyFontToTextRange shp.TextFrame.TextRange, "Arial", 44
                    Else
                        ApplyFontToTextRange shp.TextFrame.TextRange, "Arial", 28
                    End If
                    updatedCount = updatedCount + 1
                End If
            ElseIf shp.Type = msoGroup Then
                FormatGroupShape shp, "Arial", 28, 20
                updatedCount = updatedCount + 1
            End If
        Next shp
    Next sld
    
    MsgBox "Done! Updated text/table elements on " & updatedCount & " item(s).", vbInformation, "Standardize Fonts"
End Sub

Private Sub ApplyFontToTextRange(ByVal tr As TextRange, ByVal fontName As String, ByVal fontSize As Single)
    Dim runIdx As Long
    On Error Resume Next
    For runIdx = 1 To tr.Runs.Count
        With tr.Runs(runIdx).Font
            .Name = fontName
            .Size = fontSize
        End With
    Next runIdx
    With tr.Font
        .Name = fontName
        .Size = fontSize
    End With
    On Error GoTo 0
End Sub

Private Sub FormatTableFont(ByVal tbl As Table, ByVal fontName As String, ByVal fontSize As Single)
    Dim r As Long, c As Long
    For r = 1 To tbl.Rows.Count
        For c = 1 To tbl.Columns.Count
            If tbl.Cell(r, c).Shape.HasTextFrame Then
                If tbl.Cell(r, c).Shape.TextFrame.HasText Then
                    ApplyFontToTextRange tbl.Cell(r, c).Shape.TextFrame.TextRange, fontName, fontSize
                End If
            End If
        Next c
    Next r
End Sub

Private Sub FormatGroupShape(ByVal grp As Shape, ByVal fontName As String, ByVal bodySize As Single, ByVal tableSize As Single)
    Dim i As Long
    For i = 1 To grp.GroupItems.Count
        With grp.GroupItems(i)
            If .HasTable Then
                FormatTableFont .Table, fontName, tableSize
            ElseIf .HasTextFrame Then
                If .TextFrame.HasText Then
                    ApplyFontToTextRange .TextFrame.TextRange, fontName, bodySize
                End If
            ElseIf .Type = msoGroup Then
                FormatGroupShape grp.GroupItems(i), fontName, bodySize, tableSize
            End If
        End With
    Next i
End Sub
```