# Left Align Body Text in All Slides:
```
Sub LeftAlignBodyTextAllSlides()
    Dim sld As Slide
    Dim shp As Shape
    Dim updatedCount As Long
    Dim isTitleShape As Boolean
    
    If ActivePresentation Is Nothing Then
        MsgBox "No open presentation found.", vbExclamation, "Left Align Body Text"
        Exit Sub
    End If
    
    updatedCount = 0
    
    For Each sld In ActivePresentation.Slides
        For Each shp In sld.Shapes
            isTitleShape = False
            
            ' Skip Title and Center Title placeholders safely
            If shp.Type = msoPlaceholder Then
                On Error Resume Next
                If shp.PlaceholderFormat.Type = ppPlaceholderTitle Or _
                   shp.PlaceholderFormat.Type = ppPlaceholderCenterTitle Then
                    isTitleShape = True
                End If
                On Error GoTo 0
            End If
            
            If Not isTitleShape Then
                If shp.HasTextFrame Then
                    If shp.TextFrame.HasText Then
                        LeftAlignTextRange shp.TextFrame.TextRange
                        updatedCount = updatedCount + 1
                    End If
                ElseIf shp.Type = msoGroup Then
                    LeftAlignGroupShape shp
                    updatedCount = updatedCount + 1
                End If
            End If
        Next shp
    Next sld
    
    MsgBox "Done! Left-aligned body text on " & updatedCount & " item(s).", vbInformation, "Left Align Body Text"
End Sub

Private Sub LeftAlignTextRange(ByVal tr As TextRange)
    Dim paraIdx As Long
    On Error Resume Next
    For paraIdx = 1 To tr.Paragraphs.Count
        tr.Paragraphs(paraIdx).ParagraphFormat.Alignment = ppAlignLeft
    Next paraIdx
    tr.ParagraphFormat.Alignment = ppAlignLeft
    On Error GoTo 0
End Sub

Private Sub LeftAlignGroupShape(ByVal grp As Shape)
    Dim i As Long
    For i = 1 To grp.GroupItems.Count
        With grp.GroupItems(i)
            If .HasTextFrame Then
                If .TextFrame.HasText Then
                    LeftAlignTextRange .TextFrame.TextRange
                End If
            ElseIf .Type = msoGroup Then
                LeftAlignGroupShape grp.GroupItems(i)
            End If
        End With
    Next i
End Sub
```