# Set Body Line Spacing To Single (1.0)
```
Sub SetBodyLineSpacingToSingle()
    Dim sld As Slide
    Dim shp As Shape
    Dim i As Long
    Dim pf As ParagraphFormat
    Dim updatedCount As Long

    For Each sld In ActivePresentation.Slides
        For Each shp In sld.Shapes
            If shp.HasTextFrame Then
                If shp.TextFrame.HasText And IsBodyShape(shp) Then
                    With shp.TextFrame.TextRange
                        For i = 1 To .Paragraphs.Count
                            Set pf = .Paragraphs(i).ParagraphFormat
                            pf.LineRuleWithin = msoTrue
                            pf.SpaceWithin = 1#
                        Next i
                    End With
                    updatedCount = updatedCount + 1
                End If
            End If
        Next shp
    Next sld

    MsgBox "Updated " & updatedCount & " body text box(es) to 1.0 line spacing.", vbInformation
End Sub

Private Function IsBodyShape(ByVal shp As Shape) As Boolean
    If shp.Type = msoPlaceholder Then
        Select Case shp.PlaceholderFormat.Type
            Case ppPlaceholderTitle, ppPlaceholderCenterTitle, ppPlaceholderSubtitle
                IsBodyShape = False
                Exit Function
        End Select
    End If
    IsBodyShape = True
End Function
```