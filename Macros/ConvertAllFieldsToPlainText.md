# Convert the Grey Word fields in Microsoft Word to normal text:

```

Sub ConvertAllFieldsToPlainText()

    Dim fld As Field

    For Each fld In ActiveDocument.Fields
        fld.Unlink
    Next fld

    MsgBox "All fields converted to ordinary text."

End Sub

```
