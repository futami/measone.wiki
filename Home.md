Welcome to the measone wiki!

    Public Sub SetHeader(description As String, serial As String, condition As String, lane As Integer, guid As String)
        If Enable = False Then Exit Sub
        
        uuid = Left(guid, 38)
        started_at = Now
        
        Dim obj As New clsJson
        Call obj.NewRow
        Call obj.AddData("description", description)
        Call obj.AddData("serial", serial)
        Call obj.AddData("condition", condition)
        Call obj.AddData("lane", lane)
        Call obj.AddData("uuid", uuid)
        Call obj.AddData("series", started_at)
        
        Dim url
        url = "http://133.153.129.111:8000/api/conditions/"
        Call postdata(url, obj.Encode)
    End Sub
    
    Public Sub AddEntry(item As String, value As Variant, Optional unit As String)
        If Enable = False Then Exit Sub
        
        Dim obj As New clsJson
        Call obj.NewRow
        Call obj.AddData("uuid", uuid)
        Call obj.AddData("item", item)
        Call obj.AddData("value", value)
        
        If Not IsMissing(unit) Then
            If unit <> "" Then
                Call obj.AddData("unit", unit)
            End If
        End If
        
        Dim url
        url = "http://133.153.129.111:8000/api/entries/"
        Call postdata(url, obj.Encode)
    End Sub
    
    Public Sub AddEntries(items() As String, values As Variant, Optional units As Variant)
        If Enable = False Then Exit Sub
        Dim i As Integer
        For i = 0 To UBound(items)
            If IsMissing(units) Then
                Call AddEntry(items(i), values(i))
            Else
                Call AddEntry(items(i), values(i), CStr(units(i)))
            End If
        Next
    End Sub
