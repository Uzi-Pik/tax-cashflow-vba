Attribute VB_Name = "CsvCodec"
Option Explicit

Public Function CsvRecords(ByVal source As String) As Collection
    Dim records As New Collection, fields As New Collection, ch As String
    Dim value As String, i As Long, quoted As Boolean, closed As Boolean
    If Left$(source, 1) = ChrW(-257) Then source = Mid$(source, 2)
    For i = 1 To Len(source)
        ch = Mid$(source, i, 1)
        If quoted Then
            If ch = """" Then
                If Mid$(source, i + 1, 1) = """" Then
                    value = value & ch: i = i + 1
                Else
                    quoted = False: closed = True
                End If
            Else
                value = value & ch
            End If
        Else
            Select Case ch
            Case """"
                If Len(value) > 0 Or closed Then Err.Raise 5, "CsvCodec", "Unexpected quote"
                quoted = True
            Case ","
                fields.Add value: value = "": closed = False
            Case vbCr, vbLf
                If fields.Count > 0 Or Len(value) > 0 Or closed Then
                    fields.Add value: records.Add fields
                End If
                Set fields = New Collection: value = "": closed = False
                If ch = vbCr And Mid$(source, i + 1, 1) = vbLf Then i = i + 1
            Case Else
                If closed Then Err.Raise 5, "CsvCodec", "Unexpected text after closing quote"
                value = value & ch
            End Select
        End If
    Next i
    If quoted Then Err.Raise 5, "CsvCodec", "Unclosed quoted field"
    If fields.Count > 0 Or Len(value) > 0 Or closed Then
        fields.Add value: records.Add fields
    End If
    Set CsvRecords = records
End Function

Public Function InvariantNumber(ByVal value As String) As Double
    Dim i As Long, ch As String, dots As Long, digits As Long
    value = Trim$(value)
    For i = 1 To Len(value)
        ch = Mid$(value, i, 1)
        If ch >= "0" And ch <= "9" Then
            digits = digits + 1
        ElseIf ch = "." Then
            dots = dots + 1
        ElseIf Not (ch = "-" And i = 1) Then
            Err.Raise 5, "CsvCodec", "Expected a decimal number with a period"
        End If
    Next i
    If digits = 0 Or dots > 1 Or Len(value) > 18 Then Err.Raise 5, "CsvCodec", "Invalid decimal number"
    InvariantNumber = Val(value)
End Function

Public Function IsoDate(ByVal value As String) As Date
    Dim d As Date
    If Not value Like "####-##-##" Then Err.Raise 5, "CsvCodec", "Expected YYYY-MM-DD"
    If CInt(Left$(value, 4)) < 1901 Then Err.Raise 5, "CsvCodec", "Unsupported date"
    d = DateSerial(CInt(Left$(value, 4)), CInt(Mid$(value, 6, 2)), CInt(Right$(value, 2)))
    If Format$(d, "yyyy-mm-dd") <> value Then Err.Raise 5, "CsvCodec", "Invalid calendar date"
    IsoDate = d
End Function
