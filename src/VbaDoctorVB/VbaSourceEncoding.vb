Imports System.IO
Imports System.Text
Imports System.Text.Json.Nodes

Public NotInheritable Class VbaSourceEncoding
    Private Shared ReadOnly Cp932 As Encoding = CreateCp932Encoding()
    Private Sub New()
    End Sub

    Public Shared Function ReadVbeExportText(filePath As String) As String
        Return File.ReadAllText(filePath, Cp932)
    End Function

    Public Shared Sub WriteGitSource(filePath As String, text As String)
        File.WriteAllText(filePath, text, Cp932)
    End Sub

    Public Shared Function ReadSourceText(filePath As String) As String
        Return ReadText(filePath)
    End Function

    Public Shared Function WriteVbeImportTemp(
        sourcePath As String,
        temporaryDirectory As String) As String

        Dim text As String = ReadText(sourcePath)
        Dim invalidCharacters As JsonArray = FindCp932InvalidCharacters(text)
        If invalidCharacters.Count > 0 Then
            Throw New EncoderFallbackException(
                "The source contains characters that cannot be represented in CP932: " &
                invalidCharacters.ToJsonString())
        End If

        Dim destinationPath As String = Path.Combine(
            temporaryDirectory,
            Path.GetFileName(sourcePath))
        File.WriteAllText(destinationPath, text, Cp932)
        Return destinationPath
    End Function

    Public Shared Function CheckDirectory(sourceDirectory As String) As JsonObject
        If String.IsNullOrWhiteSpace(sourceDirectory) Then
            Throw New ArgumentException("SourceDirectory is required.", NameOf(sourceDirectory))
        End If

        Dim resolvedDirectory As String = Path.GetFullPath(sourceDirectory)
        If Not Directory.Exists(resolvedDirectory) Then
            Throw New DirectoryNotFoundException($"Directory was not found: {resolvedDirectory}")
        End If

        Dim files As New JsonArray()
        Dim allSafe As Boolean = True
        Dim paths As String() = Directory.GetFiles(resolvedDirectory)
        Array.Sort(paths, StringComparer.OrdinalIgnoreCase)

        For Each filePath As String In paths
            Dim extension As String = Path.GetExtension(filePath)
            If Not IsVbaSourceExtension(extension) Then
                Continue For
            End If

            If extension.Equals(".frx", StringComparison.OrdinalIgnoreCase) Then
                files.Add(New JsonObject From {
                    {"file", Path.GetFileName(filePath)},
                    {"encoding", "binary"},
                    {"cp932_safe", True}
                })
                Continue For
            End If

            Dim encodingName As String = Detect(filePath)
            Dim invalidCharacters As JsonArray = FindCp932InvalidCharacters(ReadText(filePath))
            Dim isSafe As Boolean = invalidCharacters.Count = 0
            allSafe = allSafe AndAlso isSafe

            Dim item As New JsonObject From {
                {"file", Path.GetFileName(filePath)},
                {"encoding", encodingName},
                {"cp932_safe", isSafe}
            }
            If Not isSafe Then
                item("invalid_chars") = invalidCharacters
            End If
            files.Add(item)
        Next

        Return New JsonObject From {
            {"src_dir", resolvedDirectory},
            {"files", files},
            {"all_safe", allSafe},
            {"status", "ok"}
        }
    End Function

    Private Shared Function Detect(filePath As String) As String
        Dim bytes As Byte() = File.ReadAllBytes(filePath)
        If bytes.Length >= 3 AndAlso bytes(0) = &HEF AndAlso bytes(1) = &HBB AndAlso bytes(2) = &HBF Then
            Return "utf-8-sig"
        End If

        Try
            Dim strictUtf8 As New UTF8Encoding(False, True)
            strictUtf8.GetString(bytes)
            For Each value As Byte In bytes
                If value > &H7F Then
                    Return "utf-8"
                End If
            Next
            Return "cp932"
        Catch ex As DecoderFallbackException
            Return "cp932"
        End Try
    End Function

    Private Shared Function ReadText(filePath As String) As String
        Select Case Detect(filePath)
            Case "utf-8"
                Return File.ReadAllText(filePath, New UTF8Encoding(False, True))
            Case "utf-8-sig"
                Return File.ReadAllText(filePath, Encoding.UTF8)
            Case Else
                Return File.ReadAllText(filePath, Cp932)
        End Select
    End Function

    Private Shared Function FindCp932InvalidCharacters(text As String) As JsonArray
        Dim result As New JsonArray()
        Dim normalized As String = text.Replace(vbCrLf, vbLf).Replace(vbCr, vbLf)
        Dim lines As String() = normalized.Split(ControlChars.Lf)

        For lineIndex As Integer = 0 To lines.Length - 1
            Dim columnIndex As Integer = 0
            While columnIndex < lines(lineIndex).Length
                Dim characterLength As Integer = If(
                    Char.IsHighSurrogate(lines(lineIndex)(columnIndex)) AndAlso
                    columnIndex + 1 < lines(lineIndex).Length AndAlso
                    Char.IsLowSurrogate(lines(lineIndex)(columnIndex + 1)),
                    2,
                    1)
                Dim characterText As String = lines(lineIndex).Substring(columnIndex, characterLength)
                Try
                    Cp932.GetBytes(characterText)
                Catch ex As EncoderFallbackException
                    Dim codePoint As Integer = Char.ConvertToUtf32(characterText, 0)
                    result.Add(New JsonObject From {
                        {"line", lineIndex + 1},
                        {"col", columnIndex + 1},
                        {"char", characterText},
                        {"codepoint", $"U+{codePoint:X4}"}
                    })
                End Try
                columnIndex += characterLength
            End While
        Next

        Return result
    End Function

    Private Shared Function IsVbaSourceExtension(extension As String) As Boolean
        Return extension.Equals(".bas", StringComparison.OrdinalIgnoreCase) OrElse
            extension.Equals(".cls", StringComparison.OrdinalIgnoreCase) OrElse
            extension.Equals(".frm", StringComparison.OrdinalIgnoreCase) OrElse
            extension.Equals(".dcm", StringComparison.OrdinalIgnoreCase) OrElse
            extension.Equals(".frx", StringComparison.OrdinalIgnoreCase)
    End Function

    Private Shared Function CreateCp932Encoding() As Encoding
        Encoding.RegisterProvider(CodePagesEncodingProvider.Instance)
        Return Encoding.GetEncoding(
            932,
            EncoderFallback.ExceptionFallback,
            DecoderFallback.ExceptionFallback)
    End Function
End Class
