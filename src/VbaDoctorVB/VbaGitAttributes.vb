Imports System.IO
Imports System.Text
Imports System.Text.Json.Nodes

Public NotInheritable Class VbaGitAttributes
    Private Shared ReadOnly RequiredLines As String() = {
        "# VbaDoctor standard VBA Git attributes BEGIN",
        "# Keep exported VBA source as CP932 + CRLF in the working tree.",
        "# Git converts VBA text to UTF-8 in the index and back to CP932 on checkout.",
        "*.bas text working-tree-encoding=CP932 eol=crlf",
        "*.cls text working-tree-encoding=CP932 eol=crlf",
        "*.frm text working-tree-encoding=CP932 eol=crlf",
        "*.dcm text working-tree-encoding=CP932 eol=crlf",
        "*.frx binary",
        "*.xlsm binary",
        "*.xlsb binary",
        "*.xlsx binary",
        "*.xls binary",
        "# VbaDoctor standard VBA Git attributes END"
    }

    Private Shared ReadOnly ManagedPatterns As String() = {
        "*.bas", "*.cls", "*.frm", "*.dcm", "*.frx",
        "*.xlsm", "*.xlsb", "*.xlsx", "*.xls"
    }

    Private Sub New()
    End Sub

    Public Shared Function Check(projectDirectory As String) As JsonObject
        Dim projectPath As String = NormalizeProjectDirectory(projectDirectory)
        Dim attributesPath As String = Path.Combine(projectPath, ".gitattributes")
        Dim missing As New JsonArray()
        Dim conflicts As New JsonArray()

        If Not File.Exists(attributesPath) Then
            AddStandardRules(missing)
            Return New JsonObject From {
                {"project_dir", projectPath},
                {"path", attributesPath},
                {"exists", False},
                {"compliant", False},
                {"missing", missing},
                {"conflicts", conflicts},
                {"status", "ok"}
            }
        End If

        Dim lines As String() = File.ReadAllLines(attributesPath, New UTF8Encoding(False, False))
        For Each requiredLine As String In RequiredLines
            If requiredLine.StartsWith("#", StringComparison.Ordinal) Then
                Continue For
            End If
            If Not ContainsNormalized(lines, requiredLine) Then
                missing.Add(requiredLine)
            End If
        Next

        For Each line As String In lines
            If IsManagedPatternLine(line) AndAlso Not IsStandardRule(line) Then
                conflicts.Add(line)
            End If
        Next

        Return New JsonObject From {
            {"project_dir", projectPath},
            {"path", attributesPath},
            {"exists", True},
            {"compliant", missing.Count = 0 AndAlso conflicts.Count = 0},
            {"missing", missing},
            {"conflicts", conflicts},
            {"status", "ok"}
        }
    End Function

    Public Shared Function Ensure(
        projectDirectory As String,
        overwriteManagedPatterns As Boolean) As JsonObject

        Dim projectPath As String = NormalizeProjectDirectory(projectDirectory)
        Dim attributesPath As String = Path.Combine(projectPath, ".gitattributes")
        Dim existed As Boolean = File.Exists(attributesPath)
        Dim originalLines As String() = If(
            existed,
            File.ReadAllLines(attributesPath, New UTF8Encoding(False, False)),
            Array.Empty(Of String)())
        ValidateManagedBlocks(originalLines)
        Dim retained As New List(Of String)()
        Dim removed As New JsonArray()
        Dim inManagedBlock As Boolean = False

        For Each line As String In originalLines
            If IsManagedBlockBegin(line) Then
                inManagedBlock = True
                removed.Add(line)
                Continue For
            End If
            If inManagedBlock Then
                removed.Add(line)
                If IsManagedBlockEnd(line) Then
                    inManagedBlock = False
                End If
                Continue For
            End If
            If overwriteManagedPatterns AndAlso IsManagedPatternLine(line) Then
                removed.Add(line)
                Continue For
            End If
            retained.Add(line)
        Next

        If retained.Count > 0 AndAlso Not String.IsNullOrWhiteSpace(retained(retained.Count - 1)) Then
            retained.Add(String.Empty)
        End If
        retained.AddRange(RequiredLines)
        File.WriteAllText(
            attributesPath,
            String.Join(vbCrLf, retained) & vbCrLf,
            New UTF8Encoding(False))

        Dim standardLines As New JsonArray()
        For Each line As String In RequiredLines
            standardLines.Add(line)
        Next

        Return New JsonObject From {
            {"project_dir", projectPath},
            {"path", attributesPath},
            {"existed", existed},
            {"updated", True},
            {"overwrite_managed_patterns", overwriteManagedPatterns},
            {"removed", removed},
            {"standard_lines", standardLines},
            {"check", Check(projectPath)},
            {"status", "ok"}
        }
    End Function

    Private Shared Function NormalizeProjectDirectory(projectDirectory As String) As String
        If String.IsNullOrWhiteSpace(projectDirectory) Then
            Throw New ArgumentException("ProjectDirectory is required.", NameOf(projectDirectory))
        End If
        Dim result As String = Path.GetFullPath(projectDirectory)
        If Not Directory.Exists(result) Then
            Throw New DirectoryNotFoundException($"Directory was not found: {result}")
        End If
        Return result
    End Function

    Private Shared Sub AddStandardRules(target As JsonArray)
        For Each line As String In RequiredLines
            If Not line.StartsWith("#", StringComparison.Ordinal) Then
                target.Add(line)
            End If
        Next
    End Sub

    Private Shared Function ContainsNormalized(lines As IEnumerable(Of String), required As String) As Boolean
        Dim normalizedRequired As String = Normalize(required)
        For Each line As String In lines
            If Normalize(line).Equals(normalizedRequired, StringComparison.OrdinalIgnoreCase) Then
                Return True
            End If
        Next
        Return False
    End Function

    Private Shared Function IsStandardRule(line As String) As Boolean
        For Each requiredLine As String In RequiredLines
            If Not requiredLine.StartsWith("#", StringComparison.Ordinal) AndAlso
                Normalize(requiredLine).Equals(Normalize(line), StringComparison.OrdinalIgnoreCase) Then
                Return True
            End If
        Next
        Return False
    End Function

    Private Shared Function IsManagedPatternLine(line As String) As Boolean
        Dim trimmed As String = line.TrimStart()
        If trimmed.Length = 0 OrElse trimmed.StartsWith("#", StringComparison.Ordinal) Then
            Return False
        End If
        For Each pattern As String In ManagedPatterns
            If trimmed.Equals(pattern, StringComparison.OrdinalIgnoreCase) OrElse
                trimmed.StartsWith(pattern & " ", StringComparison.OrdinalIgnoreCase) Then
                Return True
            End If
        Next
        Return False
    End Function

    Private Shared Function IsManagedBlockBegin(line As String) As Boolean
        Return line.Trim().Equals(RequiredLines(0), StringComparison.OrdinalIgnoreCase)
    End Function

    Private Shared Function IsManagedBlockEnd(line As String) As Boolean
        Return line.Trim().Equals(RequiredLines(RequiredLines.Length - 1), StringComparison.OrdinalIgnoreCase)
    End Function

    Private Shared Sub ValidateManagedBlocks(lines As IEnumerable(Of String))
        Dim inManagedBlock As Boolean
        For Each line As String In lines
            If IsManagedBlockBegin(line) Then
                If inManagedBlock Then
                    Throw New InvalidDataException(
                        "The VBA Git attributes managed block contains a nested BEGIN marker.")
                End If
                inManagedBlock = True
            ElseIf IsManagedBlockEnd(line) Then
                If Not inManagedBlock Then
                    Throw New InvalidDataException(
                        "The VBA Git attributes managed block contains an END marker without BEGIN.")
                End If
                inManagedBlock = False
            End If
        Next

        If inManagedBlock Then
            Throw New InvalidDataException(
                "The VBA Git attributes managed block has no END marker. The file was not changed.")
        End If
    End Sub

    Private Shared Function Normalize(line As String) As String
        Dim commentIndex As Integer = line.IndexOf("#"c)
        Dim body As String = If(commentIndex >= 0, line.Substring(0, commentIndex), line)
        Return String.Join(" ", body.Split(CType(Nothing, Char()), StringSplitOptions.RemoveEmptyEntries))
    End Function
End Class
