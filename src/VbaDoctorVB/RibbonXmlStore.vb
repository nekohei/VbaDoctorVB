Imports System
Imports System.Collections.Generic
Imports System.IO
Imports System.IO.Compression
Imports System.Security.Cryptography
Imports System.Text
Imports System.Text.Json
Imports System.Text.Json.Nodes
Imports System.Text.RegularExpressions
Imports System.Xml

Public NotInheritable Class RibbonXmlStore
    Private Const RibbonDirectoryName As String = "ribbon"
    Private Const ManifestFileName As String = "ribbon-manifest.json"
    Private Const AttributesFileName As String = ".gitattributes"

    Private Shared ReadOnly RibbonEntries As String() = {
        "customUI/customUI.xml",
        "customUI14/customUI14.xml"
    }

    Private Shared ReadOnly IndentedJson As New JsonSerializerOptions With {
        .WriteIndented = True
    }

    Private ReadOnly _workbookVersions As WorkbookVersionStore

    Public Sub New(workbookVersions As WorkbookVersionStore)
        _workbookVersions = workbookVersions
        Encoding.RegisterProvider(CodePagesEncodingProvider.Instance)
    End Sub

    Public Function GetRibbonXml(filePath As String) As JsonObject
        Dim workbookPath As String = ResolveWorkbook(filePath)
        Dim definitions As JsonArray = ReadDefinitions(workbookPath, includeXml:=True)

        Dim result As New JsonObject From {
            {"Success", True},
            {"Path", workbookPath},
            {"Status", If(definitions.Count = 0, "NoCustomUi", "Ok")},
            {"Definitions", definitions}
        }

        If definitions.Count > 0 Then
            Dim first As JsonObject = DirectCast(definitions(0), JsonObject)
            result("Entry") = first("Entry")?.DeepClone()
            result("Xml") = first("Xml")?.DeepClone()
            result("Encoding") = first("Encoding")?.DeepClone()
            result("HasBom") = first("HasBom")?.DeepClone()
        End If

        Return result
    End Function

    Public Function SetRibbonXml(
        filePath As String,
        xml As String,
        entryName As String,
        repositoryPath As String) As JsonObject

        Dim workbookPath As String = ResolveWorkbook(filePath)
        Dim selectedEntry As String = SelectExistingEntry(workbookPath, entryName)
        Dim originalBytes As Byte() = ReadEntryBytes(workbookPath, selectedEntry)
        Dim originalFormat As XmlEncodingInfo = DetectEncoding(originalBytes)
        ValidateDeclarationEncoding(xml, originalFormat)
        Dim outputBytes As Byte() = EncodeXml(xml, originalFormat)
        ValidateXml(outputBytes, selectedEntry)

        Dim repositoryRoot As String = ResolveRepositoryPath(repositoryPath, workbookPath, Nothing)
        EnsureWorkbookUnlocked(workbookPath)
        Dim backup As JsonObject = _workbookVersions.CreateVersion(workbookPath, repositoryRoot)
        ReplaceEntries(workbookPath, New Dictionary(Of String, Byte()) From {
            {selectedEntry, outputBytes}
        })

        Return New JsonObject From {
            {"Success", True},
            {"Status", "Updated"},
            {"Path", workbookPath},
            {"Entry", selectedEntry},
            {"Encoding", originalFormat.Name},
            {"HasBom", originalFormat.Preamble.Length > 0},
            {"Backup", backup}
        }
    End Function

    Public Function SyncToSource(filePath As String, sourceDirectory As String) As JsonObject
        Dim workbookPath As String = ResolveWorkbook(filePath)
        Dim sourceRoot As String = ResolveSourceDirectory(sourceDirectory, create:=True)
        Dim ribbonRoot As String = Path.Combine(sourceRoot, RibbonDirectoryName)
        Directory.CreateDirectory(ribbonRoot)

        Dim manifestDefinitions As New JsonArray()
        Dim exported As New JsonArray()
        Dim attributeLines As New List(Of String) From {
            "# VbaDoctor ribbon XML Git attributes BEGIN",
            "# Keep ribbon XML in its workbook encoding; Git stores text as UTF-8."
        }

        Using archive As ZipArchive = ZipFile.OpenRead(workbookPath)
            For Each entryName As String In RibbonEntries
                Dim entry As ZipArchiveEntry = archive.GetEntry(entryName)
                If entry Is Nothing Then
                    Continue For
                End If

                Dim bytes As Byte() = ReadAllBytes(entry)
                Dim encodingInfo As XmlEncodingInfo = DetectEncoding(bytes)
                ValidateXml(bytes, entryName)

                Dim relativePath As String = entryName.Replace("/"c, Path.DirectorySeparatorChar)
                Dim outputPath As String = Path.Combine(ribbonRoot, relativePath)
                Directory.CreateDirectory(Path.GetDirectoryName(outputPath))
                File.WriteAllBytes(outputPath, bytes)

                Dim lineEnding As String = DetectLineEnding(encodingInfo.Encoding.GetString(
                    bytes,
                    encodingInfo.Preamble.Length,
                    bytes.Length - encodingInfo.Preamble.Length))
                Dim manifestEntry As New JsonObject From {
                    {"Entry", entryName},
                    {"RelativePath", entryName},
                    {"Encoding", encodingInfo.Name},
                    {"HasBom", encodingInfo.Preamble.Length > 0},
                    {"LineEnding", lineEnding},
                    {"Sha256", ComputeSha256(bytes)}
                }
                manifestDefinitions.Add(manifestEntry)
                exported.Add(outputPath)
                attributeLines.Add(CreateGitAttributeLine(entryName, encodingInfo, lineEnding))
            Next
        End Using

        Dim manifest As New JsonObject From {
            {"SchemaVersion", 1},
            {"Workbook", Path.GetFileName(workbookPath)},
            {"Definitions", manifestDefinitions}
        }
        Dim manifestPath As String = Path.Combine(ribbonRoot, ManifestFileName)
        File.WriteAllText(
            manifestPath,
            manifest.ToJsonString(IndentedJson) & vbLf,
            New UTF8Encoding(encoderShouldEmitUTF8Identifier:=False))

        attributeLines.Add("ribbon-manifest.json text eol=lf")
        attributeLines.Add("# VbaDoctor ribbon XML Git attributes END")
        Dim attributesPath As String = Path.Combine(ribbonRoot, AttributesFileName)
        File.WriteAllText(
            attributesPath,
            String.Join(vbLf, attributeLines) & vbLf,
            New UTF8Encoding(encoderShouldEmitUTF8Identifier:=False))

        Return New JsonObject From {
            {"Success", True},
            {"Status", If(manifestDefinitions.Count = 0, "NoCustomUi", "Exported")},
            {"Path", workbookPath},
            {"RibbonDirectory", ribbonRoot},
            {"ManifestPath", manifestPath},
            {"GitAttributesPath", attributesPath},
            {"Exported", exported},
            {"DefinitionCount", manifestDefinitions.Count}
        }
    End Function

    Public Function SyncFromSource(
        filePath As String,
        sourceDirectory As String,
        repositoryPath As String) As JsonObject

        Dim workbookPath As String = ResolveWorkbook(filePath)
        Dim sourceRoot As String = ResolveSourceDirectory(sourceDirectory, create:=False)
        Dim ribbonRoot As String = Path.Combine(sourceRoot, RibbonDirectoryName)
        Dim manifestPath As String = Path.Combine(ribbonRoot, ManifestFileName)
        If Not File.Exists(manifestPath) Then
            Throw New FileNotFoundException($"Ribbon manifest was not found: {manifestPath}", manifestPath)
        End If

        Dim manifest As JsonObject = TryCast(JsonNode.Parse(File.ReadAllText(manifestPath)), JsonObject)
        Dim definitions As JsonArray = If(manifest Is Nothing, Nothing, TryCast(manifest("Definitions"), JsonArray))
        If definitions Is Nothing OrElse definitions.Count = 0 Then
            Throw New InvalidDataException("The ribbon manifest contains no definitions.")
        End If

        Dim replacements As New Dictionary(Of String, Byte())(StringComparer.Ordinal)
        Dim imported As New JsonArray()
        For Each definitionNode As JsonNode In definitions
            Dim definition As JsonObject = TryCast(definitionNode, JsonObject)
            If definition Is Nothing Then
                Throw New InvalidDataException("The ribbon manifest contains an invalid definition.")
            End If

            Dim entryName As String = GetManifestString(definition, "Entry")
            EnsureSupportedEntry(entryName)
            Dim relativePath As String = GetManifestString(definition, "RelativePath")
            If Not String.Equals(relativePath.Replace("\"c, "/"c), entryName, StringComparison.Ordinal) Then
                Throw New InvalidDataException($"Ribbon manifest path does not match its entry: {relativePath}")
            End If

            Dim sourcePath As String = Path.GetFullPath(Path.Combine(ribbonRoot, relativePath))
            EnsurePathWithin(sourcePath, ribbonRoot)
            If Not File.Exists(sourcePath) Then
                Throw New FileNotFoundException($"Ribbon source file was not found: {sourcePath}", sourcePath)
            End If

            Dim bytes As Byte() = File.ReadAllBytes(sourcePath)
            ValidateXml(bytes, entryName)
            Dim actualFormat As XmlEncodingInfo = DetectEncoding(bytes)
            Dim expectedEncoding As String = GetManifestString(definition, "Encoding")
            Dim expectedBom As Boolean = definition("HasBom") IsNot Nothing AndAlso
                definition("HasBom").GetValue(Of Boolean)()
            If Not String.Equals(actualFormat.Name, expectedEncoding, StringComparison.OrdinalIgnoreCase) OrElse
                (actualFormat.Preamble.Length > 0) <> expectedBom Then
                Throw New InvalidDataException(
                    $"Ribbon source encoding differs from its manifest: {relativePath}. " &
                    "Keep the exported encoding and BOM, or export the ribbon source again.")
            End If
            replacements.Add(entryName, bytes)
            imported.Add(sourcePath)
        Next

        EnsureEntriesExist(workbookPath, replacements.Keys)
        Dim repositoryRoot As String = ResolveRepositoryPath(repositoryPath, workbookPath, sourceRoot)
        EnsureWorkbookUnlocked(workbookPath)
        Dim backup As JsonObject = _workbookVersions.CreateVersion(workbookPath, repositoryRoot)
        ReplaceEntries(workbookPath, replacements)

        Return New JsonObject From {
            {"Success", True},
            {"Status", "Imported"},
            {"Path", workbookPath},
            {"RibbonDirectory", ribbonRoot},
            {"Imported", imported},
            {"DefinitionCount", replacements.Count},
            {"Backup", backup}
        }
    End Function

    Private Shared Function ReadDefinitions(workbookPath As String, includeXml As Boolean) As JsonArray
        Dim definitions As New JsonArray()
        Using archive As ZipArchive = ZipFile.OpenRead(workbookPath)
            For Each entryName As String In RibbonEntries
                Dim entry As ZipArchiveEntry = archive.GetEntry(entryName)
                If entry Is Nothing Then
                    Continue For
                End If
                Dim bytes As Byte() = ReadAllBytes(entry)
                Dim encodingInfo As XmlEncodingInfo = DetectEncoding(bytes)
                Dim xml As String = encodingInfo.Encoding.GetString(
                    bytes,
                    encodingInfo.Preamble.Length,
                    bytes.Length - encodingInfo.Preamble.Length)
                ValidateXmlText(xml, entryName)
                Dim definition As New JsonObject From {
                    {"Entry", entryName},
                    {"Encoding", encodingInfo.Name},
                    {"HasBom", encodingInfo.Preamble.Length > 0},
                    {"Size", bytes.Length},
                    {"Sha256", ComputeSha256(bytes)}
                }
                If includeXml Then
                    definition("Xml") = xml
                End If
                definitions.Add(definition)
            Next
        End Using
        Return definitions
    End Function

    Private Shared Function SelectExistingEntry(workbookPath As String, requestedEntry As String) As String
        If Not String.IsNullOrWhiteSpace(requestedEntry) Then
            EnsureSupportedEntry(requestedEntry)
            Using archive As ZipArchive = ZipFile.OpenRead(workbookPath)
                If archive.GetEntry(requestedEntry) Is Nothing Then
                    Throw New InvalidOperationException($"Ribbon entry was not found: {requestedEntry}")
                End If
            End Using
            Return requestedEntry
        End If

        Using archive As ZipArchive = ZipFile.OpenRead(workbookPath)
            For Each entryName As String In RibbonEntries
                If archive.GetEntry(entryName) IsNot Nothing Then
                    Return entryName
                End If
            Next
        End Using
        Throw New InvalidOperationException("The workbook does not contain a custom ribbon XML entry.")
    End Function

    Private Shared Sub ReplaceEntries(workbookPath As String, replacements As IDictionary(Of String, Byte()))
        EnsureWorkbookUnlocked(workbookPath)
        Dim originalHash As String = ComputeSha256(File.ReadAllBytes(workbookPath))
        Dim temporaryPath As String = Path.Combine(
            Path.GetDirectoryName(workbookPath),
            $".{Path.GetFileName(workbookPath)}.{Guid.NewGuid():N}.ribbon")
        Dim displacedPath As String = Path.Combine(
            Path.GetDirectoryName(workbookPath),
            $".{Path.GetFileName(workbookPath)}.{Guid.NewGuid():N}.displaced")
        Dim replacementVerified As Boolean = False

        Try
            File.Copy(workbookPath, temporaryPath, overwrite:=False)
            Using archive As ZipArchive = ZipFile.Open(temporaryPath, ZipArchiveMode.Update)
                For Each replacement As KeyValuePair(Of String, Byte()) In replacements
                    Dim oldEntry As ZipArchiveEntry = archive.GetEntry(replacement.Key)
                    If oldEntry Is Nothing Then
                        Throw New InvalidOperationException($"Ribbon entry was not found: {replacement.Key}")
                    End If
                    oldEntry.Delete()
                    Dim newEntry As ZipArchiveEntry = archive.CreateEntry(replacement.Key, CompressionLevel.Optimal)
                    Using stream As Stream = newEntry.Open()
                        stream.Write(replacement.Value, 0, replacement.Value.Length)
                    End Using
                Next
            End Using

            EnsureWorkbookUnlocked(workbookPath)
            Dim currentHash As String = ComputeSha256(File.ReadAllBytes(workbookPath))
            If Not String.Equals(originalHash, currentHash, StringComparison.OrdinalIgnoreCase) Then
                Throw New IOException("The workbook changed while ribbon XML was being prepared. The original was not replaced.")
            End If
            File.Replace(temporaryPath, workbookPath, displacedPath, ignoreMetadataErrors:=True)
            Dim displacedHash As String = ComputeSha256(File.ReadAllBytes(displacedPath))
            If Not String.Equals(originalHash, displacedHash, StringComparison.OrdinalIgnoreCase) Then
                Try
                    File.Replace(displacedPath, workbookPath, temporaryPath, ignoreMetadataErrors:=True)
                Catch ex As Exception
                    Throw New IOException(
                        $"The workbook changed during ribbon commit and automatic restoration failed. " &
                        $"The displaced workbook is retained at: {displacedPath}",
                        ex)
                End Try
                Throw New IOException(
                    "The workbook changed immediately before ribbon commit. The concurrent version was restored and the ribbon update was not applied.")
            End If
            replacementVerified = True
        Finally
            If File.Exists(temporaryPath) Then
                File.Delete(temporaryPath)
            End If
            If replacementVerified AndAlso File.Exists(displacedPath) Then
                File.Delete(displacedPath)
            End If
        End Try
    End Sub

    Private Shared Sub EnsureEntriesExist(workbookPath As String, entryNames As IEnumerable(Of String))
        Using archive As ZipArchive = ZipFile.OpenRead(workbookPath)
            For Each entryName As String In entryNames
                If archive.GetEntry(entryName) Is Nothing Then
                    Throw New InvalidOperationException(
                        $"Ribbon entry does not exist in the workbook and cannot be added safely: {entryName}")
                End If
            Next
        End Using
    End Sub

    Private Shared Function ReadEntryBytes(workbookPath As String, entryName As String) As Byte()
        Using archive As ZipArchive = ZipFile.OpenRead(workbookPath)
            Dim entry As ZipArchiveEntry = archive.GetEntry(entryName)
            If entry Is Nothing Then
                Throw New InvalidOperationException($"Ribbon entry was not found: {entryName}")
            End If
            Return ReadAllBytes(entry)
        End Using
    End Function

    Private Shared Function ReadAllBytes(entry As ZipArchiveEntry) As Byte()
        Using source As Stream = entry.Open()
            Using destination As New MemoryStream()
                source.CopyTo(destination)
                Return destination.ToArray()
            End Using
        End Using
    End Function

    Private Shared Function DetectEncoding(bytes As Byte()) As XmlEncodingInfo
        If bytes.Length >= 3 AndAlso bytes(0) = &HEF AndAlso bytes(1) = &HBB AndAlso bytes(2) = &HBF Then
            Return New XmlEncodingInfo(New UTF8Encoding(True, True), {&HEF, &HBB, &HBF}, "utf-8")
        End If
        If bytes.Length >= 2 AndAlso bytes(0) = &HFF AndAlso bytes(1) = &HFE Then
            Return New XmlEncodingInfo(New UnicodeEncoding(False, True, True), {&HFF, &HFE}, "utf-16le")
        End If
        If bytes.Length >= 2 AndAlso bytes(0) = &HFE AndAlso bytes(1) = &HFF Then
            Return New XmlEncodingInfo(New UnicodeEncoding(True, True, True), {&HFE, &HFF}, "utf-16be")
        End If

        Dim prefixLength As Integer = Math.Min(bytes.Length, 512)
        Dim prefix As String = System.Text.Encoding.ASCII.GetString(bytes, 0, prefixLength)
        Dim match As Match = Regex.Match(
            prefix,
            "<\?xml\s+[^>]*encoding\s*=\s*['""](?<encoding>[^'""]+)['""]",
            RegexOptions.IgnoreCase Or RegexOptions.CultureInvariant)
        Dim encodingName As String = If(match.Success, match.Groups("encoding").Value, "utf-8")
        Dim selectedEncoding As Encoding = System.Text.Encoding.GetEncoding(
            encodingName,
            EncoderFallback.ExceptionFallback,
            DecoderFallback.ExceptionFallback)
        Return New XmlEncodingInfo(
            selectedEncoding,
            Array.Empty(Of Byte)(),
            NormalizeEncodingName(selectedEncoding))
    End Function

    Private Shared Function EncodeXml(xml As String, format As XmlEncodingInfo) As Byte()
        If xml Is Nothing Then
            Throw New ArgumentNullException(NameOf(xml))
        End If
        ValidateXmlText(xml, "Xml")
        Dim body As Byte() = format.Encoding.GetBytes(xml)
        If format.Preamble.Length = 0 Then
            Return body
        End If
        Dim result(format.Preamble.Length + body.Length - 1) As Byte
        Buffer.BlockCopy(format.Preamble, 0, result, 0, format.Preamble.Length)
        Buffer.BlockCopy(body, 0, result, format.Preamble.Length, body.Length)
        Return result
    End Function

    Private Shared Sub ValidateXml(bytes As Byte(), entryName As String)
        Dim encodingInfo As XmlEncodingInfo = DetectEncoding(bytes)
        Dim xml As String = encodingInfo.Encoding.GetString(
            bytes,
            encodingInfo.Preamble.Length,
            bytes.Length - encodingInfo.Preamble.Length)
        ValidateXmlText(xml, entryName)
    End Sub

    Private Shared Sub ValidateXmlText(xml As String, entryName As String)
        Try
            Dim document As New XmlDocument With {.PreserveWhitespace = True}
            document.LoadXml(xml)
        Catch ex As XmlException
            Throw New InvalidDataException($"Ribbon XML is not well-formed ({entryName}): {ex.Message}", ex)
        End Try
    End Sub

    Private Shared Sub ValidateDeclarationEncoding(xml As String, format As XmlEncodingInfo)
        Dim match As Match = Regex.Match(
            xml,
            "^\s*<\?xml\s+[^>]*encoding\s*=\s*['""](?<encoding>[^'""]+)['""]",
            RegexOptions.IgnoreCase Or RegexOptions.CultureInvariant)
        If Not match.Success Then
            If format.Encoding.CodePage <> 65001 Then
                Throw New InvalidDataException(
                    $"Xml must declare encoding '{format.Name}' because the existing ribbon XML is not UTF-8.")
            End If
            Return
        End If

        Dim declared As Encoding = System.Text.Encoding.GetEncoding(match.Groups("encoding").Value)
        If declared.CodePage <> format.Encoding.CodePage Then
            Throw New InvalidDataException(
                $"Xml declares '{match.Groups("encoding").Value}', but the existing ribbon XML uses '{format.Name}'.")
        End If
    End Sub

    Private Shared Function ResolveWorkbook(filePath As String) As String
        If String.IsNullOrWhiteSpace(filePath) Then
            Throw New ArgumentException("FilePath is required.", NameOf(filePath))
        End If
        Dim resolvedPath As String = Path.GetFullPath(filePath)
        If Not File.Exists(resolvedPath) Then
            Throw New FileNotFoundException($"Workbook was not found: {resolvedPath}", resolvedPath)
        End If
        Dim extension As String = Path.GetExtension(resolvedPath)
        If Not extension.Equals(".xlsm", StringComparison.OrdinalIgnoreCase) AndAlso
            Not extension.Equals(".xlam", StringComparison.OrdinalIgnoreCase) AndAlso
            Not extension.Equals(".xlsb", StringComparison.OrdinalIgnoreCase) Then
            Throw New ArgumentException("Ribbon XML is supported only for .xlsm, .xlam, or .xlsb files.", NameOf(filePath))
        End If
        Return resolvedPath
    End Function

    Private Shared Function ResolveSourceDirectory(sourceDirectory As String, create As Boolean) As String
        If String.IsNullOrWhiteSpace(sourceDirectory) Then
            Throw New ArgumentException("SourceDirectory is required.", NameOf(sourceDirectory))
        End If
        Dim resolvedPath As String = Path.GetFullPath(sourceDirectory)
        If create Then
            Directory.CreateDirectory(resolvedPath)
        ElseIf Not Directory.Exists(resolvedPath) Then
            Throw New DirectoryNotFoundException($"Source directory was not found: {resolvedPath}")
        End If
        Return resolvedPath
    End Function

    Private Shared Function ResolveRepositoryPath(
        repositoryPath As String,
        workbookPath As String,
        sourceRoot As String) As String

        If Not String.IsNullOrWhiteSpace(repositoryPath) Then
            Return Path.GetFullPath(repositoryPath)
        End If

        For Each startingPath As String In {sourceRoot, Path.GetDirectoryName(workbookPath)}
            If String.IsNullOrWhiteSpace(startingPath) Then
                Continue For
            End If
            Dim current As New DirectoryInfo(startingPath)
            Do While current IsNot Nothing
                If Directory.Exists(Path.Combine(current.FullName, ".git")) OrElse
                    File.Exists(Path.Combine(current.FullName, ".git")) Then
                    Return current.FullName
                End If
                current = current.Parent
            Loop
        Next

        Return Path.GetDirectoryName(workbookPath)
    End Function

    Private Shared Sub EnsureWorkbookUnlocked(workbookPath As String)
        Try
            Using stream As New FileStream(workbookPath, FileMode.Open, FileAccess.ReadWrite, FileShare.None)
            End Using
        Catch ex As IOException
            Throw New IOException("The workbook is open or locked. Close it before changing ribbon XML.", ex)
        End Try
    End Sub

    Private Shared Sub EnsureSupportedEntry(entryName As String)
        For Each supported As String In RibbonEntries
            If String.Equals(entryName, supported, StringComparison.Ordinal) Then
                Return
            End If
        Next
        Throw New InvalidDataException($"Unsupported ribbon entry: {entryName}")
    End Sub

    Private Shared Sub EnsurePathWithin(candidatePath As String, rootPath As String)
        Dim relative As String = Path.GetRelativePath(Path.GetFullPath(rootPath), candidatePath)
        If Path.IsPathRooted(relative) OrElse relative.Equals("..", StringComparison.Ordinal) OrElse
            relative.StartsWith($"..{Path.DirectorySeparatorChar}", StringComparison.Ordinal) Then
            Throw New InvalidDataException("Ribbon source path is outside the ribbon directory.")
        End If
    End Sub

    Private Shared Function GetManifestString(source As JsonObject, propertyName As String) As String
        Dim node As JsonNode = source(propertyName)
        If node Is Nothing OrElse String.IsNullOrWhiteSpace(node.GetValue(Of String)()) Then
            Throw New InvalidDataException($"Ribbon manifest property is required: {propertyName}")
        End If
        Return node.GetValue(Of String)()
    End Function

    Private Shared Function CreateGitAttributeLine(
        relativePath As String,
        encodingInfo As XmlEncodingInfo,
        lineEnding As String) As String

        Dim normalizedPath As String = relativePath.Replace("\"c, "/"c)
        Dim eol As String = If(String.Equals(lineEnding, "CRLF", StringComparison.Ordinal), "crlf", "lf")
        Dim workingTreeEncoding As String = GitEncodingName(encodingInfo)
        If String.IsNullOrEmpty(workingTreeEncoding) Then
            Return $"{normalizedPath} text eol={eol}"
        End If
        Return $"{normalizedPath} text working-tree-encoding={workingTreeEncoding} eol={eol}"
    End Function

    Private Shared Function GitEncodingName(encodingInfo As XmlEncodingInfo) As String
        If encodingInfo.Encoding.CodePage = 65001 Then
            Return String.Empty
        End If
        If encodingInfo.Encoding.CodePage = 932 Then
            Return "CP932"
        End If
        If encodingInfo.Encoding.CodePage = 1200 AndAlso encodingInfo.Preamble.Length > 0 Then
            Return "UTF-16LE-BOM"
        End If
        If encodingInfo.Encoding.CodePage = 1201 AndAlso encodingInfo.Preamble.Length > 0 Then
            Return "UTF-16BE-BOM"
        End If
        Return encodingInfo.Encoding.WebName
    End Function

    Private Shared Function DetectLineEnding(xml As String) As String
        If xml.Contains(vbCrLf, StringComparison.Ordinal) Then
            Return "CRLF"
        End If
        Return "LF"
    End Function

    Private Shared Function NormalizeEncodingName(encoding As Encoding) As String
        If encoding.CodePage = 932 Then
            Return "cp932"
        End If
        Return encoding.WebName.ToLowerInvariant()
    End Function

    Private Shared Function ComputeSha256(bytes As Byte()) As String
        Return Convert.ToHexString(SHA256.HashData(bytes)).ToLowerInvariant()
    End Function

    Private NotInheritable Class XmlEncodingInfo
        Public Sub New(encoding As Encoding, preamble As Byte(), name As String)
            Me.Encoding = encoding
            Me.Preamble = preamble
            Me.Name = name
        End Sub

        Public ReadOnly Property Encoding As Encoding
        Public ReadOnly Property Preamble As Byte()
        Public ReadOnly Property Name As String
    End Class
End Class
