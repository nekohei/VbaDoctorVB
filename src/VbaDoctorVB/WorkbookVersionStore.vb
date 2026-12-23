Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.IO
Imports System.Security.Cryptography
Imports System.Text
Imports System.Text.Json
Imports System.Text.Json.Nodes

Public NotInheritable Class WorkbookVersionStore
    Private Const LocalStoreDirectoryName As String = ".vba-doctor"
    Private Const VersionsDirectoryName As String = "versions"
    Private Const HistoryFileName As String = "history.jsonl"
    Private Const GitIgnoreEntry As String = "/.vba-doctor/"

    Private Shared ReadOnly CompactJson As New JsonSerializerOptions With {
        .WriteIndented = False
    }

    Public Function CreateVersion(workbookPath As String, repositoryPath As String) As JsonObject
        Dim sourcePath As String = ResolveExistingFile(workbookPath, NameOf(workbookPath))
        Dim repositoryRoot As String = ResolveRepositoryRoot(repositoryPath)
        Dim storeRoot As String = Path.Combine(repositoryRoot, LocalStoreDirectoryName)
        Dim versionsRoot As String = Path.Combine(storeRoot, VersionsDirectoryName)

        Directory.CreateDirectory(versionsRoot)
        EnsureLocalStoreIgnored(repositoryRoot)

        Dim sourceHash As String = ComputeSha256(sourcePath)
        Dim existingVersion As JsonObject = FindLatestMatchingVersion(storeRoot, Path.GetFileName(sourcePath), sourceHash)
        If existingVersion IsNot Nothing Then
            Dim existingVersionPath As String = Path.Combine(
                versionsRoot,
                GetString(existingVersion, "VersionFileName"))
            Return New JsonObject From {
                {"Created", False},
                {"Message", "The workbook content is unchanged; no version was created."},
                {"VersionPath", existingVersionPath},
                {"Version", existingVersion.DeepClone()}
            }
        End If

        Dim createdAt As DateTimeOffset = DateTimeOffset.Now
        Dim versionFileName As String = CreateVersionFileName(sourcePath, createdAt)
        Dim versionPath As String = Path.Combine(versionsRoot, versionFileName)
        Dim collisionIndex As Integer = 2
        While File.Exists(versionPath)
            versionFileName = CreateVersionFileName(sourcePath, createdAt, collisionIndex)
            versionPath = Path.Combine(versionsRoot, versionFileName)
            collisionIndex += 1
        End While

        CopyStableFile(sourcePath, versionPath, sourceHash)

        Dim versionEntry As New JsonObject From {
            {"Type", "Version"},
            {"CreatedAt", createdAt.ToString("O", CultureInfo.InvariantCulture)},
            {"OriginalFileName", Path.GetFileName(sourcePath)},
            {"VersionFileName", versionFileName},
            {"Sha256", sourceHash},
            {"Size", New FileInfo(versionPath).Length}
        }

        AppendHistory(storeRoot, versionEntry)

        Return New JsonObject From {
            {"Created", True},
            {"Message", "Workbook version was created."},
            {"VersionPath", versionPath},
            {"Version", versionEntry.DeepClone()}
        }
    End Function

    Public Function ListVersions(repositoryPath As String) As JsonObject
        Dim repositoryRoot As String = ResolveRepositoryRoot(repositoryPath)
        Dim storeRoot As String = Path.Combine(repositoryRoot, LocalStoreDirectoryName)
        Dim versionsRoot As String = Path.Combine(storeRoot, VersionsDirectoryName)
        Dim versions As New JsonArray()

        For Each entry As JsonObject In ReadHistory(storeRoot)
            If String.Equals(GetString(entry, "Type"), "Version", StringComparison.Ordinal) Then
                Dim listedEntry As JsonObject = DirectCast(entry.DeepClone(), JsonObject)
                listedEntry("VersionPath") = Path.Combine(
                    versionsRoot,
                    GetString(entry, "VersionFileName"))
                versions.Add(listedEntry)
            End If
        Next

        Return New JsonObject From {
            {"RepositoryPath", repositoryRoot},
            {"Count", versions.Count},
            {"Versions", versions}
        }
    End Function

    Public Function RestoreVersion(
        workbookPath As String,
        versionPath As String,
        repositoryPath As String) As JsonObject

        Dim targetPath As String = ResolveExistingFile(workbookPath, NameOf(workbookPath))
        Dim repositoryRoot As String = ResolveRepositoryRoot(repositoryPath)
        Dim storeRoot As String = Path.Combine(repositoryRoot, LocalStoreDirectoryName)
        Dim versionsRoot As String = Path.Combine(storeRoot, VersionsDirectoryName)
        Dim sourceVersionPath As String = ResolveExistingFile(versionPath, NameOf(versionPath))

        EnsurePathIsWithin(sourceVersionPath, versionsRoot)

        If Not String.Equals(
            Path.GetExtension(targetPath),
            Path.GetExtension(sourceVersionPath),
            StringComparison.OrdinalIgnoreCase) Then

            Throw New InvalidOperationException("The workbook and version file extensions do not match.")
        End If

        EnsureFileCanBeReplaced(targetPath)

        Dim currentVersionResult As JsonObject = CreateVersion(targetPath, repositoryRoot)
        Dim currentVersion As JsonObject = TryCast(currentVersionResult("Version"), JsonObject)
        If currentVersion Is Nothing Then
            Throw New InvalidDataException("The current workbook backup did not contain version metadata.")
        End If
        Dim expectedCurrentHash As String = GetString(currentVersion, "Sha256")
        If String.IsNullOrEmpty(expectedCurrentHash) Then
            Throw New InvalidDataException("The current workbook backup did not contain a SHA-256 hash.")
        End If
        Dim restoreHash As String = ComputeSha256(sourceVersionPath)
        Dim temporaryPath As String = Path.Combine(
            Path.GetDirectoryName(targetPath),
            $".{Path.GetFileName(targetPath)}.{Guid.NewGuid():N}.restore")
        Dim displacedPath As String = Path.Combine(
            Path.GetDirectoryName(targetPath),
            $".{Path.GetFileName(targetPath)}.{Guid.NewGuid():N}.displaced")
        Dim restoreVerified As Boolean

        Try
            CopyStableFile(sourceVersionPath, temporaryPath, restoreHash)
            EnsureFileCanBeReplaced(targetPath)
            File.Replace(temporaryPath, targetPath, displacedPath, ignoreMetadataErrors:=True)

            Dim displacedHash As String = ComputeSha256(displacedPath)
            If Not String.Equals(expectedCurrentHash, displacedHash, StringComparison.OrdinalIgnoreCase) Then
                Try
                    File.Replace(displacedPath, targetPath, temporaryPath, ignoreMetadataErrors:=True)
                Catch ex As Exception
                    Throw New IOException(
                        $"The workbook changed during restore and automatic restoration failed. " &
                        $"The displaced workbook is retained at: {displacedPath}",
                        ex)
                End Try
                Throw New IOException(
                    "The workbook changed immediately before restore. The concurrent version was restored and the selected version was not applied.")
            End If

            Dim restoredHash As String = ComputeSha256(targetPath)
            If Not String.Equals(restoreHash, restoredHash, StringComparison.OrdinalIgnoreCase) Then
                Try
                    File.Replace(displacedPath, targetPath, temporaryPath, ignoreMetadataErrors:=True)
                Catch ex As Exception
                    Throw New IOException(
                        $"The restored workbook failed SHA-256 verification and automatic restoration failed. " &
                        $"The previous workbook is retained at: {displacedPath}",
                        ex)
                End Try
                Throw New IOException(
                    "The restored workbook failed SHA-256 verification. The previous workbook was restored.")
            End If
            restoreVerified = True
        Finally
            If File.Exists(temporaryPath) Then
                File.Delete(temporaryPath)
            End If
            If restoreVerified AndAlso File.Exists(displacedPath) Then
                File.Delete(displacedPath)
            End If
        End Try

        Dim restoredAt As DateTimeOffset = DateTimeOffset.Now
        Dim restoreEntry As New JsonObject From {
            {"Type", "Restore"},
            {"RestoredAt", restoredAt.ToString("O", CultureInfo.InvariantCulture)},
            {"WorkbookFileName", Path.GetFileName(targetPath)},
            {"VersionFileName", Path.GetFileName(sourceVersionPath)},
            {"Sha256", restoreHash}
        }
        AppendHistory(storeRoot, restoreEntry)

        Return New JsonObject From {
            {"Restored", True},
            {"Message", "Workbook version was restored."},
            {"WorkbookPath", targetPath},
            {"RestoredFrom", sourceVersionPath},
            {"Sha256", restoreHash},
            {"CurrentVersionBackup", currentVersionResult("Version")?.DeepClone()}
        }
    End Function

    Private Shared Function CreateVersionFileName(
        sourcePath As String,
        createdAt As DateTimeOffset,
        Optional collisionIndex As Integer = 1) As String

        Dim baseName As String = Path.GetFileNameWithoutExtension(sourcePath)
        Dim extension As String = Path.GetExtension(sourcePath)
        Dim timestamp As String = createdAt.ToString("yyyyMMdd-HHmmss-fff", CultureInfo.InvariantCulture)
        Dim collisionSuffix As String = If(collisionIndex > 1, $"-{collisionIndex}", String.Empty)
        Return $"{baseName}_{timestamp}{collisionSuffix}{extension}"
    End Function

    Private Shared Sub CopyStableFile(sourcePath As String, destinationPath As String, expectedHash As String)
        Dim sourceInfoBefore As New FileInfo(sourcePath)
        Dim lengthBefore As Long = sourceInfoBefore.Length
        Dim lastWriteBefore As DateTime = sourceInfoBefore.LastWriteTimeUtc

        Try
            Using source As New FileStream(
                sourcePath,
                FileMode.Open,
                FileAccess.Read,
                FileShare.ReadWrite Or FileShare.Delete)

                Using destination As New FileStream(
                    destinationPath,
                    FileMode.CreateNew,
                    FileAccess.Write,
                    FileShare.None)

                    source.CopyTo(destination)
                    destination.Flush(flushToDisk:=True)
                End Using
            End Using

            Dim sourceInfoAfter As New FileInfo(sourcePath)
            Dim destinationHash As String = ComputeSha256(destinationPath)
            Dim sourceHashAfter As String = ComputeSha256(sourcePath)

            If lengthBefore <> sourceInfoAfter.Length OrElse
                lastWriteBefore <> sourceInfoAfter.LastWriteTimeUtc OrElse
                Not String.Equals(expectedHash, sourceHashAfter, StringComparison.OrdinalIgnoreCase) OrElse
                Not String.Equals(expectedHash, destinationHash, StringComparison.OrdinalIgnoreCase) Then

                Throw New IOException("The workbook changed while its version was being created.")
            End If
        Catch
            If File.Exists(destinationPath) Then
                File.Delete(destinationPath)
            End If
            Throw
        End Try
    End Sub

    Private Shared Function ComputeSha256(filePath As String) As String
        Using stream As New FileStream(
            filePath,
            FileMode.Open,
            FileAccess.Read,
            FileShare.ReadWrite Or FileShare.Delete)

            Dim hash As Byte() = SHA256.HashData(stream)
            Return Convert.ToHexString(hash).ToLowerInvariant()
        End Using
    End Function

    Private Shared Sub EnsureFileCanBeReplaced(filePath As String)
        Try
            Using stream As New FileStream(filePath, FileMode.Open, FileAccess.ReadWrite, FileShare.None)
            End Using
        Catch ex As IOException
            Throw New IOException(
                "The workbook cannot be restored while it is open or locked. Close it and try again.",
                ex)
        End Try
    End Sub

    Private Shared Sub EnsurePathIsWithin(candidatePath As String, directoryPath As String)
        Dim directoryRoot As String = Path.GetFullPath(directoryPath)
        Dim relativePath As String = Path.GetRelativePath(directoryRoot, candidatePath)

        If Path.IsPathRooted(relativePath) OrElse
            relativePath.Equals("..", StringComparison.Ordinal) OrElse
            relativePath.StartsWith($"..{Path.DirectorySeparatorChar}", StringComparison.Ordinal) Then

            Throw New InvalidOperationException("The selected version is outside the repository version directory.")
        End If
    End Sub

    Private Shared Function ResolveExistingFile(filePath As String, argumentName As String) As String
        If String.IsNullOrWhiteSpace(filePath) Then
            Throw New ArgumentException($"{argumentName} is required.", argumentName)
        End If

        Dim resolvedPath As String = Path.GetFullPath(filePath)
        If Not File.Exists(resolvedPath) Then
            Throw New FileNotFoundException($"File was not found: {resolvedPath}", resolvedPath)
        End If

        Return resolvedPath
    End Function

    Private Shared Function ResolveRepositoryRoot(repositoryPath As String) As String
        If String.IsNullOrWhiteSpace(repositoryPath) Then
            Throw New ArgumentException("repositoryPath is required.", NameOf(repositoryPath))
        End If

        Dim resolvedPath As String = Path.GetFullPath(repositoryPath)
        Directory.CreateDirectory(resolvedPath)
        Return resolvedPath
    End Function

    Private Shared Sub EnsureLocalStoreIgnored(repositoryRoot As String)
        Dim gitIgnorePath As String = Path.Combine(repositoryRoot, ".gitignore")
        If File.Exists(gitIgnorePath) Then
            Dim lines As String() = File.ReadAllLines(gitIgnorePath)
            If Array.Exists(lines, Function(line) String.Equals(line.Trim(), GitIgnoreEntry, StringComparison.Ordinal)) Then
                Return
            End If

            Dim existingText As String = File.ReadAllText(gitIgnorePath)
            Dim prefix As String = If(
                existingText.Length > 0 AndAlso
                Not existingText.EndsWith(ControlChars.Cr) AndAlso
                Not existingText.EndsWith(ControlChars.Lf),
                Environment.NewLine,
                String.Empty)
            File.AppendAllText(
                gitIgnorePath,
                prefix & GitIgnoreEntry & Environment.NewLine,
                New UTF8Encoding(encoderShouldEmitUTF8Identifier:=False))
            Return
        End If

        File.WriteAllText(
            gitIgnorePath,
            GitIgnoreEntry & Environment.NewLine,
            New UTF8Encoding(encoderShouldEmitUTF8Identifier:=False))
    End Sub

    Private Shared Sub AppendHistory(storeRoot As String, entry As JsonObject)
        Directory.CreateDirectory(storeRoot)
        Dim historyPath As String = Path.Combine(storeRoot, HistoryFileName)
        File.AppendAllText(
            historyPath,
            entry.ToJsonString(CompactJson) & Environment.NewLine,
            New UTF8Encoding(encoderShouldEmitUTF8Identifier:=False))
    End Sub

    Private Shared Function ReadHistory(storeRoot As String) As List(Of JsonObject)
        Dim entries As New List(Of JsonObject)()
        Dim historyPath As String = Path.Combine(storeRoot, HistoryFileName)

        If Not File.Exists(historyPath) Then
            Return entries
        End If

        For Each line As String In File.ReadLines(historyPath)
            If String.IsNullOrWhiteSpace(line) Then
                Continue For
            End If

            Dim entry As JsonObject = TryCast(JsonNode.Parse(line), JsonObject)
            If entry Is Nothing Then
                Throw New InvalidDataException($"Invalid history entry in {historyPath}.")
            End If
            entries.Add(entry)
        Next

        Return entries
    End Function

    Private Shared Function FindLatestMatchingVersion(
        storeRoot As String,
        originalFileName As String,
        sha256 As String) As JsonObject

        Dim entries As List(Of JsonObject) = ReadHistory(storeRoot)
        For index As Integer = entries.Count - 1 To 0 Step -1
            Dim entry As JsonObject = entries(index)
            If String.Equals(GetString(entry, "Type"), "Version", StringComparison.Ordinal) AndAlso
                String.Equals(GetString(entry, "OriginalFileName"), originalFileName, StringComparison.OrdinalIgnoreCase) AndAlso
                String.Equals(GetString(entry, "Sha256"), sha256, StringComparison.OrdinalIgnoreCase) Then

                Dim versionPath As String = Path.Combine(
                    storeRoot,
                    VersionsDirectoryName,
                    GetString(entry, "VersionFileName"))
                If File.Exists(versionPath) AndAlso
                    String.Equals(ComputeSha256(versionPath), sha256, StringComparison.OrdinalIgnoreCase) Then

                    Return entry
                End If
            End If
        Next

        Return Nothing
    End Function

    Private Shared Function GetString(source As JsonObject, propertyName As String) As String
        Dim value As JsonNode = source(propertyName)
        Return If(value Is Nothing, String.Empty, value.GetValue(Of String)())
    End Function
End Class
