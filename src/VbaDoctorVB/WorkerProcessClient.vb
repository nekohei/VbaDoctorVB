Imports System
Imports System.Collections.Generic
Imports System.Diagnostics
Imports System.IO
Imports System.Text.Json
Imports System.Text.Json.Nodes
Imports System.Threading
Imports System.Threading.Tasks

Public NotInheritable Class WorkerProcessClient
    Implements IAsyncDisposable

    Private NotInheritable Class OwnedProcessIdentity
        Public Property ProcessId As Integer
        Public Property ProcessName As String
        Public Property StartTimeUtc As DateTime
    End Class

    Private Shared ReadOnly CompactJson As New JsonSerializerOptions With {
        .WriteIndented = False
    }

    Private ReadOnly _gate As New SemaphoreSlim(1, 1)
    Private _process As Process
    Private _standardErrorTask As Task(Of String)
    Private _ownedWorkerPid As Integer?
    Private ReadOnly _ownedOfficeProcesses As New Dictionary(Of Integer, OwnedProcessIdentity)()

    Public Async Function StartAsync() As Task(Of JsonObject)
        Await _gate.WaitAsync().ConfigureAwait(False)
        Try
            Return Await StartCoreAsync().ConfigureAwait(False)
        Catch
            TerminateOwnedWorker()
            DisposeProcess()
            Throw
        Finally
            _gate.Release()
        End Try
    End Function

    Public Async Function ExecuteCommandAsync(
        command As String,
        arguments As JsonObject,
        Optional timeout As TimeSpan? = Nothing,
        Optional confirmKnownVbeDialogs As Boolean = False) As Task(Of JsonObject)

        Await _gate.WaitAsync().ConfigureAwait(False)
        Try
            If Not IsRunning() Then
                Await StartCoreAsync().ConfigureAwait(False)
            End If

            Return Await SendCommandCoreAsync(
                command,
                arguments,
                timeout,
                confirmKnownVbeDialogs).ConfigureAwait(False)
        Catch ex As TimeoutException
            Dim workerPid As Integer? = _ownedWorkerPid
            TerminateOwnedWorker()
            DisposeProcess()
            Return New JsonObject From {
                {"Success", False},
                {"Status", "Timeout"},
                {"Tool", command},
                {"Message", ex.Message},
                {"WorkerPid", workerPid},
                {"WorkerTerminated", True},
                {"OwnedOfficeProcessIds", GetAliveOwnedOfficeProcessIds()}
            }
        Catch
            TerminateOwnedWorker()
            DisposeProcess()
            Throw
        Finally
            _gate.Release()
        End Try
    End Function

    Private Async Function StartCoreAsync() As Task(Of JsonObject)
        If IsRunning() Then
            Return CreateLocalStatus("Worker is already running.")
        End If

        DisposeProcess()

        Dim workerPath As String = Path.Combine(
            AppContext.BaseDirectory,
            "worker",
            "VbaDoctorVB.Worker.exe")

        If Not File.Exists(workerPath) Then
            Throw New FileNotFoundException("COM Worker executable was not found.", workerPath)
        End If

        Dim startInfo As New ProcessStartInfo With {
            .FileName = workerPath,
            .UseShellExecute = False,
            .CreateNoWindow = True,
            .RedirectStandardInput = True,
            .RedirectStandardOutput = True,
            .RedirectStandardError = True
        }
        startInfo.ArgumentList.Add("--parent-pid")
        startInfo.ArgumentList.Add(Environment.ProcessId.ToString())

        Dim workerProcess As New Process With {
            .StartInfo = startInfo,
            .EnableRaisingEvents = True
        }

        If Not workerProcess.Start() Then
            workerProcess.Dispose()
            Throw New InvalidOperationException("COM Worker process could not be started.")
        End If

        _process = workerProcess
        _ownedWorkerPid = workerProcess.Id
        _standardErrorTask = workerProcess.StandardError.ReadToEndAsync()

        Return Await SendCommandCoreAsync("Ping", Nothing, TimeSpan.FromSeconds(10)).ConfigureAwait(False)
    End Function

    Public Async Function GetStatusAsync() As Task(Of JsonObject)
        Await _gate.WaitAsync().ConfigureAwait(False)
        Try
            If Not IsRunning() Then
                DisposeProcess()
                Return CreateLocalStatus("Worker is not running.")
            End If

            Try
                Return Await SendCommandCoreAsync(
                    "Ping",
                    Nothing,
                    TimeSpan.FromSeconds(10)).ConfigureAwait(False)
            Catch
                TerminateOwnedWorker()
                DisposeProcess()
                Throw
            End Try
        Finally
            _gate.Release()
        End Try
    End Function

    Public Async Function StopAsync() As Task(Of JsonObject)
        Await _gate.WaitAsync().ConfigureAwait(False)
        Try
            Return Await StopCoreAsync().ConfigureAwait(False)
        Finally
            _gate.Release()
        End Try
    End Function

    Public Async Function GetExcelProcessStatusAsync() As Task(Of JsonObject)
        Await _gate.WaitAsync().ConfigureAwait(False)
        Try
            If IsRunning() Then
                Return Await SendCommandCoreAsync(
                    "ExcelProcessStatus",
                    Nothing,
                    TimeSpan.FromSeconds(15)).ConfigureAwait(False)
            End If

            Return New JsonObject From {
                {"Success", True},
                {"Status", "WorkerUnavailable"},
                {"WorkerRunning", False},
                {"OwnedExcelProcessIds", GetAliveOwnedOfficeProcessIds()},
                {"OpenWorkbooksUnavailable", True}
            }
        Finally
            _gate.Release()
        End Try
    End Function

    Public Async Function GetDialogStatusAsync() As Task(Of JsonObject)
        Await _gate.WaitAsync().ConfigureAwait(False)
        Try
            Dim processIds As JsonArray = GetAliveOwnedOfficeProcessIds()
            Dim integerProcessIds As New List(Of Integer)()
            For Each processIdNode As JsonNode In processIds
                integerProcessIds.Add(processIdNode.GetValue(Of Integer)())
            Next
            Dim dialogs As JsonArray = NativeDialogService.FindDialogsByProcessIds(integerProcessIds)
            Return New JsonObject From {
                {"Success", True},
                {"DialogCount", dialogs.Count},
                {"Dialogs", dialogs}
            }
        Finally
            _gate.Release()
        End Try
    End Function

    Public Function DismissDialog(dialogHwnd As Long, buttonText As String, inputText As String) As JsonObject
        Dim integerProcessIds As New List(Of Integer)()
        For Each processIdNode As JsonNode In GetAliveOwnedOfficeProcessIds()
            integerProcessIds.Add(processIdNode.GetValue(Of Integer)())
        Next
        Return NativeDialogService.DismissDialog(
            New IntPtr(dialogHwnd),
            buttonText,
            inputText,
            integerProcessIds)
    End Function

    Public Async Function RecoverExcelAsync(killEvenWithOpenWorkbooks As Boolean) As Task(Of JsonObject)
        Await _gate.WaitAsync().ConfigureAwait(False)
        Try
            If IsRunning() Then
                Return Await SendCommandCoreAsync(
                    "RecoverExcel",
                    New JsonObject From {
                        {"KillEvenWithOpenWorkbooks", killEvenWithOpenWorkbooks}
                    },
                    TimeSpan.FromSeconds(30)).ConfigureAwait(False)
            End If

            Dim processIds As JsonArray = GetAliveOwnedOfficeProcessIds()
            If Not killEvenWithOpenWorkbooks Then
                Return New JsonObject From {
                    {"Success", True},
                    {"Status", "Skipped"},
                    {"Reason", "WorkerUnavailableOpenWorkbooksUnknown"},
                    {"Message", "Worker is unavailable, so open workbooks cannot be checked. Set KillEvenWithOpenWorkbooks to true to terminate the recorded Excel processes."},
                    {"OwnedExcelProcessIds", processIds}
                }
            End If

            Dim killedProcessIds As JsonArray = KillOwnedOfficeProcesses()
            Return New JsonObject From {
                {"Success", True},
                {"Status", "Recovered"},
                {"KilledProcessIds", killedProcessIds}
            }
        Finally
            _gate.Release()
        End Try
    End Function

    Private Async Function StopCoreAsync() As Task(Of JsonObject)
        If Not IsRunning() Then
            DisposeProcess()
            Return New JsonObject From {
                {"Success", True},
                {"Status", "WorkerNotRunning"},
                {"Message", "Worker is not running. Recorded Office processes were left running for manual recovery."},
                {"IsRunning", False},
                {"WorkerPid", Nothing},
                {"OfficeProcessIds", GetAliveOwnedOfficeProcessIds()}
            }
        End If

        Dim statusResponse As JsonObject = Await SendCommandCoreAsync(
            "ExcelProcessStatus",
            Nothing,
            TimeSpan.FromSeconds(15)).ConfigureAwait(False)
        Dim openWorkbooks As JsonArray = TryCast(statusResponse("OpenWorkbooks"), JsonArray)
        If openWorkbooks Is Nothing Then
            Return New JsonObject From {
                {"Success", False},
                {"Status", "Skipped"},
                {"Reason", "OpenWorkbookStatusUnavailable"},
                {"Message", "Worker was not stopped because its open-workbook status could not be verified."},
                {"WorkerPid", _ownedWorkerPid},
                {"OfficeProcessIds", GetAliveOwnedOfficeProcessIds()}
            }
        End If
        If openWorkbooks IsNot Nothing AndAlso openWorkbooks.Count > 0 Then
            Return New JsonObject From {
                {"Success", True},
                {"Status", "Skipped"},
                {"Reason", "OpenWorkbooksExist"},
                {"Message", "Worker was not stopped because it has open workbooks. Close them first, or use RecoverExcel with KillEvenWithOpenWorkbooks=true to discard them explicitly."},
                {"WorkerPid", _ownedWorkerPid},
                {"OfficeProcessIds", GetAliveOwnedOfficeProcessIds()},
                {"OpenWorkbooks", openWorkbooks.DeepClone()}
            }
        End If

        Dim response As JsonObject
        Try
            response = Await SendCommandCoreAsync(
                "Shutdown",
                Nothing,
                TimeSpan.FromSeconds(15)).ConfigureAwait(False)
            Await _process.WaitForExitAsync().WaitAsync(TimeSpan.FromSeconds(5)).ConfigureAwait(False)
        Catch ex As Exception
            TerminateOwnedWorker()
            response = New JsonObject From {
                {"Success", False},
                {"Status", "WorkerTerminated"},
                {"Message", $"Worker was terminated after shutdown failed. Recorded Office processes were left running for manual recovery: {ex.Message}"},
                {"IsRunning", False},
                {"WorkerPid", Nothing},
                {"OfficeProcessIds", GetAliveOwnedOfficeProcessIds()}
            }
        Finally
            DisposeProcess()
        End Try

        Return response
    End Function

    Private Async Function SendCommandCoreAsync(
        command As String,
        arguments As JsonObject,
        timeout As TimeSpan?,
        Optional confirmKnownVbeDialogs As Boolean = False) As Task(Of JsonObject)

        If Not IsRunning() Then
            Throw New InvalidOperationException("COM Worker is not running.")
        End If

        Dim requestId As String = Guid.NewGuid().ToString("N")
        Dim request As New JsonObject From {
            {"Id", requestId},
            {"Command", command}
        }
        If arguments IsNot Nothing Then
            request("Arguments") = arguments.DeepClone()
        End If

        Await _process.StandardInput.WriteLineAsync(request.ToJsonString(CompactJson)).ConfigureAwait(False)
        Await _process.StandardInput.FlushAsync().ConfigureAwait(False)

        Dim effectiveTimeout As TimeSpan = If(timeout, TimeSpan.FromSeconds(60))
        Dim timeoutAt As DateTime = DateTime.UtcNow.Add(effectiveTimeout)
        Do
            Dim remaining As TimeSpan = timeoutAt - DateTime.UtcNow
            If remaining <= TimeSpan.Zero Then
                Throw New TimeoutException($"COM Worker did not respond within {effectiveTimeout.TotalSeconds} seconds.")
            End If

            Dim readTask As Task(Of String) = _process.StandardOutput.ReadLineAsync()
            Do
                Dim pollingDelay As TimeSpan = TimeSpan.FromMilliseconds(
                    Math.Min(200, Math.Max(1, (timeoutAt - DateTime.UtcNow).TotalMilliseconds)))
                Dim completedTask As Task = Await Task.WhenAny(
                    readTask,
                    Task.Delay(pollingDelay)).ConfigureAwait(False)
                If completedTask Is readTask Then
                    Exit Do
                End If

                Dim ownedProcessIds As JsonArray = GetAliveOwnedOfficeProcessIds()
                Dim integerProcessIds As New List(Of Integer)()
                For Each processIdNode As JsonNode In ownedProcessIds
                    integerProcessIds.Add(processIdNode.GetValue(Of Integer)())
                Next
                If confirmKnownVbeDialogs Then
                    NativeDialogService.ClickKnownVbeResetDialogs(integerProcessIds)
                End If

                Dim dialogs As JsonArray = NativeDialogService.FindDialogsByProcessIds(integerProcessIds)
                For Each dialogNode As JsonNode In dialogs
                    Dim dialogObject As JsonObject = DirectCast(dialogNode, JsonObject)
                    Dim title As String = dialogObject("Title").GetValue(Of String)()
                    Dim handle As New IntPtr(dialogObject("Hwnd").GetValue(Of Long)())
                    If title = "Microsoft Visual Basic for Applications" AndAlso
                        Not NativeDialogService.IsKnownVbeResetDialog(handle) Then

                        Dim workerPid As Integer? = _ownedWorkerPid
                        TerminateOwnedWorker()
                        DisposeProcess()
                        Return New JsonObject From {
                            {"Success", False},
                            {"Status", "VbeDialog"},
                            {"Tool", command},
                            {"Message", "A VBE dialog was detected, so the COM Worker was terminated."},
                            {"WorkerPid", workerPid},
                            {"WorkerTerminated", True},
                            {"OwnedOfficeProcessIds", ownedProcessIds},
                            {"Dialogs", dialogs}
                        }
                    End If
                Next

                If DateTime.UtcNow >= timeoutAt Then
                    Throw New TimeoutException($"COM Worker did not respond within {effectiveTimeout.TotalSeconds} seconds.")
                End If
            Loop

            Dim responseLine As String = Await readTask.ConfigureAwait(False)
            If responseLine Is Nothing Then
                Throw New EndOfStreamException("COM Worker closed its output stream unexpectedly.")
            End If

            Dim response As JsonObject = TryCast(JsonNode.Parse(responseLine), JsonObject)
            If response Is Nothing Then
                Throw New InvalidDataException("COM Worker returned an invalid response.")
            End If

            Dim messageType As String = If(
                response("Type") Is Nothing,
                String.Empty,
                response("Type").GetValue(Of String)())
            If String.Equals(messageType, "OwnedProcess", StringComparison.Ordinal) Then
                TrackOwnedOfficeProcess(response)
                Continue Do
            End If

            Dim responseId As String = If(response("Id") Is Nothing, String.Empty, response("Id").GetValue(Of String)())
            If Not String.Equals(requestId, responseId, StringComparison.Ordinal) Then
                Throw New InvalidDataException("COM Worker returned a mismatched response Id.")
            End If

            TrackOwnedOfficeProcesses(response)
            Return response
        Loop
    End Function

    Private Sub TrackOwnedOfficeProcess(message As JsonObject)
        If message("ProcessId") Is Nothing OrElse message("Application") Is Nothing Then
            Throw New InvalidDataException("COM Worker returned an invalid owned-process event.")
        End If

        Dim processId As Integer = message("ProcessId").GetValue(Of Integer)()
        Dim applicationName As String = message("Application").GetValue(Of String)()
        If Not String.Equals(applicationName, "Excel", StringComparison.OrdinalIgnoreCase) AndAlso
            Not String.Equals(applicationName, "Access", StringComparison.OrdinalIgnoreCase) Then

            Throw New InvalidDataException($"COM Worker reported an unexpected application: {applicationName}.")
        End If
        TrackOwnedOfficeProcess(processId)
    End Sub

    Private Function CreateLocalStatus(message As String) As JsonObject
        Dim running As Boolean = IsRunning()
        Return New JsonObject From {
            {"Success", True},
            {"Message", message},
            {"IsRunning", running},
            {"WorkerPid", If(running, _ownedWorkerPid, Nothing)},
            {"OfficeProcessIds", GetAliveOwnedOfficeProcessIds()}
        }
    End Function

    Private Function IsRunning() As Boolean
        Return _process IsNot Nothing AndAlso Not _process.HasExited
    End Function

    Private Sub TerminateOwnedWorker()
        If _process Is Nothing OrElse Not _ownedWorkerPid.HasValue Then
            Return
        End If

        Try
            If _process.Id = _ownedWorkerPid.Value AndAlso Not _process.HasExited Then
                _process.Kill(entireProcessTree:=False)
                _process.WaitForExit(5000)
            End If
        Catch ex As InvalidOperationException
            ' The owned process has already exited.
        End Try
    End Sub

    Private Sub TrackOwnedOfficeProcesses(response As JsonObject)
        Dim processIds As JsonArray = TryCast(response("OfficeProcessIds"), JsonArray)
        If processIds Is Nothing Then
            Return
        End If

        For Each processIdNode As JsonNode In processIds
            TrackOwnedOfficeProcess(processIdNode.GetValue(Of Integer)())
        Next
    End Sub

    Private Sub TrackOwnedOfficeProcess(processId As Integer)
        If _ownedOfficeProcesses.ContainsKey(processId) Then
            Return
        End If

        Try
            Using officeProcess As Process = Process.GetProcessById(processId)
                Dim processName As String = officeProcess.ProcessName
                If Not String.Equals(processName, "EXCEL", StringComparison.OrdinalIgnoreCase) AndAlso
                    Not String.Equals(processName, "MSACCESS", StringComparison.OrdinalIgnoreCase) Then

                    Throw New InvalidOperationException(
                        $"Worker reported an unexpected Office process: {processName} ({processId}).")
                End If

                _ownedOfficeProcesses.Add(
                    processId,
                    New OwnedProcessIdentity With {
                        .ProcessId = processId,
                        .ProcessName = processName,
                        .StartTimeUtc = officeProcess.StartTime.ToUniversalTime()
                    })
            End Using
        Catch ex As ArgumentException
            ' The Office process exited before it could be recorded.
        End Try
    End Sub

    Private Function GetAliveOwnedOfficeProcessIds() As JsonArray
        Dim processIds As New JsonArray()
        Dim exitedIds As New List(Of Integer)()

        For Each item As KeyValuePair(Of Integer, OwnedProcessIdentity) In _ownedOfficeProcesses
            If IsSameOwnedProcessAlive(item.Value) Then
                processIds.Add(item.Key)
            Else
                exitedIds.Add(item.Key)
            End If
        Next

        For Each processId As Integer In exitedIds
            _ownedOfficeProcesses.Remove(processId)
        Next
        Return processIds
    End Function

    Private Function KillOwnedOfficeProcesses() As JsonArray
        Dim killedProcessIds As New JsonArray()
        For Each identity As OwnedProcessIdentity In New List(Of OwnedProcessIdentity)(_ownedOfficeProcesses.Values)
            Try
                Using officeProcess As Process = Process.GetProcessById(identity.ProcessId)
                    If IsSameOwnedProcess(officeProcess, identity) AndAlso Not officeProcess.HasExited Then
                        officeProcess.Kill(entireProcessTree:=False)
                        officeProcess.WaitForExit(5000)
                        killedProcessIds.Add(identity.ProcessId)
                    End If
                End Using
            Catch ex As ArgumentException
                ' The recorded owned process has already exited.
            Catch ex As InvalidOperationException
                ' The recorded owned process has already exited.
            End Try
        Next
        _ownedOfficeProcesses.Clear()
        Return killedProcessIds
    End Function

    Private Shared Function IsSameOwnedProcessAlive(identity As OwnedProcessIdentity) As Boolean
        Try
            Using officeProcess As Process = Process.GetProcessById(identity.ProcessId)
                Return Not officeProcess.HasExited AndAlso IsSameOwnedProcess(officeProcess, identity)
            End Using
        Catch ex As ArgumentException
            Return False
        Catch ex As InvalidOperationException
            Return False
        End Try
    End Function

    Private Shared Function IsSameOwnedProcess(
        officeProcess As Process,
        identity As OwnedProcessIdentity) As Boolean

        Return String.Equals(
            officeProcess.ProcessName,
            identity.ProcessName,
            StringComparison.OrdinalIgnoreCase) AndAlso
            officeProcess.StartTime.ToUniversalTime() = identity.StartTimeUtc
    End Function

    Private Sub DisposeProcess()
        If _process IsNot Nothing Then
            _process.Dispose()
            _process = Nothing
        End If

        _standardErrorTask = Nothing
        _ownedWorkerPid = Nothing
    End Sub

    Public Function DisposeAsync() As ValueTask Implements IAsyncDisposable.DisposeAsync
        Return New ValueTask(DisposeCoreAsync())
    End Function

    Private Async Function DisposeCoreAsync() As Task
        Await _gate.WaitAsync().ConfigureAwait(False)
        Try
            Await StopCoreAsync().ConfigureAwait(False)
        Finally
            _gate.Release()
            _gate.Dispose()
        End Try
    End Function
End Class
