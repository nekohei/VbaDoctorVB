Imports System
Imports System.Collections.Generic
Imports System.Diagnostics
Imports System.Text
Imports System.Text.Json
Imports System.Text.Json.Nodes
Imports System.Threading

Module Program
    Private ReadOnly OutputLock As New Object()
    Private ReadOnly CompactJson As New JsonSerializerOptions With {
        .WriteIndented = False
    }

    <STAThread>
    Public Sub Main(args As String())
        Console.InputEncoding = New UTF8Encoding(encoderShouldEmitUTF8Identifier:=False)
        Console.OutputEncoding = New UTF8Encoding(encoderShouldEmitUTF8Identifier:=False)
        StartParentMonitor(GetParentProcessId(args))
        Using excelService As New ExcelComService(AddressOf WriteOwnedProcess)
            Run(excelService)
        End Using
    End Sub

    Private Sub Run(excelService As ExcelComService)
        Do
            Dim line As String = Console.In.ReadLine()
            If line Is Nothing Then
                Exit Do
            End If

            If String.IsNullOrWhiteSpace(line) Then
                Continue Do
            End If

            Dim shouldExit As Boolean = False
            Dim response As JsonObject

            Try
                Dim request As JsonObject = TryCast(JsonNode.Parse(line), JsonObject)
                If request Is Nothing Then
                    response = CreateResponse(Nothing, False, "Invalid request.", Nothing, excelService)
                Else
                    Dim command As String = GetString(request, "Command")
                    Dim id As JsonNode = CloneNode(request("Id"))
                    Dim arguments As JsonObject = TryCast(request("Arguments"), JsonObject)

                    Select Case command
                        Case "Ping"
                            response = CreateResponse(id, True, "Worker is ready.", Nothing, excelService)
                        Case "OpenWorkbook"
                            Dim result As JsonObject = excelService.OpenWorkbook(
                                GetRequiredString(arguments, "FilePath"),
                                GetOptionalBoolean(arguments, "EnableMacros", False))
                            response = CreateResponse(id, True, "Workbook was opened.", result, excelService)
                        Case "ListOpenFiles"
                            response = CreateResponse(
                                id,
                                True,
                                "Open workbooks were listed.",
                                excelService.ListOpenFiles(),
                                excelService)
                        Case "CloseFile"
                            Dim result As JsonObject = excelService.CloseFile(
                                GetRequiredString(arguments, "FileName"),
                                GetOptionalBoolean(arguments, "Save", True))
                            response = CreateResponse(id, True, "Workbook was closed.", result, excelService)
                        Case "ExcelProcessStatus"
                            response = CreateResponse(
                                id,
                                True,
                                "Excel process status was retrieved.",
                                excelService.GetProcessStatus(),
                                excelService)
                        Case "RecoverExcel"
                            Dim result As JsonObject = excelService.RecoverOwnedExcel(
                                GetOptionalBoolean(arguments, "KillEvenWithOpenWorkbooks", False))
                            response = CreateResponse(id, True, "Excel recovery was completed.", result, excelService)
                        Case "ListVbaModules"
                            response = CreateResponse(
                                id,
                                True,
                                "VBA modules were listed.",
                                excelService.ListVbaModules(GetRequiredString(arguments, "FileName")),
                                excelService)
                        Case "GetRangeValues"
                            response = CreateResponse(
                                id,
                                True,
                                "Range values were retrieved.",
                                excelService.GetRangeValues(
                                    GetRequiredString(arguments, "FileName"),
                                    GetRequiredString(arguments, "SheetName"),
                                    GetRequiredString(arguments, "Address")),
                                excelService)
                        Case "SetRangeValues"
                            response = CreateResponse(
                                id,
                                True,
                                "Range values were updated without saving the workbook.",
                                excelService.SetRangeValues(
                                    GetRequiredString(arguments, "FileName"),
                                    GetRequiredString(arguments, "SheetName"),
                                    GetRequiredString(arguments, "Address"),
                                    GetRequiredArray(arguments, "Values")),
                                excelService)
                        Case "ExportSheetToJson"
                            response = CreateResponse(
                                id,
                                True,
                                "Worksheet data was exported as JSON.",
                                excelService.ExportSheetToJson(
                                    GetOptionalString(arguments, "FilePath", String.Empty),
                                    GetOptionalString(arguments, "WorkbookName", String.Empty),
                                    GetOptionalString(arguments, "SheetName", String.Empty),
                                    GetOptionalInteger(arguments, "SheetIndex", 1),
                                    GetOptionalBoolean(arguments, "IncludeEmptyCells", False),
                                    GetOptionalBoolean(arguments, "IncludeFormulas", True),
                                    GetOptionalBoolean(arguments, "IncludeText", True),
                                    GetOptionalBoolean(arguments, "IncludeMergeInfo", True),
                                    GetOptionalInteger(arguments, "MaxCells", 5000),
                                    GetOptionalInteger(arguments, "MaxScannedCells", 50000),
                                    GetOptionalBoolean(arguments, "CloseAfterRead", True)),
                                excelService)
                        Case "GetVbaCode"
                            response = CreateResponse(
                                id,
                                True,
                                "VBA code was retrieved.",
                                excelService.GetVbaCode(
                                    GetRequiredString(arguments, "FileName"),
                                    GetRequiredString(arguments, "ModuleName")),
                                excelService)
                        Case "SetVbaCode"
                            response = CreateResponse(
                                id,
                                True,
                                "VBA code was updated.",
                                excelService.SetVbaCode(
                                    GetRequiredString(arguments, "FileName"),
                                    GetRequiredString(arguments, "ModuleName"),
                                    GetRequiredStringAllowEmpty(arguments, "Code")),
                                excelService)
                        Case "AddVbaModule"
                            response = CreateResponse(
                                id,
                                True,
                                "VBA module was added.",
                                excelService.AddVbaModule(
                                    GetRequiredString(arguments, "FileName"),
                                    GetRequiredString(arguments, "ModuleName"),
                                    GetOptionalString(arguments, "ModuleType", "Standard"),
                                    GetOptionalString(arguments, "Code", String.Empty)),
                                excelService)
                        Case "RemoveVbaModule"
                            response = CreateResponse(
                                id,
                                True,
                                "VBA module was removed.",
                                excelService.RemoveVbaModule(
                                    GetRequiredString(arguments, "FileName"),
                                    GetRequiredString(arguments, "ModuleName")),
                                excelService)
                        Case "SyncToSource"
                            response = CreateResponse(
                                id,
                                True,
                                "VBA modules were exported to source files.",
                                excelService.SyncToSource(
                                    GetRequiredString(arguments, "FilePath"),
                                    GetRequiredString(arguments, "DestinationDirectory"),
                                    GetOptionalBoolean(arguments, "CloseAfter", True)),
                                excelService)
                        Case "SyncFromSource"
                            response = CreateResponse(
                                id,
                                True,
                                "VBA modules were imported from source files.",
                                excelService.SyncFromSource(
                                    GetRequiredString(arguments, "FilePath"),
                                    GetRequiredString(arguments, "SourceDirectory"),
                                    GetOptionalBoolean(arguments, "CloseAfter", True)),
                                excelService)
                        Case "ApplyVbaSourceToWorkbook"
                            response = CreateResponse(
                                id,
                                True,
                                "VBA source was applied to the workbook.",
                                excelService.ApplyVbaSourceToWorkbook(
                                    GetRequiredString(arguments, "FilePath"),
                                    GetRequiredString(arguments, "SourceDirectory"),
                                    GetOptionalBoolean(arguments, "CloseAfterApply", True),
                                    GetOptionalBoolean(arguments, "UseAsciiTempPath", False)),
                                excelService)
                        Case "CreateWorkbookFromVbaSource"
                            response = CreateResponse(
                                id,
                                True,
                                "A workbook was created from VBA source files.",
                                excelService.CreateWorkbookFromVbaSource(
                                    GetRequiredString(arguments, "FilePath"),
                                    GetRequiredString(arguments, "SourceDirectory"),
                                    GetOptionalBoolean(arguments, "UseAsciiTempPath", True)),
                                excelService)
                        Case "RunMacro"
                            response = CreateResponse(
                                id,
                                True,
                                "Macro execution was requested.",
                                excelService.RunMacro(
                                    GetRequiredString(arguments, "FileName"),
                                    GetRequiredString(arguments, "MacroName"),
                                    GetOptionalStringArray(arguments, "Arguments")),
                                excelService)
                        Case "GetMacroResult"
                            response = CreateResponse(
                                id,
                                True,
                                "Macro execution status was retrieved.",
                                excelService.GetMacroResult(
                                    GetRequiredString(arguments, "RequestId")),
                                excelService)
                        Case "CompileVbaProject"
                            response = CreateResponse(
                                id,
                                True,
                                "VBA project compile was requested.",
                                excelService.CompileVbaProject(
                                    GetRequiredString(arguments, "FileName")),
                                excelService)
                        Case "Screenshot"
                            response = CreateResponse(
                                id,
                                True,
                                "Excel window screenshot was requested.",
                                excelService.Screenshot(
                                    GetRequiredString(arguments, "SavePath")),
                                excelService)
                        Case "Shutdown"
                            excelService.Shutdown()
                            response = CreateResponse(id, True, "Worker is shutting down.", Nothing, excelService)
                            shouldExit = True
                        Case Else
                            response = CreateResponse(id, False, $"Unknown command: {command}", Nothing, excelService)
                    End Select
                End If
            Catch ex As JsonException
                response = CreateResponse(Nothing, False, "Invalid JSON.", Nothing, excelService)
            Catch ex As Exception
                Dim responseId As JsonNode = Nothing
                Try
                    Dim failedRequest As JsonObject = TryCast(JsonNode.Parse(line), JsonObject)
                    If failedRequest IsNot Nothing Then
                        responseId = CloneNode(failedRequest("Id"))
                    End If
                Catch
                    ' The error response can omit the Id when the request cannot be parsed.
                End Try
                response = CreateResponse(responseId, False, ex.Message, Nothing, excelService)
            End Try

            response("Type") = "Response"
            WriteMessage(response)

            If shouldExit Then
                Exit Do
            End If
        Loop
    End Sub

    Private Function CreateResponse(
        id As JsonNode,
        success As Boolean,
        message As String,
        result As JsonObject,
        excelService As ExcelComService) As JsonObject

        Dim response As New JsonObject From {
            {"Id", CloneNode(id)},
            {"Success", success},
            {"Message", message},
            {"WorkerPid", Environment.ProcessId},
            {"OfficeProcessIds", excelService.GetOfficeProcessIds()}
        }

        If result IsNot Nothing Then
            For Each propertyItem As KeyValuePair(Of String, JsonNode) In result
                If propertyItem.Key <> "Success" AndAlso
                    propertyItem.Key <> "Message" AndAlso
                    propertyItem.Key <> "message" Then
                    response(propertyItem.Key) = CloneNode(propertyItem.Value)
                End If
            Next
            If result("Success") IsNot Nothing Then
                response("Success") = result("Success").GetValue(Of Boolean)()
            End If
            If result("Message") IsNot Nothing Then
                response("Message") = result("Message").GetValue(Of String)()
            ElseIf result("message") IsNot Nothing Then
                response("Message") = result("message").GetValue(Of String)()
            End If
        End If

        Return response
    End Function

    Private Function GetRequiredString(arguments As JsonObject, propertyName As String) As String
        If arguments Is Nothing OrElse arguments(propertyName) Is Nothing Then
            Throw New ArgumentException($"{propertyName} is required.", propertyName)
        End If

        Dim value As String = arguments(propertyName).GetValue(Of String)()
        If String.IsNullOrWhiteSpace(value) Then
            Throw New ArgumentException($"{propertyName} is required.", propertyName)
        End If
        Return value
    End Function

    Private Function GetRequiredStringAllowEmpty(arguments As JsonObject, propertyName As String) As String
        If arguments Is Nothing OrElse arguments(propertyName) Is Nothing Then
            Throw New ArgumentException($"{propertyName} is required.", propertyName)
        End If
        Return arguments(propertyName).GetValue(Of String)()
    End Function

    Private Function GetOptionalBoolean(
        arguments As JsonObject,
        propertyName As String,
        defaultValue As Boolean) As Boolean

        If arguments Is Nothing OrElse arguments(propertyName) Is Nothing Then
            Return defaultValue
        End If
        Return arguments(propertyName).GetValue(Of Boolean)()
    End Function

    Private Function GetOptionalString(
        arguments As JsonObject,
        propertyName As String,
        defaultValue As String) As String

        If arguments Is Nothing OrElse arguments(propertyName) Is Nothing Then
            Return defaultValue
        End If
        Return arguments(propertyName).GetValue(Of String)()
    End Function

    Private Function GetOptionalDouble(
        arguments As JsonObject,
        propertyName As String,
        defaultValue As Double) As Double

        If arguments Is Nothing OrElse arguments(propertyName) Is Nothing Then
            Return defaultValue
        End If
        Return arguments(propertyName).GetValue(Of Double)()
    End Function

    Private Function GetOptionalInteger(
        arguments As JsonObject,
        propertyName As String,
        defaultValue As Integer) As Integer

        If arguments Is Nothing OrElse arguments(propertyName) Is Nothing Then
            Return defaultValue
        End If
        Return arguments(propertyName).GetValue(Of Integer)()
    End Function

    Private Function GetOptionalStringArray(
        arguments As JsonObject,
        propertyName As String) As IReadOnlyList(Of String)

        Dim values As New List(Of String)()
        If arguments Is Nothing OrElse arguments(propertyName) Is Nothing Then
            Return values
        End If

        Dim source As JsonArray = TryCast(arguments(propertyName), JsonArray)
        If source Is Nothing Then
            Throw New ArgumentException($"{propertyName} must be an array of strings.", propertyName)
        End If
        For Each valueNode As JsonNode In source
            values.Add(valueNode.GetValue(Of String)())
        Next
        Return values
    End Function

    Private Function GetRequiredArray(arguments As JsonObject, propertyName As String) As JsonArray
        If arguments Is Nothing OrElse arguments(propertyName) Is Nothing Then
            Throw New ArgumentException($"{propertyName} is required.", propertyName)
        End If
        Dim values As JsonArray = TryCast(arguments(propertyName), JsonArray)
        If values Is Nothing Then
            Throw New ArgumentException($"{propertyName} must be an array.", propertyName)
        End If
        Return values
    End Function

    Private Function GetString(source As JsonObject, propertyName As String) As String
        Dim value As JsonNode = source(propertyName)
        Return If(value Is Nothing, String.Empty, value.GetValue(Of String)())
    End Function

    Private Function CloneNode(node As JsonNode) As JsonNode
        Return If(node Is Nothing, Nothing, node.DeepClone())
    End Function

    Private Sub WriteOwnedProcess(applicationName As String, processId As Integer)
        WriteMessage(New JsonObject From {
            {"Type", "OwnedProcess"},
            {"Application", applicationName},
            {"ProcessId", processId}
        })
    End Sub

    Private Sub WriteMessage(message As JsonObject)
        SyncLock OutputLock
            Console.Out.WriteLine(message.ToJsonString(CompactJson))
            Console.Out.Flush()
        End SyncLock
    End Sub

    Private Function GetParentProcessId(args As String()) As Integer?
        For index As Integer = 0 To args.Length - 2
            If String.Equals(args(index), "--parent-pid", StringComparison.OrdinalIgnoreCase) Then
                Dim processId As Integer
                If Integer.TryParse(args(index + 1), processId) AndAlso processId > 0 Then
                    Return processId
                End If
            End If
        Next
        Return Nothing
    End Function

    Private Sub StartParentMonitor(parentProcessId As Integer?)
        If Not parentProcessId.HasValue Then
            Return
        End If

        Dim monitor As New Thread(
            Sub()
                Try
                    Using parentProcess As Process = Process.GetProcessById(parentProcessId.Value)
                        parentProcess.WaitForExit()
                    End Using
                Catch ex As ArgumentException
                    ' The parent already exited.
                Catch ex As InvalidOperationException
                    ' The parent already exited.
                End Try

                Try
                    Using currentProcess As Process = Process.GetCurrentProcess()
                        currentProcess.Kill(entireProcessTree:=False)
                    End Using
                Catch
                    Environment.FailFast("The MCP parent process exited.")
                End Try
            End Sub) With {
            .IsBackground = True,
            .Name = "VbaDoctorVB parent monitor"
        }
        monitor.Start()
    End Sub
End Module
