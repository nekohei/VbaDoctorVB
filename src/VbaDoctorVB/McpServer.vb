Imports System
Imports System.IO
Imports System.Runtime.ExceptionServices
Imports System.Runtime.InteropServices
Imports System.Text.Json
Imports System.Text.Json.Nodes
Imports System.Threading.Tasks

Public NotInheritable Class McpServer
    Private Const ServerName As String = "vba-doctor-vb"
    Private Const ServerVersion As String = "0.1.0"

    Private Shared ReadOnly CompactJson As New JsonSerializerOptions With {
        .WriteIndented = False
    }

    Private ReadOnly _input As TextReader
    Private ReadOnly _output As TextWriter
    Private ReadOnly _worker As New WorkerProcessClient()
    Private ReadOnly _workbookVersions As New WorkbookVersionStore()
    Private ReadOnly _ribbonXml As RibbonXmlStore

    Public Sub New(input As TextReader, output As TextWriter)
        _input = input
        _output = output
        _ribbonXml = New RibbonXmlStore(_workbookVersions)
    End Sub

    Public Async Function RunAsync() As Task
        Dim runError As Exception = Nothing

        Try
            Do
                Dim line As String = Await _input.ReadLineAsync().ConfigureAwait(False)
                If line Is Nothing Then
                    Exit Do
                End If

                If String.IsNullOrWhiteSpace(line) Then
                    Continue Do
                End If

                Dim response As JsonObject
                Try
                    Dim requestNode As JsonNode = JsonNode.Parse(line)
                    Dim request As JsonObject = TryCast(requestNode, JsonObject)
                    If request Is Nothing Then
                        response = CreateError(Nothing, -32600, "Invalid Request")
                    Else
                        response = Await HandleRequestAsync(request).ConfigureAwait(False)
                    End If
                Catch ex As JsonException
                    response = CreateError(Nothing, -32700, "Parse error")
                Catch ex As Exception
                    response = CreateError(Nothing, -32603, ex.Message)
                End Try

                If response IsNot Nothing Then
                    Await _output.WriteLineAsync(response.ToJsonString(CompactJson)).ConfigureAwait(False)
                    Await _output.FlushAsync().ConfigureAwait(False)
                End If
            Loop
        Catch ex As Exception
            runError = ex
        End Try

        Await _worker.DisposeAsync().ConfigureAwait(False)

        If runError IsNot Nothing Then
            ExceptionDispatchInfo.Capture(runError).Throw()
        End If
    End Function

    Private Async Function HandleRequestAsync(request As JsonObject) As Task(Of JsonObject)
        Dim methodNode As JsonNode = request("method")
        Dim methodName As String = If(methodNode Is Nothing, String.Empty, methodNode.GetValue(Of String)())
        Dim id As JsonNode = CloneNode(request("id"))

        Select Case methodName
            Case "initialize"
                Return CreateResult(id, CreateInitializeResult(request))
            Case "notifications/initialized"
                Return Nothing
            Case "ping"
                Return CreateResult(id, New JsonObject())
            Case "tools/list"
                Return CreateResult(id, CreateToolsList())
            Case "tools/call"
                Return CreateResult(id, Await CallToolAsync(request).ConfigureAwait(False))
            Case Else
                If id Is Nothing Then
                    Return Nothing
                End If
                Return CreateError(id, -32601, $"Method not found: {methodName}")
        End Select
    End Function

    Private Shared Function CreateInitializeResult(request As JsonObject) As JsonObject
        Dim protocolVersion As String = "2024-11-05"
        Dim parameters As JsonObject = TryCast(request("params"), JsonObject)
        If parameters IsNot Nothing AndAlso parameters("protocolVersion") IsNot Nothing Then
            protocolVersion = parameters("protocolVersion").GetValue(Of String)()
        End If

        Dim capabilities As New JsonObject()
        capabilities("tools") = New JsonObject()

        Dim serverInfo As New JsonObject()
        serverInfo("name") = ServerName
        serverInfo("version") = ServerVersion

        Dim result As New JsonObject()
        result("protocolVersion") = protocolVersion
        result("capabilities") = capabilities
        result("serverInfo") = serverInfo
        Return result
    End Function

    Private Shared Function CreateToolsList() As JsonObject
        Dim inputSchema As New JsonObject()
        inputSchema("type") = "object"
        inputSchema("properties") = New JsonObject()
        inputSchema("additionalProperties") = False

        Dim tool As New JsonObject()
        tool("name") = "ServerStatus"
        tool("description") = "VbaDoctorVB MCPサーバーの実行状態を取得します。"
        tool("inputSchema") = inputSchema

        Dim tools As New JsonArray()
        tools.Add(tool)
        tools.Add(CreateToolDefinition("StartComWorker", "COM Worker子プロセスを起動し、疎通を確認します。"))
        tools.Add(CreateToolDefinition("ComWorkerStatus", "COM Worker子プロセスの実行状態を取得します。"))
        tools.Add(CreateToolDefinition("StopComWorker", "VbaDoctorVBが起動したCOM Worker子プロセスを終了します。"))
        tools.Add(CreateToolDefinition(
            "OpenWorkbook",
            "VbaDoctorVB専用の新しいExcelプロセスでブックを開きます。既存Excelには接続しません。",
            {"FilePath"},
            {"EnableMacros"}))
        tools.Add(CreateToolDefinition(
            "ListOpenFiles",
            "VbaDoctorVBが所有するExcelで開いているブックを一覧します。"))
        tools.Add(CreateToolDefinition(
            "CloseFile",
            "VbaDoctorVBが開いた指定ブックを閉じます。",
            {"FileName"},
            {"Save"}))
        tools.Add(CreateToolDefinition(
            "ExcelProcessStatus",
            "VbaDoctorVBが起動したExcelプロセスと開いているブックを確認します。"))
        tools.Add(CreateToolDefinition(
            "RecoverExcel",
            "VbaDoctorVBが起動したExcelを復旧します。開いているブックがある場合は既定で終了しません。",
            Array.Empty(Of String)(),
            {"KillEvenWithOpenWorkbooks"}))
        tools.Add(CreateToolDefinition(
            "ListVbaModules",
            "ExcelブックのVBAプロジェクト内にあるモジュールを一覧します。",
            {"FileName"}))
        tools.Add(CreateToolDefinition(
            "GetRangeValues",
            "開いているExcelブックのセル範囲を2次元配列として読み取ります。最大10000セルです。",
            {"FileName", "SheetName", "Address"}))
        tools.Add(CreateToolDefinition(
            "SetRangeValues",
            "開いているExcelブックのセル範囲へ2次元配列を書き込みます。自動保存はしません。最大10000セルです。",
            {"FileName", "SheetName", "Address"},
            requiredArrayArguments:={"Values"}))
        tools.Add(CreateToolDefinition(
            "ExportSheetToJson",
            "ワークシートのUsedRangeをAI読解向けJSONとして読み取ります。出力はMaxCells、走査はMaxScannedCellsで制限します。FilePath指定時はマクロを無効化して開きます。",
            Array.Empty(Of String)(),
            {"IncludeEmptyCells", "IncludeFormulas", "IncludeText", "IncludeMergeInfo", "CloseAfterRead"},
            optionalStringArguments:={"FilePath", "WorkbookName", "SheetName"},
            numberArguments:={"DoctorTimeout"},
            integerArguments:={"SheetIndex", "MaxCells", "MaxScannedCells"}))
        tools.Add(CreateToolDefinition(
            "GetVbaCode",
            "Excelブックの指定VBAモジュールからコードを取得します。",
            {"FileName", "ModuleName"}))
        tools.Add(CreateToolDefinition(
            "SetVbaCode",
            "Excelブックの指定VBAモジュールのコードを上書きします。既知のVBEリセット確認は既定で承認します。",
            {"FileName", "ModuleName", "Code"},
            {"ConfirmKnownVbeDialogs"},
            numberArguments:={"DoctorTimeout"}))
        tools.Add(CreateToolDefinition(
            "AddVbaModule",
            "Excelブックに標準モジュールまたはクラスモジュールを追加します。",
            {"FileName", "ModuleName"},
            {"ConfirmKnownVbeDialogs"},
            optionalStringArguments:={"ModuleType", "Code"},
            numberArguments:={"DoctorTimeout"}))
        tools.Add(CreateToolDefinition(
            "RemoveVbaModule",
            "ExcelブックからVBAモジュールを削除します。ドキュメントモジュールは削除できません。",
            {"FileName", "ModuleName"},
            {"ConfirmKnownVbeDialogs"},
            numberArguments:={"DoctorTimeout"}))
        tools.Add(CreateToolDefinition(
            "CheckDialog",
            "VbaDoctorVBが所有するExcelプロセスのダイアログを確認します。"))
        tools.Add(CreateToolDefinition(
            "DismissDialog",
            "所有Excelに属する確認済みダイアログの指定ボタンを押し、必要なら入力欄へ文字を設定します。",
            {"ButtonText"},
            optionalStringArguments:={"InputText"},
            integerRequiredArguments:={"DialogHwnd"}))
        tools.Add(CreateToolDefinition(
            "Screenshot",
            "所有ExcelプロセスのメインウィンドウをPNGとして保存します。",
            {"SavePath"}))
        tools.Add(CreateToolDefinition(
            "RunMacro",
            "ExcelブックのVBAマクロをWorkerのSTAスレッドで同期実行します。TimeoutまたはDoctorTimeout超過時はWorkerを終了し、Excelは復旧用に残します。",
            {"FileName", "MacroName"},
            {"ConfirmKnownVbeDialogs"},
            numberArguments:={"Timeout", "DoctorTimeout"},
            stringArrayArguments:={"Arguments"}))
        tools.Add(CreateToolDefinition(
            "GetMacroResult",
            "互換性のため、RunMacroが保存した直近の実行結果をRequestIdで取得します。",
            {"RequestId"}))
        tools.Add(CreateToolDefinition(
            "CompileVbaProject",
            "ExcelブックのVBAプロジェクトをVBEでコンパイルします。",
            {"FileName"},
            {"ConfirmKnownVbeDialogs"},
            numberArguments:={"DoctorTimeout"}))
        tools.Add(CreateToolDefinition(
            "SyncToSource",
            "Excelブックをマクロ無効で開き、VBAモジュールをCP932のソースファイルとしてフォルダへ出力します。",
            {"FilePath", "DestinationDirectory"},
            {"CloseAfter"},
            numberArguments:={"DoctorTimeout"}))
        tools.Add(CreateToolDefinition(
            "SyncFromSource",
            "Excelブックをマクロ無効で開き、CP932またはUTF-8のVBAソースをインポートします。既知のVBEリセット確認は既定で承認します。",
            {"FilePath", "SourceDirectory"},
            {"CloseAfter", "ConfirmKnownVbeDialogs"},
            numberArguments:={"DoctorTimeout"}))
        tools.Add(CreateToolDefinition(
            "ApplyVbaSourceToWorkbook",
            "VBAソースをマクロ無効で作業コピーへ適用し、安全確認後にExcelブックを置換します。CloseAfterApply=trueが必要です。",
            {"FilePath", "SourceDirectory"},
            {"CloseAfterApply", "UseAsciiTempPath", "ConfirmKnownVbeDialogs"},
            numberArguments:={"DoctorTimeout"}))
        tools.Add(CreateToolDefinition(
            "CreateWorkbookFromVbaSource",
            "VBAソースフォルダから新しいマクロ有効Excelブックを作成します。既存ファイルは上書きしません。",
            {"FilePath", "SourceDirectory"},
            {"UseAsciiTempPath", "ConfirmKnownVbeDialogs"},
            numberArguments:={"DoctorTimeout"}))
        tools.Add(CreateToolDefinition(
            "GetRibbonXml",
            "Excelブック内のcustomUI/customUI.xmlとcustomUI14/customUI14.xmlを読み取ります。",
            {"FilePath"}))
        tools.Add(CreateToolDefinition(
            "SetRibbonXml",
            "既存のリボンXMLを検証して置換します。置換前にブック本体をローカル履歴へ自動退避します。",
            {"FilePath", "Xml"},
            {"CloseIfOpen"},
            optionalStringArguments:={"Entry", "RepositoryPath"}))
        tools.Add(CreateToolDefinition(
            "SyncRibbonToSource",
            "ブック内のリボンXMLを元の文字コードのままsrc/ribbon相当のサブフォルダへ書き出します。",
            {"FilePath", "SourceDirectory"}))
        tools.Add(CreateToolDefinition(
            "SyncRibbonFromSource",
            "ribbon-manifest.jsonで管理されたリボンXMLを検証してブックへ戻します。反映前に自動退避します。",
            {"FilePath", "SourceDirectory"},
            {"CloseIfOpen"},
            optionalStringArguments:={"RepositoryPath"}))
        tools.Add(CreateToolDefinition(
            "CheckEncoding",
            "VBAソースファイルの文字コードとCP932へ変換可能かを検査します。",
            {"SourceDirectory"}))
        tools.Add(CreateToolDefinition(
            "CheckVbaGitAttributes",
            "VBA向け.gitattributes標準設定を検査します。",
            {"ProjectDirectory"}))
        tools.Add(CreateToolDefinition(
            "EnsureVbaGitAttributes",
            "VBA向け.gitattributes標準設定を作成または更新します。",
            {"ProjectDirectory"},
            {"OverwriteManagedPatterns"}))
        tools.Add(CreateToolDefinition(
            "CreateWorkbookVersion",
            "保存済みブック本体を、Git管理外のローカル履歴へ日時付き別名で保存します。",
            {"WorkbookPath", "RepositoryPath"}))
        tools.Add(CreateToolDefinition(
            "ListWorkbookVersions",
            "ローカルに保存されたブック本体のバージョン一覧を取得します。",
            {"RepositoryPath"}))
        tools.Add(CreateToolDefinition(
            "RestoreWorkbookVersion",
            "現在のブックを自動退避した後、指定バージョンのブック本体を復元します。",
            {"WorkbookPath", "VersionPath", "RepositoryPath"}))

        Dim result As New JsonObject()
        result("tools") = tools
        Return result
    End Function

    Private Shared Function CreateToolDefinition(name As String, description As String) As JsonObject
        Dim inputSchema As New JsonObject From {
            {"type", "object"},
            {"properties", New JsonObject()},
            {"additionalProperties", False}
        }

        Return New JsonObject From {
            {"name", name},
            {"description", description},
            {"inputSchema", inputSchema}
        }
    End Function

    Private Shared Function CreateToolDefinition(
        name As String,
        description As String,
        requiredArguments As String(),
        Optional booleanArguments As String() = Nothing,
        Optional optionalStringArguments As String() = Nothing,
        Optional numberArguments As String() = Nothing,
        Optional integerArguments As String() = Nothing,
        Optional stringArrayArguments As String() = Nothing,
        Optional requiredArrayArguments As String() = Nothing,
        Optional integerRequiredArguments As String() = Nothing) As JsonObject

        Dim properties As New JsonObject()
        Dim required As New JsonArray()
        For Each argumentName As String In requiredArguments
            properties(argumentName) = New JsonObject From {
                {"type", "string"}
            }
            required.Add(argumentName)
        Next
        If booleanArguments IsNot Nothing Then
            For Each argumentName As String In booleanArguments
                properties(argumentName) = New JsonObject From {
                    {"type", "boolean"}
                }
            Next
        End If
        If optionalStringArguments IsNot Nothing Then
            For Each argumentName As String In optionalStringArguments
                properties(argumentName) = New JsonObject From {
                    {"type", "string"}
                }
            Next
        End If
        If numberArguments IsNot Nothing Then
            For Each argumentName As String In numberArguments
                properties(argumentName) = New JsonObject From {
                    {"type", "number"}
                }
            Next
        End If
        If integerArguments IsNot Nothing Then
            For Each argumentName As String In integerArguments
                properties(argumentName) = New JsonObject From {
                    {"type", "integer"}
                }
            Next
        End If
        If stringArrayArguments IsNot Nothing Then
            For Each argumentName As String In stringArrayArguments
                properties(argumentName) = New JsonObject From {
                    {"type", "array"},
                    {"items", New JsonObject From {{"type", "string"}}}
                }
            Next
        End If
        If requiredArrayArguments IsNot Nothing Then
            For Each argumentName As String In requiredArrayArguments
                properties(argumentName) = New JsonObject From {
                    {"type", "array"},
                    {"items", New JsonObject From {{"type", "array"}}}
                }
                required.Add(argumentName)
            Next
        End If
        If integerRequiredArguments IsNot Nothing Then
            For Each argumentName As String In integerRequiredArguments
                properties(argumentName) = New JsonObject From {
                    {"type", "integer"}
                }
                required.Add(argumentName)
            Next
        End If

        Dim inputSchema As New JsonObject From {
            {"type", "object"},
            {"properties", properties},
            {"required", required},
            {"additionalProperties", False}
        }

        Return New JsonObject From {
            {"name", name},
            {"description", description},
            {"inputSchema", inputSchema}
        }
    End Function

    Private Async Function CallToolAsync(request As JsonObject) As Task(Of JsonObject)
        Dim parameters As JsonObject = TryCast(request("params"), JsonObject)
        Dim name As String = String.Empty
        If parameters IsNot Nothing AndAlso parameters("name") IsNot Nothing Then
            name = parameters("name").GetValue(Of String)()
        End If
        Dim arguments As JsonObject = If(
            parameters Is Nothing,
            Nothing,
            TryCast(parameters("arguments"), JsonObject))

        Select Case name
            Case "ServerStatus"
                Return ToolText(CreateServerStatus().ToJsonString(CompactJson), isError:=False)
            Case "StartComWorker"
                Return WorkerToolText(Await _worker.StartAsync().ConfigureAwait(False))
            Case "ComWorkerStatus"
                Return WorkerToolText(Await _worker.GetStatusAsync().ConfigureAwait(False))
            Case "StopComWorker"
                Return WorkerToolText(Await _worker.StopAsync().ConfigureAwait(False))
            Case "OpenWorkbook"
                Dim openArguments As New JsonObject From {
                    {"FilePath", GetRequiredStringArgument(arguments, "FilePath")},
                    {"EnableMacros", GetOptionalBooleanArgument(arguments, "EnableMacros", False)}
                }
                Return WorkerToolText(
                    Await _worker.ExecuteCommandAsync(
                        "OpenWorkbook",
                        openArguments,
                        TimeSpan.FromSeconds(60)).ConfigureAwait(False))
            Case "ListOpenFiles"
                Return WorkerToolText(
                    Await _worker.ExecuteCommandAsync(
                        "ListOpenFiles",
                        Nothing,
                        TimeSpan.FromSeconds(15)).ConfigureAwait(False))
            Case "CloseFile"
                Dim closeArguments As New JsonObject From {
                    {"FileName", GetRequiredStringArgument(arguments, "FileName")},
                    {"Save", GetOptionalBooleanArgument(arguments, "Save", True)}
                }
                Return WorkerToolText(
                    Await _worker.ExecuteCommandAsync(
                        "CloseFile",
                        closeArguments,
                        TimeSpan.FromSeconds(30)).ConfigureAwait(False))
            Case "ExcelProcessStatus"
                Return WorkerToolText(
                    Await _worker.GetExcelProcessStatusAsync().ConfigureAwait(False))
            Case "RecoverExcel"
                Return WorkerToolText(
                    Await _worker.RecoverExcelAsync(
                        GetOptionalBooleanArgument(
                            arguments,
                            "KillEvenWithOpenWorkbooks",
                            False)).ConfigureAwait(False))
            Case "ListVbaModules"
                Return WorkerToolText(
                    Await _worker.ExecuteCommandAsync(
                        "ListVbaModules",
                        New JsonObject From {
                            {"FileName", GetRequiredStringArgument(arguments, "FileName")}
                        },
                        TimeSpan.FromSeconds(10)).ConfigureAwait(False))
            Case "GetRangeValues"
                Return WorkerToolText(
                    Await _worker.ExecuteCommandAsync(
                        "GetRangeValues",
                        New JsonObject From {
                            {"FileName", GetRequiredStringArgument(arguments, "FileName")},
                            {"SheetName", GetRequiredStringArgument(arguments, "SheetName")},
                            {"Address", GetRequiredStringArgument(arguments, "Address")}
                        },
                        TimeSpan.FromSeconds(15)).ConfigureAwait(False))
            Case "SetRangeValues"
                Return WorkerToolText(
                    Await _worker.ExecuteCommandAsync(
                        "SetRangeValues",
                        New JsonObject From {
                            {"FileName", GetRequiredStringArgument(arguments, "FileName")},
                            {"SheetName", GetRequiredStringArgument(arguments, "SheetName")},
                            {"Address", GetRequiredStringArgument(arguments, "Address")},
                            {"Values", GetRequiredArrayArgument(arguments, "Values").DeepClone()}
                        },
                        TimeSpan.FromSeconds(15)).ConfigureAwait(False))
            Case "ExportSheetToJson"
                Return WorkerToolText(
                    Await _worker.ExecuteCommandAsync(
                        "ExportSheetToJson",
                        New JsonObject From {
                            {"FilePath", GetOptionalStringArgument(arguments, "FilePath", String.Empty)},
                            {"WorkbookName", GetOptionalStringArgument(arguments, "WorkbookName", String.Empty)},
                            {"SheetName", GetOptionalStringArgument(arguments, "SheetName", String.Empty)},
                            {"SheetIndex", GetOptionalIntegerArgument(arguments, "SheetIndex", 1)},
                            {"IncludeEmptyCells", GetOptionalBooleanArgument(arguments, "IncludeEmptyCells", False)},
                            {"IncludeFormulas", GetOptionalBooleanArgument(arguments, "IncludeFormulas", True)},
                            {"IncludeText", GetOptionalBooleanArgument(arguments, "IncludeText", True)},
                            {"IncludeMergeInfo", GetOptionalBooleanArgument(arguments, "IncludeMergeInfo", True)},
                            {"MaxCells", GetOptionalIntegerArgument(arguments, "MaxCells", 5000)},
                            {"MaxScannedCells", GetOptionalIntegerArgument(arguments, "MaxScannedCells", 50000)},
                            {"CloseAfterRead", GetOptionalBooleanArgument(arguments, "CloseAfterRead", True)}
                        },
                        TimeSpan.FromSeconds(
                            GetOptionalDoubleArgument(arguments, "DoctorTimeout", 20.0))).ConfigureAwait(False))
            Case "GetVbaCode"
                Return WorkerToolText(
                    Await _worker.ExecuteCommandAsync(
                        "GetVbaCode",
                        New JsonObject From {
                            {"FileName", GetRequiredStringArgument(arguments, "FileName")},
                            {"ModuleName", GetRequiredStringArgument(arguments, "ModuleName")}
                        },
                        TimeSpan.FromSeconds(10)).ConfigureAwait(False))
            Case "SetVbaCode"
                Return WorkerToolText(
                    Await _worker.ExecuteCommandAsync(
                        "SetVbaCode",
                        New JsonObject From {
                            {"FileName", GetRequiredStringArgument(arguments, "FileName")},
                            {"ModuleName", GetRequiredStringArgument(arguments, "ModuleName")},
                            {"Code", GetRequiredStringArgument(arguments, "Code", allowEmpty:=True)}
                        },
                        TimeSpan.FromSeconds(
                            GetOptionalDoubleArgument(arguments, "DoctorTimeout", 30.0)),
                        GetOptionalBooleanArgument(
                            arguments,
                            "ConfirmKnownVbeDialogs",
                            True)).ConfigureAwait(False))
            Case "AddVbaModule"
                Return WorkerToolText(
                    Await _worker.ExecuteCommandAsync(
                        "AddVbaModule",
                        New JsonObject From {
                            {"FileName", GetRequiredStringArgument(arguments, "FileName")},
                            {"ModuleName", GetRequiredStringArgument(arguments, "ModuleName")},
                            {"ModuleType", GetOptionalStringArgument(arguments, "ModuleType", "Standard")},
                            {"Code", GetOptionalStringArgument(arguments, "Code", String.Empty)}
                        },
                        TimeSpan.FromSeconds(
                            GetOptionalDoubleArgument(arguments, "DoctorTimeout", 30.0)),
                        GetOptionalBooleanArgument(
                            arguments,
                            "ConfirmKnownVbeDialogs",
                            True)).ConfigureAwait(False))
            Case "RemoveVbaModule"
                Return WorkerToolText(
                    Await _worker.ExecuteCommandAsync(
                        "RemoveVbaModule",
                        New JsonObject From {
                            {"FileName", GetRequiredStringArgument(arguments, "FileName")},
                            {"ModuleName", GetRequiredStringArgument(arguments, "ModuleName")}
                        },
                        TimeSpan.FromSeconds(
                            GetOptionalDoubleArgument(arguments, "DoctorTimeout", 30.0)),
                        GetOptionalBooleanArgument(
                            arguments,
                            "ConfirmKnownVbeDialogs",
                            True)).ConfigureAwait(False))
            Case "CheckDialog"
                Return WorkerToolText(
                    Await _worker.GetDialogStatusAsync().ConfigureAwait(False))
            Case "DismissDialog"
                Dim dialogHwnd As Long
                If arguments Is Nothing OrElse arguments("DialogHwnd") Is Nothing Then
                    Throw New ArgumentException("DialogHwnd is required.", "DialogHwnd")
                End If
                dialogHwnd = arguments("DialogHwnd").GetValue(Of Long)()
                Return WorkerToolText(
                    _worker.DismissDialog(
                        dialogHwnd,
                        GetRequiredStringArgument(arguments, "ButtonText"),
                        If(arguments IsNot Nothing AndAlso arguments("InputText") IsNot Nothing,
                            arguments("InputText").GetValue(Of String)(),
                            Nothing)))
            Case "Screenshot"
                Return WorkerToolText(
                    Await _worker.ExecuteCommandAsync(
                        "Screenshot",
                        New JsonObject From {
                            {"SavePath", GetRequiredStringArgument(arguments, "SavePath")}
                        },
                        TimeSpan.FromSeconds(30)).ConfigureAwait(False))
            Case "RunMacro"
                Dim macroTimeoutSeconds As Double = Math.Max(
                    0.1,
                    GetOptionalDoubleArgument(arguments, "Timeout", 10.0))
                Dim doctorTimeoutSeconds As Double = Math.Max(
                    0.1,
                    GetOptionalDoubleArgument(arguments, "DoctorTimeout", 20.0))
                Dim macroArguments As New JsonObject From {
                    {"FileName", GetRequiredStringArgument(arguments, "FileName")},
                    {"MacroName", GetRequiredStringArgument(arguments, "MacroName")}
                }
                If arguments IsNot Nothing AndAlso arguments("Arguments") IsNot Nothing Then
                    macroArguments("Arguments") = arguments("Arguments").DeepClone()
                End If
                Return WorkerToolText(
                    Await _worker.ExecuteCommandAsync(
                        "RunMacro",
                        macroArguments,
                        TimeSpan.FromSeconds(Math.Min(macroTimeoutSeconds, doctorTimeoutSeconds)),
                        GetOptionalBooleanArgument(
                            arguments,
                            "ConfirmKnownVbeDialogs",
                            False)).ConfigureAwait(False))
            Case "GetMacroResult"
                Return WorkerToolText(
                    Await _worker.ExecuteCommandAsync(
                        "GetMacroResult",
                        New JsonObject From {
                            {"RequestId", GetRequiredStringArgument(arguments, "RequestId")}
                        },
                        TimeSpan.FromSeconds(10)).ConfigureAwait(False))
            Case "CompileVbaProject"
                Return WorkerToolText(
                    Await _worker.ExecuteCommandAsync(
                        "CompileVbaProject",
                        New JsonObject From {
                            {"FileName", GetRequiredStringArgument(arguments, "FileName")}
                        },
                        TimeSpan.FromSeconds(
                            GetOptionalDoubleArgument(arguments, "DoctorTimeout", 15.0)),
                        GetOptionalBooleanArgument(
                            arguments,
                            "ConfirmKnownVbeDialogs",
                            False)).ConfigureAwait(False))
            Case "SyncToSource"
                Return WorkerToolText(
                    Await _worker.ExecuteCommandAsync(
                        "SyncToSource",
                        New JsonObject From {
                            {"FilePath", GetRequiredStringArgument(arguments, "FilePath")},
                            {"DestinationDirectory", GetRequiredStringArgument(arguments, "DestinationDirectory")},
                            {"CloseAfter", GetOptionalBooleanArgument(arguments, "CloseAfter", True)}
                        },
                        TimeSpan.FromSeconds(
                            GetOptionalDoubleArgument(arguments, "DoctorTimeout", 45.0))).ConfigureAwait(False))
            Case "SyncFromSource"
                Return WorkerToolText(
                    Await _worker.ExecuteCommandAsync(
                        "SyncFromSource",
                        New JsonObject From {
                            {"FilePath", GetRequiredStringArgument(arguments, "FilePath")},
                            {"SourceDirectory", GetRequiredStringArgument(arguments, "SourceDirectory")},
                            {"CloseAfter", GetOptionalBooleanArgument(arguments, "CloseAfter", True)}
                        },
                        TimeSpan.FromSeconds(
                            GetOptionalDoubleArgument(arguments, "DoctorTimeout", 45.0)),
                        GetOptionalBooleanArgument(
                            arguments,
                            "ConfirmKnownVbeDialogs",
                            True)).ConfigureAwait(False))
            Case "ApplyVbaSourceToWorkbook"
                Return WorkerToolText(
                    Await _worker.ExecuteCommandAsync(
                        "ApplyVbaSourceToWorkbook",
                        New JsonObject From {
                            {"FilePath", GetRequiredStringArgument(arguments, "FilePath")},
                            {"SourceDirectory", GetRequiredStringArgument(arguments, "SourceDirectory")},
                            {"CloseAfterApply", GetOptionalBooleanArgument(arguments, "CloseAfterApply", True)},
                            {"UseAsciiTempPath", GetOptionalBooleanArgument(arguments, "UseAsciiTempPath", False)}
                        },
                        TimeSpan.FromSeconds(
                            GetOptionalDoubleArgument(arguments, "DoctorTimeout", 45.0)),
                        GetOptionalBooleanArgument(
                            arguments,
                            "ConfirmKnownVbeDialogs",
                            True)).ConfigureAwait(False))
            Case "CreateWorkbookFromVbaSource"
                Return WorkerToolText(
                    Await _worker.ExecuteCommandAsync(
                        "CreateWorkbookFromVbaSource",
                        New JsonObject From {
                            {"FilePath", GetRequiredStringArgument(arguments, "FilePath")},
                            {"SourceDirectory", GetRequiredStringArgument(arguments, "SourceDirectory")},
                            {"UseAsciiTempPath", GetOptionalBooleanArgument(arguments, "UseAsciiTempPath", True)}
                        },
                        TimeSpan.FromSeconds(
                            GetOptionalDoubleArgument(arguments, "DoctorTimeout", 45.0)),
                        GetOptionalBooleanArgument(
                            arguments,
                            "ConfirmKnownVbeDialogs",
                            True)).ConfigureAwait(False))
            Case "GetRibbonXml"
                Return ToolText(
                    _ribbonXml.GetRibbonXml(
                        GetRequiredStringArgument(arguments, "FilePath")).ToJsonString(CompactJson),
                    isError:=False)
            Case "SetRibbonXml"
                Dim setRibbonPath As String = GetRequiredStringArgument(arguments, "FilePath")
                Dim setRibbonClosed As Boolean = Await CloseOwnedWorkbookIfRequestedAsync(
                    setRibbonPath,
                    GetOptionalBooleanArgument(arguments, "CloseIfOpen", False)).ConfigureAwait(False)
                Dim setRibbonResult As JsonObject = _ribbonXml.SetRibbonXml(
                    setRibbonPath,
                    GetRequiredStringArgument(arguments, "Xml", allowEmpty:=True),
                    GetOptionalStringArgument(arguments, "Entry", String.Empty),
                    GetOptionalStringArgument(arguments, "RepositoryPath", String.Empty))
                setRibbonResult("ClosedOwnedWorkbook") = setRibbonClosed
                Return ToolText(setRibbonResult.ToJsonString(CompactJson), isError:=False)
            Case "SyncRibbonToSource"
                Return ToolText(
                    _ribbonXml.SyncToSource(
                        GetRequiredStringArgument(arguments, "FilePath"),
                        GetRequiredStringArgument(arguments, "SourceDirectory")).ToJsonString(CompactJson),
                    isError:=False)
            Case "SyncRibbonFromSource"
                Dim syncRibbonPath As String = GetRequiredStringArgument(arguments, "FilePath")
                Dim syncRibbonClosed As Boolean = Await CloseOwnedWorkbookIfRequestedAsync(
                    syncRibbonPath,
                    GetOptionalBooleanArgument(arguments, "CloseIfOpen", False)).ConfigureAwait(False)
                Dim syncRibbonResult As JsonObject = _ribbonXml.SyncFromSource(
                    syncRibbonPath,
                    GetRequiredStringArgument(arguments, "SourceDirectory"),
                    GetOptionalStringArgument(arguments, "RepositoryPath", String.Empty))
                syncRibbonResult("ClosedOwnedWorkbook") = syncRibbonClosed
                Return ToolText(syncRibbonResult.ToJsonString(CompactJson), isError:=False)
            Case "CheckEncoding"
                Return ToolText(
                    VbaSourceEncoding.CheckDirectory(
                        GetRequiredStringArgument(arguments, "SourceDirectory")).ToJsonString(CompactJson),
                    isError:=False)
            Case "CheckVbaGitAttributes"
                Return ToolText(
                    VbaGitAttributes.Check(
                        GetRequiredStringArgument(arguments, "ProjectDirectory")).ToJsonString(CompactJson),
                    isError:=False)
            Case "EnsureVbaGitAttributes"
                Return ToolText(
                    VbaGitAttributes.Ensure(
                        GetRequiredStringArgument(arguments, "ProjectDirectory"),
                        GetOptionalBooleanArgument(
                            arguments,
                            "OverwriteManagedPatterns",
                            True)).ToJsonString(CompactJson),
                    isError:=False)
            Case "CreateWorkbookVersion"
                Return ToolText(
                    _workbookVersions.CreateVersion(
                        GetRequiredStringArgument(arguments, "WorkbookPath"),
                        GetRequiredStringArgument(arguments, "RepositoryPath")).ToJsonString(CompactJson),
                    isError:=False)
            Case "ListWorkbookVersions"
                Return ToolText(
                    _workbookVersions.ListVersions(
                        GetRequiredStringArgument(arguments, "RepositoryPath")).ToJsonString(CompactJson),
                    isError:=False)
            Case "RestoreWorkbookVersion"
                Return ToolText(
                    _workbookVersions.RestoreVersion(
                        GetRequiredStringArgument(arguments, "WorkbookPath"),
                        GetRequiredStringArgument(arguments, "VersionPath"),
                        GetRequiredStringArgument(arguments, "RepositoryPath")).ToJsonString(CompactJson),
                    isError:=False)
            Case Else
                Return ToolText($"Unknown tool: {name}", isError:=True)
        End Select
    End Function

    Private Async Function CloseOwnedWorkbookIfRequestedAsync(
        filePath As String,
        closeIfOpen As Boolean) As Task(Of Boolean)

        If Not closeIfOpen Then
            Return False
        End If

        Dim fullPath As String = Path.GetFullPath(filePath)
        Dim listResult As JsonObject = Await _worker.ExecuteCommandAsync(
            "ListOpenFiles",
            Nothing,
            TimeSpan.FromSeconds(15)).ConfigureAwait(False)
        Dim workbooks As JsonArray = TryCast(listResult("Excel"), JsonArray)
        If workbooks Is Nothing Then
            Return False
        End If

        For Each workbookNode As JsonNode In workbooks
            Dim workbook As JsonObject = TryCast(workbookNode, JsonObject)
            If workbook Is Nothing OrElse workbook("Path") Is Nothing OrElse workbook("Name") Is Nothing Then
                Continue For
            End If
            If String.Equals(
                Path.GetFullPath(workbook("Path").GetValue(Of String)()),
                fullPath,
                StringComparison.OrdinalIgnoreCase) Then

                Dim closeResult As JsonObject = Await _worker.ExecuteCommandAsync(
                    "CloseFile",
                    New JsonObject From {
                        {"FileName", workbook("Name").GetValue(Of String)()},
                        {"Save", True}
                    },
                    TimeSpan.FromSeconds(30)).ConfigureAwait(False)
                If closeResult("Success") Is Nothing OrElse
                    Not closeResult("Success").GetValue(Of Boolean)() Then
                    Throw New IOException("The owned workbook could not be closed before changing ribbon XML.")
                End If
                Return True
            End If
        Next

        Return False
    End Function

    Private Shared Function GetOptionalBooleanArgument(
        arguments As JsonObject,
        argumentName As String,
        defaultValue As Boolean) As Boolean

        If arguments Is Nothing OrElse arguments(argumentName) Is Nothing Then
            Return defaultValue
        End If
        Return arguments(argumentName).GetValue(Of Boolean)()
    End Function

    Private Shared Function GetOptionalStringArgument(
        arguments As JsonObject,
        argumentName As String,
        defaultValue As String) As String

        If arguments Is Nothing OrElse arguments(argumentName) Is Nothing Then
            Return defaultValue
        End If
        Return arguments(argumentName).GetValue(Of String)()
    End Function

    Private Shared Function GetOptionalDoubleArgument(
        arguments As JsonObject,
        argumentName As String,
        defaultValue As Double) As Double

        If arguments Is Nothing OrElse arguments(argumentName) Is Nothing Then
            Return defaultValue
        End If
        Dim value As Double = arguments(argumentName).GetValue(Of Double)()
        If value <= 0 Then
            Throw New ArgumentOutOfRangeException(argumentName, "The timeout must be greater than zero.")
        End If
        Return value
    End Function

    Private Shared Function GetOptionalIntegerArgument(
        arguments As JsonObject,
        argumentName As String,
        defaultValue As Integer) As Integer

        If arguments Is Nothing OrElse arguments(argumentName) Is Nothing Then
            Return defaultValue
        End If
        Return arguments(argumentName).GetValue(Of Integer)()
    End Function

    Private Shared Function GetRequiredStringArgument(
        arguments As JsonObject,
        argumentName As String,
        Optional allowEmpty As Boolean = False) As String
        If arguments Is Nothing OrElse arguments(argumentName) Is Nothing Then
            Throw New ArgumentException($"{argumentName} is required.", argumentName)
        End If

        Dim value As String = arguments(argumentName).GetValue(Of String)()
        If Not allowEmpty AndAlso String.IsNullOrWhiteSpace(value) Then
            Throw New ArgumentException($"{argumentName} is required.", argumentName)
        End If

        Return value
    End Function

    Private Shared Function GetRequiredArrayArgument(arguments As JsonObject, argumentName As String) As JsonArray
        If arguments Is Nothing OrElse arguments(argumentName) Is Nothing Then
            Throw New ArgumentException($"{argumentName} is required.", argumentName)
        End If
        Dim values As JsonArray = TryCast(arguments(argumentName), JsonArray)
        If values Is Nothing Then
            Throw New ArgumentException($"{argumentName} must be an array.", argumentName)
        End If
        Return values
    End Function

    Private Shared Function CreateServerStatus() As JsonObject
        Dim status As New JsonObject()
        status("status") = "ok"
        status("server_name") = ServerName
        status("version") = ServerVersion
        status("language") = "VB.NET"
        status("framework") = RuntimeInformation.FrameworkDescription
        status("os") = RuntimeInformation.OSDescription
        status("process_id") = Environment.ProcessId
        Return status
    End Function

    Private Shared Function ToolText(text As String, isError As Boolean) As JsonObject
        Dim contentItem As New JsonObject()
        contentItem("type") = "text"
        contentItem("text") = text

        Dim content As New JsonArray()
        content.Add(contentItem)

        Dim result As New JsonObject()
        result("content") = content
        If isError Then
            result("isError") = True
        End If
        Return result
    End Function

    Private Shared Function WorkerToolText(response As JsonObject) As JsonObject
        Dim success As Boolean = response("Success") IsNot Nothing AndAlso
            response("Success").GetValue(Of Boolean)()
        Return ToolText(response.ToJsonString(CompactJson), isError:=Not success)
    End Function

    Private Shared Function CreateResult(id As JsonNode, resultNode As JsonNode) As JsonObject
        Dim response As New JsonObject()
        response("jsonrpc") = "2.0"
        response("id") = CloneNode(id)
        response("result") = resultNode
        Return response
    End Function

    Private Shared Function CreateError(id As JsonNode, code As Integer, message As String) As JsonObject
        Dim errorNode As New JsonObject()
        errorNode("code") = code
        errorNode("message") = message

        Dim response As New JsonObject()
        response("jsonrpc") = "2.0"
        response("id") = CloneNode(id)
        response("error") = errorNode
        Return response
    End Function

    Private Shared Function CloneNode(node As JsonNode) As JsonNode
        Return If(node Is Nothing, Nothing, node.DeepClone())
    End Function

End Class
