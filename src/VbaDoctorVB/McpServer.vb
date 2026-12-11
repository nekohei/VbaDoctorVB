Imports System
Imports System.IO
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

    Public Sub New(input As TextReader, output As TextWriter)
        _input = input
        _output = output
    End Sub

    Public Async Function RunAsync() As Task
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
                    response = HandleRequest(request)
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
    End Function

    Private Shared Function HandleRequest(request As JsonObject) As JsonObject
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
                Return CreateResult(id, CallTool(request))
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

        Dim result As New JsonObject()
        result("tools") = tools
        Return result
    End Function

    Private Shared Function CallTool(request As JsonObject) As JsonObject
        Dim parameters As JsonObject = TryCast(request("params"), JsonObject)
        Dim name As String = String.Empty
        If parameters IsNot Nothing AndAlso parameters("name") IsNot Nothing Then
            name = parameters("name").GetValue(Of String)()
        End If

        Select Case name
            Case "ServerStatus"
                Return ToolText(CreateServerStatus().ToJsonString(CompactJson), isError:=False)
            Case Else
                Return ToolText($"Unknown tool: {name}", isError:=True)
        End Select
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
