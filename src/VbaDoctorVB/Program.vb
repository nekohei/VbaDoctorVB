Imports System
Imports System.Text
Imports System.Threading.Tasks

Module Program
    Public Sub Main(args As String())
        Console.InputEncoding = New UTF8Encoding(encoderShouldEmitUTF8Identifier:=False)
        Console.OutputEncoding = New UTF8Encoding(encoderShouldEmitUTF8Identifier:=False)

        Dim server As New McpServer(Console.In, Console.Out)
        server.RunAsync().GetAwaiter().GetResult()
    End Sub
End Module
