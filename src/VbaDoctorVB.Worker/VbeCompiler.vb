Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Runtime.InteropServices
Imports System.Text.Json.Nodes
Imports System.Threading
Imports System.Windows.Automation

Public NotInheritable Class VbeCompiler
    Private Shared ReadOnly DebugMenuFragments As String() = {"Debug", "デバッグ"}
    Private Shared ReadOnly CompileMenuFragments As String() = {"Compile VBAProject", "VBAProject のコンパイル"}
    Private Shared ReadOnly VbeWindowFragments As String() = {"Microsoft Visual Basic", "Visual Basic"}

    Private ReadOnly _logs As JsonArray
    Private ReadOnly _dialogDetectionMilliseconds As Integer

    Public Sub New(logs As JsonArray, Optional dialogDetectionMilliseconds As Integer = 3000)
        _logs = logs
        _dialogDetectionMilliseconds = Math.Max(500, dialogDetectionMilliseconds)
    End Sub

    Public Function Compile(appWindowHandle As IntPtr, processIds As IReadOnlyList(Of Integer)) As JsonObject
        Log("Starting UI Automation compile.")
        Try
            Dim uiResult As JsonObject = TryCompileWithUiAutomation(appWindowHandle, processIds)
            If uiResult("Success").GetValue(Of Boolean)() OrElse
                uiResult("DialogDetected").GetValue(Of Boolean)() Then

                Return uiResult
            End If

            Log("UI Automation was unavailable; using the SendKeys fallback.")
            Return CompileWithSendKeys(appWindowHandle, processIds)
        Catch ex As Exception
            Log($"Compile failed: {ex.Message}")
            Return CreateResult(
                False,
                "Unknown",
                False,
                False,
                $"Compile failed: {ex.Message}",
                New JsonArray(),
                ex.Message)
        End Try
    End Function

    Private Function TryCompileWithUiAutomation(
        appWindowHandle As IntPtr,
        processIds As IReadOnlyList(Of Integer)) As JsonObject

        Dim processId As Integer = GetProcessId(appWindowHandle)
        Dim vbeWindow As AutomationElement = FindVbeWindow(processId)
        If vbeWindow Is Nothing Then
            Return CreateResult(False, "UIAutomation", False, False, String.Empty, New JsonArray(), "VBE window not found")
        End If

        Try
            Dim windowPatternObject As Object = Nothing
            If vbeWindow.TryGetCurrentPattern(WindowPattern.Pattern, windowPatternObject) Then
                DirectCast(windowPatternObject, WindowPattern).SetWindowVisualState(WindowVisualState.Normal)
            End If
            vbeWindow.SetFocus()
            SetForegroundWindow(New IntPtr(vbeWindow.Current.NativeWindowHandle))
        Catch ex As ElementNotAvailableException
            Return CreateResult(False, "UIAutomation", False, False, String.Empty, New JsonArray(), ex.Message)
        End Try

        Dim debugMenu As AutomationElement = FindByNameFragments(
            vbeWindow,
            TreeScope.Descendants,
            DebugMenuFragments,
            0,
            ControlType.MenuItem)
        If debugMenu Is Nothing Then
            Return CreateResult(False, "UIAutomation", False, False, String.Empty, New JsonArray(), "Debug menu not found")
        End If

        OpenMenu(debugMenu)
        Thread.Sleep(300)
        Dim compileMenu As AutomationElement = FindByNameFragments(
            debugMenu,
            TreeScope.Descendants,
            CompileMenuFragments,
            0,
            ControlType.MenuItem)
        If compileMenu Is Nothing Then
            compileMenu = FindByNameFragments(
                AutomationElement.RootElement,
                TreeScope.Descendants,
                CompileMenuFragments,
                processId,
                ControlType.MenuItem)
        End If
        If compileMenu Is Nothing Then
            Return CreateResult(False, "UIAutomation", False, False, String.Empty, New JsonArray(), "Compile menu item not found")
        End If

        If Not compileMenu.Current.IsEnabled Then
            Log("Compile menu item is disabled; the VBA project is already compiled.")
            Return CreateAlreadyCompiledResult()
        End If

        Dim invokePatternObject As Object = Nothing
        If Not compileMenu.TryGetCurrentPattern(InvokePattern.Pattern, invokePatternObject) Then
            Return CreateResult(False, "UIAutomation", False, False, String.Empty, New JsonArray(), "Compile menu item cannot be invoked")
        End If
        Try
            DirectCast(invokePatternObject, InvokePattern).Invoke()
        Catch ex As ElementNotEnabledException
            Log("Compile menu item became disabled before invocation; the VBA project is already compiled.")
            Return CreateAlreadyCompiledResult()
        Catch ex As COMException
            If Not compileMenu.Current.IsEnabled Then
                Log("Compile invocation reported a COM error after the menu became disabled; the VBA project is already compiled.")
                Return CreateAlreadyCompiledResult()
            End If
            Throw
        End Try
        Log("Compile menu item was invoked with UI Automation.")
        Thread.Sleep(_dialogDetectionMilliseconds)

        Dim dialogs As JsonArray = NativeDialogService.FindDialogsByProcessIds(processIds)
        Dim hasDialogs As Boolean = dialogs.Count > 0
        Return CreateResult(
            Not hasDialogs,
            "UIAutomation",
            hasDialogs,
            False,
            If(hasDialogs, "A dialog was detected after compile.", "Compile completed without a detected dialog."),
            dialogs,
            Nothing)
    End Function

    Private Function CompileWithSendKeys(
        appWindowHandle As IntPtr,
        processIds As IReadOnlyList(Of Integer)) As JsonObject

        SetForegroundWindow(appWindowHandle)
        System.Windows.Forms.SendKeys.SendWait("%d")
        Thread.Sleep(300)
        System.Windows.Forms.SendKeys.SendWait("l")
        Thread.Sleep(1500)
        Dim dialogs As JsonArray = NativeDialogService.FindDialogsByProcessIds(processIds)
        Dim hasDialogs As Boolean = dialogs.Count > 0
        Return CreateResult(
            Not hasDialogs,
            "SendKeys",
            hasDialogs,
            True,
            If(hasDialogs, "A dialog was detected after compile.", "Compile completed with the SendKeys fallback."),
            dialogs,
            Nothing)
    End Function

    Private Shared Sub OpenMenu(menuItem As AutomationElement)
        Dim patternObject As Object = Nothing
        If menuItem.TryGetCurrentPattern(InvokePattern.Pattern, patternObject) Then
            DirectCast(patternObject, InvokePattern).Invoke()
        ElseIf menuItem.TryGetCurrentPattern(ExpandCollapsePattern.Pattern, patternObject) Then
            Dim expandPattern As ExpandCollapsePattern = DirectCast(patternObject, ExpandCollapsePattern)
            If expandPattern.Current.ExpandCollapseState = ExpandCollapseState.Collapsed Then
                expandPattern.Expand()
            End If
        End If
    End Sub

    Private Shared Function FindVbeWindow(processId As Integer) As AutomationElement
        Return FindByNameFragments(
            AutomationElement.RootElement,
            TreeScope.Children,
            VbeWindowFragments,
            processId,
            Nothing)
    End Function

    Private Shared Function FindByNameFragments(
        root As AutomationElement,
        scope As TreeScope,
        fragments As IReadOnlyList(Of String),
        processId As Integer,
        controlType As ControlType) As AutomationElement

        Dim elements As AutomationElementCollection = root.FindAll(scope, Condition.TrueCondition)
        For Each element As AutomationElement In elements
            If processId <> 0 AndAlso element.Current.ProcessId <> processId Then
                Continue For
            End If
            If controlType IsNot Nothing AndAlso Not element.Current.ControlType.Equals(controlType) Then
                Continue For
            End If
            Dim name As String = If(element.Current.Name, String.Empty)
            For Each fragment As String In fragments
                If name.Contains(fragment, StringComparison.OrdinalIgnoreCase) Then
                    Return element
                End If
            Next
        Next
        Return Nothing
    End Function

    Private Shared Function CreateResult(
        success As Boolean,
        methodName As String,
        dialogDetected As Boolean,
        fallbackUsed As Boolean,
        message As String,
        dialogs As JsonArray,
        reason As String) As JsonObject

        Return New JsonObject From {
            {"Success", success},
            {"Method", methodName},
            {"DialogDetected", dialogDetected},
            {"FallbackUsed", fallbackUsed},
            {"Message", message},
            {"Dialogs", dialogs},
            {"Reason", reason}
        }
    End Function

    Private Shared Function CreateAlreadyCompiledResult() As JsonObject
        Return CreateResult(
            True,
            "UIAutomation",
            False,
            False,
            "The VBA project is already compiled; no compilation was required.",
            New JsonArray(),
            "AlreadyCompiled")
    End Function

    Private Sub Log(message As String)
        _logs.Add($"[VbeCompiler] {message}")
    End Sub

    Private Shared Function GetProcessId(windowHandle As IntPtr) As Integer
        Dim processId As UInteger
        GetWindowThreadProcessId(windowHandle, processId)
        Return CInt(processId)
    End Function

    <DllImport("user32.dll")>
    Private Shared Function GetWindowThreadProcessId(
        windowHandle As IntPtr,
        ByRef processId As UInteger) As UInteger
    End Function

    <DllImport("user32.dll")>
    Private Shared Function SetForegroundWindow(windowHandle As IntPtr) As Boolean
    End Function
End Class
