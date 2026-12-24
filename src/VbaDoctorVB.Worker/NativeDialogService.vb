Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Runtime.InteropServices
Imports System.Text
Imports System.Text.Json.Nodes

Public NotInheritable Class NativeDialogService
    Private Const ButtonClickMessage As Integer = &HF5
    Private Const GetTextMessage As Integer = &HD
    Private Const GetTextLengthMessage As Integer = &HE
    Private Const AbortIfHung As UInteger = &H2UI
    Private Const MessageTimeoutMilliseconds As UInteger = 500UI

    Private Sub New()
    End Sub

    Public Shared Function FindDialogsByProcessIds(processIds As IEnumerable(Of Integer)) As JsonArray
        Dim allowed As New HashSet(Of UInteger)()
        For Each processId As Integer In processIds
            If processId > 0 Then
                allowed.Add(CUInt(processId))
            End If
        Next

        Dim dialogs As New JsonArray()
        If allowed.Count = 0 Then
            Return dialogs
        End If

        EnumWindows(
            Function(windowHandle As IntPtr, parameter As IntPtr) As Boolean
                Dim processId As UInteger
                GetWindowThreadProcessId(windowHandle, processId)
                If IsWindowVisible(windowHandle) AndAlso
                    String.Equals(GetWindowClassName(windowHandle), "#32770", StringComparison.Ordinal) AndAlso
                    allowed.Contains(processId) Then

                    dialogs.Add(AnalyzeDialog(windowHandle, processId))
                End If
                Return True
            End Function,
            IntPtr.Zero)
        Return dialogs
    End Function

    Public Shared Function IsKnownVbeResetDialog(dialogHandle As IntPtr) As Boolean
        If Not String.Equals(
            GetWindowText(dialogHandle),
            "Microsoft Visual Basic for Applications",
            StringComparison.Ordinal) Then

            Return False
        End If

        Dim hasResetMessage As Boolean
        Dim hasOkButton As Boolean
        EnumChildWindows(
            dialogHandle,
            Function(childHandle As IntPtr, parameter As IntPtr) As Boolean
                Dim className As String = GetWindowClassName(childHandle)
                Dim text As String = GetWindowText(childHandle)
                hasResetMessage = hasResetMessage OrElse
                    (className = "Static" AndAlso text.Contains("プロジェクトがリセットされます", StringComparison.Ordinal))
                hasOkButton = hasOkButton OrElse (className = "Button" AndAlso text = "OK")
                Return True
            End Function,
            IntPtr.Zero)
        Return hasResetMessage AndAlso hasOkButton
    End Function

    Public Shared Function ClickKnownVbeResetDialogs(processIds As IEnumerable(Of Integer)) As Integer
        Dim clicked As Integer
        For Each dialogNode As JsonNode In FindDialogsByProcessIds(processIds)
            Dim dialogObject As JsonObject = DirectCast(dialogNode, JsonObject)
            Dim dialogHandle As New IntPtr(dialogObject("Hwnd").GetValue(Of Long)())
            If IsKnownVbeResetDialog(dialogHandle) Then
                ClickOkButton(dialogHandle)
                clicked += 1
            End If
        Next
        Return clicked
    End Function

    Public Shared Function DismissDialog(
        dialogHwnd As IntPtr,
        buttonText As String,
        inputText As String,
        processIds As IEnumerable(Of Integer)) As JsonObject

        Dim allowed As New HashSet(Of UInteger)()
        For Each processId As Integer In processIds
            If processId > 0 Then
                allowed.Add(CUInt(processId))
            End If
        Next

        If dialogHwnd = IntPtr.Zero OrElse Not IsWindowVisible(dialogHwnd) Then
            Return CreateDismissError("DialogNotVisible", "The dialog handle is not visible.")
        End If
        If Not String.Equals(GetWindowClassName(dialogHwnd), "#32770", StringComparison.Ordinal) Then
            Return CreateDismissError("InvalidDialogType", "The handle is not a visible dialog window.")
        End If

        Dim dialogProcessId As UInteger
        GetWindowThreadProcessId(dialogHwnd, dialogProcessId)
        If Not allowed.Contains(dialogProcessId) Then
            Return CreateDismissError("DialogNotOwned", "The dialog does not belong to an Excel process owned by VbaDoctorVB.")
        End If

        Dim editHandle As IntPtr = IntPtr.Zero
        Dim buttonHandle As IntPtr = IntPtr.Zero
        EnumChildWindows(
            dialogHwnd,
            Function(childHandle As IntPtr, parameter As IntPtr) As Boolean
                Dim className As String = GetWindowClassName(childHandle)
                Dim text As String = GetWindowText(childHandle)
                If editHandle = IntPtr.Zero AndAlso className = "Edit" Then
                    editHandle = childHandle
                End If
                If buttonHandle = IntPtr.Zero AndAlso className = "Button" AndAlso text = buttonText Then
                    buttonHandle = childHandle
                End If
                Return editHandle = IntPtr.Zero OrElse buttonHandle = IntPtr.Zero
            End Function,
            IntPtr.Zero)

        If buttonHandle = IntPtr.Zero Then
            Return CreateDismissError("ButtonNotFound", $"Button was not found: {buttonText}")
        End If

        Dim textEntered As Boolean = False
        If inputText IsNot Nothing Then
            If editHandle = IntPtr.Zero Then
                Return CreateDismissError("EditNotFound", "InputText was specified but the dialog has no Edit control.")
            End If

            Dim result As IntPtr
            If SendMessageTimeout(
                editHandle,
                &HC,
                IntPtr.Zero,
                inputText,
                AbortIfHung,
                MessageTimeoutMilliseconds,
                result) = IntPtr.Zero Then

                Return CreateDismissError("SetTextFailed", "The dialog input text could not be set.")
            End If
            textEntered = True
        End If

        If Not PostMessage(buttonHandle, ButtonClickMessage, IntPtr.Zero, IntPtr.Zero) Then
            Return CreateDismissError("ButtonClickFailed", "The specified dialog button could not be clicked.")
        End If

        Return New JsonObject From {
            {"Success", True},
            {"Status", "Dismissed"},
            {"Hwnd", dialogHwnd.ToInt64()},
            {"ButtonClicked", buttonText},
            {"TextEntered", textEntered}
        }
    End Function

    Private Shared Function CreateDismissError(status As String, message As String) As JsonObject
        Return New JsonObject From {
            {"Success", False},
            {"Status", status},
            {"Message", message}
        }
    End Function

    Private Shared Function AnalyzeDialog(dialogHandle As IntPtr, processId As UInteger) As JsonObject
        Dim messages As New List(Of String)()
        Dim buttons As New JsonArray()
        Dim editFields As New JsonArray()
        EnumChildWindows(
            dialogHandle,
            Function(childHandle As IntPtr, parameter As IntPtr) As Boolean
                Dim className As String = GetWindowClassName(childHandle)
                Dim text As String = GetWindowText(childHandle)
                If className = "Static" AndAlso text.Length > 0 Then
                    messages.Add(text)
                ElseIf className = "Button" Then
                    buttons.Add(New JsonObject From {
                        {"Hwnd", childHandle.ToInt64()},
                        {"Text", text}
                    })
                ElseIf className = "Edit" Then
                    editFields.Add(New JsonObject From {
                        {"Hwnd", childHandle.ToInt64()},
                        {"Text", text}
                    })
                End If
                Return True
            End Function,
            IntPtr.Zero)

        Return New JsonObject From {
            {"Hwnd", dialogHandle.ToInt64()},
            {"ProcessId", CInt(processId)},
            {"Title", GetWindowText(dialogHandle)},
            {"Message", String.Join(Environment.NewLine, messages)},
            {"Buttons", buttons},
            {"EditFields", editFields},
            {"DialogType", If(editFields.Count > 0, "InputBox", If(buttons.Count > 0, "MessageBox", "Unknown"))}
        }
    End Function

    Private Shared Sub ClickOkButton(dialogHandle As IntPtr)
        EnumChildWindows(
            dialogHandle,
            Function(childHandle As IntPtr, parameter As IntPtr) As Boolean
                If GetWindowClassName(childHandle) = "Button" AndAlso GetWindowText(childHandle) = "OK" Then
                    PostMessage(childHandle, ButtonClickMessage, IntPtr.Zero, IntPtr.Zero)
                    Return False
                End If
                Return True
            End Function,
            IntPtr.Zero)
    End Sub

    Private Shared Function GetWindowClassName(windowHandle As IntPtr) As String
        Dim value As New StringBuilder(256)
        GetClassName(windowHandle, value, value.Capacity)
        Return value.ToString()
    End Function

    Private Shared Function GetWindowText(windowHandle As IntPtr) As String
        Dim result As IntPtr
        If SendMessageTimeout(
            windowHandle,
            GetTextLengthMessage,
            IntPtr.Zero,
            IntPtr.Zero,
            AbortIfHung,
            MessageTimeoutMilliseconds,
            result) = IntPtr.Zero Then

            Return String.Empty
        End If

        Dim length As Integer = result.ToInt32()
        If length = 0 Then
            Return String.Empty
        End If

        Dim value As New StringBuilder(length + 1)
        If SendMessageTimeout(
            windowHandle,
            GetTextMessage,
            value.Capacity,
            value,
            AbortIfHung,
            MessageTimeoutMilliseconds,
            result) = IntPtr.Zero Then

            Return String.Empty
        End If
        Return value.ToString()
    End Function

    Private Delegate Function EnumWindowsCallback(windowHandle As IntPtr, parameter As IntPtr) As Boolean

    <DllImport("user32.dll")>
    Private Shared Function EnumWindows(callback As EnumWindowsCallback, parameter As IntPtr) As Boolean
    End Function

    <DllImport("user32.dll")>
    Private Shared Function EnumChildWindows(
        parentHandle As IntPtr,
        callback As EnumWindowsCallback,
        parameter As IntPtr) As Boolean
    End Function

    <DllImport("user32.dll")>
    Private Shared Function IsWindowVisible(windowHandle As IntPtr) As Boolean
    End Function

    <DllImport("user32.dll", EntryPoint:="GetClassNameW", CharSet:=CharSet.Unicode)>
    Private Shared Function GetClassName(
        windowHandle As IntPtr,
        className As StringBuilder,
        maximumCount As Integer) As Integer
    End Function

    <DllImport("user32.dll")>
    Private Shared Function GetWindowThreadProcessId(
        windowHandle As IntPtr,
        ByRef processId As UInteger) As UInteger
    End Function

    <DllImport("user32.dll", EntryPoint:="SendMessageTimeoutW", CharSet:=CharSet.Unicode, SetLastError:=True)>
    Private Shared Function SendMessageTimeout(
        windowHandle As IntPtr,
        message As Integer,
        wordParameter As IntPtr,
        longParameter As IntPtr,
        flags As UInteger,
        timeout As UInteger,
        ByRef result As IntPtr) As IntPtr
    End Function

    <DllImport("user32.dll", EntryPoint:="SendMessageTimeoutW", CharSet:=CharSet.Unicode, SetLastError:=True)>
    Private Shared Function SendMessageTimeout(
        windowHandle As IntPtr,
        message As Integer,
        wordParameter As Integer,
        longParameter As StringBuilder,
        flags As UInteger,
        timeout As UInteger,
        ByRef result As IntPtr) As IntPtr
    End Function

    <DllImport("user32.dll", EntryPoint:="SendMessageTimeoutW", CharSet:=CharSet.Unicode, SetLastError:=True)>
    Private Shared Function SendMessageTimeout(
        windowHandle As IntPtr,
        message As Integer,
        wordParameter As IntPtr,
        <MarshalAs(UnmanagedType.LPWStr)> longParameter As String,
        flags As UInteger,
        timeout As UInteger,
        ByRef result As IntPtr) As IntPtr
    End Function

    <DllImport("user32.dll")>
    Private Shared Function PostMessage(
        windowHandle As IntPtr,
        message As Integer,
        wordParameter As IntPtr,
        longParameter As IntPtr) As Boolean
    End Function
End Class
