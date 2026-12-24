Option Strict Off

Imports System
Imports System.Collections.Generic
Imports System.Diagnostics
Imports System.IO
Imports System.Reflection
Imports System.Runtime.InteropServices
Imports System.Security.Cryptography
Imports System.Text.Json
Imports System.Text.Json.Nodes
Imports System.Threading
Imports System.Drawing
Imports System.Drawing.Imaging

Public NotInheritable Class ExcelComService
    Implements IDisposable

    Private Const MaximumRangeCellCount As Integer = 10000
    Private Const MaximumRetainedMacroResults As Integer = 100

    Private NotInheritable Class WorkbookEntry
        Public Property WorkbookId As String
        Public Property Workbook As Object
        Public Property FullPath As String
    End Class

    Private NotInheritable Class MacroResultEntry
        Public Property RequestId As String
        Public Property Status As String = "Running"
        Public Property Result As String
        Public Property [Error] As String
    End Class

    Private NotInheritable Class FileSnapshot
        Public Property Length As Long
        Public Property LastWriteTimeUtc As DateTime
        Public Property Sha256 As String
    End Class

    <DllImport("user32.dll", SetLastError:=True)>
    Private Shared Function GetWindowThreadProcessId(
        windowHandle As IntPtr,
        ByRef processId As UInteger) As UInteger
    End Function

    <DllImport("user32.dll", SetLastError:=True)>
    Private Shared Function GetWindowRect(windowHandle As IntPtr, ByRef rect As RECT) As Boolean
    End Function

    <DllImport("user32.dll")>
    Private Shared Function IsWindowVisible(windowHandle As IntPtr) As Boolean
    End Function

    <DllImport("user32.dll")>
    Private Shared Function IsIconic(windowHandle As IntPtr) As Boolean
    End Function

    <DllImport("user32.dll", SetLastError:=True)>
    Private Shared Function PrintWindow(
        windowHandle As IntPtr,
        deviceContextHandle As IntPtr,
        flags As UInteger) As Boolean
    End Function

    <StructLayout(LayoutKind.Sequential)>
    Private Structure RECT
        Public Left As Integer
        Public Top As Integer
        Public Right As Integer
        Public Bottom As Integer
    End Structure

    Private ReadOnly _workbooks As New Dictionary(Of String, WorkbookEntry)(StringComparer.Ordinal)
    Private ReadOnly _macroResults As New Dictionary(Of String, MacroResultEntry)(StringComparer.Ordinal)
    Private ReadOnly _macroResultOrder As New Queue(Of String)()
    Private ReadOnly _macroResultsLock As New Object()
    Private ReadOnly _ownedProcessObserver As Action(Of String, Integer)
    Private _excelApplication As Object
    Private _ownedExcelPid As Integer?

    Public Sub New(Optional ownedProcessObserver As Action(Of String, Integer) = Nothing)
        _ownedProcessObserver = ownedProcessObserver
    End Sub

    Public Function OpenWorkbook(filePath As String, enableMacros As Boolean) As JsonObject
        If String.IsNullOrWhiteSpace(filePath) Then
            Throw New ArgumentException("FilePath is required.", NameOf(filePath))
        End If

        Dim resolvedPath As String = Path.GetFullPath(filePath)
        If Not File.Exists(resolvedPath) Then
            Throw New FileNotFoundException($"Workbook was not found: {resolvedPath}", resolvedPath)
        End If

        For Each existingEntry As WorkbookEntry In _workbooks.Values
            If String.Equals(existingEntry.FullPath, resolvedPath, StringComparison.OrdinalIgnoreCase) Then
                Return CreateWorkbookResult(existingEntry, "AlreadyOpen")
            End If

            If String.Equals(
                CStr(existingEntry.Workbook.Name),
                Path.GetFileName(resolvedPath),
                StringComparison.OrdinalIgnoreCase) Then

                Throw New InvalidOperationException(
                    $"A workbook with the same name is already open from another path: {existingEntry.FullPath}")
            End If
        Next

        EnsureExcelApplication()

        Dim workbook As Object = Nothing
        Dim workbooksCollection As Object = Nothing
        Dim originalSecurity As Object = _excelApplication.AutomationSecurity
        Try
            ' msoAutomationSecurityLow = 1, msoAutomationSecurityForceDisable = 3.
            ' Always set the requested mode explicitly; leaving Excel's current mode in
            ' place does not guarantee that EnableMacros=False is actually safe.
            _excelApplication.AutomationSecurity = If(enableMacros, 1, 3)
            workbooksCollection = _excelApplication.Workbooks
            workbook = workbooksCollection.Open(resolvedPath, UpdateLinks:=0)

            Dim workbookId As String = Guid.NewGuid().ToString("N")
            Dim entry As New WorkbookEntry With {
                .WorkbookId = workbookId,
                .Workbook = workbook,
                .FullPath = resolvedPath
            }
            _workbooks.Add(workbookId, entry)
            workbook = Nothing

            Return CreateWorkbookResult(entry, "Opened")
        Catch
            ReleaseComObject(workbook)
            If _workbooks.Count = 0 Then
                ShutdownExcelApplication()
            End If
            Throw
        Finally
            If _excelApplication IsNot Nothing Then
                _excelApplication.AutomationSecurity = originalSecurity
            End If
            ReleaseComObject(workbooksCollection)
        End Try
    End Function

    Public Function ListOpenFiles() As JsonObject
        Dim files As New JsonArray()
        For Each entry As WorkbookEntry In _workbooks.Values
            files.Add(CreateWorkbookInfo(entry))
        Next

        Return New JsonObject From {
            {"Success", True},
            {"Message", $"{files.Count} workbook(s) are open."},
            {"Excel", files},
            {"Access", New JsonArray()}
        }
    End Function

    Public Function CloseFile(fileName As String, save As Boolean) As JsonObject
        If String.IsNullOrWhiteSpace(fileName) Then
            Throw New ArgumentException("FileName is required.", NameOf(fileName))
        End If

        Dim entry As WorkbookEntry = Nothing
        Dim workbookId As String = Nothing
        For Each item As KeyValuePair(Of String, WorkbookEntry) In _workbooks
            If String.Equals(CStr(item.Value.Workbook.Name), fileName, StringComparison.Ordinal) Then
                workbookId = item.Key
                entry = item.Value
                Exit For
            End If
        Next
        If entry Is Nothing Then
            Throw New KeyNotFoundException($"Workbook was not found: {fileName}")
        End If

        Dim workbookName As String = CStr(entry.Workbook.Name)
        entry.Workbook.Close(SaveChanges:=save)
        ReleaseComObject(entry.Workbook)
        entry.Workbook = Nothing
        _workbooks.Remove(workbookId)

        If _workbooks.Count = 0 Then
            ShutdownExcelApplication()
        End If

        Return New JsonObject From {
            {"Success", True},
            {"Message", "Workbook was closed."},
            {"Name", workbookName},
            {"Saved", save},
            {"Status", "Closed"}
        }
    End Function

    Public Function GetOfficeProcessIds() As JsonArray
        Dim processIds As New JsonArray()
        If _ownedExcelPid.HasValue Then
            processIds.Add(_ownedExcelPid.Value)
        End If
        Return processIds
    End Function

    Public Function GetProcessStatus() As JsonObject
        Dim processItems As New JsonArray()
        If _ownedExcelPid.HasValue Then
            Dim processItem As New JsonObject From {
                {"ProcessId", _ownedExcelPid.Value}
            }
            Try
                Using excelProcess As Process = Process.GetProcessById(_ownedExcelPid.Value)
                    processItem("Exists") = Not excelProcess.HasExited
                    processItem("Responding") = Not excelProcess.HasExited AndAlso excelProcess.Responding
                    processItem("MainWindowHandle") = excelProcess.MainWindowHandle.ToInt64()
                End Using
            Catch ex As ArgumentException
                processItem("Exists") = False
                processItem("Responding") = False
                processItem("MainWindowHandle") = 0
            End Try
            processItems.Add(processItem)
        End If

        Return New JsonObject From {
            {"OwnedExcelProcessIds", GetOfficeProcessIds()},
            {"Processes", processItems},
            {"OpenWorkbooks", CreateOpenWorkbookArray()}
        }
    End Function

    Public Function Screenshot(savePath As String) As JsonObject
        If String.IsNullOrWhiteSpace(savePath) Then
            Throw New ArgumentException("SavePath is required.", NameOf(savePath))
        End If
        If Not _ownedExcelPid.HasValue Then
            Return New JsonObject From {
                {"Success", False},
                {"Status", "ExcelNotRunning"},
                {"Message", "VbaDoctorVB does not own a running Excel process."}
            }
        End If

        Dim resolvedPath As String = Path.GetFullPath(savePath)
        Dim directoryPath As String = Path.GetDirectoryName(resolvedPath)
        If String.IsNullOrWhiteSpace(directoryPath) Then
            Throw New ArgumentException("SavePath must include a directory.", NameOf(savePath))
        End If

        Dim windowHandle As IntPtr = IntPtr.Zero
        Try
            Using excelProcess As Process = Process.GetProcessById(_ownedExcelPid.Value)
                windowHandle = excelProcess.MainWindowHandle
            End Using
        Catch ex As ArgumentException
            Return New JsonObject From {
                {"Success", False},
                {"Status", "ExcelNotRunning"},
                {"Message", "The owned Excel process is no longer running."}
            }
        End Try

        If windowHandle = IntPtr.Zero Then
            Return New JsonObject From {
                {"Success", False},
                {"Status", "WindowNotFound"},
                {"Message", "The owned Excel process has no main window handle."}
            }
        End If

        Dim windowProcessId As UInteger
        GetWindowThreadProcessId(windowHandle, windowProcessId)
        If windowProcessId <> CUInt(_ownedExcelPid.Value) Then
            Return New JsonObject From {
                {"Success", False},
                {"Status", "WindowNotOwned"},
                {"Message", "The main window handle does not belong to the owned Excel process."}
            }
        End If
        If Not IsWindowVisible(windowHandle) Then
            Return New JsonObject From {
                {"Success", False},
                {"Status", "WindowNotVisible"},
                {"Message", "The owned Excel window is not visible."}
            }
        End If
        If IsIconic(windowHandle) Then
            Return New JsonObject From {
                {"Success", False},
                {"Status", "WindowMinimized"},
                {"Message", "The owned Excel window is minimized."}
            }
        End If

        Dim rect As RECT
        If Not GetWindowRect(windowHandle, rect) Then
            Return New JsonObject From {
                {"Success", False},
                {"Status", "WindowBoundsUnavailable"},
                {"Message", "Excel window bounds could not be retrieved."}
            }
        End If
        Dim width As Integer = rect.Right - rect.Left
        Dim height As Integer = rect.Bottom - rect.Top
        If width <= 0 OrElse height <= 0 Then
            Return New JsonObject From {
                {"Success", False},
                {"Status", "InvalidWindowBounds"},
                {"Message", "Excel window has invalid bounds."}
            }
        End If

        Dim resolvedWindow As New Rectangle(rect.Left, rect.Top, width, height)
        Dim monitorIntersections As New List(Of Rectangle)()
        Dim coveredArea As Long
        Dim screens() As System.Windows.Forms.Screen = System.Windows.Forms.Screen.AllScreens
        Dim seenMonitorBounds As New HashSet(Of Rectangle)()
        For Each monitor As System.Windows.Forms.Screen In screens
            If Not seenMonitorBounds.Add(monitor.Bounds) Then
                Continue For
            End If
            Dim overlap As Rectangle = Rectangle.Intersect(resolvedWindow, monitor.Bounds)
            If overlap.Width > 0 AndAlso overlap.Height > 0 Then
                monitorIntersections.Add(overlap)
                coveredArea += CLng(overlap.Width) * overlap.Height
            End If
        Next

        Dim totalArea As Long = CLng(width) * height
        If monitorIntersections.Count = 0 Then
            Return New JsonObject From {
                {"Success", False},
                {"Status", "WindowOutsideDisplays"},
                {"Message", "The Excel window does not intersect any connected display."}
            }
        End If

        Dim captureMethod As String = "PrintWindow"
        Using bitmap As New Bitmap(width, height, PixelFormat.Format32bppArgb)
            Using graphics As Graphics = Graphics.FromImage(bitmap)
                Dim deviceContext As IntPtr = graphics.GetHdc()
                Dim printed As Boolean
                Try
                    printed = PrintWindow(windowHandle, deviceContext, 3UI)
                Finally
                    graphics.ReleaseHdc(deviceContext)
                End Try

                If Not printed Then
                    If coveredArea <> totalArea Then
                        Return New JsonObject From {
                            {"Success", False},
                            {"Status", "WindowPartiallyOutsideDisplays"},
                            {"Message", "PrintWindow failed and the visible monitor bounds do not cover the whole Excel window."},
                            {"MonitorCount", screens.Length},
                            {"IntersectingMonitorCount", monitorIntersections.Count}
                        }
                    End If

                    captureMethod = "PerMonitorScreenFallback"
                    For Each overlap As Rectangle In monitorIntersections
                        graphics.CopyFromScreen(
                            overlap.Location,
                            New Point(overlap.Left - resolvedWindow.Left, overlap.Top - resolvedWindow.Top),
                            overlap.Size,
                            CopyPixelOperation.SourceCopy)
                    Next
                End If
            End Using
            Directory.CreateDirectory(directoryPath)
            bitmap.Save(resolvedPath, ImageFormat.Png)
        End Using

        Return New JsonObject From {
            {"Success", True},
            {"Status", "Captured"},
            {"Path", resolvedPath},
            {"Size", $"{width}x{height}"},
            {"CaptureMethod", captureMethod},
            {"MonitorCount", screens.Length},
            {"IntersectingMonitorCount", monitorIntersections.Count}
        }
    End Function

    Public Function RecoverOwnedExcel(killEvenWithOpenWorkbooks As Boolean) As JsonObject
        Dim openWorkbooks As JsonArray = CreateOpenWorkbookArray()
        If openWorkbooks.Count > 0 AndAlso Not killEvenWithOpenWorkbooks Then
            Return New JsonObject From {
                {"Success", True},
                {"Status", "Skipped"},
                {"Reason", "OpenWorkbooksExist"},
                {"OpenWorkbooks", openWorkbooks},
                {"OwnedExcelProcessIds", GetOfficeProcessIds()}
            }
        End If

        Dim killedProcessIds As New JsonArray()
        If _ownedExcelPid.HasValue Then
            killedProcessIds.Add(_ownedExcelPid.Value)
        End If
        Shutdown()
        Return New JsonObject From {
            {"Success", True},
            {"Status", "Recovered"},
            {"KilledProcessIds", killedProcessIds},
            {"OpenWorkbooks", openWorkbooks}
        }
    End Function

    Public Function ListVbaModules(fileName As String) As JsonObject
        Dim project As Object = Nothing
        Dim components As Object = Nothing
        Dim modules As New JsonArray()
        Try
            project = GetVbaProject(fileName)
            components = project.VBComponents
            For index As Integer = 1 To CInt(components.Count)
                Dim component As Object = Nothing
                Dim codeModule As Object = Nothing
                Try
                    component = components.Item(index)
                    codeModule = component.CodeModule
                    modules.Add(New JsonObject From {
                        {"Name", CStr(component.Name)},
                        {"Type", GetModuleTypeName(CInt(component.Type))},
                        {"LineCount", CInt(codeModule.CountOfLines)}
                    })
                Finally
                    ReleaseComObject(codeModule)
                    ReleaseComObject(component)
                End Try
            Next
        Finally
            ReleaseComObject(components)
            ReleaseComObject(project)
        End Try

        Return New JsonObject From {
            {"Success", True},
            {"FileName", fileName},
            {"Modules", modules}
        }
    End Function

    Public Function GetRangeValues(fileName As String, sheetName As String, address As String) As JsonObject
        Dim worksheets As Object = Nothing
        Dim worksheet As Object = Nothing
        Dim cellRange As Object = Nothing
        Dim rows As Object = Nothing
        Dim columns As Object = Nothing
        Try
            Dim workbook As Object = GetWorkbook(fileName)
            worksheets = workbook.Worksheets
            worksheet = worksheets.Item(sheetName)
            cellRange = worksheet.Range(address)
            rows = cellRange.Rows
            columns = cellRange.Columns
            Dim rowCount As Integer = CInt(rows.Count)
            Dim columnCount As Integer = CInt(columns.Count)
            ValidateRangeSize(rowCount, columnCount)

            Dim rawValues As Object = cellRange.Value2
            Dim values As New JsonArray()
            If rowCount = 1 AndAlso columnCount = 1 Then
                values.Add(New JsonArray From {ToJsonCellValue(rawValues)})
            Else
                Dim valueArray As Array = DirectCast(rawValues, Array)
                For rowIndex As Integer = valueArray.GetLowerBound(0) To valueArray.GetUpperBound(0)
                    Dim rowValues As New JsonArray()
                    For columnIndex As Integer = valueArray.GetLowerBound(1) To valueArray.GetUpperBound(1)
                        rowValues.Add(ToJsonCellValue(valueArray.GetValue(rowIndex, columnIndex)))
                    Next
                    values.Add(rowValues)
                Next
            End If

            Return New JsonObject From {
                {"Success", True},
                {"FileName", fileName},
                {"SheetName", CStr(worksheet.Name)},
                {"Address", CStr(cellRange.Address)},
                {"RowCount", rowCount},
                {"ColumnCount", columnCount},
                {"Values", values}
            }
        Finally
            ReleaseComObject(columns)
            ReleaseComObject(rows)
            ReleaseComObject(cellRange)
            ReleaseComObject(worksheet)
            ReleaseComObject(worksheets)
        End Try
    End Function

    Public Function SetRangeValues(
        fileName As String,
        sheetName As String,
        address As String,
        values As JsonArray) As JsonObject

        Dim worksheets As Object = Nothing
        Dim worksheet As Object = Nothing
        Dim cellRange As Object = Nothing
        Dim rows As Object = Nothing
        Dim columns As Object = Nothing
        Try
            Dim workbook As Object = GetWorkbook(fileName)
            worksheets = workbook.Worksheets
            worksheet = worksheets.Item(sheetName)
            cellRange = worksheet.Range(address)
            rows = cellRange.Rows
            columns = cellRange.Columns
            Dim rowCount As Integer = CInt(rows.Count)
            Dim columnCount As Integer = CInt(columns.Count)
            ValidateRangeSize(rowCount, columnCount)
            ValidateValueMatrix(values, rowCount, columnCount)

            If rowCount = 1 AndAlso columnCount = 1 Then
                Dim firstRow As JsonArray = DirectCast(values(0), JsonArray)
                cellRange.Value2 = FromJsonCellValue(firstRow(0))
            Else
                Dim valueArray As Array = Array.CreateInstance(
                    GetType(Object),
                    New Integer() {rowCount, columnCount},
                    New Integer() {1, 1})
                For rowIndex As Integer = 0 To rowCount - 1
                    Dim rowValues As JsonArray = DirectCast(values(rowIndex), JsonArray)
                    For columnIndex As Integer = 0 To columnCount - 1
                        valueArray.SetValue(
                            FromJsonCellValue(rowValues(columnIndex)),
                            rowIndex + 1,
                            columnIndex + 1)
                    Next
                Next
                cellRange.Value2 = valueArray
            End If

            Return New JsonObject From {
                {"Success", True},
                {"FileName", fileName},
                {"SheetName", CStr(worksheet.Name)},
                {"Address", CStr(cellRange.Address)},
                {"RowCount", rowCount},
                {"ColumnCount", columnCount},
                {"Status", "Updated"},
                {"Saved", False}
            }
        Finally
            ReleaseComObject(columns)
            ReleaseComObject(rows)
            ReleaseComObject(cellRange)
            ReleaseComObject(worksheet)
            ReleaseComObject(worksheets)
        End Try
    End Function

    Public Function ExportSheetToJson(
        filePath As String,
        workbookName As String,
        sheetName As String,
        sheetIndex As Integer,
        includeEmptyCells As Boolean,
        includeFormulas As Boolean,
        includeText As Boolean,
        includeMergeInfo As Boolean,
        maxCells As Integer,
        maxScannedCells As Integer,
        closeAfterRead As Boolean) As JsonObject

        If maxCells <= 0 Then
            Throw New ArgumentOutOfRangeException(NameOf(maxCells), "MaxCells must be greater than zero.")
        End If
        If maxScannedCells <= 0 Then
            Throw New ArgumentOutOfRangeException(
                NameOf(maxScannedCells),
                "MaxScannedCells must be greater than zero.")
        End If
        If sheetIndex <= 0 Then
            Throw New ArgumentOutOfRangeException(NameOf(sheetIndex), "SheetIndex must be greater than zero.")
        End If

        Dim openedHere As Boolean = False
        Dim openResult As JsonObject = Nothing
        If Not String.IsNullOrWhiteSpace(filePath) Then
            Dim resolvedPath As String = Path.GetFullPath(filePath)
            Dim existingEntry As WorkbookEntry = FindWorkbookByPath(resolvedPath)
            If existingEntry Is Nothing Then
                openResult = OpenWorkbook(resolvedPath, enableMacros:=False)
                workbookName = openResult("Name").GetValue(Of String)()
                openedHere = True
            Else
                workbookName = CStr(existingEntry.Workbook.Name)
            End If
        End If

        If String.IsNullOrWhiteSpace(workbookName) Then
            Throw New ArgumentException("FilePath or WorkbookName is required.")
        End If

        Dim worksheets As Object = Nothing
        Dim worksheet As Object = Nothing
        Dim usedRange As Object = Nothing
        Dim usedCells As Object = Nothing
        Dim rows As Object = Nothing
        Dim columns As Object = Nothing
        Try
            Dim workbook As Object = GetWorkbook(workbookName)
            worksheets = workbook.Worksheets
            worksheet = If(
                String.IsNullOrWhiteSpace(sheetName),
                worksheets.Item(sheetIndex),
                worksheets.Item(sheetName))
            usedRange = worksheet.UsedRange
            rows = usedRange.Rows
            columns = usedRange.Columns

            Dim rowCount As Integer = CInt(rows.Count)
            Dim columnCount As Integer = CInt(columns.Count)
            Dim firstRow As Integer = CInt(usedRange.Row)
            Dim firstColumn As Integer = CInt(usedRange.Column)
            Dim totalUsedCells As Long = CLng(rowCount) * CLng(columnCount)
            Dim rawValues As Object = usedRange.Value2
            Dim rawFormulas As Object = If(includeFormulas, usedRange.Formula, Nothing)
            If includeText OrElse includeMergeInfo Then
                usedCells = usedRange.Cells
            End If
            Dim cells As New JsonArray()
            Dim emittedCells As Integer = 0
            Dim scannedCells As Integer = 0
            Dim truncated As Boolean = False
            Dim truncationReason As String = Nothing

            For rowOffset As Integer = 1 To rowCount
                For columnOffset As Integer = 1 To columnCount
                    If emittedCells >= maxCells Then
                        truncated = True
                        truncationReason = "MaxCells"
                        Exit For
                    End If
                    If scannedCells >= maxScannedCells Then
                        truncated = True
                        truncationReason = "MaxScannedCells"
                        Exit For
                    End If
                    scannedCells += 1

                    Dim rawValue As Object = GetRangeArrayValue(
                        rawValues,
                        rowCount,
                        columnCount,
                        rowOffset,
                        columnOffset)
                    Dim rawFormula As Object = If(
                        includeFormulas,
                        GetRangeArrayValue(
                            rawFormulas,
                            rowCount,
                            columnCount,
                            rowOffset,
                            columnOffset),
                        Nothing)
                    Dim formula As String = Nothing
                    If includeFormulas AndAlso TypeOf rawFormula Is String AndAlso
                        CStr(rawFormula).StartsWith("=", StringComparison.Ordinal) Then
                        formula = CStr(rawFormula)
                    End If

                    If Not includeEmptyCells AndAlso
                        rawValue Is Nothing AndAlso
                        String.IsNullOrEmpty(formula) Then
                        Continue For
                    End If

                    Dim cell As Object = Nothing
                    Dim mergeArea As Object = Nothing
                    Try
                        Dim text As String = Nothing
                        Dim isMerged As Boolean = False
                        If includeText OrElse includeMergeInfo Then
                            cell = usedCells.Item(rowOffset, columnOffset)
                        End If
                        If includeText Then
                            text = Convert.ToString(cell.Text, Globalization.CultureInfo.CurrentCulture)
                        End If

                        Dim isEmpty As Boolean = rawValue Is Nothing AndAlso
                            String.IsNullOrEmpty(formula) AndAlso
                            String.IsNullOrEmpty(text)
                        If Not includeEmptyCells AndAlso isEmpty Then
                            Continue For
                        End If

                        Dim item As New JsonObject From {
                            {"Address", ToRelativeCellAddress(firstRow + rowOffset - 1, firstColumn + columnOffset - 1)},
                            {"Row", firstRow + rowOffset - 1},
                            {"Column", firstColumn + columnOffset - 1},
                            {"Value", ToJsonCellValue(rawValue)}
                        }
                        If includeText Then
                            item("Text") = text
                            If Not String.IsNullOrEmpty(text) AndAlso text.StartsWith("#", StringComparison.Ordinal) Then
                                item("IsError") = True
                                item("ErrorText") = text
                            End If
                        End If
                        If formula IsNot Nothing Then
                            item("Formula") = formula
                        End If
                        If includeMergeInfo Then
                            isMerged = CBool(cell.MergeCells)
                            If isMerged Then
                                mergeArea = cell.MergeArea
                                Dim mergeRows As Object = Nothing
                                Dim mergeColumns As Object = Nothing
                                Try
                                    mergeRows = mergeArea.Rows
                                    mergeColumns = mergeArea.Columns
                                    item("MergeArea") = CStr(mergeArea.Address(False, False))
                                    item("MergeRows") = CInt(mergeRows.Count)
                                    item("MergeColumns") = CInt(mergeColumns.Count)
                                Finally
                                    ReleaseComObject(mergeColumns)
                                    ReleaseComObject(mergeRows)
                                End Try
                            End If
                        End If

                        cells.Add(item)
                        emittedCells += 1
                    Finally
                        ReleaseComObject(mergeArea)
                        ReleaseComObject(cell)
                    End Try
                Next
                If truncated Then
                    Exit For
                End If
            Next

            Return New JsonObject From {
                {"Success", True},
                {"Status", "Exported"},
                {"Workbook", CStr(workbook.Name)},
                {"Path", CStr(workbook.FullName)},
                {"Sheet", CStr(worksheet.Name)},
                {"SheetIndex", CInt(worksheet.Index)},
                {"UsedRange", CStr(usedRange.Address(False, False))},
                {"RowCount", rowCount},
                {"ColumnCount", columnCount},
                {"TotalUsedCells", totalUsedCells},
                {"EmittedCells", emittedCells},
                {"ScannedCells", scannedCells},
                {"Truncated", truncated},
                {"TruncationReason", truncationReason},
                {"MaxCells", maxCells},
                {"MaxScannedCells", maxScannedCells},
                {"IncludeEmptyCells", includeEmptyCells},
                {"IncludeFormulas", includeFormulas},
                {"IncludeText", includeText},
                {"IncludeMergeInfo", includeMergeInfo},
                {"CloseAfterRead", closeAfterRead},
                {"OpenedHere", openedHere},
                {"OpenResult", If(openResult Is Nothing, Nothing, openResult.DeepClone())},
                {"Cells", cells}
            }
        Finally
            ReleaseComObject(columns)
            ReleaseComObject(rows)
            ReleaseComObject(usedCells)
            ReleaseComObject(usedRange)
            ReleaseComObject(worksheet)
            ReleaseComObject(worksheets)
            If openedHere AndAlso closeAfterRead Then
                CloseFile(workbookName, save:=False)
            End If
        End Try
    End Function

    Public Function SyncToSource(
        filePath As String,
        destinationDirectory As String,
        closeAfter As Boolean) As JsonObject

        Dim resolvedPath As String = Path.GetFullPath(filePath)
        Dim alreadyOpen As Boolean = FindWorkbookByPath(resolvedPath) IsNot Nothing
        Dim openResult As JsonObject = OpenWorkbook(resolvedPath, enableMacros:=False)
        Dim workbookName As String = openResult("Name").GetValue(Of String)()

        Try
            Return ExportModules(workbookName, destinationDirectory)
        Finally
            If closeAfter AndAlso Not alreadyOpen Then
                CloseFile(workbookName, save:=False)
            End If
        End Try
    End Function

    Public Function SyncFromSource(
        filePath As String,
        sourceDirectory As String,
        closeAfter As Boolean) As JsonObject

        If Not closeAfter Then
            Throw New InvalidOperationException(
                "CloseAfter=true is required so the working copy can be safely committed.")
        End If

        Return ApplyVbaSourceToWorkbookSafely(
            filePath,
            sourceDirectory,
            useAsciiTempPath:=False)
    End Function

    Public Function ApplyVbaSourceToWorkbook(
        filePath As String,
        sourceDirectory As String,
        closeAfterApply As Boolean,
        useAsciiTempPath As Boolean) As JsonObject

        Dim resolvedPath As String = Path.GetFullPath(filePath)
        If Not File.Exists(resolvedPath) Then
            Throw New FileNotFoundException($"Workbook was not found: {resolvedPath}", resolvedPath)
        End If

        If Not closeAfterApply Then
            Throw New InvalidOperationException(
                "CloseAfterApply=true is required so the working copy can be safely committed.")
        End If

        Return ApplyVbaSourceToWorkbookSafely(
            resolvedPath,
            sourceDirectory,
            useAsciiTempPath)
    End Function

    Private Function ApplyVbaSourceToWorkbookSafely(
        filePath As String,
        sourceDirectory As String,
        useAsciiTempPath As Boolean) As JsonObject

        Dim resolvedPath As String = Path.GetFullPath(filePath)
        If Not File.Exists(resolvedPath) Then
            Throw New FileNotFoundException($"Workbook was not found: {resolvedPath}", resolvedPath)
        End If

        If FindWorkbookByPath(resolvedPath) IsNot Nothing Then
            Return CreateTargetConflictResult(
                "target_already_open",
                resolvedPath,
                Nothing,
                False,
                "The target workbook is already open in VbaDoctorVB. Close it before applying changes.")
        End If

        Dim initialSnapshot As FileSnapshot = Nothing
        Dim availabilityResult As JsonObject = TryCaptureExclusiveSnapshot(
            resolvedPath,
            "target_already_open",
            "The target workbook is open or locked. Close it before applying changes.",
            initialSnapshot)
        If availabilityResult IsNot Nothing Then
            Return availabilityResult
        End If

        Dim directoryPath As String = Path.GetDirectoryName(resolvedPath)
        If String.IsNullOrEmpty(directoryPath) Then
            directoryPath = Directory.GetCurrentDirectory()
        End If
        Dim temporaryFileName As String
        If useAsciiTempPath Then
            temporaryFileName =
                "VbaDoctorApply_" & Guid.NewGuid().ToString("N") & Path.GetExtension(resolvedPath)
        Else
            temporaryFileName =
                Path.GetFileNameWithoutExtension(resolvedPath) &
                ".VbaDoctorApply_" &
                Guid.NewGuid().ToString("N") &
                Path.GetExtension(resolvedPath)
        End If
        Dim temporaryPath As String = Path.Combine(directoryPath, temporaryFileName)
        Dim displacedPath As String = Path.Combine(
            directoryPath,
            "." & Path.GetFileName(resolvedPath) & "." & Guid.NewGuid().ToString("N") & ".displaced")

        Dim preserveWorkingCopy As Boolean
        Try
            Try
                File.Copy(resolvedPath, temporaryPath, overwrite:=False)
            Catch ex As IOException When IsSharingViolation(ex)
                Return CreateTargetConflictResult(
                    "target_opened_during_operation",
                    resolvedPath,
                    Nothing,
                    False,
                    "The target workbook was opened after the initial availability check.")
            End Try

            Dim result As JsonObject = ApplyVbaSourceToWorkbookCore(
                temporaryPath,
                sourceDirectory,
                closeAfterApply:=True)

            Dim finalSnapshot As FileSnapshot = Nothing
            availabilityResult = TryCaptureExclusiveSnapshot(
                resolvedPath,
                "target_opened_during_operation",
                "The target workbook was opened while changes were being prepared. The original workbook was not modified.",
                finalSnapshot,
                temporaryPath)
            If availabilityResult IsNot Nothing Then
                preserveWorkingCopy = True
                Return availabilityResult
            End If

            If Not SnapshotsMatch(initialSnapshot, finalSnapshot) Then
                preserveWorkingCopy = True
                Return CreateTargetConflictResult(
                    "target_changed_during_operation",
                    resolvedPath,
                    temporaryPath,
                    True,
                    "The target workbook changed while changes were being prepared. The original workbook was not modified.")
            End If

            Try
                File.Replace(temporaryPath, resolvedPath, displacedPath, ignoreMetadataErrors:=True)
            Catch ex As IOException When IsSharingViolation(ex)
                preserveWorkingCopy = True
                Return CreateTargetConflictResult(
                    "target_opened_during_operation",
                    resolvedPath,
                    temporaryPath,
                    False,
                    "The target workbook was opened immediately before commit. The original workbook was not modified.")
            End Try

            Dim displacedHash As String = ComputeFileSha256(displacedPath)
            If Not String.Equals(displacedHash, initialSnapshot.Sha256, StringComparison.Ordinal) Then
                Try
                    File.Replace(displacedPath, resolvedPath, temporaryPath, ignoreMetadataErrors:=True)
                Catch ex As Exception
                    preserveWorkingCopy = File.Exists(temporaryPath)
                    Throw New IOException(
                        $"The target changed during commit and automatic restoration failed. " &
                        $"The displaced target is retained at: {displacedPath}",
                        ex)
                End Try

                preserveWorkingCopy = True
                Return CreateTargetConflictResult(
                    "target_changed_during_operation",
                    resolvedPath,
                    temporaryPath,
                    True,
                    "The target workbook changed immediately before commit. The concurrent version was restored and the prepared working copy was retained.")
            End If

            Try
                File.Delete(displacedPath)
            Catch
                ' A verified displaced copy is redundant; cleanup failure must not hide success.
            End Try

            Return New JsonObject From {
                {"Success", True},
                {"file_path", resolvedPath},
                {"working_copy_path", Nothing},
                {"used_working_copy", True},
                {"used_ascii_temp_path", useAsciiTempPath},
                {"result", result},
                {"status", "ok"}
            }
        Finally
            Try
                If Not preserveWorkingCopy AndAlso File.Exists(temporaryPath) Then
                    File.Delete(temporaryPath)
                End If
            Catch
                ' Failure to remove a temporary copy must not hide the apply result.
            End Try
        End Try
    End Function

    Private Shared Function ComputeFileSha256(filePath As String) As String
        Using stream As New FileStream(filePath, FileMode.Open, FileAccess.Read, FileShare.Read)
            Return Convert.ToHexString(SHA256.HashData(stream)).ToLowerInvariant()
        End Using
    End Function

    Private Shared Function TryCaptureExclusiveSnapshot(
        filePath As String,
        conflictStatus As String,
        conflictMessage As String,
        ByRef snapshot As FileSnapshot,
        Optional workingCopyPath As String = Nothing) As JsonObject

        Try
            Using stream As New FileStream(
                filePath,
                FileMode.Open,
                FileAccess.ReadWrite,
                FileShare.None)

                snapshot = New FileSnapshot With {
                    .Length = stream.Length,
                    .LastWriteTimeUtc = File.GetLastWriteTimeUtc(filePath),
                    .Sha256 = Convert.ToHexString(SHA256.HashData(stream)).ToLowerInvariant()
                }
            End Using
            Return Nothing
        Catch ex As IOException When IsSharingViolation(ex)
            Return CreateTargetConflictResult(
                conflictStatus,
                filePath,
                workingCopyPath,
                False,
                conflictMessage)
        Catch ex As UnauthorizedAccessException
            Return CreateTargetConflictResult(
                "target_not_writable",
                filePath,
                workingCopyPath,
                False,
                $"The target workbook is not writable: {ex.Message}")
        End Try
    End Function

    Private Shared Function SnapshotsMatch(
        expected As FileSnapshot,
        actual As FileSnapshot) As Boolean

        Return expected IsNot Nothing AndAlso
            actual IsNot Nothing AndAlso
            expected.Length = actual.Length AndAlso
            expected.LastWriteTimeUtc = actual.LastWriteTimeUtc AndAlso
            String.Equals(expected.Sha256, actual.Sha256, StringComparison.Ordinal)
    End Function

    Private Shared Function IsSharingViolation(exception As IOException) As Boolean
        Dim nativeError As Integer = exception.HResult And &HFFFF
        Return nativeError = 32 OrElse nativeError = 33
    End Function

    Private Shared Function CreateTargetConflictResult(
        status As String,
        targetPath As String,
        workingCopyPath As String,
        targetChanged As Boolean,
        message As String) As JsonObject

        Return New JsonObject From {
            {"Success", False},
            {"status", status},
            {"target_path", targetPath},
            {"working_copy_path", workingCopyPath},
            {"target_modified", False},
            {"target_changed", targetChanged},
            {"message", message}
        }
    End Function

    Public Function CreateWorkbookFromVbaSource(
        filePath As String,
        sourceDirectory As String,
        useAsciiTempPath As Boolean) As JsonObject

        Dim resolvedPath As String = Path.GetFullPath(filePath)
        If Not Path.GetExtension(resolvedPath).Equals(".xlsm", StringComparison.OrdinalIgnoreCase) Then
            Throw New ArgumentException("FilePath must have the .xlsm extension.", NameOf(filePath))
        End If
        If File.Exists(resolvedPath) Then
            Throw New IOException($"The destination file already exists: {resolvedPath}")
        End If
        Dim resolvedSourceDirectory As String = Path.GetFullPath(sourceDirectory)
        If Not Directory.Exists(resolvedSourceDirectory) Then
            Throw New DirectoryNotFoundException(
                $"Directory was not found: {resolvedSourceDirectory}")
        End If

        Dim directoryPath As String = Path.GetDirectoryName(resolvedPath)
        If String.IsNullOrEmpty(directoryPath) Then
            directoryPath = Directory.GetCurrentDirectory()
        End If
        Directory.CreateDirectory(directoryPath)
        Dim createPath As String = If(
            useAsciiTempPath,
            Path.Combine(
                directoryPath,
                "VbaDoctorCreate_" & Guid.NewGuid().ToString("N") & ".xlsm"),
            resolvedPath)

        EnsureExcelApplication()
        Dim workbooks As Object = Nothing
        Dim workbook As Object = Nothing
        Dim workbookEntry As WorkbookEntry = Nothing
        Try
            workbooks = _excelApplication.Workbooks
            workbook = workbooks.Add()
            workbook.SaveAs(createPath, FileFormat:=52)

            workbookEntry = New WorkbookEntry With {
                .WorkbookId = Guid.NewGuid().ToString("N"),
                .Workbook = workbook,
                .FullPath = createPath
            }
            _workbooks.Add(workbookEntry.WorkbookId, workbookEntry)
            workbook = Nothing

            Dim importResult As JsonObject = ImportModules(
                CStr(workbookEntry.Workbook.Name),
                resolvedSourceDirectory,
                throwOnImportError:=True)
            CloseFile(CStr(workbookEntry.Workbook.Name), save:=True)
            workbookEntry = Nothing

            If useAsciiTempPath Then
                File.Move(createPath, resolvedPath)
            End If

            Return New JsonObject From {
                {"Success", True},
                {"file_path", resolvedPath},
                {"used_ascii_temp_path", useAsciiTempPath},
                {"import_result", importResult},
                {"status", "ok"}
            }
        Catch
            If workbookEntry IsNot Nothing Then
                Try
                    CloseFile(CStr(workbookEntry.Workbook.Name), save:=False)
                Catch
                    ' Continue with best-effort cleanup below.
                End Try
            ElseIf workbook IsNot Nothing Then
                Try
                    workbook.Close(SaveChanges:=False)
                Catch
                    ' Continue with best-effort cleanup below.
                End Try
            End If
            Try
                If File.Exists(createPath) Then
                    File.Delete(createPath)
                End If
            Catch
                ' Preserve the original creation error.
            End Try
            Throw
        Finally
            ReleaseComObject(workbook)
            ReleaseComObject(workbooks)
        End Try
    End Function

    Private Function ApplyVbaSourceToWorkbookCore(
        filePath As String,
        sourceDirectory As String,
        closeAfterApply As Boolean) As JsonObject

        Dim resolvedPath As String = Path.GetFullPath(filePath)
        Dim alreadyOpen As Boolean = FindWorkbookByPath(resolvedPath) IsNot Nothing
        Dim openResult As JsonObject = OpenWorkbook(resolvedPath, enableMacros:=False)
        Dim workbookName As String = openResult("Name").GetValue(Of String)()
        Dim importResult As JsonObject
        Try
            importResult = ImportModules(
                workbookName,
                sourceDirectory,
                throwOnImportError:=True)

            If closeAfterApply AndAlso Not alreadyOpen Then
                CloseFile(workbookName, save:=True)
            End If
        Catch
            If Not alreadyOpen Then
                Try
                    CloseFile(workbookName, save:=False)
                Catch
                    ' Preserve the import error while making a best-effort cleanup.
                End Try
            End If
            Throw
        End Try

        Return New JsonObject From {
            {"Success", True},
            {"workbook", workbookName},
            {"file_path", resolvedPath},
            {"already_open", alreadyOpen},
            {"import_result", importResult},
            {"status", "ok"}
        }
    End Function

    Private Function ImportModules(
        fileName As String,
        sourceDirectory As String,
        throwOnImportError As Boolean) As JsonObject

        Dim resolvedDirectory As String = Path.GetFullPath(sourceDirectory)
        If Not Directory.Exists(resolvedDirectory) Then
            Throw New DirectoryNotFoundException($"Directory was not found: {resolvedDirectory}")
        End If

        Dim project As Object = Nothing
        Dim imported As New JsonArray()
        Dim skipped As New JsonArray()
        Dim temporaryDirectory As String = Path.Combine(
            Path.GetTempPath(),
            "VbaDoctorVB-" & Guid.NewGuid().ToString("N"))
        Directory.CreateDirectory(temporaryDirectory)

        Try
            project = GetVbaProject(fileName)
            Dim sourcePaths As String() = Directory.GetFiles(resolvedDirectory)
            Array.Sort(sourcePaths, StringComparer.OrdinalIgnoreCase)

            For Each sourcePath As String In sourcePaths
                Dim extension As String = Path.GetExtension(sourcePath)
                Dim moduleType As String = GetImportModuleType(extension)
                If moduleType Is Nothing Then
                    Continue For
                End If

                Dim moduleName As String = Path.GetFileNameWithoutExtension(sourcePath)
                Try
                    If moduleType.Equals("Document", StringComparison.Ordinal) Then
                        SetVbaCode(
                            fileName,
                            moduleName,
                            ExtractCodeFromDocumentModule(
                                VbaSourceEncoding.ReadSourceText(sourcePath)))
                        imported.Add(New JsonObject From {
                            {"name", moduleName},
                            {"type", moduleType},
                            {"file", Path.GetFileName(sourcePath)},
                            {"method", "set_code"}
                        })
                        Continue For
                    End If

                    Dim importPath As String = VbaSourceEncoding.WriteVbeImportTemp(
                        sourcePath,
                        temporaryDirectory)
                    If extension.Equals(".frm", StringComparison.OrdinalIgnoreCase) Then
                        Dim sourceFrx As String = Path.Combine(resolvedDirectory, moduleName & ".frx")
                        If File.Exists(sourceFrx) Then
                            File.Copy(
                                sourceFrx,
                                Path.Combine(temporaryDirectory, moduleName & ".frx"),
                                overwrite:=True)
                        End If
                    End If

                    TryRemoveComponent(project, moduleName)
                    Dim importedComponent As Object = Nothing
                    Try
                        importedComponent = project.VBComponents.Import(importPath)
                    Finally
                        ReleaseComObject(importedComponent)
                    End Try
                    imported.Add(New JsonObject From {
                        {"name", moduleName},
                        {"type", moduleType},
                        {"file", Path.GetFileName(sourcePath)},
                        {"method", "Import"}
                    })
                Catch ex As Exception
                    If throwOnImportError Then
                        Throw New InvalidOperationException(
                            $"Failed to import {Path.GetFileName(sourcePath)}: {ex.Message}",
                            ex)
                    End If
                    skipped.Add(New JsonObject From {
                        {"file", Path.GetFileName(sourcePath)},
                        {"reason", ex.Message}
                    })
                End Try
            Next
        Finally
            ReleaseComObject(project)
            If Directory.Exists(temporaryDirectory) Then
                Directory.Delete(temporaryDirectory, recursive:=True)
            End If
        End Try

        Return New JsonObject From {
            {"Success", True},
            {"imported", imported},
            {"skipped", skipped},
            {"src_dir", resolvedDirectory},
            {"status", "ok"}
        }
    End Function

    Private Function ExportModules(fileName As String, destinationDirectory As String) As JsonObject
        Dim resolvedDirectory As String = Path.GetFullPath(destinationDirectory)
        Directory.CreateDirectory(resolvedDirectory)

        Dim project As Object = Nothing
        Dim components As Object = Nothing
        Dim exported As New JsonArray()
        Dim exportedNames As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase)
        Dim temporaryDirectory As String = Path.Combine(
            Path.GetTempPath(),
            "VbaDoctorVB-" & Guid.NewGuid().ToString("N"))
        Dim stagingDirectory As String = Path.Combine(
            Path.GetTempPath(),
            "VbaDoctorVB-Stage-" & Guid.NewGuid().ToString("N"))
        Directory.CreateDirectory(temporaryDirectory)
        Directory.CreateDirectory(stagingDirectory)

        Try
            project = GetVbaProject(fileName)
            components = project.VBComponents
            For index As Integer = 1 To CInt(components.Count)
                Dim component As Object = Nothing
                Try
                    component = components.Item(index)
                    Dim componentName As String = CStr(component.Name)
                    Dim typeId As Integer = CInt(component.Type)
                    Dim extension As String = GetExportExtension(typeId)
                    Dim temporaryExtension As String = If(typeId = 100, ".cls", extension)
                    Dim temporaryPath As String = Path.Combine(
                        temporaryDirectory,
                        componentName & temporaryExtension)
                    component.Export(temporaryPath)

                    Dim finalName As String = componentName & extension
                    Dim exportedText As String = VbaSourceEncoding.ReadVbeExportText(temporaryPath)
                    If typeId = 100 Then
                        exportedText = ExtractCodeFromDocumentModule(exportedText)
                    End If
                    VbaSourceEncoding.WriteGitSource(
                        Path.Combine(stagingDirectory, finalName),
                        exportedText)
                    exportedNames.Add(finalName)

                    If typeId = 3 Then
                        Dim temporaryFrx As String = Path.Combine(temporaryDirectory, componentName & ".frx")
                        If File.Exists(temporaryFrx) Then
                            Dim frxName As String = componentName & ".frx"
                            File.Copy(
                                temporaryFrx,
                                Path.Combine(stagingDirectory, frxName),
                                overwrite:=True)
                            exportedNames.Add(frxName)
                        End If
                    End If

                    exported.Add(New JsonObject From {
                        {"name", componentName},
                        {"type", GetModuleTypeName(typeId)},
                        {"file", finalName}
                    })
                Finally
                    ReleaseComObject(component)
                End Try
            Next
            CommitStagedFiles(stagingDirectory, resolvedDirectory, exportedNames)
        Finally
            ReleaseComObject(components)
            ReleaseComObject(project)
            If Directory.Exists(temporaryDirectory) Then
                Directory.Delete(temporaryDirectory, recursive:=True)
            End If
            If Directory.Exists(stagingDirectory) Then
                Directory.Delete(stagingDirectory, recursive:=True)
            End If
        End Try

        Dim orphaned As New JsonArray()
        For Each existingPath As String In Directory.GetFiles(resolvedDirectory)
            Dim existingName As String = Path.GetFileName(existingPath)
            If IsVbaFileExtension(Path.GetExtension(existingPath)) AndAlso
                Not exportedNames.Contains(existingName) Then
                orphaned.Add(existingName)
            End If
        Next

        Return New JsonObject From {
            {"Success", True},
            {"exported", exported},
            {"orphaned", orphaned},
            {"dest_dir", resolvedDirectory},
            {"status", "ok"}
        }
    End Function

    Private Shared Sub CommitStagedFiles(
        stagingDirectory As String,
        destinationDirectory As String,
        fileNames As IEnumerable(Of String))

        Dim backupDirectory As String = Path.Combine(
            Path.GetTempPath(),
            "VbaDoctorVB-Backup-" & Guid.NewGuid().ToString("N"))
        Dim committedNames As New List(Of String)()
        Dim retainBackup As Boolean
        Directory.CreateDirectory(backupDirectory)

        Try
            Dim orderedNames As New List(Of String)(fileNames)
            orderedNames.Sort(StringComparer.OrdinalIgnoreCase)
            For Each fileName As String In orderedNames
                Dim stagedPath As String = Path.Combine(stagingDirectory, fileName)
                Dim destinationPath As String = Path.Combine(destinationDirectory, fileName)
                Dim backupPath As String = Path.Combine(backupDirectory, fileName)
                If File.Exists(destinationPath) Then
                    File.Copy(destinationPath, backupPath, overwrite:=False)
                End If

                committedNames.Add(fileName)
                File.Copy(stagedPath, destinationPath, overwrite:=True)
            Next
        Catch ex As Exception
            For index As Integer = committedNames.Count - 1 To 0 Step -1
                Dim fileName As String = committedNames(index)
                Dim destinationPath As String = Path.Combine(destinationDirectory, fileName)
                Dim backupPath As String = Path.Combine(backupDirectory, fileName)
                Try
                    If File.Exists(backupPath) Then
                        File.Copy(backupPath, destinationPath, overwrite:=True)
                    ElseIf File.Exists(destinationPath) Then
                        File.Delete(destinationPath)
                    End If
                Catch
                    retainBackup = True
                    ' Preserve the original commit failure. Backup files remain for manual recovery.
                End Try
            Next
            If retainBackup Then
                Throw New IOException(
                    $"VBA source commit failed and rollback was incomplete. Backups are retained at: {backupDirectory}",
                    ex)
            End If
            Throw
        Finally
            Try
                If Not retainBackup AndAlso Directory.Exists(backupDirectory) Then
                    Directory.Delete(backupDirectory, recursive:=True)
                End If
            Catch
                ' Cleanup failure must not hide a successful commit or its original error.
            End Try
        End Try
    End Sub

    Public Function GetVbaCode(fileName As String, moduleName As String) As JsonObject
        Dim component As Object = Nothing
        Dim codeModule As Object = Nothing
        Try
            component = GetVbaComponent(fileName, moduleName)
            codeModule = component.CodeModule
            Dim lineCount As Integer = CInt(codeModule.CountOfLines)
            Dim code As String = If(lineCount = 0, String.Empty, CStr(codeModule.Lines(1, lineCount)))
            Return New JsonObject From {
                {"Success", True},
                {"FileName", fileName},
                {"ModuleName", moduleName},
                {"Code", code}
            }
        Finally
            ReleaseComObject(codeModule)
            ReleaseComObject(component)
        End Try
    End Function

    Public Function SetVbaCode(fileName As String, moduleName As String, code As String) As JsonObject
        Dim component As Object = Nothing
        Dim codeModule As Object = Nothing
        Try
            component = GetVbaComponent(fileName, moduleName)
            codeModule = component.CodeModule
            Dim lineCount As Integer = CInt(codeModule.CountOfLines)
            If lineCount > 0 Then
                codeModule.DeleteLines(1, lineCount)
            End If
            If Not String.IsNullOrEmpty(code) Then
                codeModule.AddFromString(code)
            End If
            Return New JsonObject From {
                {"Success", True},
                {"FileName", fileName},
                {"ModuleName", moduleName},
                {"Status", "Updated"}
            }
        Finally
            ReleaseComObject(codeModule)
            ReleaseComObject(component)
        End Try
    End Function

    Public Function AddVbaModule(
        fileName As String,
        moduleName As String,
        moduleType As String,
        code As String) As JsonObject

        Dim project As Object = Nothing
        Dim components As Object = Nothing
        Dim component As Object = Nothing
        Dim codeModule As Object = Nothing
        Try
            project = GetVbaProject(fileName)
            components = project.VBComponents
            Dim componentType As Integer
            Select Case moduleType
                Case "Standard"
                    componentType = 1
                Case "ClassModule"
                    componentType = 2
                Case Else
                    Throw New ArgumentException("ModuleType must be Standard or ClassModule.", NameOf(moduleType))
            End Select

            component = components.Add(componentType)
            component.Name = moduleName
            If Not String.IsNullOrEmpty(code) Then
                codeModule = component.CodeModule
                codeModule.AddFromString(code)
            End If
            Return New JsonObject From {
                {"Success", True},
                {"FileName", fileName},
                {"ModuleName", moduleName},
                {"ModuleType", moduleType},
                {"Status", "Added"}
            }
        Finally
            ReleaseComObject(codeModule)
            ReleaseComObject(component)
            ReleaseComObject(components)
            ReleaseComObject(project)
        End Try
    End Function

    Public Function RemoveVbaModule(fileName As String, moduleName As String) As JsonObject
        Dim project As Object = Nothing
        Dim components As Object = Nothing
        Dim component As Object = Nothing
        Try
            project = GetVbaProject(fileName)
            components = project.VBComponents
            component = GetVbaComponent(components, moduleName)
            If CInt(component.Type) = 100 Then
                Throw New InvalidOperationException("Document modules cannot be removed.")
            End If
            components.Remove(component)
            Return New JsonObject From {
                {"Success", True},
                {"FileName", fileName},
                {"ModuleName", moduleName},
                {"Status", "Removed"}
            }
        Finally
            ReleaseComObject(component)
            ReleaseComObject(components)
            ReleaseComObject(project)
        End Try
    End Function

    Public Function RunMacro(
        fileName As String,
        macroName As String,
        arguments As IReadOnlyList(Of String)) As JsonObject

        EnsureWorkbookIsOpen(fileName)
        Dim requestId As String = Guid.NewGuid().ToString("N").Substring(0, 12)
        Dim resultEntry As New MacroResultEntry With {
            .RequestId = requestId
        }
        SyncLock _macroResultsLock
            _macroResults(requestId) = resultEntry
            _macroResultOrder.Enqueue(requestId)
            While _macroResultOrder.Count > MaximumRetainedMacroResults
                _macroResults.Remove(_macroResultOrder.Dequeue())
            End While
        End SyncLock

        Dim qualifiedMacroName As String = $"'{fileName}'!{macroName}"
        Try
            Dim invocationArguments As New List(Of Object) From {
                qualifiedMacroName
            }
            If arguments IsNot Nothing Then
                For Each argument As String In arguments
                    invocationArguments.Add(argument)
                Next
            End If

            Dim returnValue As Object = _excelApplication.GetType().InvokeMember(
                "Run",
                BindingFlags.InvokeMethod,
                Nothing,
                _excelApplication,
                invocationArguments.ToArray())
            resultEntry.Status = "Completed"
            resultEntry.Result = If(
                returnValue Is Nothing,
                "(completed without a return value)",
                CStr(returnValue))
        Catch ex As Exception
            resultEntry.Status = "Error"
            resultEntry.Error = If(ex.InnerException?.Message, ex.Message)
        End Try

        Return CreateMacroResult(resultEntry)
    End Function

    Public Function GetMacroResult(requestId As String) As JsonObject
        Dim resultEntry As MacroResultEntry = Nothing
        SyncLock _macroResultsLock
            If Not _macroResults.TryGetValue(requestId, resultEntry) Then
                Throw New KeyNotFoundException($"Unknown macro request ID: {requestId}")
            End If
            Return CreateMacroResult(resultEntry)
        End SyncLock
    End Function

    Public Function CompileVbaProject(fileName As String) As JsonObject
        EnsureWorkbookIsOpen(fileName)
        Dim logs As New JsonArray()
        Dim project As Object = Nothing
        Dim components As Object = Nothing
        Dim vbe As Object = Nothing
        Dim mainWindow As Object = Nothing
        Dim dialogs As JsonArray
        Dim stage As String = "InitializeVbaProject"
        Try
            project = GetVbaProject(fileName)
            components = project.VBComponents
            Dim componentCount As Integer = CInt(components.Count)
            logs.Add($"[ExcelComService] Initialized the VBA project with {componentCount} component(s).")

            stage = "ShowExcel"
            _excelApplication.Visible = True
            stage = "AccessVbe"
            vbe = _excelApplication.VBE
            stage = "GetVbeMainWindow"
            mainWindow = vbe.MainWindow
            stage = "ShowVbe"
            mainWindow.Visible = True
            Thread.Sleep(800)

            stage = "GetVbeWindowHandle"
            Dim windowHandle As New IntPtr(CLng(mainWindow.HWnd))
            stage = "Compile"
            Dim compiler As New VbeCompiler(logs)
            Dim compileResult As JsonObject = compiler.Compile(windowHandle, GetOwnedProcessIdList())
            stage = "BuildResponse"
            dialogs = DirectCast(compileResult("Dialogs").DeepClone(), JsonArray)
            Dim compileSucceeded As Boolean = compileResult("Success").GetValue(Of Boolean)()
            Return New JsonObject From {
                {"Success", compileSucceeded},
                {"Workbook", fileName},
                {"Status", If(compileSucceeded, "Ok", "Error")},
                {"Method", compileResult("Method").DeepClone()},
                {"DialogDetected", compileResult("DialogDetected").DeepClone()},
                {"FallbackUsed", compileResult("FallbackUsed").DeepClone()},
                {"Message", compileResult("Message").DeepClone()},
                {"Dialogs", dialogs},
                {"Reason", compileResult("Reason")?.DeepClone()},
                {"Logs", logs}
            }
        Catch ex As Exception
            Dim errorCode As String = $"0x{ex.HResult:X8}"
            logs.Add($"[ExcelComService] Compile failed at {stage}: {errorCode} {ex.Message}")
            Return New JsonObject From {
                {"Success", False},
                {"Workbook", fileName},
                {"Status", "Error"},
                {"Method", "VBE"},
                {"DialogDetected", False},
                {"FallbackUsed", False},
                {"Message", $"Compile failed at {stage}: {ex.Message}"},
                {"Dialogs", New JsonArray()},
                {"Reason", "VbeOperationFailed"},
                {"Stage", stage},
                {"ErrorCode", errorCode},
                {"ExceptionType", ex.GetType().FullName},
                {"Logs", logs}
            }
        Finally
            If mainWindow IsNot Nothing Then
                Try
                    mainWindow.Visible = False
                Catch
                    ' The VBE window may already be closed.
                End Try
            End If
            ReleaseComObject(mainWindow)
            ReleaseComObject(vbe)
            ReleaseComObject(components)
            ReleaseComObject(project)
        End Try
    End Function

    Public Sub Shutdown()
        For Each entry As WorkbookEntry In New List(Of WorkbookEntry)(_workbooks.Values)
            Try
                entry.Workbook.Close(SaveChanges:=False)
            Catch
                ' Continue releasing other owned workbooks.
            Finally
                ReleaseComObject(entry.Workbook)
                entry.Workbook = Nothing
            End Try
        Next
        _workbooks.Clear()
        ShutdownExcelApplication()
    End Sub

    Private Sub EnsureExcelApplication()
        If _excelApplication IsNot Nothing Then
            Return
        End If

        Dim createdApplication As Object = Nothing
        Try
            createdApplication = CreateObject("Excel.Application")
            createdApplication.Visible = True
            createdApplication.DisplayAlerts = False
            createdApplication.UserControl = False

            Dim windowHandle As New IntPtr(CLng(createdApplication.Hwnd))
            Dim processId As UInteger
            If windowHandle = IntPtr.Zero OrElse GetWindowThreadProcessId(windowHandle, processId) = 0 OrElse processId = 0 Then
                Throw New InvalidOperationException("The owned Excel process ID could not be determined.")
            End If

            _excelApplication = createdApplication
            _ownedExcelPid = CInt(processId)
            createdApplication = Nothing
            _ownedProcessObserver?.Invoke("Excel", _ownedExcelPid.Value)
        Catch
            If createdApplication IsNot Nothing Then
                Try
                    createdApplication.Quit()
                Catch
                    ' Best-effort cleanup of the newly created Excel instance.
                End Try
            End If
            ReleaseComObject(createdApplication)
            If _excelApplication IsNot Nothing Then
                ShutdownExcelApplication()
            End If
            Throw
        End Try
    End Sub

    Private Sub ShutdownExcelApplication()
        If _excelApplication IsNot Nothing Then
            Try
                _excelApplication.Quit()
            Catch
                ' The parent process can terminate only the recorded owned PID if needed.
            Finally
                ReleaseComObject(_excelApplication)
                _excelApplication = Nothing
            End Try
        End If

        _ownedExcelPid = Nothing
        GC.Collect()
        GC.WaitForPendingFinalizers()
        GC.Collect()
        GC.WaitForPendingFinalizers()
    End Sub

    Private Function CreateWorkbookResult(entry As WorkbookEntry, status As String) As JsonObject
        Dim result As JsonObject = CreateWorkbookInfo(entry)
        result("Success") = True
        result("Message") = If(status = "Opened", "Workbook was opened.", "Workbook is already open.")
        result("Status") = status
        Return result
    End Function

    Private Function CreateOpenWorkbookArray() As JsonArray
        Dim workbooks As New JsonArray()
        For Each entry As WorkbookEntry In _workbooks.Values
            workbooks.Add(CreateWorkbookInfo(entry))
        Next
        Return workbooks
    End Function

    Private Function GetVbaProject(fileName As String) As Object
        For Each entry As WorkbookEntry In _workbooks.Values
            If String.Equals(CStr(entry.Workbook.Name), fileName, StringComparison.Ordinal) Then
                Return entry.Workbook.VBProject
            End If
        Next
        Throw New KeyNotFoundException($"Workbook was not found: {fileName}")
    End Function

    Private Function FindWorkbookByPath(filePath As String) As WorkbookEntry
        For Each entry As WorkbookEntry In _workbooks.Values
            If String.Equals(entry.FullPath, filePath, StringComparison.OrdinalIgnoreCase) Then
                Return entry
            End If
        Next
        Return Nothing
    End Function

    Private Function GetWorkbook(fileName As String) As Object
        For Each entry As WorkbookEntry In _workbooks.Values
            If String.Equals(CStr(entry.Workbook.Name), fileName, StringComparison.Ordinal) Then
                Return entry.Workbook
            End If
        Next
        Throw New KeyNotFoundException($"Workbook was not found: {fileName}")
    End Function

    Private Shared Sub ValidateRangeSize(rowCount As Integer, columnCount As Integer)
        Dim cellCount As Long = CLng(rowCount) * CLng(columnCount)
        If rowCount <= 0 OrElse columnCount <= 0 OrElse cellCount > MaximumRangeCellCount Then
            Throw New ArgumentOutOfRangeException(
                "Address",
                $"A range must contain between 1 and {MaximumRangeCellCount} cells.")
        End If
    End Sub

    Private Shared Sub ValidateValueMatrix(values As JsonArray, rowCount As Integer, columnCount As Integer)
        If values Is Nothing OrElse values.Count <> rowCount Then
            Throw New ArgumentException($"Values must contain exactly {rowCount} row(s).", "Values")
        End If
        For rowIndex As Integer = 0 To values.Count - 1
            Dim rowValues As JsonArray = TryCast(values(rowIndex), JsonArray)
            If rowValues Is Nothing OrElse rowValues.Count <> columnCount Then
                Throw New ArgumentException(
                    $"Values row {rowIndex + 1} must contain exactly {columnCount} value(s).",
                    "Values")
            End If
        Next
    End Sub

    Private Shared Function ToJsonCellValue(value As Object) As JsonNode
        If value Is Nothing Then
            Return Nothing
        End If
        If TypeOf value Is ErrorWrapper Then
            Return New JsonObject From {
                {"Type", "Error"},
                {"Code", DirectCast(value, ErrorWrapper).ErrorCode}
            }
        End If
        If TypeOf value Is Boolean Then
            Return JsonValue.Create(CBool(value))
        End If
        If TypeOf value Is String OrElse TypeOf value Is Char Then
            Return JsonValue.Create(CStr(value))
        End If
        If TypeOf value Is DateTime Then
            Return JsonValue.Create(DirectCast(value, DateTime).ToString("O"))
        End If
        If TypeOf value Is Byte OrElse TypeOf value Is SByte OrElse
            TypeOf value Is Short OrElse TypeOf value Is UShort OrElse
            TypeOf value Is Integer OrElse TypeOf value Is UInteger OrElse
            TypeOf value Is Long OrElse TypeOf value Is ULong OrElse
            TypeOf value Is Single OrElse TypeOf value Is Double OrElse
            TypeOf value Is Decimal Then

            Return JsonValue.Create(Convert.ToDouble(value, Globalization.CultureInfo.InvariantCulture))
        End If
        Return JsonValue.Create(CStr(value))
    End Function

    Private Shared Function GetRangeArrayValue(
        values As Object,
        rowCount As Integer,
        columnCount As Integer,
        rowOffset As Integer,
        columnOffset As Integer) As Object

        If rowCount = 1 AndAlso columnCount = 1 Then
            Return values
        End If
        Return DirectCast(values, Array).GetValue(rowOffset, columnOffset)
    End Function

    Private Shared Function ToRelativeCellAddress(rowNumber As Integer, columnNumber As Integer) As String
        Dim columnName As String = String.Empty
        Dim remaining As Integer = columnNumber
        Do While remaining > 0
            remaining -= 1
            columnName = ChrW(AscW("A"c) + (remaining Mod 26)) & columnName
            remaining \= 26
        Loop
        Return columnName & rowNumber.ToString(Globalization.CultureInfo.InvariantCulture)
    End Function

    Private Shared Function FromJsonCellValue(value As JsonNode) As Object
        If value Is Nothing Then
            Return Nothing
        End If
        Select Case value.GetValueKind()
            Case JsonValueKind.String
                Return value.GetValue(Of String)()
            Case JsonValueKind.Number
                Return value.GetValue(Of Double)()
            Case JsonValueKind.True
                Return True
            Case JsonValueKind.False
                Return False
            Case JsonValueKind.Null
                Return Nothing
            Case Else
                Throw New ArgumentException("Cell values must be strings, numbers, booleans, or null.", "Values")
        End Select
    End Function

    Private Sub EnsureWorkbookIsOpen(fileName As String)
        For Each entry As WorkbookEntry In _workbooks.Values
            If String.Equals(CStr(entry.Workbook.Name), fileName, StringComparison.Ordinal) Then
                Return
            End If
        Next
        Throw New KeyNotFoundException($"Workbook was not found: {fileName}")
    End Sub

    Private Function GetOwnedProcessIdList() As IReadOnlyList(Of Integer)
        If _ownedExcelPid.HasValue Then
            Return New Integer() {_ownedExcelPid.Value}
        End If
        Return Array.Empty(Of Integer)()
    End Function

    Private Shared Function CreateMacroResult(resultEntry As MacroResultEntry) As JsonObject
        Return New JsonObject From {
            {"Success", Not String.Equals(resultEntry.Status, "Error", StringComparison.Ordinal)},
            {"RequestId", resultEntry.RequestId},
            {"Status", resultEntry.Status},
            {"Result", resultEntry.Result},
            {"Error", resultEntry.Error}
        }
    End Function

    Private Function GetVbaComponent(fileName As String, moduleName As String) As Object
        Dim project As Object = Nothing
        Dim components As Object = Nothing
        Try
            project = GetVbaProject(fileName)
            components = project.VBComponents
            Return GetVbaComponent(components, moduleName)
        Finally
            ReleaseComObject(components)
            ReleaseComObject(project)
        End Try
    End Function

    Private Function GetVbaComponent(components As Object, moduleName As String) As Object
        For index As Integer = 1 To CInt(components.Count)
            Dim component As Object = components.Item(index)
            If String.Equals(CStr(component.Name), moduleName, StringComparison.Ordinal) Then
                Return component
            End If
            ReleaseComObject(component)
        Next
        Throw New KeyNotFoundException($"VBA module was not found: {moduleName}")
    End Function

    Private Shared Function GetModuleTypeName(moduleType As Integer) As String
        Select Case moduleType
            Case 1
                Return "Standard"
            Case 2
                Return "ClassModule"
            Case 3
                Return "UserForm"
            Case 100
                Return "Document"
            Case Else
                Return $"Unknown({moduleType})"
        End Select
    End Function

    Private Shared Function GetExportExtension(moduleType As Integer) As String
        Select Case moduleType
            Case 1
                Return ".bas"
            Case 2
                Return ".cls"
            Case 3
                Return ".frm"
            Case 100
                Return ".dcm"
            Case Else
                Return ".bas"
        End Select
    End Function

    Private Shared Function IsVbaFileExtension(extension As String) As Boolean
        Return extension.Equals(".bas", StringComparison.OrdinalIgnoreCase) OrElse
            extension.Equals(".cls", StringComparison.OrdinalIgnoreCase) OrElse
            extension.Equals(".frm", StringComparison.OrdinalIgnoreCase) OrElse
            extension.Equals(".frx", StringComparison.OrdinalIgnoreCase) OrElse
            extension.Equals(".dcm", StringComparison.OrdinalIgnoreCase)
    End Function

    Private Shared Function GetImportModuleType(extension As String) As String
        If extension.Equals(".bas", StringComparison.OrdinalIgnoreCase) Then
            Return "Standard"
        End If
        If extension.Equals(".cls", StringComparison.OrdinalIgnoreCase) Then
            Return "ClassModule"
        End If
        If extension.Equals(".frm", StringComparison.OrdinalIgnoreCase) Then
            Return "Form"
        End If
        If extension.Equals(".dcm", StringComparison.OrdinalIgnoreCase) Then
            Return "Document"
        End If
        Return Nothing
    End Function

    Private Shared Sub TryRemoveComponent(project As Object, moduleName As String)
        Dim components As Object = Nothing
        Dim component As Object = Nothing
        Try
            components = project.VBComponents
            component = components.Item(moduleName)
            components.Remove(component)
            Thread.Sleep(300)
        Catch
            ' A missing component does not prevent importing the new component.
        Finally
            ReleaseComObject(component)
            ReleaseComObject(components)
        End Try
    End Sub

    Private Shared Function ExtractCodeFromDocumentModule(text As String) As String
        Dim lines As String() = text.Replace(vbCrLf, vbLf).Replace(vbCr, vbLf).Split(ControlChars.Lf)
        Dim code As New List(Of String)()
        Dim inCode As Boolean = False
        Dim inDesigner As Boolean = False

        For Each line As String In lines
            If Not inCode Then
                Dim stripped As String = line.Trim()
                If inDesigner Then
                    If stripped.Equals("END", StringComparison.Ordinal) Then
                        inDesigner = False
                    End If
                    Continue For
                End If
                If stripped.StartsWith("Attribute ", StringComparison.OrdinalIgnoreCase) OrElse
                    stripped.StartsWith("VERSION ", StringComparison.OrdinalIgnoreCase) Then
                    Continue For
                End If
                If stripped.Equals("BEGIN", StringComparison.Ordinal) Then
                    inDesigner = True
                    Continue For
                End If
                inCode = True
            End If
            code.Add(line)
        Next

        While code.Count > 0 AndAlso String.IsNullOrWhiteSpace(code(code.Count - 1))
            code.RemoveAt(code.Count - 1)
        End While
        Return String.Join(vbLf, code)
    End Function

    Private Function CreateWorkbookInfo(entry As WorkbookEntry) As JsonObject
        Return New JsonObject From {
            {"Name", CStr(entry.Workbook.Name)},
            {"Path", CStr(entry.Workbook.FullName)}
        }
    End Function

    Private Shared Sub ReleaseComObject(comObject As Object)
        If comObject Is Nothing Then
            Return
        End If

        Try
            If Marshal.IsComObject(comObject) Then
                Marshal.FinalReleaseComObject(comObject)
            End If
        Catch ex As InvalidComObjectException
            ' The RCW has already been released.
        End Try
    End Sub

    Public Sub Dispose() Implements IDisposable.Dispose
        Shutdown()
    End Sub
End Class
