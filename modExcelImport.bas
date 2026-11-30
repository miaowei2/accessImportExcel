Option Compare Database
Option Explicit

Private Const lngADO_INTEGER As Long = 3
Private Const lngADO_BOOLEAN As Long = 11
Private Const lngADO_DECIMAL As Long = 14
Private Const lngADO_UNICODE_TEXT As Long = 202
Private Const lngADO_UNICODE_LONG_TEXT As Long = 203
Private Const lngADO_TIMESTAMP As Long = 135
Private Const lngADO_EXECUTE_NO_RECORDS As Long = 128
Private Const strMASTER_PREFIX As String = "M|"
Private Const strDETAIL_PREFIX As String = "D|"
Private Const strGROUP_SEPARATOR As String = "|EI|"
Public Type typImportColumn
    strFieldName As String
    lngSourceColumnIndex As Long
    lngFieldType As Long
    lngFieldSize As Long
    bytPrecision As Byte
    bytScale As Byte
    strSqlType As String
    blnRequired As Boolean
    strRole As String
End Type
Private mobjExcelApplication As Object
Private mobjWorkbook As Object
Private mblnImportBusy As Boolean
Private mblnCancelRequested As Boolean
Private mlngExcelDateOffset As Long
Private mblnMappingReady As Boolean
Private mobjServerConnections As Object
Private mstrLanguage As String
Private mblnDetailMode As Boolean

Public Function EI_Language() As String
    If Len(mstrLanguage) = 0 Then
        mstrLanguage = EI_SavedLanguage()
    End If
    EI_Language = mstrLanguage
End Function

Private Function EI_SavedLanguage() As String
    On Error GoTo NotSaved
    EI_SavedLanguage = LCase$(CStr(CurrentProject.Properties("EI_Language").Value))
    If EI_SavedLanguage <> "zh" Then
        EI_SavedLanguage = "en"
    End If
    Exit Function
NotSaved:
    EI_SavedLanguage = "en"
End Function

Public Sub EI_SetLanguage(ByVal strLanguage As String)
    strLanguage = LCase$(Trim$(strLanguage))
    If strLanguage = "zh-cn" Or strLanguage = "cn" Or strLanguage = "chinese" Then
        strLanguage = "zh"
    ElseIf strLanguage = "en-us" Or strLanguage = "english" Then
        strLanguage = "en"
    End If
    If strLanguage <> "en" And strLanguage <> "zh" Then
        Err.Raise vbObjectError + 2142, "ExcelImport.Language", "Language must be ""en"" or ""zh"". / 语言只能是 ""en"" 或 ""zh""。"
    End If
    EI_SaveLanguage strLanguage
    mstrLanguage = strLanguage
    EI_ApplyOpenFormsLanguage
End Sub

Private Sub EI_SaveLanguage(ByVal strLanguage As String)
    On Error GoTo AddProperty
    CurrentProject.Properties("EI_Language").Value = strLanguage
    Exit Sub
AddProperty:
    CurrentProject.Properties.Add "EI_Language", strLanguage
End Sub

Public Function EI_ToggleLanguage() As Boolean
    On Error GoTo Failed
    If mblnImportBusy Then
        Exit Function
    End If
    If EI_Language() = "zh" Then
        EI_SetLanguage "en"
    Else
        EI_SetLanguage "zh"
    End If
    EI_ToggleLanguage = True
    Exit Function
Failed:
    MsgBox Err.Description, vbExclamation, EI_Text("Language", "语言")
End Function

' Returns the message for the current language; English is the default.
Public Function EI_Text(ByVal strEnglish As String, ByVal strChinese As String) As String
    If EI_Language() = "zh" Then
        EI_Text = strChinese
    Else
        EI_Text = strEnglish
    End If
End Function

Public Function EI_Format(ByVal strTemplate As String, ParamArray varValues() As Variant) As String
    Dim lngValueIndex As Long
    EI_Format = strTemplate
    For lngValueIndex = LBound(varValues) To UBound(varValues)
        EI_Format = Replace(EI_Format, "{" & lngValueIndex & "}", CStr(Nz(varValues(lngValueIndex), "")))
    Next
End Function

' Uses Access's own connection so exclusive-mode databases can still be written.
Public Function EI_LocalConnection() As Object
    Set EI_LocalConnection = CurrentProject.Connection
End Function

Private Function EI_IsProjectConnection(ByVal objConnection As Object) As Boolean
    EI_IsProjectConnection = (objConnection Is CurrentProject.Connection)
End Function

Public Sub EI_RefreshMapForm()
    If CurrentProject.AllForms(strIMPORT_FORM_NAME).IsLoaded Then
        DBEngine.Idle dbRefreshCache
        Forms(strIMPORT_FORM_NAME)!sfrDetail.Form.Requery
    End If
End Sub

' Prevents the same target field from being selected for two Excel columns.
Public Function EI_MapFieldUsed(ByVal frmMap As Access.Form) As Boolean
    Dim rstMap As Object
    Dim strFieldName As String
    strFieldName = CStr(Nz(frmMap!cboAccFld, ""))
    If Len(strFieldName) = 0 Then
        Exit Function
    End If
    Set rstMap = frmMap.RecordsetClone
    If rstMap.RecordCount > 0 Then
        rstMap.MoveFirst
    End If
    Do Until rstMap.EOF
        If rstMap!ColIndex <> frmMap!txtIndex Then
            If StrComp(CStr(Nz(rstMap!AccessField, "")), strFieldName, vbTextCompare) = 0 Then
                EI_MapFieldUsed = True
                MsgBox EI_Format(EI_Text("Target field ""{0}"" is already mapped to column {1}.", "目标字段“{0}”已映射到第 {1} 列。"), EI_FieldDisplay(strFieldName), rstMap!ColLetter), vbExclamation, EI_Text("Field mapping", "字段映射")
                Exit Function
            End If
        End If
        rstMap.MoveNext
    Loop
End Function

' A document key can only be a master-table column.
Public Function EI_MapFieldChanged(ByVal frmMap As Access.Form) As Boolean
    frmMap!chkSkip = IsNull(frmMap!cboAccFld)
    If Left$(CStr(Nz(frmMap!cboAccFld, "")), 2) <> strMASTER_PREFIX Then
        frmMap!chkKey = False
    End If
    EI_MapFieldChanged = True
End Function

Public Function EI_IsDetailMode() As Boolean
    EI_IsDetailMode = mblnDetailMode
End Function

Private Function EI_FieldDisplay(ByVal strMappedField As String) As String
    If Left$(strMappedField, 2) = strMASTER_PREFIX Then
        EI_FieldDisplay = EI_Text("Master", "主表") & " · " & Mid$(strMappedField, 3)
    ElseIf Left$(strMappedField, 2) = strDETAIL_PREFIX Then
        EI_FieldDisplay = EI_Text("Detail", "子表") & " · " & Mid$(strMappedField, 3)
    Else
        EI_FieldDisplay = strMappedField
    End If
End Function

' Marker row above the header in a master-detail template.
Private Function EI_MarkerRole(ByVal varValue As Variant) As String
    Dim strMarker As String
    If IsError(varValue) Or IsEmpty(varValue) Or IsNull(varValue) Then Exit Function
    strMarker = LCase$(Replace(Replace(Replace(Trim$(CStr(varValue)), " ", ""), "（", "("), "）", ")"))
    Select Case strMarker
        Case "主表键", "主表(键)", "单据键", "masterkey", "master(key)", "key"
            EI_MarkerRole = "KEY"
        Case "主表", "表头", "master", "header"
            EI_MarkerRole = "MASTER"
        Case "子表", "明细", "detail", "line"
            EI_MarkerRole = "DETAIL"
    End Select
End Function

Private Function EI_Command(ByVal objConnection As Object, ByVal strSql As String) As Object
    Dim objCommand As Object
    Set objCommand = CreateObject("ADODB.Command")
    Set objCommand.ActiveConnection = objConnection
    objCommand.CommandType = 1
    objCommand.CommandTimeout = 120
    objCommand.CommandText = strSql
    Set EI_Command = objCommand
End Function

Private Sub EI_AddParameter(ByVal objCommand As Object, ByVal lngAdoDataType As Long, ByVal varParameterValue As Variant, Optional ByVal lngParameterSize As Long = 0, Optional ByVal bytParameterPrecision As Byte = 0, Optional ByVal bytParameterScale As Byte = 0)
    Dim objParameter As Object
    ' Reading Parameters.Count before Append triggers automatic parameter discovery.
    If lngAdoDataType = lngADO_UNICODE_TEXT Or lngAdoDataType = lngADO_UNICODE_LONG_TEXT Then
        If Not IsNull(varParameterValue) Then
            If Len(CStr(varParameterValue)) > lngParameterSize Then lngParameterSize = Len(CStr(varParameterValue))
        End If
        If lngParameterSize < 1 Then lngParameterSize = 1
        Set objParameter = objCommand.CreateParameter(, lngAdoDataType, 1, lngParameterSize)
    Else
        Set objParameter = objCommand.CreateParameter(, lngAdoDataType, 1)
    End If
    If lngAdoDataType = lngADO_DECIMAL Or lngAdoDataType = 131 Then
        objParameter.Precision = bytParameterPrecision
        objParameter.NumericScale = bytParameterScale
    End If
    objParameter.Value = varParameterValue
    objCommand.Parameters.Append objParameter
End Sub

Public Sub EI_Execute(ByVal objConnection As Object, ByVal strSql As String)
    objConnection.Execute strSql, , lngADO_EXECUTE_NO_RECORDS
End Sub

Public Sub EI_CloseConnection(ByRef objConnection As Object)
    If Not objConnection Is Nothing Then
        If Not EI_IsProjectConnection(objConnection) Then
            If objConnection.State <> 0 Then
                objConnection.Close
            End If
        End If
        Set objConnection = Nothing
    End If
End Sub

Public Sub EI_SetSqlServerConnection(ByVal strAccessTableName As String, ByVal strConnectionString As String)
    If mblnImportBusy Then Err.Raise vbObjectError + 2130, , EI_Text("The database connection cannot be changed during an import.", "导入期间不能更换数据库连接。")
    If mobjServerConnections Is Nothing Then
        Set mobjServerConnections = CreateObject("Scripting.Dictionary")
        mobjServerConnections.CompareMode = vbTextCompare
    End If
    If Len(strConnectionString) = 0 Then
        If mobjServerConnections.Exists(strAccessTableName) Then mobjServerConnections.Remove strAccessTableName
    Else
        mobjServerConnections(strAccessTableName) = strConnectionString
    End If
    mblnMappingReady = False
End Sub

Public Function EI_Q(ByVal strObjectName As String) As String
    If InStr(strObjectName, "]") > 0 Then
        Err.Raise vbObjectError + 2100, "ExcelImport", EI_Text("Object names cannot contain a right square bracket: ", "对象名称不能包含右方括号：") & strObjectName
    End If
    EI_Q = "[" & strObjectName & "]"
End Function

Private Function EI_Supported(ByVal fldField As DAO.Field) As Boolean
    If (fldField.Attributes And dbAutoIncrField) <> 0 Then Exit Function
    If Len(EI_Property(fldField, "Expression")) > 0 Then Exit Function
    Select Case fldField.Type
        Case dbBoolean, dbByte, dbInteger, dbLong, dbCurrency, dbSingle, dbDouble, dbDate, dbText, dbMemo, 16, 20
            EI_Supported = True
    End Select
End Function

Private Function EI_Property(ByVal objAccessObject As Object, ByVal strPropertyName As String) As String
    Dim prpFieldProperty As DAO.Property
    For Each prpFieldProperty In objAccessObject.Properties
        If prpFieldProperty.Name = strPropertyName Then
            EI_Property = Nz(prpFieldProperty.Value, "")
            Exit Function
        End If
    Next
End Function

Private Function EI_ServerTable(ByVal strSourceTableName As String) As String
    Dim varTableNameParts As Variant
    varTableNameParts = Split(strSourceTableName, ".")
    If UBound(varTableNameParts) = 0 Then
        EI_ServerTable = EI_Q(CStr(varTableNameParts(0)))
    ElseIf UBound(varTableNameParts) = 1 Then
        EI_ServerTable = EI_Q(CStr(varTableNameParts(0))) & "." & EI_Q(CStr(varTableNameParts(1)))
    Else
        Err.Raise vbObjectError + 2131, , EI_Text("The SQL Server source table must be schema.table; cross-database and four-part names are not supported.", "SQL Server 源表名应为 schema.table，不支持跨库或四段表名。")
    End If
End Function

Private Function EI_TargetMetadata(ByVal tdfTargetTable As DAO.TableDef, ByRef objTargetConnection As Object, ByRef blnSqlServer As Boolean) As Object
    Dim objFieldMetadata As Object
    Dim objFieldInfo As Object
    Dim objCommand As Object
    Dim rstData As Object
    Dim fldField As DAO.Field
    Dim strConnectionString As String
    Dim strDataType As String
    Dim strSqlType As String
    Dim lngFieldSize As Long
    Dim lngFieldType As Long
    Set objFieldMetadata = CreateObject("Scripting.Dictionary")
    objFieldMetadata.CompareMode = vbTextCompare
    blnSqlServer = (tdfTargetTable.Attributes And dbAttachedODBC) <> 0
    If Not blnSqlServer Then
        If Len(tdfTargetTable.Connect) > 0 And Left$(tdfTargetTable.Connect, 10) <> ";DATABASE=" Then
            Err.Raise vbObjectError + 2113, , EI_Text("Only local Access tables, linked Access back-end tables and SQL Server ODBC linked tables are supported.", "只支持本地 Access 表、Access 后端链接表及 SQL Server ODBC 链接表。")
        End If
        Set objTargetConnection = EI_LocalConnection()
        Set rstData = objTargetConnection.Execute("SELECT * FROM " & EI_Q(tdfTargetTable.Name) & " WHERE 1=0")
        For Each fldField In tdfTargetTable.Fields
            Set objFieldInfo = CreateObject("Scripting.Dictionary")
            objFieldInfo.Add "Name", fldField.Name
            objFieldInfo.Add "FieldType", CLng(fldField.Type)
            objFieldInfo.Add "Size", CLng(fldField.Size)
            objFieldInfo.Add "Precision", 28
            objFieldInfo.Add "Scale", 0
            If fldField.Type = 20 Then
                objFieldInfo("Precision") = CLng(rstData.Fields(fldField.Name).Precision)
                objFieldInfo("Scale") = CLng(rstData.Fields(fldField.Name).NumericScale)
            End If
            objFieldInfo.Add "Required", fldField.Required
            objFieldInfo.Add "Default", Len(Nz(fldField.DefaultValue, "")) > 0
            objFieldInfo.Add "Writable", (fldField.Attributes And dbAutoIncrField) = 0 And Len(EI_Property(fldField, "Expression")) = 0
            objFieldInfo.Add "Supported", EI_Supported(fldField)
            objFieldInfo.Add "Identity", (fldField.Attributes And dbAutoIncrField) <> 0
            objFieldInfo.Add "SqlType", ""
            objFieldMetadata.Add fldField.Name, objFieldInfo
        Next
        rstData.Close
        Set EI_TargetMetadata = objFieldMetadata
        Exit Function
    End If
    If Not mobjServerConnections Is Nothing Then
        If mobjServerConnections.Exists(tdfTargetTable.Name) Then strConnectionString = mobjServerConnections(tdfTargetTable.Name)
    End If
    If Len(strConnectionString) = 0 Then
        If Left$(tdfTargetTable.Connect, 5) <> "ODBC;" Then Err.Raise vbObjectError + 2132, , EI_Text("The ODBC connection cannot be read. Call EI_SetSqlServerConnection to configure a direct ADO connection.", "无法读取 ODBC 连接，请调用 EI_SetSqlServerConnection 配置直连 ADO 连接。")
        strConnectionString = "Provider=MSDASQL;" & Mid$(tdfTargetTable.Connect, 6)
    End If
    Set objTargetConnection = CreateObject("ADODB.Connection")
    objTargetConnection.ConnectionTimeout = 15
    objTargetConnection.CommandTimeout = 120
    objTargetConnection.Open strConnectionString
    Set rstData = objTargetConnection.Execute("SELECT CAST(SERVERPROPERTY('ProductVersion') AS nvarchar(128)) AS Version")
    If rstData.EOF Then Err.Raise vbObjectError + 2133, , EI_Text("The ODBC back end is not a supported SQL Server.", "ODBC 后端不是支持的 SQL Server。")
    If IsNull(rstData.Fields(0).Value) Then Err.Raise vbObjectError + 2133, , EI_Text("The SQL Server back end cannot be identified.", "无法识别 SQL Server 后端。")
    rstData.Close
    EI_ServerTable tdfTargetTable.SourceTableName
    Set objCommand = EI_Command(objTargetConnection, "SELECT c.name,t.name AS TypeName,c.max_length,c.precision,c.scale,c.is_nullable,c.is_identity,c.is_computed,c.default_object_id,COLUMNPROPERTY(c.object_id,c.name,'GeneratedAlwaysType') AS GeneratedType FROM sys.columns AS c INNER JOIN sys.types AS t ON c.system_type_id=t.user_type_id WHERE c.object_id=OBJECT_ID(?) AND OBJECTPROPERTY(c.object_id,'IsUserTable')=1 ORDER BY c.column_id")
    EI_AddParameter objCommand, lngADO_UNICODE_TEXT, tdfTargetTable.SourceTableName, 776
    Set rstData = objCommand.Execute
    If rstData.EOF Then Err.Raise vbObjectError + 2134, , EI_Text("The SQL Server user table was not found, or you cannot read its structure.", "未找到 SQL Server 用户表或没有读取表结构的权限。")
    Do Until rstData.EOF
        strDataType = LCase$(CStr(rstData!TypeName))
        lngFieldSize = CLng(rstData!max_length)
        lngFieldType = 0
        strSqlType = strDataType
        Select Case strDataType
            Case "bit": lngFieldType = dbBoolean
            Case "tinyint": lngFieldType = dbByte
            Case "smallint": lngFieldType = dbInteger
            Case "int": lngFieldType = dbLong
            Case "bigint": lngFieldType = 16
            Case "money", "smallmoney": lngFieldType = dbCurrency
            Case "real": lngFieldType = dbSingle
            Case "float": lngFieldType = dbDouble
            Case "decimal", "numeric"
                lngFieldType = 20
                strSqlType = strDataType & "(" & rstData!precision & "," & rstData!scale & ")"
            Case "date", "datetime", "smalldatetime", "datetime2"
                lngFieldType = dbDate
                If strDataType = "datetime2" Then strSqlType = strDataType & "(" & rstData!scale & ")"
            Case "nvarchar", "nchar", "varchar", "char"
                lngFieldType = dbText
                If strDataType = "nvarchar" Or strDataType = "nchar" Then
                    If lngFieldSize > 0 Then lngFieldSize = lngFieldSize \ 2
                End If
                If lngFieldSize = -1 Then
                    lngFieldType = dbMemo
                    strSqlType = strDataType & "(max)"
                    lngFieldSize = 0
                Else
                    strSqlType = strDataType & "(" & lngFieldSize & ")"
                End If
            Case "text", "ntext"
                lngFieldType = dbMemo
                lngFieldSize = 0
                If strDataType = "text" Then
                    strSqlType = "varchar(max)"
                Else
                    strSqlType = "nvarchar(max)"
                End If
        End Select
        Set objFieldInfo = CreateObject("Scripting.Dictionary")
        objFieldInfo.Add "Name", CStr(rstData!name)
        objFieldInfo.Add "FieldType", lngFieldType
        objFieldInfo.Add "Size", lngFieldSize
        objFieldInfo.Add "Precision", CLng(rstData!precision)
        objFieldInfo.Add "Scale", CLng(rstData!scale)
        objFieldInfo.Add "Required", Not CBool(rstData!is_nullable)
        objFieldInfo.Add "Default", CLng(rstData!default_object_id) <> 0
        objFieldInfo.Add "Writable", Not CBool(rstData!is_identity) And Not CBool(rstData!is_computed) And Nz(rstData!GeneratedType, 0) = 0 And strDataType <> "timestamp" And strDataType <> "rowversion"
        objFieldInfo.Add "Supported", lngFieldType <> 0 And CBool(objFieldInfo("Writable"))
        objFieldInfo.Add "Identity", CBool(rstData!is_identity)
        objFieldInfo.Add "SqlType", strSqlType
        objFieldMetadata.Add CStr(rstData!name), objFieldInfo
        rstData.MoveNext
    Loop
    rstData.Close
    Set EI_TargetMetadata = objFieldMetadata
End Function

Private Function EI_MetadataAllows(ByVal objFieldMetadata As Object, ByVal strFieldName As String) As Boolean
    If objFieldMetadata.Exists(strFieldName) Then EI_MetadataAllows = CBool(objFieldMetadata(strFieldName)("Supported"))
End Function

Private Function EI_ColumnLetter(ByVal lngColumnIndex As Long) As String
    Do While lngColumnIndex > 0
        lngColumnIndex = lngColumnIndex - 1
        EI_ColumnLetter = Chr$(65 + lngColumnIndex Mod 26) & EI_ColumnLetter
        lngColumnIndex = lngColumnIndex \ 26
    Loop
End Function

Private Sub EI_Status(ByVal strMessage As String)
    If CurrentProject.AllForms(strIMPORT_FORM_NAME).IsLoaded Then
        Forms(strIMPORT_FORM_NAME)!lblStatus.Caption = strMessage
        Forms(strIMPORT_FORM_NAME).Repaint
    End If
End Sub

Private Sub EI_CheckCancel()
    DoEvents
    If mblnCancelRequested Then Err.Raise vbObjectError + 2101, "ExcelImport", EI_Text("Import cancelled; nothing was written to the target table.", "已取消；本批次未写入目标表。")
End Sub

Public Function EI_IsBusy() As Boolean
    EI_IsBusy = mblnImportBusy
End Function

Public Function EI_Cancel() As Boolean
    mblnCancelRequested = True
    EI_Status EI_Text("Cancelling; please wait for the current step to finish...", "正在取消，请等待当前步骤结束...")
    EI_Cancel = True
End Function

Public Function EI_Close() As Boolean
    On Error GoTo Failed
    If mblnImportBusy Then
        EI_Cancel
        Exit Function
    End If
    EI_ReleaseExcel
    DoCmd.Close acForm, strIMPORT_FORM_NAME
    EI_Close = True
    Exit Function
Failed:
    MsgBox Err.Description, vbExclamation, EI_Text("Close import form", "关闭导入窗体")
End Function

Public Sub EI_ReleaseExcel()
    If Not mobjWorkbook Is Nothing Then
        mobjWorkbook.Close False
        Set mobjWorkbook = Nothing
    End If
    If Not mobjExcelApplication Is Nothing Then
        mobjExcelApplication.Quit
        Set mobjExcelApplication = Nothing
    End If
End Sub

Public Function EI_Load() As Boolean
    On Error GoTo Failed
    Dim dbsDatabase As DAO.Database
    Dim tdfTargetTable As DAO.TableDef
    Dim frmImport As Access.Form
    Dim objConnection As Object
    Dim strMessage As String
    Set frmImport = Forms(strIMPORT_FORM_NAME)
    Set dbsDatabase = CurrentDb
    mblnMappingReady = False
    EI_ApplyImportFormLanguage frmImport
    Set objConnection = EI_LocalConnection()
    EI_RequireImportTables objConnection
    EI_Execute objConnection, "DELETE FROM tblEI_Map"
    frmImport!cboTableName.RowSource = ""
    frmImport!cboSheetName.RowSource = ""
    frmImport!cboSheetName.Enabled = False
    frmImport!cboDetailTable.RowSource = ""
    frmImport!cboLinkField.RowSource = ""
    mblnDetailMode = False
    frmImport!sfrDetail.Form!chkKey.ColumnHidden = True
    For Each tdfTargetTable In dbsDatabase.TableDefs
        If Left$(tdfTargetTable.Name, 4) <> "MSys" And Left$(tdfTargetTable.Name, 5) <> "tblEI" And Left$(tdfTargetTable.Name, 4) <> "USys" And Left$(tdfTargetTable.Name, 1) <> "~" Then
            If (tdfTargetTable.Attributes And dbHiddenObject) = 0 Then
                frmImport!cboTableName.AddItem """" & Replace(tdfTargetTable.Name, """", """""") & """"
                frmImport!cboDetailTable.AddItem """" & Replace(tdfTargetTable.Name, """", """""") & """"
            End If
        End If
    Next
    If Len(Nz(frmImport.OpenArgs, "")) > 0 Then
        If Not EI_TableExists(objConnection, CStr(frmImport.OpenArgs)) Then
            Err.Raise vbObjectError + 2102, , EI_Text("The target table passed in OpenArgs does not exist.", "OpenArgs 指定的目标表不存在。")
        End If
        frmImport!cboTableName = frmImport.OpenArgs
        frmImport!cboTableName.Enabled = False
    End If
    EI_CloseConnection objConnection
    EI_RefreshMapForm
    EI_Status EI_Text("Select a target table and an Excel file, then confirm the field mapping.", "请选择目标表和 Excel 文件，然后确认字段映射。")
    EI_Load = True
    If Len(Nz(frmImport.OpenArgs, "")) > 0 Then
        ' Same as the old form: a preset target table goes straight to file selection.
        frmImport.Visible = True
        EI_Browse
    End If
    Exit Function
Failed:
    strMessage = Err.Description
    On Error GoTo CleanupFailed
    EI_CloseConnection objConnection
    MsgBox strMessage, vbCritical, EI_Text("Initialize import", "初始化导入")
    Exit Function
CleanupFailed:
    MsgBox strMessage & vbCrLf & EI_Text("Releasing the connection also failed: ", "释放连接失败：") & Err.Description, vbCritical, EI_Text("Initialize import", "初始化导入")
End Function

Public Function EI_Browse() As Boolean
    On Error GoTo Failed
    Dim strFileName As String
    Dim strMessage As String
    If mblnImportBusy Then Exit Function
    With Application.FileDialog(3)
        .AllowMultiSelect = False
        .Title = EI_Text("Choose Excel file", "选择 Excel 文件")
        .Filters.Clear
        .Filters.Add EI_Text("Excel workbooks", "Excel 工作簿"), "*.xls;*.xlsx;*.xlsm;*.xlsb"
        If .Show = 0 Then Exit Function
        strFileName = .SelectedItems(1)
    End With
    EI_OpenWorkbook strFileName
    EI_Map
    EI_Browse = True
    Exit Function
Failed:
    strMessage = Err.Description
    EI_ReportCleanup
    MsgBox strMessage, vbCritical, EI_Text("Open Excel", "打开 Excel 失败")
End Function

Public Sub EI_OpenWorkbook(ByVal strFileName As String)
    Dim frmImport As Access.Form
    Dim objWorksheet As Object
    Set frmImport = Forms(strIMPORT_FORM_NAME)
    If mblnImportBusy Then Err.Raise vbObjectError + 2123, , EI_Text("An import is running; the file cannot be changed.", "正在导入，不能更换文件。")
    EI_ReleaseExcel
    mblnMappingReady = False
    frmImport!txtFileName = Null
    frmImport!cboSheetName = Null
    frmImport!cboSheetName.RowSource = ""
    Set mobjExcelApplication = CreateObject("Excel.Application")
    mobjExcelApplication.DisplayAlerts = False
    mobjExcelApplication.AutomationSecurity = 3
    Set mobjWorkbook = mobjExcelApplication.Workbooks.Open(strFileName, 0, True)
    mlngExcelDateOffset = 0
    If mobjWorkbook.Date1904 Then mlngExcelDateOffset = 1462
    For Each objWorksheet In mobjWorkbook.Worksheets
        ' Like the old form, only worksheets that contain data can be selected.
        If mobjExcelApplication.WorksheetFunction.CountA(objWorksheet.UsedRange) > 0 Then
            frmImport!cboSheetName.AddItem """" & Replace(objWorksheet.Name, """", """""") & """"
        End If
    Next
    If frmImport!cboSheetName.ListCount = 0 Then
        EI_ReleaseExcel
        Err.Raise vbObjectError + 2103, , EI_Text("The workbook has no worksheet containing data.", "工作簿中没有包含数据的工作表。")
    End If
    frmImport!txtFileName = strFileName
    frmImport!cboSheetName = frmImport!cboSheetName.ItemData(0)
    frmImport!cboSheetName.Enabled = (frmImport!cboSheetName.ListCount > 1)
End Sub

Private Sub EI_ReportCleanup()
    On Error GoTo Failed
    EI_ReleaseExcel
    Exit Sub
Failed:
    MsgBox EI_Text("Closing the Excel instance failed: ", "清理 Excel 实例失败：") & Err.Description, vbExclamation, EI_Text("Release resources", "资源清理")
End Sub

Private Sub EI_Bounds(ByVal objWorksheet As Object, ByRef lngLastRow As Long, ByRef lngLastColumn As Long)
    Dim objFoundCell As Object
    Set objFoundCell = objWorksheet.Cells.Find("*", objWorksheet.Cells(1, 1), -4123, 2, 1, 2, False, False, False)
    If objFoundCell Is Nothing Then Err.Raise vbObjectError + 2103, , EI_Text("The worksheet has no data.", "工作表没有数据。")
    lngLastRow = objFoundCell.Row
    Set objFoundCell = objWorksheet.Cells.Find("*", objWorksheet.Cells(1, 1), -4123, 2, 2, 2, False, False, False)
    lngLastColumn = objFoundCell.Column
End Sub

Private Function EI_HeaderRow(ByVal frmImport As Access.Form) As Long
    Dim dblHeaderNumber As Double
    If Not IsNumeric(Nz(frmImport!txtHeaderRow, "")) Then
        Err.Raise vbObjectError + 2104, , EI_Text("The header row must be a positive whole number.", "标题行必须是正整数。")
    End If
    dblHeaderNumber = CDbl(frmImport!txtHeaderRow)
    If dblHeaderNumber < 1 Or dblHeaderNumber > 1048576 Or dblHeaderNumber <> Fix(dblHeaderNumber) Then
        Err.Raise vbObjectError + 2104, , EI_Text("The header row must be a valid Excel row number.", "标题行必须是有效的 Excel 行号。")
    End If
    EI_HeaderRow = CLng(dblHeaderNumber)
End Function

Private Function EI_ListItem(ByVal strValue As String) As String
    EI_ListItem = """" & Replace(strValue, """", """""") & """"
End Function

' Always returns a 1-based array, also for a single-cell range.
Private Function EI_RowValues(ByVal objWorksheet As Object, ByVal lngRow As Long, ByVal lngLastColumn As Long) As Variant
    Dim varRange As Variant
    Dim varValues() As Variant
    Dim lngColumnIndex As Long
    varRange = objWorksheet.Range(objWorksheet.Cells(lngRow, 1), objWorksheet.Cells(lngRow, lngLastColumn)).Value2
    ReDim varValues(1 To lngLastColumn)
    If lngLastColumn = 1 Then
        varValues(1) = varRange
    Else
        For lngColumnIndex = 1 To lngLastColumn
            varValues(lngColumnIndex) = varRange(1, lngColumnIndex)
        Next
    End If
    EI_RowValues = varValues
End Function

Private Function EI_RowHasMarkers(ByVal objWorksheet As Object, ByVal lngRow As Long, ByVal lngLastColumn As Long) As Boolean
    Dim varValues As Variant
    Dim lngColumnIndex As Long
    varValues = EI_RowValues(objWorksheet, lngRow, lngLastColumn)
    For lngColumnIndex = 1 To lngLastColumn
        If Len(EI_MarkerRole(varValues(lngColumnIndex))) > 0 Then
            EI_RowHasMarkers = True
            Exit Function
        End If
    Next
End Function

' Both tables must share one transaction: both Access, or the same SQL Server database.
Private Sub EI_RequireSameBackEnd(ByVal blnMasterSqlServer As Boolean, ByVal blnDetailSqlServer As Boolean, ByVal objMasterConnection As Object, ByVal objDetailConnection As Object)
    If blnMasterSqlServer = blnDetailSqlServer Then
        If Not blnMasterSqlServer Then Exit Sub
        If StrComp(EI_ServerDatabase(objMasterConnection), EI_ServerDatabase(objDetailConnection), vbTextCompare) = 0 Then Exit Sub
    End If
    Err.Raise vbObjectError + 2150, , EI_Text("The master and detail tables must both be Access tables, or both be in the same SQL Server database.", "主表和子表必须同为 Access 表，或位于同一个 SQL Server 数据库。")
End Sub

Private Function EI_ServerDatabase(ByVal objConnection As Object) As String
    Dim rstData As Object
    Set rstData = objConnection.Execute("SELECT CAST(SERVERPROPERTY('ServerName') AS nvarchar(256)) AS ServerName, DB_NAME() AS DatabaseName")
    EI_ServerDatabase = Nz(rstData!ServerName, "") & "|" & Nz(rstData!DatabaseName, "")
    rstData.Close
End Function

Private Function EI_IsLinkField(ByVal objFieldInfo As Object) As Boolean
    If CBool(objFieldInfo("Supported")) Then
        EI_IsLinkField = (CLng(objFieldInfo("FieldType")) = dbLong Or CLng(objFieldInfo("FieldType")) = 16)
    End If
End Function

' Access AutoNumber or SQL Server int/bigint IDENTITY.
Private Function EI_AutoNumberField(ByVal objMetadata As Object, ByVal strTableName As String) As String
    Dim varFieldKey As Variant
    For Each varFieldKey In objMetadata.Keys
        If CBool(objMetadata(varFieldKey)("Identity")) Then
            If CLng(objMetadata(varFieldKey)("FieldType")) = dbLong Or CLng(objMetadata(varFieldKey)("FieldType")) = 16 Then
                EI_AutoNumberField = CStr(varFieldKey)
                Exit Function
            End If
        End If
    Next
    Err.Raise vbObjectError + 2151, , EI_Text("The master table must have an AutoNumber (SQL Server: int/bigint IDENTITY) primary key: ", "主表必须使用自动编号（SQL Server 为 int/bigint IDENTITY）主键：") & strTableName
End Function

' Unique indexes without identity columns: index name -> array of field names.
Private Function EI_UniqueKeys(ByVal tdfTable As DAO.TableDef, ByVal objConnection As Object, ByVal blnSqlServer As Boolean, ByVal objMetadata As Object) As Object
    Dim objUniqueKeys As Object
    Dim objFieldLists As Object
    Dim objCommand As Object
    Dim rstData As Object
    Dim idxIndex As DAO.Index
    Dim fldField As DAO.Field
    Dim varIndexName As Variant
    Dim varFieldName As Variant
    Dim strIndexName As String
    Dim blnUsable As Boolean
    Set objFieldLists = CreateObject("Scripting.Dictionary")
    If blnSqlServer Then
        Set objCommand = EI_Command(objConnection, "SELECT i.name AS IndexName,c.name AS ColumnName FROM sys.indexes AS i INNER JOIN sys.index_columns AS ic ON ic.object_id=i.object_id AND ic.index_id=i.index_id INNER JOIN sys.columns AS c ON c.object_id=ic.object_id AND c.column_id=ic.column_id WHERE i.object_id=OBJECT_ID(?) AND i.is_unique=1 AND i.has_filter=0 AND ic.is_included_column=0 ORDER BY i.index_id,ic.key_ordinal")
        EI_AddParameter objCommand, lngADO_UNICODE_TEXT, tdfTable.SourceTableName, 776
        Set rstData = objCommand.Execute
        Do Until rstData.EOF
            strIndexName = CStr(rstData!IndexName)
            If objFieldLists.Exists(strIndexName) Then
                objFieldLists(strIndexName) = objFieldLists(strIndexName) & vbTab & CStr(rstData!ColumnName)
            Else
                objFieldLists.Add strIndexName, CStr(rstData!ColumnName)
            End If
            rstData.MoveNext
        Loop
        rstData.Close
    Else
        For Each idxIndex In tdfTable.Indexes
            If idxIndex.Unique Then
                For Each fldField In idxIndex.Fields
                    If objFieldLists.Exists(idxIndex.Name) Then
                        objFieldLists(idxIndex.Name) = objFieldLists(idxIndex.Name) & vbTab & fldField.Name
                    Else
                        objFieldLists.Add idxIndex.Name, fldField.Name
                    End If
                Next
            End If
        Next
    End If
    Set objUniqueKeys = CreateObject("Scripting.Dictionary")
    For Each varIndexName In objFieldLists.Keys
        blnUsable = True
        For Each varFieldName In Split(objFieldLists(varIndexName), vbTab)
            If Not objMetadata.Exists(CStr(varFieldName)) Then
                blnUsable = False
            ElseIf CBool(objMetadata(CStr(varFieldName))("Identity")) Then
                blnUsable = False
            End If
        Next
        If blnUsable Then objUniqueKeys.Add varIndexName, Split(objFieldLists(varIndexName), vbTab)
    Next
    Set EI_UniqueKeys = objUniqueKeys
End Function

' Lists integer fields of the detail table that can hold the master AutoNumber.
Private Sub EI_FillLinkFields(ByVal frmImport As Access.Form, ByVal objMasterMetadata As Object, ByVal objDetailMetadata As Object)
    Dim varFieldKey As Variant
    Dim strMasterKeyField As String
    Dim strCurrentLink As String
    Dim strDefaultLink As String
    Dim blnCurrentFound As Boolean
    If StrComp(CStr(frmImport!cboTableName), CStr(frmImport!cboDetailTable), vbTextCompare) = 0 Then
        Err.Raise vbObjectError + 2152, , EI_Text("The master table and the detail table must be different.", "主表和子表不能是同一张表。")
    End If
    strMasterKeyField = EI_AutoNumberField(objMasterMetadata, CStr(frmImport!cboTableName))
    strCurrentLink = CStr(Nz(frmImport!cboLinkField, ""))
    frmImport!cboLinkField.RowSource = ""
    For Each varFieldKey In objDetailMetadata.Keys
        If EI_IsLinkField(objDetailMetadata(varFieldKey)) Then
            frmImport!cboLinkField.AddItem EI_ListItem(CStr(varFieldKey))
            If StrComp(CStr(varFieldKey), strCurrentLink, vbTextCompare) = 0 Then blnCurrentFound = True
            If StrComp(CStr(varFieldKey), strMasterKeyField, vbTextCompare) = 0 Then strDefaultLink = CStr(varFieldKey)
        End If
    Next
    If frmImport!cboLinkField.ListCount = 0 Then
        Err.Raise vbObjectError + 2153, , EI_Text("The detail table has no integer field (Long / int / bigint) that can store the master AutoNumber.", "子表中没有可保存主表自动编号的整型字段（长整型 / int / bigint）。")
    End If
    If blnCurrentFound Then
        frmImport!cboLinkField = strCurrentLink
    ElseIf Len(strDefaultLink) > 0 Then
        frmImport!cboLinkField = strDefaultLink
    Else
        frmImport!cboLinkField = Null
    End If
End Sub

Private Sub EI_AddFieldItems(ByVal frmMap As Access.Form, ByVal tdfTable As DAO.TableDef, ByVal objMetadata As Object, ByVal strPrefix As String, ByVal strExcludedField As String)
    Dim fldField As DAO.Field
    For Each fldField In tdfTable.Fields
        If EI_MetadataAllows(objMetadata, fldField.Name) And StrComp(fldField.Name, strExcludedField, vbTextCompare) <> 0 Then
            frmMap!cboAccFld.AddItem EI_ListItem(strPrefix & fldField.Name) & ";" & EI_ListItem(EI_FieldDisplay(strPrefix & fldField.Name)) & ";" & EI_ListItem(EI_Property(fldField, "Caption"))
        End If
    Next
End Sub

Private Function EI_MatchField(ByVal tdfTable As DAO.TableDef, ByVal objMetadata As Object, ByVal strHeaderText As String, ByVal strPrefix As String, ByVal strExcludedField As String, ByVal objUsedFields As Object) As String
    Dim fldField As DAO.Field
    For Each fldField In tdfTable.Fields
        If EI_MetadataAllows(objMetadata, fldField.Name) And StrComp(fldField.Name, strExcludedField, vbTextCompare) <> 0 Then
            If StrComp(strHeaderText, fldField.Name, vbTextCompare) = 0 Or StrComp(strHeaderText, EI_Property(fldField, "Caption"), vbTextCompare) = 0 Then
                If Not objUsedFields.Exists(strPrefix & fldField.Name) Then
                    EI_MatchField = strPrefix & fldField.Name
                    objUsedFields.Add EI_MatchField, True
                End If
                Exit Function
            End If
        End If
    Next
End Function

Public Function EI_Map() As Boolean
    On Error GoTo Failed
    Dim frmImport As Access.Form
    Dim frmMap As Access.Form
    Dim dbsDatabase As DAO.Database
    Dim tdfTargetTable As DAO.TableDef
    Dim tdfDetailTable As DAO.TableDef
    Dim objConnection As Object
    Dim objCommand As Object
    Dim objTargetConnection As Object
    Dim objDetailConnection As Object
    Dim objTargetMetadata As Object
    Dim objDetailMetadata As Object
    Dim objUniqueKeys As Object
    Dim objWorksheet As Object
    Dim varHeaders As Variant
    Dim varIndexName As Variant
    Dim varFieldName As Variant
    Dim varMarkers As Variant
    Dim varValue As Variant
    Dim strHeaderText As String
    Dim strMatchedField As String
    Dim strMasterPrefix As String
    Dim strRole As String
    Dim strLinkField As String
    Dim objUsedFields As Object
    Dim lngExcelRow As Long
    Dim lngLastRow As Long
    Dim lngLastColumn As Long
    Dim lngColumnIndex As Long
    Dim blnSqlServer As Boolean
    Dim blnDetailSqlServer As Boolean
    Dim blnHasMarkers As Boolean
    Dim blnHasKeyMarker As Boolean
    Dim blnIndexMapped As Boolean
    Dim blnInTransaction As Boolean
    Dim strMessage As String
    Set frmImport = Forms(strIMPORT_FORM_NAME)
    If mblnImportBusy Then Exit Function
    mblnMappingReady = False
    Set frmMap = frmImport!sfrDetail.Form
    Set dbsDatabase = CurrentDb
    mblnDetailMode = Len(Nz(frmImport!cboDetailTable, "")) > 0
    frmMap!chkKey.ColumnHidden = Not mblnDetailMode
    If Not mblnDetailMode Then
        frmImport!cboLinkField = Null
        frmImport!cboLinkField.RowSource = ""
        If mobjWorkbook Is Nothing Then Exit Function
    End If
    If Len(Nz(frmImport!cboTableName, "")) = 0 Then Exit Function
    Set tdfTargetTable = dbsDatabase.TableDefs(CStr(frmImport!cboTableName))
    Set objTargetMetadata = EI_TargetMetadata(tdfTargetTable, objTargetConnection, blnSqlServer)
    If mblnDetailMode Then
        strMasterPrefix = strMASTER_PREFIX
        Set tdfDetailTable = dbsDatabase.TableDefs(CStr(frmImport!cboDetailTable))
        Set objDetailMetadata = EI_TargetMetadata(tdfDetailTable, objDetailConnection, blnDetailSqlServer)
        EI_RequireSameBackEnd blnSqlServer, blnDetailSqlServer, objTargetConnection, objDetailConnection
        EI_FillLinkFields frmImport, objTargetMetadata, objDetailMetadata
        strLinkField = CStr(Nz(frmImport!cboLinkField, ""))
        Set objUniqueKeys = EI_UniqueKeys(tdfTargetTable, objTargetConnection, blnSqlServer, objTargetMetadata)
    End If
    EI_CloseConnection objTargetConnection
    EI_CloseConnection objDetailConnection
    If mobjWorkbook Is Nothing Or Len(Nz(frmImport!cboSheetName, "")) = 0 Then Exit Function
    Set objWorksheet = mobjWorkbook.Worksheets(CStr(frmImport!cboSheetName))
    lngExcelRow = EI_HeaderRow(frmImport)
    EI_Bounds objWorksheet, lngLastRow, lngLastColumn
    ' A master-detail template has its marker row above the header row.
    If mblnDetailMode And lngExcelRow = 1 And lngLastRow > 2 Then
        If EI_RowHasMarkers(objWorksheet, 1, lngLastColumn) Then
            lngExcelRow = 2
            frmImport!txtHeaderRow = 2
        End If
    End If
    If lngExcelRow >= lngLastRow Then Err.Raise vbObjectError + 2105, , EI_Text("There is no data below the header row.", "标题行下方没有数据。")
    If mblnDetailMode And lngExcelRow > 1 Then
        varMarkers = EI_RowValues(objWorksheet, lngExcelRow - 1, lngLastColumn)
        blnHasMarkers = True
    End If
    If frmMap.Dirty Then frmMap.Dirty = False
    Set objConnection = EI_LocalConnection()
    objConnection.BeginTrans
    blnInTransaction = True
    EI_Execute objConnection, "DELETE FROM tblEI_Map"
    frmMap!cboAccFld.RowSource = ""
    EI_AddFieldItems frmMap, tdfTargetTable, objTargetMetadata, strMasterPrefix, ""
    If mblnDetailMode Then EI_AddFieldItems frmMap, tdfDetailTable, objDetailMetadata, strDETAIL_PREFIX, strLinkField
    varHeaders = EI_RowValues(objWorksheet, lngExcelRow, lngLastColumn)
    Set objUsedFields = CreateObject("Scripting.Dictionary")
    objUsedFields.CompareMode = vbTextCompare
    Set objCommand = EI_Command(objConnection, "INSERT INTO tblEI_Map (ColIndex,ColLetter,ExcelField,AccessField,SkipColumn,KeyColumn) VALUES (?,?,?,?,?,?)")
    EI_AddParameter objCommand, lngADO_INTEGER, 0
    EI_AddParameter objCommand, lngADO_UNICODE_TEXT, "", 8
    EI_AddParameter objCommand, lngADO_UNICODE_TEXT, "", 255
    EI_AddParameter objCommand, lngADO_UNICODE_TEXT, Null, 80
    EI_AddParameter objCommand, lngADO_INTEGER, -1
    EI_AddParameter objCommand, lngADO_INTEGER, 0
    For lngColumnIndex = 1 To lngLastColumn
        varValue = varHeaders(lngColumnIndex)
        strHeaderText = ""
        If Not IsError(varValue) And Not IsEmpty(varValue) Then strHeaderText = Trim$(CStr(varValue))
        strRole = ""
        If blnHasMarkers Then strRole = EI_MarkerRole(varMarkers(lngColumnIndex))
        strMatchedField = ""
        If Len(strHeaderText) > 0 Then
            If strRole <> "DETAIL" Then
                strMatchedField = EI_MatchField(tdfTargetTable, objTargetMetadata, strHeaderText, strMasterPrefix, "", objUsedFields)
            End If
            If mblnDetailMode And Len(strMatchedField) = 0 And (strRole = "DETAIL" Or strRole = "") Then
                strMatchedField = EI_MatchField(tdfDetailTable, objDetailMetadata, strHeaderText, strDETAIL_PREFIX, strLinkField, objUsedFields)
            End If
        End If
        objCommand.Parameters(0).Value = lngColumnIndex
        objCommand.Parameters(1).Value = EI_ColumnLetter(lngColumnIndex)
        objCommand.Parameters(2).Value = Left$(strHeaderText, 255)
        objCommand.Parameters(3).Value = Null
        If Len(strMatchedField) > 0 Then objCommand.Parameters(3).Value = strMatchedField
        objCommand.Parameters(4).Value = CLng(Len(strMatchedField) = 0)
        objCommand.Parameters(5).Value = CLng(strRole = "KEY" And Left$(strMatchedField, 2) = strMASTER_PREFIX)
        If strRole = "KEY" And Left$(strMatchedField, 2) = strMASTER_PREFIX Then blnHasKeyMarker = True
        objCommand.Execute , , lngADO_EXECUTE_NO_RECORDS
    Next
    ' Without key markers, the first fully mapped master unique index becomes the document key.
    If mblnDetailMode And Not blnHasKeyMarker Then
        For Each varIndexName In objUniqueKeys.Keys
            blnIndexMapped = True
            For Each varFieldName In objUniqueKeys(varIndexName)
                If Not objUsedFields.Exists(strMASTER_PREFIX & CStr(varFieldName)) Then blnIndexMapped = False
            Next
            If blnIndexMapped Then
                Set objCommand = EI_Command(objConnection, "UPDATE tblEI_Map SET KeyColumn=True WHERE AccessField=?")
                EI_AddParameter objCommand, lngADO_UNICODE_TEXT, "", 80
                For Each varFieldName In objUniqueKeys(varIndexName)
                    objCommand.Parameters(0).Value = strMASTER_PREFIX & CStr(varFieldName)
                    objCommand.Execute , , lngADO_EXECUTE_NO_RECORDS
                Next
                Exit For
            End If
        Next
    End If
    objConnection.CommitTrans
    blnInTransaction = False
    EI_CloseConnection objConnection
    EI_CloseConnection objTargetConnection
    EI_CloseConnection objDetailConnection
    EI_RefreshMapForm
    mblnMappingReady = True
    strMessage = EI_Format(EI_Text("{0} data rows found. Confirm the mapping; unmatched columns are skipped.", "数据范围：{0} 行；请确认映射，未匹配的列默认跳过。"), lngLastRow - lngExcelRow)
    If mblnDetailMode Then
        strMessage = strMessage & " " & EI_Text("Master-detail: rows with the same document key become one master record; without a key, identical master columns are grouped.", "主子表：单据键相同的行合并为一条主表记录；未勾选单据键时按全部主表列分组。")
    End If
    EI_Status strMessage
    EI_Map = True
    Exit Function
Failed:
    strMessage = Err.Description
    On Error GoTo CleanupFailed
    If blnInTransaction Then objConnection.RollbackTrans
    EI_CloseConnection objConnection
    EI_CloseConnection objTargetConnection
    EI_CloseConnection objDetailConnection
    MsgBox strMessage, vbExclamation, EI_Text("Field mapping", "生成字段映射")
    Exit Function
CleanupFailed:
    MsgBox strMessage & vbCrLf & EI_Text("Releasing the connection also failed: ", "释放连接时又发生错误：") & Err.Description, vbExclamation, EI_Text("Field mapping", "生成字段映射")
End Function

Public Function EI_Template() As Boolean
    On Error GoTo Failed
    Dim frmImport As Access.Form
    Dim dbsDatabase As DAO.Database
    Dim tdfTargetTable As DAO.TableDef
    Dim tdfDetailTable As DAO.TableDef
    Dim objTargetConnection As Object
    Dim objDetailConnection As Object
    Dim objTargetMetadata As Object
    Dim objDetailMetadata As Object
    Dim objExcelApplication As Object
    Dim objTemplateWorkbook As Object
    Dim objWorksheet As Object
    Dim strFileName As String
    Dim strLinkField As String
    Dim strMessage As String
    Dim lngColumnIndex As Long
    Dim blnSqlServer As Boolean
    Dim blnDetailSqlServer As Boolean
    Dim blnDetailMode As Boolean
    If mblnImportBusy Then Exit Function
    Set frmImport = Forms(strIMPORT_FORM_NAME)
    If Len(Nz(frmImport!cboTableName, "")) = 0 Then Err.Raise vbObjectError + 2154, , EI_Text("Select the target (master) table first.", "请先选择目标表（主表）。")
    Set dbsDatabase = CurrentDb
    Set tdfTargetTable = dbsDatabase.TableDefs(CStr(frmImport!cboTableName))
    Set objTargetMetadata = EI_TargetMetadata(tdfTargetTable, objTargetConnection, blnSqlServer)
    blnDetailMode = Len(Nz(frmImport!cboDetailTable, "")) > 0
    If blnDetailMode Then
        Set tdfDetailTable = dbsDatabase.TableDefs(CStr(frmImport!cboDetailTable))
        Set objDetailMetadata = EI_TargetMetadata(tdfDetailTable, objDetailConnection, blnDetailSqlServer)
        EI_RequireSameBackEnd blnSqlServer, blnDetailSqlServer, objTargetConnection, objDetailConnection
        EI_FillLinkFields frmImport, objTargetMetadata, objDetailMetadata
        strLinkField = CStr(Nz(frmImport!cboLinkField, ""))
    End If
    EI_CloseConnection objTargetConnection
    EI_CloseConnection objDetailConnection
    With Application.FileDialog(2)
        .Title = EI_Text("Save import template", "保存导入模板")
        If blnDetailMode Then
            .InitialFileName = tdfTargetTable.Name & "_" & tdfDetailTable.Name & "_" & EI_Text("ImportTemplate", "导入模板") & ".xlsx"
        Else
            .InitialFileName = tdfTargetTable.Name & "_" & EI_Text("ImportTemplate", "导入模板") & ".xlsx"
        End If
        If .Show = 0 Then Exit Function
        strFileName = .SelectedItems(1)
    End With
    If LCase$(Right$(strFileName, 5)) <> ".xlsx" Then strFileName = strFileName & ".xlsx"
    Set objExcelApplication = CreateObject("Excel.Application")
    objExcelApplication.DisplayAlerts = False
    Set objTemplateWorkbook = objExcelApplication.Workbooks.Add(-4167)
    Set objWorksheet = objTemplateWorkbook.Worksheets(1)
    If blnDetailMode Then
        EI_TemplateFields objWorksheet, tdfTargetTable, objTargetMetadata, "MASTER", "", lngColumnIndex
        EI_TemplateFields objWorksheet, tdfDetailTable, objDetailMetadata, "DETAIL", strLinkField, lngColumnIndex
    Else
        EI_TemplateFields objWorksheet, tdfTargetTable, objTargetMetadata, "", "", lngColumnIndex
    End If
    If lngColumnIndex = 0 Then Err.Raise vbObjectError + 2155, , EI_Text("The selected tables have no importable fields.", "所选表中没有可导入的字段。")
    objWorksheet.Columns.AutoFit
    objTemplateWorkbook.SaveAs strFileName, 51
    objTemplateWorkbook.Close False
    Set objTemplateWorkbook = Nothing
    objExcelApplication.Quit
    Set objExcelApplication = Nothing
    strMessage = EI_Text("The import template was saved:", "导入模板已保存：") & vbCrLf & strFileName
    If blnDetailMode Then
        strMessage = strMessage & vbCrLf & vbCrLf & EI_Text("Row 1 marks each column as Master key / Master / Detail; row 2 is the header. Repeat the master values on every line of the same document.", "第 1 行标记“主表键 / 主表 / 子表”，第 2 行为标题；同一张单据的每一行都要重复填写主表列。")
    End If
    MsgBox strMessage, vbInformation, EI_Text("Import template", "导入模板")
    EI_Template = True
    Exit Function
Failed:
    strMessage = Err.Description
    On Error Resume Next
    EI_CloseConnection objTargetConnection
    EI_CloseConnection objDetailConnection
    If Not objTemplateWorkbook Is Nothing Then objTemplateWorkbook.Close False
    If Not objExcelApplication Is Nothing Then objExcelApplication.Quit
    On Error GoTo 0
    MsgBox strMessage, vbExclamation, EI_Text("Import template", "导入模板")
End Function

Private Sub EI_TemplateFields(ByVal objWorksheet As Object, ByVal tdfTable As DAO.TableDef, ByVal objMetadata As Object, ByVal strRole As String, ByVal strExcludedField As String, ByRef lngColumnIndex As Long)
    Dim fldField As DAO.Field
    Dim strHeaderText As String
    Dim lngHeaderRow As Long
    Dim lngBackColor As Long
    Dim blnFirstField As Boolean
    lngHeaderRow = 1
    If Len(strRole) > 0 Then lngHeaderRow = 2
    lngBackColor = RGB(221, 235, 247)
    If strRole = "DETAIL" Then lngBackColor = RGB(226, 239, 218)
    blnFirstField = True
    For Each fldField In tdfTable.Fields
        If EI_MetadataAllows(objMetadata, fldField.Name) And StrComp(fldField.Name, strExcludedField, vbTextCompare) <> 0 Then
            lngColumnIndex = lngColumnIndex + 1
            strHeaderText = EI_Property(fldField, "Caption")
            If Len(strHeaderText) = 0 Then strHeaderText = fldField.Name
            ' Text columns keep leading zeros such as 00001.
            If fldField.Type = dbText Or fldField.Type = dbMemo Then objWorksheet.Columns(lngColumnIndex).NumberFormat = "@"
            If fldField.Type = dbDate Then objWorksheet.Columns(lngColumnIndex).NumberFormat = "yyyy-mm-dd"
            objWorksheet.Cells(lngHeaderRow, lngColumnIndex).Value = strHeaderText
            objWorksheet.Cells(lngHeaderRow, lngColumnIndex).Font.Bold = True
            If fldField.Required Then objWorksheet.Cells(lngHeaderRow, lngColumnIndex).Font.Color = RGB(192, 0, 0)
            If Len(strRole) > 0 Then
                If strRole = "DETAIL" Then
                    objWorksheet.Cells(1, lngColumnIndex).Value = EI_Text("Detail", "子表")
                ElseIf blnFirstField Then
                    objWorksheet.Cells(1, lngColumnIndex).Value = EI_Text("Master key", "主表键")
                Else
                    objWorksheet.Cells(1, lngColumnIndex).Value = EI_Text("Master", "主表")
                End If
                objWorksheet.Cells(1, lngColumnIndex).Font.Bold = True
                objWorksheet.Range(objWorksheet.Cells(1, lngColumnIndex), objWorksheet.Cells(2, lngColumnIndex)).Interior.Color = lngBackColor
            Else
                objWorksheet.Cells(1, lngColumnIndex).Interior.Color = lngBackColor
            End If
            blnFirstField = False
        End If
    Next
End Sub

Private Function EI_CellText(ByVal varValue As Variant) As String
    If IsError(varValue) Then
        EI_CellText = "#EI_EXCEL_ERROR#"
    ElseIf Not IsEmpty(varValue) And Not IsNull(varValue) Then
        EI_CellText = CStr(varValue)
    End If
End Function

Private Function EI_StageBuffer(ByVal objConnection As Object, ByVal strTableName As String) As Object
    Dim rstData As Object
    Set rstData = CreateObject("ADODB.Recordset")
    rstData.CursorLocation = 3
    rstData.Open "SELECT * FROM " & EI_Q(strTableName) & " WHERE 1=0", objConnection, 3, 4
    If Not rstData.Supports(65536) Then Err.Raise vbObjectError + 2140, , EI_Text("The current ADO provider does not support batch updates of staging tables.", "当前 ADO 提供程序不支持暂存表批量更新。")
    Set EI_StageBuffer = rstData
End Function

Private Function EI_WriteStage(ByVal objConnection As Object, ByVal objWorksheet As Object, ByVal lngHeaderRow As Long, ByRef udtColumns() As typImportColumn) As Long
    Dim rstData As Object
    Dim lngSourceColumnIndices() As Long
    Dim varExcelData As Variant
    Dim varCellValues() As Variant
    Dim strValue As String
    Dim lngLastRow As Long
    Dim lngLastColumn As Long
    Dim lngMaxColumn As Long
    Dim lngColumnCount As Long
    Dim lngColumnIndex As Long
    Dim lngExcelRow As Long
    Dim lngStartRow As Long
    Dim lngEndRow As Long
    Dim lngChunkRows As Long
    Dim blnHasData As Boolean
    Dim blnInTransaction As Boolean
    Dim lngErrorNumber As Long
    Dim strErrorText As String
    On Error GoTo Failed
    EI_Bounds objWorksheet, lngLastRow, lngLastColumn
    lngColumnCount = UBound(udtColumns)
    If lngColumnCount > 254 Then Err.Raise vbObjectError + 2106, , EI_Text("At most 254 columns can be mapped at once (one staging column holds the Excel row number).", "一次最多映射 254 列（暂存表保留一列用于 Excel 行号）。")
    ReDim lngSourceColumnIndices(1 To lngColumnCount)
    For lngColumnIndex = 1 To lngColumnCount
        lngSourceColumnIndices(lngColumnIndex) = udtColumns(lngColumnIndex).lngSourceColumnIndex
        If lngSourceColumnIndices(lngColumnIndex) > lngMaxColumn Then lngMaxColumn = lngSourceColumnIndices(lngColumnIndex)
    Next
    EI_DropStage objConnection
    EI_CreateStageTable objConnection, udtColumns, False
    ReDim varCellValues(1 To lngColumnCount)
    lngChunkRows = 100000 \ lngMaxColumn
    If lngChunkRows < 1 Then lngChunkRows = 1
    If lngChunkRows > 2000 Then lngChunkRows = 2000
    objConnection.BeginTrans
    blnInTransaction = True
    For lngStartRow = lngHeaderRow + 1 To lngLastRow Step lngChunkRows
        EI_CheckCancel
        lngEndRow = lngStartRow + lngChunkRows - 1
        If lngEndRow > lngLastRow Then lngEndRow = lngLastRow
        varExcelData = objWorksheet.Range(objWorksheet.Cells(lngStartRow, 1), objWorksheet.Cells(lngEndRow, lngMaxColumn)).Value2
        Set rstData = EI_StageBuffer(objConnection, strRAW_STAGE_TABLE_NAME)
        For lngExcelRow = 1 To lngEndRow - lngStartRow + 1
            blnHasData = False
            For lngColumnIndex = 1 To lngColumnCount
                If lngStartRow = lngEndRow And lngMaxColumn = 1 Then
                    strValue = EI_CellText(varExcelData)
                Else
                    strValue = EI_CellText(varExcelData(lngExcelRow, lngSourceColumnIndices(lngColumnIndex)))
                End If
                If Len(strValue) > 0 Then blnHasData = True
                varCellValues(lngColumnIndex) = Null
                If Len(strValue) > 0 Then varCellValues(lngColumnIndex) = strValue
            Next
            If blnHasData Then
                rstData.AddNew
                rstData.Fields(0).Value = lngStartRow + lngExcelRow - 1
                For lngColumnIndex = 1 To lngColumnCount
                    rstData.Fields(lngColumnIndex).Value = varCellValues(lngColumnIndex)
                Next
                rstData.Update
                EI_WriteStage = EI_WriteStage + 1
            End If
        Next
        rstData.UpdateBatch 3
        rstData.Close
        Set rstData = Nothing
        EI_Status EI_Format(EI_Text("Reading and staging in blocks: {0} / {1} rows", "正在分块读取及批量暂存：{0} / {1} 行"), lngEndRow - lngHeaderRow, lngLastRow - lngHeaderRow)
    Next
    EI_CheckCancel
    objConnection.CommitTrans
    blnInTransaction = False
    Exit Function
Failed:
    lngErrorNumber = Err.Number
    strErrorText = Err.Description
    On Error GoTo CleanupFailed
    If Not rstData Is Nothing Then
        If rstData.State <> 0 Then rstData.Close
    End If
    If blnInTransaction Then objConnection.RollbackTrans
    On Error GoTo 0
    Err.Raise lngErrorNumber, "ExcelImport.Stage", strErrorText
CleanupFailed:
    Err.Raise lngErrorNumber, "ExcelImport.Stage", strErrorText & EI_Text("; closing or rolling back staging failed: ", "；关闭或回滚暂存失败：") & Err.Description
End Function

Public Function EI_Convert(ByVal varValue As Variant, ByVal lngFieldType As Long, ByVal lngDateOffset As Long) As Variant
    Dim strCellText As String
    Dim dblNumber As Double
    EI_Convert = Null
    If IsNull(varValue) Or IsEmpty(varValue) Then Exit Function
    strCellText = CStr(varValue)
    If Len(strCellText) = 0 Then Exit Function
    If strCellText = "#EI_EXCEL_ERROR#" Then Err.Raise vbObjectError + 2107, , EI_Text("The Excel cell contains a formula error.", "Excel 单元格含公式错误。")
    Select Case lngFieldType
        Case dbText, dbMemo
            EI_Convert = strCellText
        Case dbBoolean
            Select Case LCase$(Trim$(strCellText))
                Case "true", "yes", "是", "真", "1", "-1"
                    EI_Convert = True
                Case "false", "no", "否", "假", "0"
                    EI_Convert = False
                Case Else
                    Err.Raise vbObjectError + 2108, , EI_Text("Invalid Yes/No value.", "无效的是/否值。")
            End Select
        Case dbDate
            If IsNumeric(strCellText) Then
                dblNumber = CDbl(strCellText) + lngDateOffset
                If dblNumber < 1 Or dblNumber >= 2958466# Then Err.Raise vbObjectError + 2109, , EI_Text("The Excel date serial number is out of range.", "Excel 日期序号超出范围。")
                If lngDateOffset = 0 And Fix(dblNumber) = 60 Then Err.Raise vbObjectError + 2109, , EI_Text("Excel's 1900-02-29 is not a valid date.", "Excel 的 1900-02-29 并非有效日期。")
                If lngDateOffset = 0 And dblNumber < 60 Then dblNumber = dblNumber + 1
                EI_Convert = CDate(dblNumber)
            Else
                EI_Convert = CDate(Replace(strCellText, ".", "-"))
            End If
        Case dbByte, dbInteger, dbLong
            dblNumber = CDbl(strCellText)
            If dblNumber <> Fix(dblNumber) Then Err.Raise vbObjectError + 2110, , EI_Text("Whole numbers cannot contain decimals.", "整数不能包含小数。")
            Select Case lngFieldType
                Case dbByte: EI_Convert = CByte(dblNumber)
                Case dbInteger: EI_Convert = CInt(dblNumber)
                Case dbLong: EI_Convert = CLng(dblNumber)
            End Select
        Case dbCurrency: EI_Convert = CCur(strCellText)
        Case dbSingle: EI_Convert = CSng(strCellText)
        Case dbDouble: EI_Convert = CDbl(strCellText)
        Case 20: EI_Convert = CDec(strCellText)
        Case 16
            EI_Convert = CDec(strCellText)
            If EI_Convert <> Fix(EI_Convert) Then Err.Raise vbObjectError + 2110, , EI_Text("Whole numbers cannot contain decimals.", "整数不能包含小数。")
            If EI_Convert < CDec("-9223372036854775808") Or EI_Convert > CDec("9223372036854775807") Then
                Err.Raise vbObjectError + 2110, , EI_Text("The value is outside the bigint range.", "数值超出 bigint 范围。")
            End If
        Case Else
            Err.Raise vbObjectError + 2111, , EI_Text("Unsupported target field type.", "不支持的目标字段类型。")
    End Select
End Function

Public Function EI_Reason(ByVal varValue As Variant, ByVal lngFieldType As Long, ByVal lngFieldSize As Long, ByVal blnRequired As Boolean, ByVal lngDateOffset As Long) As String
    On Error GoTo InvalidValue
    Dim varConvertedValue As Variant
    varConvertedValue = EI_Convert(varValue, lngFieldType, lngDateOffset)
    If IsNull(varConvertedValue) Then
        If blnRequired Then EI_Reason = EI_Text("Required field is empty.", "必填字段为空。")
    ElseIf lngFieldType = dbText Then
        If Len(CStr(varConvertedValue)) > lngFieldSize Then EI_Reason = EI_Format(EI_Text("Text is longer than the field size ({0}).", "文本长度超过字段限制（{0}）。"), lngFieldSize)
    End If
    Exit Function
InvalidValue:
    EI_Reason = EI_Text("Type conversion failed: ", "类型转换失败：") & Err.Description
End Function

Private Function EI_StartBatch(ByVal objConnection As Object, ByVal frmImport As Access.Form) As Long
    Dim objCommand As Object
    Dim rstData As Object
    Set objCommand = EI_Command(objConnection, "INSERT INTO tblEI_Batches (StartedAt,FileName,SheetName,TargetTable,Status) VALUES (?,?,?,?,?)")
    EI_AddParameter objCommand, lngADO_TIMESTAMP, Now()
    EI_AddParameter objCommand, lngADO_UNICODE_LONG_TEXT, CStr(frmImport!txtFileName)
    EI_AddParameter objCommand, lngADO_UNICODE_TEXT, CStr(frmImport!cboSheetName), 255
    If mblnDetailMode Then
        EI_AddParameter objCommand, lngADO_UNICODE_TEXT, Left$(CStr(frmImport!cboTableName) & " / " & CStr(frmImport!cboDetailTable), 64), 64
    Else
        EI_AddParameter objCommand, lngADO_UNICODE_TEXT, CStr(frmImport!cboTableName), 64
    End If
    EI_AddParameter objCommand, lngADO_UNICODE_TEXT, EI_Text("Running", "进行中"), 32
    objCommand.Execute , , lngADO_EXECUTE_NO_RECORDS
    Set rstData = objConnection.Execute("SELECT @@IDENTITY AS BatchID")
    EI_StartBatch = CLng(rstData!BatchID)
    rstData.Close
End Function

Private Sub EI_FinishBatch(ByVal objConnection As Object, ByVal lngBatchID As Long, ByVal strStatus As String, ByVal lngSourceRows As Long, ByVal varImportedRows As Variant, ByVal lngRejectedRows As Long, ByVal strDetails As String)
    Dim objCommand As Object
    Dim varAffectedRows As Variant
    Set objCommand = EI_Command(objConnection, "UPDATE tblEI_Batches SET FinishedAt=?,Status=?,SourceRows=?,ImportedRows=?,RejectedRows=?,Details=? WHERE BatchID=?")
    EI_AddParameter objCommand, lngADO_TIMESTAMP, Now()
    EI_AddParameter objCommand, lngADO_UNICODE_TEXT, strStatus, 32
    EI_AddParameter objCommand, lngADO_INTEGER, lngSourceRows
    EI_AddParameter objCommand, lngADO_INTEGER, varImportedRows
    EI_AddParameter objCommand, lngADO_INTEGER, lngRejectedRows
    EI_AddParameter objCommand, lngADO_UNICODE_LONG_TEXT, strDetails
    EI_AddParameter objCommand, lngADO_INTEGER, lngBatchID
    objCommand.Execute varAffectedRows, , lngADO_EXECUTE_NO_RECORDS
    If CLng(varAffectedRows) <> 1 Then Err.Raise vbObjectError + 2135, , EI_Text("Unexpected row count while updating the batch log.", "批次日志更新行数异常。")
End Sub

Private Sub EI_LogError(ByVal objConnection As Object, ByVal lngBatchID As Long, ByVal lngExcelRow As Long, ByVal varFieldName As Variant, ByVal varValue As Variant, ByVal strReason As String)
    Dim objCommand As Object
    Set objCommand = EI_Command(objConnection, "INSERT INTO tblEI_Errors (BatchID,ExcelRow,FieldName,SourceValue,Reason) VALUES (?,?,?,?,?)")
    EI_AddParameter objCommand, lngADO_INTEGER, lngBatchID
    EI_AddParameter objCommand, lngADO_INTEGER, lngExcelRow
    EI_AddParameter objCommand, lngADO_UNICODE_TEXT, varFieldName, 64
    EI_AddParameter objCommand, lngADO_UNICODE_LONG_TEXT, varValue
    EI_AddParameter objCommand, lngADO_UNICODE_LONG_TEXT, strReason
    objCommand.Execute , , lngADO_EXECUTE_NO_RECORDS
End Sub

Private Sub EI_SetBusy(ByVal blnBusy As Boolean)
    Dim frmImport As Access.Form
    mblnImportBusy = blnBusy
    DoCmd.Hourglass blnBusy
    If Not CurrentProject.AllForms(strIMPORT_FORM_NAME).IsLoaded Then Exit Sub
    Set frmImport = Forms(strIMPORT_FORM_NAME)
    frmImport!cmdBrowse.Enabled = Not blnBusy
    frmImport!cboSheetName.Enabled = Not blnBusy And frmImport!cboSheetName.ListCount > 1
    frmImport!cboTableName.Enabled = Not blnBusy And Len(Nz(frmImport.OpenArgs, "")) = 0
    frmImport!cboDetailTable.Enabled = Not blnBusy
    frmImport!cboLinkField.Enabled = Not blnBusy
    frmImport!cmdTemplate.Enabled = Not blnBusy
    frmImport!txtHeaderRow.Enabled = Not blnBusy
    frmImport!chkSkipInvalid.Enabled = Not blnBusy
    frmImport!cmdOK.Enabled = Not blnBusy
    frmImport!cmdErrors.Enabled = Not blnBusy
    frmImport!cmdHistory.Enabled = Not blnBusy
    frmImport!cmdLanguage.Enabled = Not blnBusy
    frmImport!sfrDetail.Enabled = Not blnBusy
    frmImport!cmdCancel.Caption = IIf(blnBusy, EI_Text("Cancel import", "取消导入"), EI_Text("Close", "关闭"))
End Sub

Private Sub EI_BuildColumns(ByVal varFieldMappings As Variant, ByVal objTargetMetadata As Object, ByVal objDetailMetadata As Object, ByVal strLinkField As String, ByRef udtColumns() As typImportColumn)
    Dim objUsedFields As Object
    Dim objFieldInfo As Object
    Dim objMetadata As Object
    Dim strMappedField As String
    Dim strFieldName As String
    Dim strRole As String
    Dim strMasterPrefix As String
    Dim lngColumnIndex As Long
    Dim lngColumnCount As Long
    Dim lngMasterColumns As Long
    Dim lngDetailColumns As Long
    lngColumnCount = UBound(varFieldMappings, 2) + 1
    If lngColumnCount > 254 Then Err.Raise vbObjectError + 2106, , EI_Text("At most 254 columns can be mapped at once.", "一次最多映射 254 列。")
    ReDim udtColumns(1 To lngColumnCount)
    Set objUsedFields = CreateObject("Scripting.Dictionary")
    objUsedFields.CompareMode = vbTextCompare
    If mblnDetailMode Then strMasterPrefix = strMASTER_PREFIX
    For lngColumnIndex = 1 To lngColumnCount
        strMappedField = CStr(Nz(varFieldMappings(1, lngColumnIndex - 1), ""))
        If Len(strMappedField) = 0 Then Err.Raise vbObjectError + 2116, , EI_Text("Every selected column must have a target field.", "选中的列必须指定目标字段。")
        strFieldName = strMappedField
        strRole = "MASTER"
        Set objMetadata = objTargetMetadata
        If mblnDetailMode Then
            If Left$(strMappedField, 2) = strDETAIL_PREFIX Then
                strRole = "DETAIL"
                Set objMetadata = objDetailMetadata
            ElseIf Left$(strMappedField, 2) <> strMASTER_PREFIX Then
                Err.Raise vbObjectError + 2156, , EI_Text("The field mapping is out of date; rebuild it.", "字段映射已过期，请重新生成。")
            End If
            strFieldName = Mid$(strMappedField, 3)
            If CBool(Nz(varFieldMappings(2, lngColumnIndex - 1), False)) Then
                If strRole = "DETAIL" Then Err.Raise vbObjectError + 2157, , EI_Text("Only master columns can be document keys: ", "只有主表列可以设为单据键：") & strFieldName
                strRole = "KEY"
            End If
            If strRole = "DETAIL" And StrComp(strFieldName, strLinkField, vbTextCompare) = 0 Then
                Err.Raise vbObjectError + 2158, , EI_Text("The link field is filled automatically and cannot be mapped: ", "关联字段由系统自动填写，不能映射：") & strFieldName
            End If
        ElseIf Left$(strMappedField, 2) = strMASTER_PREFIX Or Left$(strMappedField, 2) = strDETAIL_PREFIX Then
            Err.Raise vbObjectError + 2156, , EI_Text("The field mapping is out of date; rebuild it.", "字段映射已过期，请重新生成。")
        End If
        If Not EI_MetadataAllows(objMetadata, strFieldName) Then Err.Raise vbObjectError + 2117, , EI_Text("This field cannot be imported or is generated by the database: ", "字段不支持导入或是数据库自动生成字段：") & EI_FieldDisplay(strMappedField)
        If objUsedFields.Exists(strMappedField) Then Err.Raise vbObjectError + 2118, , EI_Text("A target field cannot be mapped more than once: ", "目标字段不能重复映射：") & EI_FieldDisplay(strMappedField)
        objUsedFields.Add strMappedField, True
        If strRole = "DETAIL" Then
            lngDetailColumns = lngDetailColumns + 1
        Else
            lngMasterColumns = lngMasterColumns + 1
        End If
        Set objFieldInfo = objMetadata(strFieldName)
        With udtColumns(lngColumnIndex)
            .strRole = strRole
            .strFieldName = CStr(objFieldInfo("Name"))
            .lngSourceColumnIndex = CLng(varFieldMappings(0, lngColumnIndex - 1))
            If .lngSourceColumnIndex < 1 Or .lngSourceColumnIndex > 16384 Then Err.Raise vbObjectError + 2136, , EI_Text("Invalid source column number.", "源列号无效。")
            .lngFieldType = CLng(objFieldInfo("FieldType"))
            .lngFieldSize = CLng(objFieldInfo("Size"))
            .bytPrecision = CByte(objFieldInfo("Precision"))
            .bytScale = CByte(objFieldInfo("Scale"))
            .strSqlType = CStr(objFieldInfo("SqlType"))
            .blnRequired = CBool(objFieldInfo("Required"))
        End With
    Next
    EI_RequireMappedFields objTargetMetadata, objUsedFields, strMasterPrefix, ""
    If mblnDetailMode Then
        EI_RequireMappedFields objDetailMetadata, objUsedFields, strDETAIL_PREFIX, strLinkField
        If lngMasterColumns = 0 Then Err.Raise vbObjectError + 2159, , EI_Text("Map at least one master column.", "至少需要映射一个主表列。")
        If lngDetailColumns = 0 Then Err.Raise vbObjectError + 2160, , EI_Text("Map at least one detail column.", "至少需要映射一个子表列。")
    End If
End Sub

Private Sub EI_RequireMappedFields(ByVal objMetadata As Object, ByVal objUsedFields As Object, ByVal strPrefix As String, ByVal strExcludedField As String)
    Dim objFieldInfo As Object
    Dim varFieldKey As Variant
    For Each varFieldKey In objMetadata.Keys
        Set objFieldInfo = objMetadata(varFieldKey)
        If CBool(objFieldInfo("Writable")) And CBool(objFieldInfo("Required")) And Not CBool(objFieldInfo("Default")) And StrComp(CStr(varFieldKey), strExcludedField, vbTextCompare) <> 0 Then
            If Not objUsedFields.Exists(strPrefix & CStr(varFieldKey)) Then Err.Raise vbObjectError + 2119, , EI_Text("A required field without a default value is not mapped: ", "必填且没有默认值的字段未映射：") & EI_FieldDisplay(strPrefix & CStr(varFieldKey))
        End If
    Next
End Sub

Private Function EI_HasKeyColumns(ByRef udtColumns() As typImportColumn) As Boolean
    Dim lngColumnIndex As Long
    For lngColumnIndex = 1 To UBound(udtColumns)
        If udtColumns(lngColumnIndex).strRole = "KEY" Then
            EI_HasKeyColumns = True
            Exit Function
        End If
    Next
End Function

Private Function EI_TrimText(ByVal varValue As Variant) As String
    EI_TrimText = Trim$(CStr(Nz(varValue, "")))
End Function

' Rows with the same key columns (or, without keys, the same master columns) form one document.
Private Function EI_GroupKey(ByVal varStageRows As Variant, ByVal lngRowIndex As Long, ByRef udtColumns() As typImportColumn, ByVal blnHasKey As Boolean) As String
    Dim lngColumnIndex As Long
    Dim strRole As String
    strRole = "MASTER"
    If blnHasKey Then strRole = "KEY"
    For lngColumnIndex = 1 To UBound(udtColumns)
        If udtColumns(lngColumnIndex).strRole = strRole Then
            EI_GroupKey = EI_GroupKey & strGROUP_SEPARATOR & EI_TrimText(varStageRows(lngColumnIndex, lngRowIndex))
        End If
    Next
End Function

Private Function EI_AccessParameterType(ByVal lngFieldType As Long) As Long
    ' ACE OLE DB accepts adNumeric rather than adDecimal for Decimal parameters.
    If lngFieldType = 20 Then
        EI_AccessParameterType = 131
    Else
        EI_AccessParameterType = EI_AdoType(lngFieldType)
    End If
End Function

Private Function EI_MasterExists(ByVal objConnection As Object, ByVal strMasterSource As String, ByVal blnSqlServer As Boolean, ByVal varStageRows As Variant, ByVal lngRowIndex As Long, ByRef udtColumns() As typImportColumn, ByVal varColumns As Variant) As Boolean
    Dim objCommand As Object
    Dim rstData As Object
    Dim varValue As Variant
    Dim varColumn As Variant
    Dim strWhere As String
    Dim lngColumnIndex As Long
    Dim lngParameterType As Long
    Set objCommand = EI_Command(objConnection, "")
    For Each varColumn In varColumns
        lngColumnIndex = CLng(varColumn)
        If Len(strWhere) > 0 Then strWhere = strWhere & " AND "
        varValue = EI_Convert(varStageRows(lngColumnIndex, lngRowIndex), udtColumns(lngColumnIndex).lngFieldType, mlngExcelDateOffset)
        If IsNull(varValue) Then
            strWhere = strWhere & EI_Q(udtColumns(lngColumnIndex).strFieldName) & " IS NULL"
        Else
            strWhere = strWhere & EI_Q(udtColumns(lngColumnIndex).strFieldName) & "=?"
            If blnSqlServer Then
                lngParameterType = EI_AdoType(udtColumns(lngColumnIndex).lngFieldType)
            Else
                lngParameterType = EI_AccessParameterType(udtColumns(lngColumnIndex).lngFieldType)
            End If
            EI_AddParameter objCommand, lngParameterType, varValue, udtColumns(lngColumnIndex).lngFieldSize, udtColumns(lngColumnIndex).bytPrecision, udtColumns(lngColumnIndex).bytScale
        End If
    Next
    objCommand.CommandText = "SELECT Count(*) AS N FROM " & strMasterSource & " WHERE " & strWhere
    Set rstData = objCommand.Execute()
    EI_MasterExists = CLng(rstData!N) > 0
    rstData.Close
End Function

' Column indexes of the master columns covering a unique index; Empty when not fully mapped or same as the document key.
Private Function EI_IndexColumns(ByRef udtColumns() As typImportColumn, ByVal varFieldNames As Variant) As Variant
    Dim lngColumns() As Long
    Dim varFieldName As Variant
    Dim lngColumnIndex As Long
    Dim lngFound As Long
    Dim lngKeyColumns As Long
    Dim blnAllKey As Boolean
    ReDim lngColumns(0 To UBound(varFieldNames))
    blnAllKey = True
    For Each varFieldName In varFieldNames
        For lngColumnIndex = 1 To UBound(udtColumns)
            If udtColumns(lngColumnIndex).strRole <> "DETAIL" And StrComp(udtColumns(lngColumnIndex).strFieldName, CStr(varFieldName), vbTextCompare) = 0 Then Exit For
        Next
        If lngColumnIndex > UBound(udtColumns) Then Exit Function
        If udtColumns(lngColumnIndex).strRole <> "KEY" Then blnAllKey = False
        lngColumns(lngFound) = lngColumnIndex
        lngFound = lngFound + 1
    Next
    For lngColumnIndex = 1 To UBound(udtColumns)
        If udtColumns(lngColumnIndex).strRole = "KEY" Then lngKeyColumns = lngKeyColumns + 1
    Next
    If blnAllKey And lngKeyColumns = lngFound Then Exit Function
    EI_IndexColumns = lngColumns
End Function

Private Function EI_KeyColumns(ByRef udtColumns() As typImportColumn) As Variant
    Dim lngColumns() As Long
    Dim lngColumnIndex As Long
    Dim lngFound As Long
    ReDim lngColumns(0 To UBound(udtColumns) - 1)
    For lngColumnIndex = 1 To UBound(udtColumns)
        If udtColumns(lngColumnIndex).strRole = "KEY" Then
            lngColumns(lngFound) = lngColumnIndex
            lngFound = lngFound + 1
        End If
    Next
    ReDim Preserve lngColumns(0 To lngFound - 1)
    EI_KeyColumns = lngColumns
End Function

' Empty when any value is blank: blank values never collide in the in-file check.
Private Function EI_ColumnValues(ByVal varStageRows As Variant, ByVal lngRowIndex As Long, ByVal varColumns As Variant) As String
    Dim varColumn As Variant
    Dim strValue As String
    Dim strValues As String
    For Each varColumn In varColumns
        strValue = EI_TrimText(varStageRows(CLng(varColumn), lngRowIndex))
        If Len(strValue) = 0 Then Exit Function
        strValues = strValues & strGROUP_SEPARATOR & strValue
    Next
    EI_ColumnValues = strValues
End Function

Private Sub EI_RejectGroup(ByVal objConnection As Object, ByVal lngBatchID As Long, ByVal varStageRows As Variant, ByVal lngRowIndex As Long, ByVal varGroupKey As Variant, ByVal strValues As String, ByVal strReason As String, ByVal objErrorRows As Object, ByVal objBadGroups As Object)
    Dim lngExcelRow As Long
    lngExcelRow = CLng(varStageRows(0, lngRowIndex))
    EI_LogError objConnection, lngBatchID, lngExcelRow, Null, Mid$(Replace(strValues, strGROUP_SEPARATOR, " / "), 4), strReason
    objErrorRows(lngExcelRow) = True
    objBadGroups(varGroupKey) = True
End Sub

' Document-level checks: consistent master values, empty keys, existing documents.
' A document with any invalid row is rejected as a whole.
Private Sub EI_ValidateDocuments(ByVal objConnection As Object, ByVal lngBatchID As Long, ByRef udtColumns() As typImportColumn, ByVal objLookupConnection As Object, ByVal strMasterSource As String, ByVal blnSqlServer As Boolean, ByVal objUniqueKeys As Object)
    On Error GoTo Failed
    Dim rstData As Object
    Dim varStageRows As Variant
    Dim strGroupKeys() As String
    Dim objErrorRows As Object
    Dim objFirstRows As Object
    Dim objBadGroups As Object
    Dim objSeenValues As Object
    Dim varGroupKey As Variant
    Dim varIndexName As Variant
    Dim varColumns As Variant
    Dim strValues As String
    Dim lngOtherRow As Long
    Dim lngRowIndex As Long
    Dim lngFirstRow As Long
    Dim lngColumnIndex As Long
    Dim lngExcelRow As Long
    Dim lngErrorNumber As Long
    Dim strMessage As String
    Dim blnHasKey As Boolean
    Dim blnInTransaction As Boolean
    Set rstData = objConnection.Execute("SELECT * FROM tblEI_Stage ORDER BY EI_Row")
    If rstData.EOF Then
        rstData.Close
        Exit Sub
    End If
    varStageRows = rstData.GetRows()
    rstData.Close
    Set objErrorRows = CreateObject("Scripting.Dictionary")
    Set rstData = objConnection.Execute("SELECT DISTINCT ExcelRow FROM tblEI_Errors WHERE BatchID=" & lngBatchID & " AND ExcelRow>0")
    Do Until rstData.EOF
        objErrorRows(CLng(rstData!ExcelRow)) = True
        rstData.MoveNext
    Loop
    rstData.Close
    Set rstData = Nothing
    Set objFirstRows = CreateObject("Scripting.Dictionary")
    Set objBadGroups = CreateObject("Scripting.Dictionary")
    blnHasKey = EI_HasKeyColumns(udtColumns)
    ReDim strGroupKeys(0 To UBound(varStageRows, 2))
    objConnection.BeginTrans
    blnInTransaction = True
    For lngRowIndex = 0 To UBound(varStageRows, 2)
        If lngRowIndex Mod 500 = 0 Then EI_CheckCancel
        lngExcelRow = CLng(varStageRows(0, lngRowIndex))
        strGroupKeys(lngRowIndex) = EI_GroupKey(varStageRows, lngRowIndex, udtColumns, blnHasKey)
        If Len(Replace(strGroupKeys(lngRowIndex), strGROUP_SEPARATOR, "")) = 0 Then
            If blnHasKey Then
                EI_LogError objConnection, lngBatchID, lngExcelRow, Null, Null, EI_Text("The document key is empty.", "单据键为空。")
            Else
                EI_LogError objConnection, lngBatchID, lngExcelRow, Null, Null, EI_Text("All master columns are empty.", "主表列全部为空。")
            End If
            objErrorRows(lngExcelRow) = True
        ElseIf Not objFirstRows.Exists(strGroupKeys(lngRowIndex)) Then
            objFirstRows.Add strGroupKeys(lngRowIndex), lngRowIndex
        Else
            lngFirstRow = objFirstRows(strGroupKeys(lngRowIndex))
            For lngColumnIndex = 1 To UBound(udtColumns)
                If udtColumns(lngColumnIndex).strRole = "MASTER" Then
                    If StrComp(EI_TrimText(varStageRows(lngColumnIndex, lngRowIndex)), EI_TrimText(varStageRows(lngColumnIndex, lngFirstRow)), vbBinaryCompare) <> 0 Then
                        EI_LogError objConnection, lngBatchID, lngExcelRow, udtColumns(lngColumnIndex).strFieldName, varStageRows(lngColumnIndex, lngRowIndex), EI_Format(EI_Text("Differs from the master value in row {0} of the same document.", "与同一单据第 {0} 行的主表值不一致。"), varStageRows(0, lngFirstRow))
                        objErrorRows(lngExcelRow) = True
                    End If
                End If
            Next
        End If
        If objErrorRows.Exists(lngExcelRow) Then objBadGroups(strGroupKeys(lngRowIndex)) = True
    Next
    If blnHasKey Then
        For Each varGroupKey In objFirstRows.Keys
            EI_CheckCancel
            If Not objBadGroups.Exists(varGroupKey) Then
                lngFirstRow = objFirstRows(varGroupKey)
                If EI_MasterExists(objLookupConnection, strMasterSource, blnSqlServer, varStageRows, lngFirstRow, udtColumns, EI_KeyColumns(udtColumns)) Then
                    lngExcelRow = CLng(varStageRows(0, lngFirstRow))
                    EI_LogError objConnection, lngBatchID, lngExcelRow, Null, Mid$(Replace(CStr(varGroupKey), strGROUP_SEPARATOR, " / "), 4), EI_Text("A master record with this document key already exists.", "主表中已存在相同单据键的记录。")
                    objErrorRows(lngExcelRow) = True
                    objBadGroups(varGroupKey) = True
                End If
            End If
        Next
    End If
    ' Master unique indexes: documents must not collide with each other or with existing records.
    For Each varIndexName In objUniqueKeys.Keys
        varColumns = EI_IndexColumns(udtColumns, objUniqueKeys(varIndexName))
        If Not IsEmpty(varColumns) Then
            Set objSeenValues = CreateObject("Scripting.Dictionary")
            objSeenValues.CompareMode = vbTextCompare
            For Each varGroupKey In objFirstRows.Keys
                EI_CheckCancel
                lngFirstRow = objFirstRows(varGroupKey)
                strValues = EI_ColumnValues(varStageRows, lngFirstRow, varColumns)
                If Len(strValues) > 0 Then
                    If objSeenValues.Exists(strValues) Then
                        lngOtherRow = objFirstRows(objSeenValues(strValues))
                        strMessage = EI_Format(EI_Text("Rows {0} and {1} are different documents but have the same value for unique index {2}. Tick the document key columns so that rows of one document are grouped together.", "第 {0} 行与第 {1} 行属于不同单据，但唯一索引 {2} 的值相同。请勾选单据键列，使同一单据的行合并在一起。"), varStageRows(0, lngOtherRow), varStageRows(0, lngFirstRow), varIndexName)
                        If Not objBadGroups.Exists(objSeenValues(strValues)) Then EI_RejectGroup objConnection, lngBatchID, varStageRows, lngOtherRow, objSeenValues(strValues), strValues, strMessage, objErrorRows, objBadGroups
                        If Not objBadGroups.Exists(varGroupKey) Then EI_RejectGroup objConnection, lngBatchID, varStageRows, lngFirstRow, varGroupKey, strValues, strMessage, objErrorRows, objBadGroups
                    Else
                        objSeenValues.Add strValues, varGroupKey
                    End If
                End If
            Next
            For Each varGroupKey In objFirstRows.Keys
                EI_CheckCancel
                If Not objBadGroups.Exists(varGroupKey) Then
                    lngFirstRow = objFirstRows(varGroupKey)
                    strValues = EI_ColumnValues(varStageRows, lngFirstRow, varColumns)
                    If Len(strValues) > 0 Then
                        If EI_MasterExists(objLookupConnection, strMasterSource, blnSqlServer, varStageRows, lngFirstRow, udtColumns, varColumns) Then
                            EI_RejectGroup objConnection, lngBatchID, varStageRows, lngFirstRow, varGroupKey, strValues, EI_Format(EI_Text("The master table already has a record with the same value for unique index {0}.", "主表中已存在唯一索引 {0} 值相同的记录。"), varIndexName), objErrorRows, objBadGroups
                        End If
                    End If
                End If
            Next
        End If
    Next
    For lngRowIndex = 0 To UBound(varStageRows, 2)
        lngExcelRow = CLng(varStageRows(0, lngRowIndex))
        If objBadGroups.Exists(strGroupKeys(lngRowIndex)) And Not objErrorRows.Exists(lngExcelRow) Then
            EI_LogError objConnection, lngBatchID, lngExcelRow, Null, Null, EI_Text("Another row of the same document has errors; the whole document was not imported.", "同一单据的其他行有错误，整张单据未导入。")
        End If
    Next
    objConnection.CommitTrans
    blnInTransaction = False
    Exit Sub
Failed:
    lngErrorNumber = Err.Number
    strMessage = Err.Description
    On Error GoTo RecoveryFailed
    If Not rstData Is Nothing Then
        If rstData.State <> 0 Then rstData.Close
    End If
    If blnInTransaction Then objConnection.RollbackTrans
    On Error GoTo 0
    Err.Raise lngErrorNumber, "ExcelImport.Documents", strMessage
RecoveryFailed:
    Err.Raise lngErrorNumber, "ExcelImport.Documents", strMessage & EI_Text("; restoring the validation transaction failed: ", "；恢复校验事务失败：") & Err.Description
End Sub

Private Function EI_RejectedRows(ByVal objConnection As Object, ByVal lngBatchID As Long) As Long
    Dim rstData As Object
    Set rstData = objConnection.Execute("SELECT Count(*) AS N FROM tblEI_Stage AS s WHERE EXISTS (SELECT * FROM tblEI_Errors AS e WHERE e.BatchID=" & lngBatchID & " AND e.ExcelRow=s.EI_Row)")
    EI_RejectedRows = CLng(rstData!N)
    rstData.Close
End Function

' Typed stage for the detail table only, plus the generated master ID.
Private Sub EI_CreateDetailStage(ByVal objConnection As Object, ByRef udtColumns() As typImportColumn)
    Dim udtDetailColumns() As typImportColumn
    Dim lngColumnIndex As Long
    Dim lngDetailCount As Long
    ReDim udtDetailColumns(1 To UBound(udtColumns))
    For lngColumnIndex = 1 To UBound(udtColumns)
        If udtColumns(lngColumnIndex).strRole = "DETAIL" Then
            lngDetailCount = lngDetailCount + 1
            udtDetailColumns(lngDetailCount) = udtColumns(lngColumnIndex)
        End If
    Next
    ReDim Preserve udtDetailColumns(1 To lngDetailCount)
    EI_CreateStageTable objConnection, udtDetailColumns, True
    EI_Execute objConnection, "ALTER TABLE " & strTYPED_STAGE_TABLE_NAME & " ADD COLUMN EI_MasterID LONG"
End Sub

Private Function EI_DetailAppendSql(ByVal strDetailTable As String, ByVal strLinkField As String, ByRef udtColumns() As typImportColumn) As String
    Dim strTargetFields As String
    Dim strStageFields As String
    Dim lngColumnIndex As Long
    Dim lngDetailCount As Long
    strTargetFields = EI_Q(strLinkField)
    strStageFields = "EI_MasterID"
    For lngColumnIndex = 1 To UBound(udtColumns)
        If udtColumns(lngColumnIndex).strRole = "DETAIL" Then
            lngDetailCount = lngDetailCount + 1
            strTargetFields = strTargetFields & "," & EI_Q(udtColumns(lngColumnIndex).strFieldName)
            strStageFields = strStageFields & ",T" & lngDetailCount
        End If
    Next
    EI_DetailAppendSql = "INSERT INTO " & EI_Q(strDetailTable) & " (" & strTargetFields & ") SELECT " & strStageFields & " FROM " & strTYPED_STAGE_TABLE_NAME
End Function

' Runs inside the caller's import transaction: inserts one master row per document,
' captures its AutoNumber and buffers the detail rows with that ID.
Private Function EI_WriteDocuments(ByVal objConnection As Object, ByVal lngBatchID As Long, ByRef udtColumns() As typImportColumn, ByVal strMasterTable As String, ByVal strMasterKeyField As String) As Long
    On Error GoTo Failed
    Dim rstData As Object
    Dim rstMaster As Object
    Dim rstStageBuffer As Object
    Dim objMasterIDs As Object
    Dim varStageRows As Variant
    Dim strGroupKey As String
    Dim strMasterFields As String
    Dim lngColumnIndex As Long
    Dim lngRowIndex As Long
    Dim lngStageColumn As Long
    Dim lngWrittenRows As Long
    Dim lngErrorNumber As Long
    Dim strMessage As String
    Dim blnHasKey As Boolean
    blnHasKey = EI_HasKeyColumns(udtColumns)
    strMasterFields = EI_Q(strMasterKeyField)
    For lngColumnIndex = 1 To UBound(udtColumns)
        If udtColumns(lngColumnIndex).strRole <> "DETAIL" Then strMasterFields = strMasterFields & "," & EI_Q(udtColumns(lngColumnIndex).strFieldName)
    Next
    Set objMasterIDs = CreateObject("Scripting.Dictionary")
    Set rstMaster = CreateObject("ADODB.Recordset")
    rstMaster.CursorLocation = 2
    rstMaster.Open "SELECT " & strMasterFields & " FROM " & EI_Q(strMasterTable) & " WHERE 1=0", objConnection, 1, 3
    Set rstData = EI_ValidRows(objConnection, lngBatchID)
    Do Until rstData.EOF
        EI_CheckCancel
        varStageRows = rstData.GetRows(1000)
        Set rstStageBuffer = EI_StageBuffer(objConnection, strTYPED_STAGE_TABLE_NAME)
        For lngRowIndex = 0 To UBound(varStageRows, 2)
            strGroupKey = EI_GroupKey(varStageRows, lngRowIndex, udtColumns, blnHasKey)
            If Not objMasterIDs.Exists(strGroupKey) Then
                rstMaster.AddNew
                lngStageColumn = 0
                For lngColumnIndex = 1 To UBound(udtColumns)
                    If udtColumns(lngColumnIndex).strRole <> "DETAIL" Then
                        lngStageColumn = lngStageColumn + 1
                        rstMaster.Fields(lngStageColumn).Value = EI_Convert(varStageRows(lngColumnIndex, lngRowIndex), udtColumns(lngColumnIndex).lngFieldType, mlngExcelDateOffset)
                    End If
                Next
                rstMaster.Update
                objMasterIDs.Add strGroupKey, CLng(rstMaster.Fields(0).Value)
            End If
            rstStageBuffer.AddNew
            rstStageBuffer.Fields(0).Value = CLng(varStageRows(0, lngRowIndex))
            lngStageColumn = 0
            For lngColumnIndex = 1 To UBound(udtColumns)
                If udtColumns(lngColumnIndex).strRole = "DETAIL" Then
                    lngStageColumn = lngStageColumn + 1
                    rstStageBuffer.Fields(lngStageColumn).Value = EI_Convert(varStageRows(lngColumnIndex, lngRowIndex), udtColumns(lngColumnIndex).lngFieldType, mlngExcelDateOffset)
                End If
            Next
            rstStageBuffer.Fields("EI_MasterID").Value = objMasterIDs(strGroupKey)
            rstStageBuffer.Update
            lngWrittenRows = lngWrittenRows + 1
        Next
        rstStageBuffer.UpdateBatch 3
        rstStageBuffer.Close
        Set rstStageBuffer = Nothing
        EI_Status EI_Format(EI_Text("Writing documents: {0} masters; {1} detail rows staged", "正在写入单据：主表 {0} 张；子表暂存 {1} 行"), objMasterIDs.Count, lngWrittenRows)
    Loop
    rstData.Close
    rstMaster.Close
    EI_WriteDocuments = objMasterIDs.Count
    Exit Function
Failed:
    lngErrorNumber = Err.Number
    strMessage = Err.Description
    On Error Resume Next
    If Not rstData Is Nothing Then
        If rstData.State <> 0 Then rstData.Close
    End If
    If Not rstStageBuffer Is Nothing Then
        If rstStageBuffer.State <> 0 Then rstStageBuffer.Close
    End If
    If Not rstMaster Is Nothing Then
        If rstMaster.State <> 0 Then
            rstMaster.CancelUpdate
            rstMaster.Close
        End If
    End If
    On Error GoTo 0
    Err.Raise lngErrorNumber, "ExcelImport.Documents", strMessage
End Function

Private Function EI_ValidateStage(ByVal objConnection As Object, ByVal lngBatchID As Long, ByRef udtColumns() As typImportColumn) As Long
    On Error GoTo Failed
    Dim rstData As Object
    Dim varStageRows As Variant
    Dim lngColumnIndex As Long
    Dim lngRowIndex As Long
    Dim lngCheckedRows As Long
    Dim lngErrorNumber As Long
    Dim strReason As String
    Dim strMessage As String
    Dim blnInvalidRow As Boolean
    Dim blnInTransaction As Boolean
    Set rstData = objConnection.Execute("SELECT * FROM tblEI_Stage ORDER BY EI_Row")
    objConnection.BeginTrans
    blnInTransaction = True
    Do Until rstData.EOF
        EI_CheckCancel
        varStageRows = rstData.GetRows(1000)
        For lngRowIndex = 0 To UBound(varStageRows, 2)
            blnInvalidRow = False
            For lngColumnIndex = 1 To UBound(udtColumns)
                strReason = EI_Reason(varStageRows(lngColumnIndex, lngRowIndex), udtColumns(lngColumnIndex).lngFieldType, udtColumns(lngColumnIndex).lngFieldSize, udtColumns(lngColumnIndex).blnRequired, mlngExcelDateOffset)
                If Len(strReason) > 0 Then
                    EI_LogError objConnection, lngBatchID, CLng(varStageRows(0, lngRowIndex)), udtColumns(lngColumnIndex).strFieldName, varStageRows(lngColumnIndex, lngRowIndex), strReason
                    blnInvalidRow = True
                End If
            Next
            If blnInvalidRow Then EI_ValidateStage = EI_ValidateStage + 1
            lngCheckedRows = lngCheckedRows + 1
        Next
        EI_Status EI_Format(EI_Text("Validating: {0} rows; {1} rows with errors", "正在校验：{0} 行；发现 {1} 行错误"), lngCheckedRows, EI_ValidateStage)
    Loop
    rstData.Close
    objConnection.CommitTrans
    blnInTransaction = False
    Exit Function
Failed:
    lngErrorNumber = Err.Number
    strMessage = Err.Description
    On Error GoTo RecoveryFailed
    If Not rstData Is Nothing Then
        If rstData.State <> 0 Then rstData.Close
    End If
    If blnInTransaction Then objConnection.RollbackTrans
    On Error GoTo 0
    Err.Raise lngErrorNumber, "ExcelImport.Validation", strMessage
RecoveryFailed:
    Err.Raise lngErrorNumber, "ExcelImport.Validation", strMessage & EI_Text("; restoring the validation transaction failed: ", "；恢复校验事务失败：") & Err.Description
End Function

Private Function EI_ValidRows(ByVal objConnection As Object, ByVal lngBatchID As Long) As Object
    Set EI_ValidRows = objConnection.Execute("SELECT s.* FROM tblEI_Stage AS s WHERE NOT EXISTS (SELECT * FROM tblEI_Errors AS e WHERE e.BatchID=" & lngBatchID & " AND e.ExcelRow=s.EI_Row) ORDER BY s.EI_Row")
End Function

Private Sub EI_WriteTypedStage(ByVal objConnection As Object, ByVal lngBatchID As Long, ByRef udtColumns() As typImportColumn)
    On Error GoTo Failed
    Dim rstData As Object
    Dim rstStageBuffer As Object
    Dim varStageRows As Variant
    Dim lngColumnIndex As Long
    Dim lngRowIndex As Long
    Dim lngCheckedRows As Long
    Dim lngErrorNumber As Long
    Dim strMessage As String
    Dim blnInTransaction As Boolean
    EI_CreateStageTable objConnection, udtColumns, True
    Set rstData = EI_ValidRows(objConnection, lngBatchID)
    objConnection.BeginTrans
    blnInTransaction = True
    Do Until rstData.EOF
        EI_CheckCancel
        varStageRows = rstData.GetRows(1000)
        Set rstStageBuffer = EI_StageBuffer(objConnection, strTYPED_STAGE_TABLE_NAME)
        For lngRowIndex = 0 To UBound(varStageRows, 2)
            rstStageBuffer.AddNew
            rstStageBuffer.Fields(0).Value = CLng(varStageRows(0, lngRowIndex))
            For lngColumnIndex = 1 To UBound(udtColumns)
                rstStageBuffer.Fields(lngColumnIndex).Value = EI_Convert(varStageRows(lngColumnIndex, lngRowIndex), udtColumns(lngColumnIndex).lngFieldType, mlngExcelDateOffset)
            Next
            rstStageBuffer.Update
            lngCheckedRows = lngCheckedRows + 1
        Next
        rstStageBuffer.UpdateBatch 3
        rstStageBuffer.Close
        Set rstStageBuffer = Nothing
        EI_Status EI_Format(EI_Text("Building typed staging data: {0} rows", "正在生成类型化暂存数据：{0} 行"), lngCheckedRows)
    Loop
    rstData.Close
    Set rstData = Nothing
    EI_CheckCancel
    objConnection.CommitTrans
    blnInTransaction = False
    Exit Sub
Failed:
    lngErrorNumber = Err.Number
    strMessage = Err.Description
    On Error GoTo CleanupFailed
    If Not rstData Is Nothing Then
        If rstData.State <> 0 Then rstData.Close
    End If
    If Not rstStageBuffer Is Nothing Then
        If rstStageBuffer.State <> 0 Then rstStageBuffer.Close
    End If
    If blnInTransaction Then objConnection.RollbackTrans
    On Error GoTo 0
    Err.Raise lngErrorNumber, "ExcelImport.TypedStage", strMessage
CleanupFailed:
    Err.Raise lngErrorNumber, "ExcelImport.TypedStage", strMessage & EI_Text("; releasing staging resources failed: ", "；释放暂存资源失败：") & Err.Description
End Sub

Private Function EI_AdoType(ByVal lngFieldType As Long) As Long
    Select Case lngFieldType
        Case dbBoolean: EI_AdoType = lngADO_BOOLEAN
        Case dbByte: EI_AdoType = 17
        Case dbInteger: EI_AdoType = 2
        Case dbLong: EI_AdoType = lngADO_INTEGER
        Case dbCurrency: EI_AdoType = 6
        Case dbSingle: EI_AdoType = 4
        Case dbDouble: EI_AdoType = 5
        Case dbDate: EI_AdoType = lngADO_TIMESTAMP
        Case dbText: EI_AdoType = lngADO_UNICODE_TEXT
        Case dbMemo: EI_AdoType = lngADO_UNICODE_LONG_TEXT
        Case 16: EI_AdoType = 20
        Case 20: EI_AdoType = lngADO_DECIMAL
        Case Else: Err.Raise vbObjectError + 2111, , EI_Text("Unsupported target field type.", "不支持的目标字段类型。")
    End Select
End Function

' With blnDocuments, also stores a document number (EI_Doc) per row; returns the document count.
Private Function EI_ServerUpload(ByVal objLocalConnection As Object, ByVal objTargetConnection As Object, ByVal lngBatchID As Long, ByRef udtColumns() As typImportColumn, Optional ByVal blnDocuments As Boolean = False) As Long
    Dim rstData As Object
    Dim objCommand As Object
    Dim objDocuments As Object
    Dim varStageRows As Variant
    Dim varValue As Variant
    Dim strTargetFields As String
    Dim strParameterMarkers As String
    Dim strGroupKey As String
    Dim strSql As String
    Dim lngColumnIndex As Long
    Dim lngRowIndex As Long
    Dim lngBatchSize As Long
    Dim lngUploadedRows As Long
    Dim blnHasKey As Boolean
    strTargetFields = "EI_Row"
    strParameterMarkers = "?"
    If blnDocuments Then
        strTargetFields = strTargetFields & ",EI_Doc"
        strParameterMarkers = strParameterMarkers & ",?"
        Set objDocuments = CreateObject("Scripting.Dictionary")
        blnHasKey = EI_HasKeyColumns(udtColumns)
    End If
    For lngColumnIndex = 1 To UBound(udtColumns)
        strTargetFields = strTargetFields & ",T" & lngColumnIndex
        strParameterMarkers = strParameterMarkers & ",?"
    Next
    EI_CreateServerStage objTargetConnection, udtColumns, blnDocuments
    lngBatchSize = 2000 \ (UBound(udtColumns) + 2)
    If lngBatchSize > 500 Then lngBatchSize = 500
    Set rstData = EI_ValidRows(objLocalConnection, lngBatchID)
    Do Until rstData.EOF
        EI_CheckCancel
        varStageRows = rstData.GetRows(lngBatchSize)
        Set objCommand = EI_Command(objTargetConnection, "")
        strSql = "INSERT INTO #EI_Stage (" & strTargetFields & ") VALUES "
        For lngRowIndex = 0 To UBound(varStageRows, 2)
            If lngRowIndex > 0 Then strSql = strSql & ","
            strSql = strSql & "(" & strParameterMarkers & ")"
            EI_AddParameter objCommand, lngADO_INTEGER, CLng(varStageRows(0, lngRowIndex))
            If blnDocuments Then
                strGroupKey = EI_GroupKey(varStageRows, lngRowIndex, udtColumns, blnHasKey)
                If Not objDocuments.Exists(strGroupKey) Then objDocuments.Add strGroupKey, objDocuments.Count + 1
                EI_AddParameter objCommand, lngADO_INTEGER, CLng(objDocuments(strGroupKey))
            End If
            For lngColumnIndex = 1 To UBound(udtColumns)
                varValue = EI_Convert(varStageRows(lngColumnIndex, lngRowIndex), udtColumns(lngColumnIndex).lngFieldType, mlngExcelDateOffset)
                EI_AddParameter objCommand, EI_AdoType(udtColumns(lngColumnIndex).lngFieldType), varValue, udtColumns(lngColumnIndex).lngFieldSize, udtColumns(lngColumnIndex).bytPrecision, udtColumns(lngColumnIndex).bytScale
            Next
            lngUploadedRows = lngUploadedRows + 1
        Next
        objCommand.CommandText = strSql
        objCommand.Execute , , lngADO_EXECUTE_NO_RECORDS
        EI_Status EI_Format(EI_Text("Uploading SQL Server staging rows in batches: {0}", "正在分批上传 SQL Server 暂存表：{0} 行"), lngUploadedRows)
    Loop
    rstData.Close
    If blnDocuments Then EI_ServerUpload = objDocuments.Count
End Function

' Collects the EI_* values selected at the end of a multi-statement batch.
Private Function EI_ServerValues(ByVal objTargetConnection As Object, ByVal strSql As String) As Object
    Dim rstData As Object
    Dim fldField As Object
    Dim objValues As Object
    Set objValues = CreateObject("Scripting.Dictionary")
    Set rstData = objTargetConnection.Execute(strSql)
    Do Until rstData Is Nothing
        If rstData.State <> 0 Then
            If Not rstData.EOF Then
                For Each fldField In rstData.Fields
                    If Left$(fldField.Name, 3) = "EI_" Then objValues(fldField.Name) = fldField.Value
                Next
            End If
        End If
        Set rstData = rstData.NextRecordset
    Loop
    Set EI_ServerValues = objValues
End Function

Private Function EI_ServerAppend(ByVal objTargetConnection As Object, ByVal strTableName As String, ByVal strTargetFields As String, ByVal strStageFields As String) As Long
    Dim objValues As Object
    Set objValues = EI_ServerValues(objTargetConnection, "SET NOCOUNT ON; DECLARE @EI_Count int; INSERT INTO " & strTableName & " (" & strTargetFields & ") SELECT " & strStageFields & " FROM #EI_Stage; SET @EI_Count=@@ROWCOUNT; DROP TABLE #EI_Stage; SELECT @EI_Count AS EI_Appended;")
    If Not objValues.Exists("EI_Appended") Then Err.Raise vbObjectError + 2137, , EI_Text("SQL Server did not return the appended row count; the batch was not committed.", "SQL Server 未返回追加行数，拒绝提交。")
    EI_ServerAppend = CLng(objValues("EI_Appended"))
End Function

' MERGE ... ON 1=0 lets OUTPUT pair each staged document with its new IDENTITY value.
Private Function EI_ServerDocumentSql(ByVal strMasterSource As String, ByVal strMasterKeyField As String, ByVal strDetailSource As String, ByVal strLinkField As String, ByRef udtColumns() As typImportColumn) As String
    Dim strMasterFields As String
    Dim strMasterValues As String
    Dim strDetailFields As String
    Dim strDetailValues As String
    Dim lngColumnIndex As Long
    For lngColumnIndex = 1 To UBound(udtColumns)
        If udtColumns(lngColumnIndex).strRole = "DETAIL" Then
            strDetailFields = strDetailFields & "," & EI_Q(udtColumns(lngColumnIndex).strFieldName)
            strDetailValues = strDetailValues & ",s.T" & lngColumnIndex
        Else
            strMasterFields = strMasterFields & "," & EI_Q(udtColumns(lngColumnIndex).strFieldName)
            strMasterValues = strMasterValues & ",s.T" & lngColumnIndex
        End If
    Next
    EI_ServerDocumentSql = "SET NOCOUNT ON; DECLARE @EI_Masters int, @EI_Details int; " & _
        "IF OBJECT_ID('tempdb..#EI_IDs') IS NOT NULL DROP TABLE #EI_IDs; " & _
        "CREATE TABLE #EI_IDs (EI_Doc int NOT NULL PRIMARY KEY, EI_ID bigint NOT NULL); " & _
        "MERGE INTO " & strMasterSource & " AS t USING (SELECT s.EI_Doc" & strMasterValues & " FROM #EI_Stage AS s WHERE s.EI_Row=(SELECT MIN(x.EI_Row) FROM #EI_Stage AS x WHERE x.EI_Doc=s.EI_Doc)) AS s ON 1=0 " & _
        "WHEN NOT MATCHED THEN INSERT (" & Mid$(strMasterFields, 2) & ") VALUES (" & Mid$(strMasterValues, 2) & ") " & _
        "OUTPUT s.EI_Doc, inserted." & EI_Q(strMasterKeyField) & " INTO #EI_IDs (EI_Doc, EI_ID); " & _
        "SET @EI_Masters=@@ROWCOUNT; " & _
        "INSERT INTO " & strDetailSource & " (" & EI_Q(strLinkField) & strDetailFields & ") SELECT m.EI_ID" & strDetailValues & " FROM #EI_Stage AS s INNER JOIN #EI_IDs AS m ON m.EI_Doc=s.EI_Doc ORDER BY s.EI_Row; " & _
        "SET @EI_Details=@@ROWCOUNT; DROP TABLE #EI_IDs; DROP TABLE #EI_Stage; SELECT @EI_Masters AS EI_Masters, @EI_Details AS EI_Details;"
End Function

Private Function EI_ServerDocuments(ByVal objTargetConnection As Object, ByVal strSql As String, ByRef lngMasterRows As Long) As Long
    Dim objValues As Object
    Set objValues = EI_ServerValues(objTargetConnection, strSql)
    If Not objValues.Exists("EI_Masters") Or Not objValues.Exists("EI_Details") Then Err.Raise vbObjectError + 2137, , EI_Text("SQL Server did not return the appended row count; the batch was not committed.", "SQL Server 未返回追加行数，拒绝提交。")
    lngMasterRows = CLng(objValues("EI_Masters"))
    EI_ServerDocuments = CLng(objValues("EI_Details"))
End Function

Private Function EI_AdoErrors(ByVal objConnection As Object) As String
    Dim objAdoError As Object
    If objConnection Is Nothing Then Exit Function
    For Each objAdoError In objConnection.Errors
        EI_AdoErrors = EI_AdoErrors & vbCrLf & "ADO " & objAdoError.NativeError & " / " & objAdoError.SQLState & "：" & objAdoError.Description
    Next
End Function

Private Function EI_RollbackError(ByVal objConnection As Object) As String
    On Error GoTo Failed
    objConnection.RollbackTrans
    Exit Function
Failed:
    EI_RollbackError = EI_Text("Rollback failed: ", "回滚失败：") & Err.Description & EI_AdoErrors(objConnection)
End Function

Public Function EI_Run(Optional ByVal blnSilent As Boolean = False) As Boolean
    On Error GoTo Failed
    Dim dbsDatabase As DAO.Database
    Dim tdfTargetTable As DAO.TableDef
    Dim tdfDetailTable As DAO.TableDef
    Dim objLocalConnection As Object
    Dim objTargetConnection As Object
    Dim objDetailConnection As Object
    Dim objTargetMetadata As Object
    Dim objDetailMetadata As Object
    Dim objUniqueKeys As Object
    Dim strLinkField As String
    Dim strMasterKeyField As String
    Dim strMasterSource As String
    Dim lngMasterRows As Long
    Dim lngDocumentCount As Long
    Dim blnDetailSqlServer As Boolean
    Dim blnLinkValid As Boolean
    Dim rstData As Object
    Dim varFieldMappings As Variant
    Dim varAffectedRows As Variant
    Dim udtColumns() As typImportColumn
    Dim frmImport As Access.Form
    Dim objWorksheet As Object
    Dim strTargetFields As String
    Dim strStageFields As String
    Dim strSql As String
    Dim strStatus As String
    Dim strMessage As String
    Dim strRollbackError As String
    Dim lngBatchID As Long
    Dim lngSourceRows As Long
    Dim lngImportedRows As Long
    Dim lngRejectedRows As Long
    Dim lngColumnIndex As Long
    Dim lngHeaderRow As Long
    Dim lngErrorNumber As Long
    Dim blnInTransaction As Boolean
    Dim blnSqlServer As Boolean
    Dim blnCommitStarted As Boolean
    Dim blnCompleted As Boolean
    Dim blnCommitUnknown As Boolean
    Dim sngStartTime As Single
    If mblnImportBusy Then Exit Function
    sngStartTime = Timer()
    Set frmImport = Forms(strIMPORT_FORM_NAME)
    If mobjWorkbook Is Nothing Then Err.Raise vbObjectError + 2112, , EI_Text("Select an Excel file first.", "请先选择 Excel 文件。")
    If Not mblnMappingReady Then Err.Raise vbObjectError + 2138, , EI_Text("Select a valid target table and worksheet, then rebuild the field mapping.", "请先选择有效的目标表、工作表并重新生成字段映射。")
    If frmImport!sfrDetail.Form.Dirty Then frmImport!sfrDetail.Form.Dirty = False
    Set dbsDatabase = CurrentDb
    Set tdfTargetTable = dbsDatabase.TableDefs(CStr(Nz(frmImport!cboTableName, "")))
    Set objLocalConnection = EI_LocalConnection()
    Set objTargetMetadata = EI_TargetMetadata(tdfTargetTable, objTargetConnection, blnSqlServer)
    If mblnDetailMode Then
        strMasterKeyField = EI_AutoNumberField(objTargetMetadata, tdfTargetTable.Name)
        Set tdfDetailTable = dbsDatabase.TableDefs(CStr(Nz(frmImport!cboDetailTable, "")))
        Set objDetailMetadata = EI_TargetMetadata(tdfDetailTable, objDetailConnection, blnDetailSqlServer)
        EI_RequireSameBackEnd blnSqlServer, blnDetailSqlServer, objTargetConnection, objDetailConnection
        EI_CloseConnection objDetailConnection
        strLinkField = CStr(Nz(frmImport!cboLinkField, ""))
        If Len(strLinkField) = 0 Then Err.Raise vbObjectError + 2161, , EI_Text("Select the detail link field.", "请选择子表关联字段。")
        blnLinkValid = objDetailMetadata.Exists(strLinkField)
        If blnLinkValid Then blnLinkValid = EI_IsLinkField(objDetailMetadata(strLinkField))
        If Not blnLinkValid Then Err.Raise vbObjectError + 2161, , EI_Text("The detail link field cannot be written: ", "子表关联字段不可写入：") & strLinkField
        If blnSqlServer Then
            strMasterSource = EI_ServerTable(tdfTargetTable.SourceTableName)
        Else
            strMasterSource = EI_Q(tdfTargetTable.Name)
        End If
        Set objUniqueKeys = EI_UniqueKeys(tdfTargetTable, objTargetConnection, blnSqlServer, objTargetMetadata)
    End If
    Set rstData = objLocalConnection.Execute("SELECT ColIndex,AccessField,KeyColumn FROM tblEI_Map WHERE SkipColumn=False ORDER BY ColIndex")
    If rstData.EOF Then Err.Raise vbObjectError + 2115, , EI_Text("Select at least one column to import.", "至少需要选择一列。")
    varFieldMappings = rstData.GetRows()
    rstData.Close
    Set rstData = Nothing
    EI_BuildColumns varFieldMappings, objTargetMetadata, objDetailMetadata, strLinkField, udtColumns
    If Not blnSqlServer Then EI_CloseConnection objTargetConnection
    lngHeaderRow = EI_HeaderRow(frmImport)
    Set objWorksheet = mobjWorkbook.Worksheets(CStr(frmImport!cboSheetName))
    mblnCancelRequested = False
    EI_SetBusy True
    lngBatchID = EI_StartBatch(objLocalConnection, frmImport)
    frmImport!txtBatchID = lngBatchID
    lngSourceRows = EI_WriteStage(objLocalConnection, objWorksheet, lngHeaderRow, udtColumns)
    If lngSourceRows = 0 Then Err.Raise vbObjectError + 2120, , EI_Text("The mapped columns contain no non-empty data rows.", "映射列中没有非空数据行。")
    Set rstData = objLocalConnection.Execute("SELECT Count(*) AS N FROM tblEI_Stage")
    If CLng(rstData!N) <> lngSourceRows Then Err.Raise vbObjectError + 2139, , EI_Text("The raw staging row count is inconsistent; import stopped.", "原始暂存行数异常，已停止导入。")
    rstData.Close
    Set rstData = Nothing
    lngRejectedRows = EI_ValidateStage(objLocalConnection, lngBatchID, udtColumns)
    If mblnDetailMode Then
        If blnSqlServer Then
            EI_ValidateDocuments objLocalConnection, lngBatchID, udtColumns, objTargetConnection, strMasterSource, True, objUniqueKeys
        Else
            EI_ValidateDocuments objLocalConnection, lngBatchID, udtColumns, objLocalConnection, strMasterSource, False, objUniqueKeys
        End If
        lngRejectedRows = EI_RejectedRows(objLocalConnection, lngBatchID)
    End If
    For lngColumnIndex = 1 To UBound(udtColumns)
        If lngColumnIndex > 1 Then
            strTargetFields = strTargetFields & ","
            strStageFields = strStageFields & ","
        End If
        strTargetFields = strTargetFields & EI_Q(udtColumns(lngColumnIndex).strFieldName)
        strStageFields = strStageFields & "T" & lngColumnIndex
    Next
    If lngRejectedRows > 0 And Not Nz(frmImport!chkSkipInvalid, False) Then
        strStatus = EI_Text("Validation failed", "校验未通过")
        strMessage = EI_Format(EI_Text("{0} rows failed validation; nothing was written to the target table. See Error details.", "有 {0} 行未通过校验；目标表未写入任何数据。请查看错误明细。"), lngRejectedRows)
    Else
        EI_CheckCancel
        If mblnDetailMode And Not blnSqlServer Then
            EI_CreateDetailStage objLocalConnection, udtColumns
            Set objTargetConnection = objLocalConnection
        ElseIf Not blnSqlServer Then
            EI_WriteTypedStage objLocalConnection, lngBatchID, udtColumns
            ' ACE must read the newly created staging table on its creating connection.
            Set objTargetConnection = objLocalConnection
        End If
        EI_CheckCancel
        objTargetConnection.BeginTrans
        blnInTransaction = True
        If mblnDetailMode And blnSqlServer Then
            lngDocumentCount = EI_ServerUpload(objLocalConnection, objTargetConnection, lngBatchID, udtColumns, True)
            EI_CheckCancel
            EI_Status EI_Text("Writing master and detail rows on SQL Server in one batch; this step cannot be cancelled...", "正在 SQL Server 上批量写入主表和子表；此步骤结束前无法取消...")
            lngImportedRows = EI_ServerDocuments(objTargetConnection, EI_ServerDocumentSql(strMasterSource, strMasterKeyField, EI_ServerTable(tdfDetailTable.SourceTableName), strLinkField, udtColumns), lngMasterRows)
            If lngMasterRows <> lngDocumentCount Then Err.Raise vbObjectError + 2162, , EI_Text("The number of master records written does not match the documents; the batch was not committed.", "写入的主表记录数与单据数不符，已拒绝提交。")
        ElseIf mblnDetailMode Then
            lngMasterRows = EI_WriteDocuments(objTargetConnection, lngBatchID, udtColumns, tdfTargetTable.Name, strMasterKeyField)
            EI_Status EI_Text("Appending detail rows in one ADO batch; this step cannot be cancelled...", "正在通过 ADO 批量追加子表；此步骤结束前无法取消...")
            objTargetConnection.Execute EI_DetailAppendSql(tdfDetailTable.Name, strLinkField, udtColumns), varAffectedRows, lngADO_EXECUTE_NO_RECORDS
            lngImportedRows = CLng(varAffectedRows)
        ElseIf blnSqlServer Then
            EI_ServerUpload objLocalConnection, objTargetConnection, lngBatchID, udtColumns
            EI_CheckCancel
            EI_Status EI_Text("Appending on SQL Server in one batch; this step cannot be cancelled...", "正在 SQL Server 上执行批量追加；此步骤结束前无法取消...")
            lngImportedRows = EI_ServerAppend(objTargetConnection, EI_ServerTable(tdfTargetTable.SourceTableName), strTargetFields, strStageFields)
        Else
            EI_Status EI_Text("Appending to Access in one ADO batch; this step cannot be cancelled...", "正在通过 ADO 执行 Access 批量追加；此步骤结束前无法取消...")
            strSql = "INSERT INTO " & EI_Q(tdfTargetTable.Name) & " (" & strTargetFields & ") SELECT " & strStageFields & " FROM tblEI_TypedStage"
            objTargetConnection.Execute strSql, varAffectedRows, lngADO_EXECUTE_NO_RECORDS
            lngImportedRows = CLng(varAffectedRows)
        End If
        If lngImportedRows <> lngSourceRows - lngRejectedRows Then Err.Raise vbObjectError + 2121, , EI_Text("The appended row count does not match validation; the batch was not committed.", "追加行数与校验结果不符，已拒绝提交。")
        blnCommitStarted = True
        objTargetConnection.CommitTrans
        blnCommitStarted = False
        blnInTransaction = False
        blnCompleted = True
        strStatus = EI_Text("Completed", "完成")
        If mblnDetailMode Then
            strMessage = EI_Format(EI_Text("Appended {0} master records and {1} detail rows; skipped {2} rows. Batch: {3}. Elapsed: {4} s.", "已追加主表 {0} 张单据、子表 {1} 行；跳过 {2} 行。批次：{3}。用时 {4} 秒。"), lngMasterRows, lngImportedRows, lngRejectedRows, lngBatchID, Format$(Timer() - sngStartTime, "0.00"))
        Else
            strMessage = EI_Format(EI_Text("Appended {0} rows; skipped {1} rows. Batch: {2}. Elapsed: {3} s.", "批量追加 {0} 行；跳过 {1} 行。批次：{2}。用时 {3} 秒。"), lngImportedRows, lngRejectedRows, lngBatchID, Format$(Timer() - sngStartTime, "0.00"))
        End If
    End If
    EI_FinishBatch objLocalConnection, lngBatchID, strStatus, lngSourceRows, lngImportedRows, lngRejectedRows, strMessage
    EI_DropStage objLocalConnection
    If blnSqlServer Then EI_CloseConnection objTargetConnection
    EI_CloseConnection objLocalConnection
    EI_SetBusy False
    EI_Status strMessage
    EI_Run = blnCompleted
    If Not blnSilent Then MsgBox strMessage, vbInformation, EI_Text("Excel import", "Excel 导入")
    Exit Function
Failed:
    lngErrorNumber = Err.Number
    strMessage = "#" & lngErrorNumber & ": " & Err.Description & EI_AdoErrors(objTargetConnection) & EI_AdoErrors(objLocalConnection)
    On Error GoTo RecoveryFailed
    If blnInTransaction Then
        strRollbackError = EI_RollbackError(objTargetConnection)
        If Not blnCommitStarted And Len(strRollbackError) = 0 Then lngImportedRows = 0
        blnInTransaction = False
    End If
    If lngBatchID > 0 Then
        strStatus = EI_Text("Failed", "失败")
        If lngErrorNumber = vbObjectError + 2101 Then strStatus = EI_Text("Cancelled", "已取消")
        If blnCommitStarted Or Len(strRollbackError) > 0 Then
            blnCommitUnknown = True
            strStatus = EI_Text("Commit status unknown", "提交状态待核实")
            strMessage = EI_Text("Commit or rollback failed, so it is unknown whether the target table was committed. Check it before retrying.", "提交或回滚异常，不能确认目标表是否已提交；请先核实，勿直接重试。") & vbCrLf & strMessage
            If Len(strRollbackError) > 0 Then strMessage = strMessage & vbCrLf & strRollbackError
        ElseIf lngImportedRows > 0 Then
            strStatus = EI_Text("Committed; cleanup failed", "已提交，后处理失败")
            strMessage = EI_Format(EI_Text("{0} rows were committed to the target table; do not import again. Post-processing error: ", "目标表已提交 {0} 行，请勿重复导入。后处理错误："), lngImportedRows) & strMessage
        Else
            strMessage = strMessage & vbCrLf & EI_Text("Nothing from this batch was committed. Unique index, validation rule and other constraint errors roll back the whole batch.", "本批次未向目标表提交数据。唯一索引、表验证规则等约束错误会使整批回滚。")
        End If
        EI_LogError objLocalConnection, lngBatchID, 0, Null, Null, strMessage
        If blnCommitUnknown Then
            EI_FinishBatch objLocalConnection, lngBatchID, strStatus, lngSourceRows, Null, lngRejectedRows, strMessage
        Else
            EI_FinishBatch objLocalConnection, lngBatchID, strStatus, lngSourceRows, lngImportedRows, lngRejectedRows, strMessage
        End If
    End If
    If Not rstData Is Nothing Then
        If rstData.State <> 0 Then rstData.Close
    End If
    If Not objLocalConnection Is Nothing Then EI_DropStage objLocalConnection
    If blnSqlServer Then EI_CloseConnection objTargetConnection
    EI_CloseConnection objDetailConnection
    EI_CloseConnection objLocalConnection
    EI_SetBusy False
    EI_Status strMessage
    If Not blnSilent Then MsgBox strMessage, vbExclamation, EI_Text("Import not completed", "导入未完成")
    Exit Function
RecoveryFailed:
    EI_SetBusy False
    If blnSilent Then
        Err.Raise lngErrorNumber, "ExcelImport.Recovery", strMessage & EI_Text("; recovery failed: ", "；恢复失败：") & Err.Description
    Else
        MsgBox strMessage & vbCrLf & EI_Text("Rollback or cleanup also failed: ", "回滚或清理时又发生错误：") & Err.Description & vbCrLf & EI_Text("Check the target table and import history to confirm the commit status before retrying.", "请检查目标表及导入历史，确认提交状态后再重试。"), vbCritical, EI_Text("Check the database", "需要检查数据库")
    End If
End Function

Public Function EI_Errors() As Boolean
    On Error GoTo Failed
    Dim lngBatchID As Long
    lngBatchID = Nz(Forms(strIMPORT_FORM_NAME)!txtBatchID, 0)
    If lngBatchID = 0 Then Err.Raise vbObjectError + 2122, , EI_Text("There is no import batch yet.", "尚无导入批次。")
    If CurrentProject.AllForms("frmExcelImportErrors").IsLoaded Then DoCmd.Close acForm, "frmExcelImportErrors"
    DBEngine.Idle dbRefreshCache
    DoCmd.OpenForm "frmExcelImportErrors", acFormDS, , "BatchID=" & lngBatchID, acFormReadOnly
    EI_Errors = True
    Exit Function
Failed:
    MsgBox Err.Description, vbExclamation, EI_Text("Error details", "错误明细")
End Function

Public Function EI_History() As Boolean
    On Error GoTo Failed
    If CurrentProject.AllForms("frmExcelImportHistory").IsLoaded Then DoCmd.Close acForm, "frmExcelImportHistory"
    DBEngine.Idle dbRefreshCache
    DoCmd.OpenForm "frmExcelImportHistory", acFormDS, , , acFormReadOnly
    EI_History = True
    Exit Function
Failed:
    MsgBox Err.Description, vbExclamation, EI_Text("Import history", "导入历史")
End Function
