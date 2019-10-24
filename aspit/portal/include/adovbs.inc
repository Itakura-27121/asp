<%

' Prototypes -
' Function OpenConnection  (objConnection, strError)
' Function OpenConnection2 (objConnection, strError)
' Function OpenConnectionT (objConnection, lngConnectTimeout, lngCommandTimeout, strError)
' Sub      CloseConnection (objConnection)
' Function CreateRecordset (objConnection, objRecordset, strSQL, intCursorType, intLockType, intOptions, strError)
' Function OpenRecordset   (objConnection, objRecordset, strSQL, intCursorType, intLockType, intOptions, strError)
' Sub      CloseRecordset  (objRecordset)
' Function ExecuteSQL      (objConnection, strSQL, strError)
' Function ExecuteTrans    (objConnection, strSQL(), strError)
' Sub      AddNewRecord    (objRecordset, astrFieldArray(), astrValueArray(), strError)
' Function FormatDBErrorMsg(objConnection, strProgFunc, strSQLInfo)
' Function FormatErrorMsg  (strProgFunc)
' Function AddCombo        (objRecordset, strSelectName, strNameField, strValueField intDefault)

'---- CursorTypeEnum Values ----
Const adOpenForwardOnly = 0
Const adOpenKeyset = 1
Const adOpenDynamic = 2
Const adOpenStatic = 3

'---- LockTypeEnum Values ----
Const adLockReadOnly = 1
Const adLockPessimistic = 2
Const adLockOptimistic = 3
Const adLockBatchOptimistic = 4

'---- CommandTypeEnum Values ----
Const adCmdUnknown = 0
Const adCmdText = 1
Const adCmdTable = 2
Const adCmdStoredProc = 4

Sub NoTokuCD(lngTokuCD)

    If IsNull(lngTokuCD) Then
        lngTokuCD = ""
    End If
    If Not IsNumeric(lngTokuCD) Or lngTokuCD = "" Then
        Call DisplayError("不正な呼び出しです。<br>" & _
                          "得意先コードが必要です", ERROR_FATAL, OPT_RETURN_PRE Or OPT_RETURN_TOP, True)
        Response.End
    End If

End Sub

Sub NoJohoID(lngJohoCD)

    If IsNull(lngJohoCD) Then
        lngJohoCD = ""
    End If
    If Not IsNumeric(lngJohoCD) Or lngJohoCD = "" Then
        Call DisplayError("不正な呼び出しです。<br>" & _
                          "情報IDが必要です", ERROR_FATAL, OPT_RETURN_PRE Or OPT_RETURN_TOP, True)
        Response.End
    End If

End Sub

' データベースに接続する
' 引数 : objConnection : ADODB.Connectionオブジェクトのインスタンスを格納するバッファ
'      : strError : エラー発生時にエラーメッセージを格納
' 戻り値 : 正常終了時 : True
'        : 異常終了時 : False
Function OpenConnection(objConnection, strError)

    On Error Resume Next

    'Application.Lock
    'Application("SrvKnow") = "ATOMS_DBSV"
    'Application("SrvRepl") = "KYUNT"
    'Application("ConnectString") = "Provider=SQLOLEDB.1;" & _
    '                               "User ID=knowledgeuser;" & _
    '                               "Password=knowledgeuser;" & _
    '                               "Persist Security Info=True;" & _
    '                               "Data Source=ATOMS_DBSV;" & _
    '                               "Initial Catalog=Testknowledge"
    'Application("ConnectString2") = "Provider=SQLOLEDB.1;" & _
    '                                "User ID=TOHODB;" & _
    '                                "Password=TOHODB;" & _
    '                                "Persist Security Info=True;" & _
    '                                "Data Source=KYUNT;" & _
    '                                "Initial Catalog=TOHODB"
    'Application.Unlock

    If Application("ConnectString") = "" Then
        strError = "Not a valid ConnectString2 in OpenConnection."
        OpenConnection = False
        Exit Function
    End If

    Set objConnection = Server.CreateObject("ADODB.Connection")
    objConnection.Open Application("ConnectString")

    If Err.Number <> 0 Or objConnection.Errors.Count > 0 Then
        strError = FormatDBErrorMsg(objConnection, "OpenConnection", "No SQL")
        OpenConnection = False
        Exit Function
    End If
    OpenConnection = True

End Function

' データベースに接続する
' 引数 : objConnection : ADODB.Connectionオブジェクトのインスタンスを格納するバッファ
'      : lngConnectTimeout : コネクションタイムアウト値
'      : lngCommandTimeout : コマンドタイムアウト値
'      : strError : エラー発生時にエラーメッセージを格納
' 戻り値 : 正常終了時 : True
'        : 異常終了時 : False
Function OpenConnectionK(objConnection, strError)

    On Error Resume Next

    If Application("ConnectString") = "" Then
        strError = "Not a valid ConnectString in OpenConnection."
        OpenConnection = False
        Exit Function
    End If

    Set objConnection = Server.CreateObject("ADODB.Connection")
    objConnection.Open Application("ConnectString")

    If Err.Number <> 0 Or objConnection.Errors.Count > 0 Then
        strError = FormatDBErrorMsg(objConnection, "OpenConnection", "No SQL")
        OpenConnectionT = False
        Exit Function
    End If
    OpenConnectionK = True

End Function

Function OpenConnection2(objConnection, strError)

    On Error Resume Next

    'Application.Lock
    'Application("SrvKnow") = "ATOMS_DBSV"
    'Application("SrvRepl") = "KYUNT"
    'Application("ConnectString") = _
    '        "Provider=SQLOLEDB.1;User ID=knowledgeuser;Password=knowledgeuser;" & _
    '        "Persist Security Info=True;Data Source=ATOMS_DBSV;" & _
    '        "Initial Catalog=Testknowledge"
    'Application("ConnectString2") = _
    '        "Provider=SQLOLEDB.1;User ID=TOHODB;Password=TOHODB;" & _
    '        "Persist Security Info=True;Data Source=KYUNT;Initial Catalog=TOHODB"
    'Application.Unlock

    If Application("ConnectString2") = "" Then
        strError = "Not a valid ConnectString in OpenConnection."
        OpenConnection2 = False
        Exit Function
    End If

    Set objConnection = Server.CreateObject("ADODB.Connection")
    objConnection.Open Application("ConnectString2")

    If Err.Number <> 0 Or objConnection.Errors.Count > 0 Then
        strError = FormatDBErrorMsg(objConnection, "OpenConnection2", "No SQL")
        OpenConnection2 = False
        Exit Function
    End If
    OpenConnection2 = True

End Function

' データベースから切断
' 引数 : objConnection : 有効なADODB.Connectionオブジェクトのインスタンス
Sub CloseConnection(objConnection)

    On Error Resume Next

    If Not objConnection Is Nothing Then
        objConnection.Close
    End If
    Set objConnection = Nothing
    Err.Clear

End Sub

' ADODB.Recordsetオブジェクトをオープンし、レコードセットを作成
' 引数 : objConnection : 有効なADODB.Connectionオブジェクトのインスタンス
'      : objRecoreset : ADODB.Recordsetオブジェクトのインスタンスを格納するバッファ
'      : strSQL : クエリー文字列
'      : intCursorType : カーソルタイプ(CursorTypeEnum Values)
'      : intLockType : ロックタイプ(LockTypeEnum Values)
'      : intOptions : コマンドタイプ(CommandTypeEnum Values)
'      : strError : エラー発生時にエラーメッセージを格納
' 戻り値 : 正常終了時 : True
'        : 異常終了時 : False
Function CreateRecordset(objConnection, objRecordset, strSQL, intCursorType, intLockType, intOptions, strError)

    On Error Resume Next

    Set objRecordset = Server.CreateObject("ADODB.Recordset")
    objRecordset.Open strSQL, objConnection, intCursorType, intLockType, intOptions
    If Err.Number <> 0 Or objConnection.Errors.Count > 0 Then
        strError = FormatDBErrorMsg(objConnection, "CreateRecordset", strSQL)
        CreateRecordset = False
        Exit Function
    End If
    CreateRecordset = True

End Function

' 有効なADODB.Recordsetオブジェクトを用いて、レコードセットを作成
' 引数 : objConnection : 有効なADODB.Connectionオブジェクトのインスタンス
'      : objRecoreset : 有効なADODB.Recordsetオブジェクトのインスタンス
'      : strSQL : クエリー文字列
'      : intCursorType : カーソルタイプ(CursorTypeEnum Values)
'      : intLockType : ロックタイプ(LockTypeEnum Values)
'      : intOptions : コマンドタイプ(CommandTypeEnum Values)
'      : strError : エラー発生時にエラーメッセージを格納
' 戻り値 : 正常終了時 : True
'        : 異常終了時 : False
Function OpenRecordset(objConnection, objRecordset, strSQL, intCursorType, intLockType, intOptions, strError)

    On Error Resume Next

    objRecordset.Open strSQL, objConnection, intCursorType, intLockType, intOptions
    If Err.Number <> 0 Or objConnection.Errors.Count > 0 Then
        strError = FormatDBErrorMsg(objConnection, "OpenRecordset", strSQL)
        OpenRecordset = False
        Exit Function
    End If
    OpenRecordset = True

End Function

' レコードセットを閉じる
' 引数 : objRecordset : 有効なADODB.Recordsetオブジェクトのインスタンス
Sub CloseRecordset(objRecordset)

    On Error Resume Next

    If Not objRecordset Is Nothing Then
        objRecordset.Close
    End If
    Set objRecordset = Nothing
    Err.Clear

End Sub

' クエリーを実行
' 引数 : objConnection : 有効なADODB.Connectionオブジェクトのインスタンス
'      : strSQL : クエリー文字列
'      : strError : エラー発生時にエラーメッセージを格納
' 戻り値 : 正常終了時 : True
'        : 異常終了時 : False
Function ExecuteSQL(objConnection, strSQL, strError)

    On Error Resume Next

    objConnection.BeginTrans
    objConnection.Execute strSQL,, adCmdText
    If objConnection.Errors.Count > 0 Or Err.Number <> 0 Then
        objConnection.RollbackTrans
        strError = FormatDBErrorMsg(objConnection, "ExecuteSQL", strSQL)
        ExecuteSQL = False
        Exit Function
    End If
    objConnection.CommitTrans
    ExecuteSQL = True

End Function

' トランザクションを実行
' 引数 : objConnection : 有効なADODB.Connectionオブジェクトのインスタンス
'      : strSQL() : 実行するクエリー配列
'      : strError : エラー発生時にエラーメッセージを格納
' 戻り値 : 正常終了時 : True
'        : 異常終了時 : False
Function ExecuteTrans(objConnection, strSQL(), strError)

    On Error Resume Next

    Dim intIdx

    objConnection.BeginTrans
    For intIdx = LBound(strSQL) To UBound(strSQL)
        If IsNull(strSQL(intIdx)) Then
            strSQL(intIdx) = ""
        End If
        If Len(strSQL(intIdx)) > 0 Then
            objConnection.Execute strSQL(intIdx),, adCmdText
        End If
        If objConnection.Errors.Count > 0 Or Err.Number <> 0 Then
            objConnection.RollbackTrans
            strError = FormatDBErrorMsg(objConnection, "ExecuteTrans", strSQL(intIdx))
            ExecuteTrans = False
            Exit Function
        End If
    Next
    objConnection.CommitTrans
    ExecuteTrans = True

End Function

' レコードを追加
' 引数 : objRecordset : 有効なADODB.Recordsetオブジェクトのインスタンス
'      : astrFieldArray() : フィールド名を格納した文字列配列のバッファ
'      : astrValueArray() : 追加する値を格納した文字列配列のバッファ
'      : strError : エラー発生時にエラーメッセージを格納
Sub AddNewRecord(objRecordset, astrFieldArray(), astrValueArray(), strError)

    On Error Resume Next

    Dim objConnection
    Dim strSQLInfo
    Dim intIdx

    objRecordset.AddNew FieldArray, ValueArray
    Set objConnection = objRecordset.ActiveConnection
    If Not objConnection Is Nothing Then
        If objConnection.Errors.Count > 0 Or Err.Number <> 0 Then
            strSQLInfo = "Field Names/Values: <BR>"
            For intIdx = 0 To UBound(FieldArray)
                strSQLInfo = strSQLInfo & FieldArray(intIdx) & " = "
                If intCnd <= UBound(ValueArray) Then
                    strSQLInfo = strSQLInfo & ValueArray(intIdx) & "<BR>"
                Else
                    strSQLInfo = strSQLInfo & "Error - array out of bounds<BR>"
                End If
            Next
            strError = FormatDBErrorMsg(objConnection, "ExecuteSQL", strSQL)
        End If
    Else
        strError = "Not a valid objConnection in AddNewRecord."
    End If

End Sub

' DBエラーメッセージフォーマットを作成
' 引数 : objConnection : 有効なADODB.Connectionオブジェクトのインスタンス
'      : strProgFunc : エラーの発生した関数名
'      : strSQLInfo : クエリー情報
' 戻り値 : エラー内容のHTML文字列
Function FormatDBErrorMsg(objConnection, strProgFunc, strSQLInfo)

    Dim intIdx

    FormatDBErrorMsg = FormatErrorMsg(strProgFunc) & "<hr>"

    FormatDBErrorMsg = FormatDBErrorMsg & _
                     "<table border=""1"">" & _
                     "<caption align=""center"">" & _
                     "SQL情報</caption>" & _
                     "<tr><th>項目</th><th>値</th></tr>" & _
                     "<tr><th align=""left"">SQL Information</th><td>" & strSQLInfo & "</td></tr>" & _
                     "<tr><th align=""left"">Number of Errors</th><td>" & objConnection.Errors.Count & "</td></tr>"
    intIdx = 0
    While intIdx < objConnection.Errors.Count
        FormatDBErrorMsg = FormatDBErrorMsg & _
                           "<tr><th align=""left"">SQL State</th><td>" & objConnection.Errors(intIdx).SQLState & "</td></tr>" & _
                           "<tr><th align=""left"">Native Error</th><td>" & objConnection.Errors(intIdx).NativeError & "</td></tr>" & _
                           "<tr><th align=""left"">Error Description</th><td>" & objConnection.Errors(intIdx).Description & "</td></tr>"
        intIdx = intIdx + 1
    Wend
    FormatDBErrorMsg = FormatDBErrorMsg & "</table>"

End Function

' DBエラーメッセージフォーマットを作成
' 引数 : objConnection : 有効なADODB.Connectionオブジェクトのインスタンス
'      : strProgFunc : エラーの発生した関数名
'      : strSQLInfo : クエリー情報
' 戻り値 : エラー内容のHTML文字列
Function FormatDBErrorMsgOld(objConnection, strProgFunc, strSQLInfo)

    Dim intIdx

    FormatDBErrorMsg = FormatErrorMsg(strProgFunc)

    FormatDBErrorMsg = FormatDBErrorMsg & "<BR>" & "SQL Information = " & strSQLInfo & "<BR>"
    FormatDBErrorMsg = FormatDBErrorMsg & "<BR>" & "Number of Errors = " & objConnection.Errors.Count & "<BR>"

    intIdx = 0
    While intIdx < objConnection.Errors.Count
        FormatDBErrorMsg = FormatDBErrorMsg & "<BR>" & "SQL State = " & objConnection.Errors(intIdx).SQLState & "<BR>"
        FormatDBErrorMsg = FormatDBErrorMsg & "<BR>" & "Native Error = " & objConnection.Errors(intIdx).NativeError
        FormatDBErrorMsg = FormatDBErrorMsg & "<BR>" & "Error Description = " & objConnection.Errors(intIdx).Description & "<BR>"
        intIdx = intIdx + 1
    Wend

End Function

' エラーメッセージフォーマットを作成
' 引数 : strProgFunc : エラーの発生した関数名
' 戻り値 : エラーの発生したスクリプト情報
Function FormatErrorMsg(strProgFunc)

    Dim strSourceFile
    Dim strForm
    Dim strMsg
    Dim strQueryString

    strSourceFile = Request.ServerVariables("SCRIPT_NAME")
    FormatErrorMsg = "<table border=""1"">" & _
                     "<caption align=""center"">" & _
                     "スクリプト情報</caption>" & _
                     "<tr><th>項目</th><th>値</th></tr>" & _
                     "<tr><th align=""left"">Source File</th>" & _
                     "<td>" & strSourceFile & "</td></tr>" & _
                     "<tr><th align=""left"">Program Function</th>" & _
                     "<td>" & strProgFunc & "</td></tr>" & _
                     "<tr><th align=""left"">Error Description</th>" & _
                     "<td>" & Err.Description & "</td></tr>" & _
                     "<tr><th align=""left"">Error Source</th>" & _
                     "<td>" & Err.Source & "</td></tr>" & _
                     "</table><hr>"
    FormatErrorMsg = FormatErrorMsg & _
                     "<table border=""1"">" & _
                     "<caption align=""center"">" & _
                     "Form情報</caption>" & _
                     "<tr><th>項目名</th><th>値</th></tr>"
    For Each strForm In Request.Form
        FormatErrorMsg = FormatErrorMsg & "<tr><th align=""left"">" & strForm & _
                         "</th><td>" & CStr(Request.Form(strForm)) & "</td></tr>"
    Next
    FormatErrorMsg = FormatErrorMsg & "</table><hr>"
    FormatErrorMsg = FormatErrorMsg & _
                     "<table border=""1"">" & _
                     "<caption align=""center"">" & _
                     "QueryString情報</caption>" & _
                     "<tr><th>項目名</th><th>値</th></tr>"
    For Each strQueryString In Request.QueryString
        FormatErrorMsg = FormatErrorMsg & "<tr><th align=""left"">" & strQueryString & _
                         "</th><td>" & CStr(Request.QueryString(strQueryString)) & "</td></tr>"
    Next
    FormatErrorMsg = FormatErrorMsg & "</table>"

End Function

' エラーメッセージフォーマットを作成
' 引数 : strProgFunc : エラーの発生した関数名
' 戻り値 : エラーの発生したスクリプト情報
Function FormatErrorMsgOld(strProgFunc)

    Dim strSourceFile
    Dim strForm
    Dim strMsg
    Dim strQueryString

    strSourceFile = Request.ServerVariables("SCRIPT_NAME")
    FormatErrorMsg = "<BR>" & "Source File = " & strSourceFile & "<BR>"
    FormatErrorMsg = FormatErrorMsg & "Program Function = " & strProgFunc & "<BR>"
    FormatErrorMsg = FormatErrorMsg & "Error Description = " & Err.Description & "<BR>"
    FormatErrorMsg = FormatErrorMsg & "Error Source = " & Err.Source & "<BR>"

    For Each strForm In Request.Form
        strMsg = strMsg & "<BR>" & strForm & "= """ & CStr(Request.Form(strForm)) & """<BR>"
    Next

    For Each strQueryString In Request.QueryString
        strMsg = strMsg & "<BR>" & strQueryString & "= """ & CStr(Request.QueryString(strQueryString)) & """<BR>"
    Next

    FormatErrorMsg = FormatErrorMsg & strMsg

End Function

' 指定されたレコードセット内のフィールドを<SELECT>タグに埋め込む
' 引数 : objRecordset : 有効なレコードセットオブジェクトのインスタンス
'      : strSelectName : <SELECT>タグのNAME値に出力する文字列
'      : strNameField : <OPTION>タグの後に出力するフィールド名
'      : strValueField : <OPTION>タグのVALUE値に出力するフィールド名
'      : intDefault : SELECTEDを付ける位置
' 戻り値 : 正常終了時 : <SELECT> ～ </SELECT>タグを示す文字列
'        : 異常終了時 : 空文字列
' 備考 : strSelectNameに空文字列が引き渡された場合、ランダムな数値文字列をstrSeleceNameに返す
Function AddCombo(objRecordset, strSelectName, strNameField, strValueField, intDefault)

    On Error Resume Next

    Dim intCount

    If Not objRecordset Is Nothing Then
        AddCombo = ""
        Exit Function
    End If

    If Len(strSelectname) <= 0 Then
        strSelectName = CStr(Timer)
    End If

    intCount = 1
    AddCombo = "<select name=""" & strSelectName & """>" & vbCrLf
    Do Until objRecordset.EOF
        AddCombo = AddCombo & "<option value=""" & objRst.Fields(strValueField).Value
        If intCount = intDefault Then
            AddCombo = AddCombo & " selected"
        End If
        AddCombo = AddCombo & """>" & objRst.Fields(strNameField).Value & vbCrLf

        objRecordset.MoveNext
        intCount = intCount + 1
    Loop
    AddCombo = AddCombo & "<select name=""" & strSelectName & """>" & vbCrLf

End Function

%>
