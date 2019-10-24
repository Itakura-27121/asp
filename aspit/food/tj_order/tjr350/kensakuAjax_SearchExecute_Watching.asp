<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tjr350/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuAjax_SearchExecute_Watching.asp
'*  機能概要    : プレビューorダウンロード実行時の監視ajax処理
'*  備考        : 
'*  更新履歴    : Rev 16.9.2 新規作成 by 藤本
'************************************************************************
Const IDX_SHORI_ID          = 0
Const IDX_EXECUTE_DATE      = 1
Const IDX_SHORI_STATUS      = 2
Const IDX_FILE_NAME         = 3
Const IDX_FILE_KUBUN        = 4
    
Dim apstrShoriId                '処理ID
Dim apOutputLogDBResult         '実行ログのDBResult
    
    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not cfValidateSessionConnection() Then
        Err.Raise 9999, , "Session Timeout"
    End If
    
    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    agstrLogName    = apRequestDataMap.GetStr("strLogName")
    apstrShoriId    = apRequestDataMap.GetStr("strShoriId")
    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    'DB接続
    If cfConnectDatabase Then
        'メイン処理呼び出し
        Call asAjaxMain()
        
        'DB接続解除
        Call cfCloseDatabase
    Else
        'DB接続エラー
        aplngResultCode = G_CON_RESULT_CODE_NG
    End If
    
    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
    Response.Write "{""lngResultCode"" : """ & aplngResultCode & """"
    Response.Write ",""strShoriId"" : """ & apstrShoriId & """"
    Response.Write ",""lngShoriStatus"" : """ & CStr(apOutputLogDBResult.RecordTbl(IDX_SHORI_STATUS, 0)) & """"
    Response.Write ",""strMessage"" : """ & afGetResultMessage(CLng(apOutputLogDBResult.RecordTbl(IDX_FILE_KUBUN, 0)),CStr(apOutputLogDBResult.RecordTbl(IDX_SHORI_STATUS, 0))) & """"
    Response.Write ",""strFileName"" : """ & CStr(apOutputLogDBResult.RecordTbl(IDX_FILE_NAME, 0)) & """"
    Response.Write ",""lngFileKubun"" : """ & CStr(apOutputLogDBResult.RecordTbl(IDX_FILE_KUBUN, 0)) & """"
    Response.Write "}"
    Set apRequestDataMap = Nothing
    
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理（履歴取得処理）
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.9.2 新規作成 by 藤本
'************************************************************************
    
    '--------------------------------------------------
    ' L_受注予定出力ログを取得
    '--------------------------------------------------
    If Not afSelectOutputLog(apOutputLogDBResult) Then
        Exit Sub
    End If
    
End Sub


Function afSelectOutputLog(ByRef rDBResult)
'************************************************************************
'*  関数名      : Function afSelectOutputLog
'*  機能概要    : L_受注予定出力ログの取得
'*  引数        : ByRef rDBResult       : L_受注予定出力ログのDBResult(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.9.2 新規作成 by 藤本
'************************************************************************
    Dim xSql
    Dim xParameterList
    
    afSelectOutputLog = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " ログ.[処理ID]"						'0
    xSql = xSql & ",ログ.[作成日時]"					'1
    xSql = xSql & ",ログ.[処理ｽﾃｰﾀｽ]"					'2
    xSql = xSql & ",ログ.[ﾌｧｲﾙ名]"						'3
    xSql = xSql & ",ログ.[ﾌｧｲﾙ区分]"				    '4
    xSql = xSql & " FROM [L_受注予定出力ログ] AS ログ WITH(NOLOCK)"
    xSql = xSql & " WHERE ログ.[処理ID] = ? "
    Call xParameterList.AddNumeric(apstrShoriId , 32 , 0)
    
    Set rDBResult = cfSelectArrayData(xSql, xParameterList, "afSelectOutputLog(kensakuAjax_SearchExecute_Watching.asp)")
    Select Case rDBResult.Code
    Case SQL_SUCCESS
        'OK
    Case SQL_DATA_NONE
        'OK
    Case Else
        'SQL_NG
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing
    
    afSelectOutputLog = True
    
End Function
%>