<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tcf110/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuAjax_SearchExecute_Watching.asp
'*  機能概要    : プレビューorダウンロード実行時の監視ajax処理
'*  備考        : 
'*  更新履歴    : Rev 17.2.6 新規作成 by 力久
'************************************************************************
    Const IDX_PROCESS_ID          = 0
    Const IDX_PROCESS_STATUS      = 1
    Const IDX_ERR_TENPO_INFO      = 2
    
    Dim apOutputLogDBResult     '実行ログのDBResult
    Dim aplngProcessStatus      'プロセスステータス
    Dim apstrErrTenpoInfo       'エラー店舗情報
    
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
    aplngShoriID   = apRequestDataMap.GetStr("lngShoriID")
    aplngProcessStatus = 0
    apstrErrTenpoInfo = ""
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
    Response.Write "{""lngResultCode"" : " & aplngResultCode
    Response.Write ",""lngShoriID"" : " & aplngShoriID
    Response.Write ",""lngProcessStatus"" : " & aplngProcessStatus
    Response.Write ",""strErrTenpoInfo"" : """ & apstrErrTenpoInfo & """"
    Response.Write "}"
    Set apRequestDataMap = Nothing
    
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理（履歴取得処理）
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.6 新規作成 by 力久
'************************************************************************
    
    '--------------------------------------------------
    ' L_調理工程表公開処理ログを取得
    '--------------------------------------------------
    If Not afSelectOutputLog(apOutputLogDBResult) Then
        Exit Sub
    End If
    
End Sub


Function afSelectOutputLog(ByRef rDBResult)
'************************************************************************
'*  関数名      : Function afSelectOutputLog
'*  機能概要    : L_調理工程表公開処理ログの取得
'*  引数        : ByRef rDBResult       : L_調理工程表公開処理ログのDBResult(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.2.6 新規作成 by 力久
'************************************************************************
    Dim xSql
    Dim xParameterList
    
    afSelectOutputLog = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " ログ.[処理ID]"						'0
    xSql = xSql & ",ログ.[処理ｽﾃｰﾀｽ]"					'1
    xSql = xSql & ",ログ.[エラー店舗情報]"				'2
    xSql = xSql & " FROM [L_調理工程表公開処理ログ] AS ログ WITH(NOLOCK)"
    xSql = xSql & " WHERE ログ.[処理ID] = ? "
    Call xParameterList.AddNumeric(aplngShoriID , 32 , 0)
    
    Set rDBResult = cfSelectArrayData(xSql, xParameterList, "afSelectOutputLog(kensakuAjax_SearchExecute_Watching.asp)")
    Select Case rDBResult.Code
    Case SQL_SUCCESS
        aplngProcessStatus = CLng(apOutputLogDBResult.RecordTbl(IDX_PROCESS_STATUS, 0))
        apstrErrTenpoInfo = CStr(apOutputLogDBResult.RecordTbl(IDX_ERR_TENPO_INFO, 0))
    Case SQL_DATA_NONE
        aplngProcessStatus = P_CON_PROCESS_STATUS_TARGET_DATA_NONE
        apstrErrTenpoInfo = ""
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing
    
    afSelectOutputLog = True
    
End Function
%>