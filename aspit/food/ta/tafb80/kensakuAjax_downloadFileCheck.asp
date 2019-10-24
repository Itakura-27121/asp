<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tafb80/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuAjax_downloadFileCheck.asp
'*  機能概要    : ダウンロードファイルチェック用Ajaxファイル
'*  備考        : 
'*  更新履歴    : Rev 16.11.15 新規作成 by 力久
'************************************************************************
Dim apstrFileName       'ファイル名
Dim apstrFilePath       'ファイルパス
    
    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not(cfSessionCheck_t) Then
        Err.Raise 9999, , "Session Timeout"
	End If
    
    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set apRequestDataMap  = New RequestDataMap
    agstrLogName            = apRequestDataMap.GetStr("strLogName")
    apstrID                 = apRequestDataMap.GetStr("strID")
    apstrWorkCreateDate     = apRequestDataMap.GetStr("strWorkCreateDate")
    aplngResultCode      = G_CON_RESULT_CODE_SUCCESSFUL    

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

    '--------------------------------------------------
    ' ダウンロード処理
    '--------------------------------------------------

    Set apRequestDataMap = Nothing
    Call asCreateHtmlDownloadFileChkResult(apstrFileName,apstrFilePath)


Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.11.15 新規作成 by 力久
'************************************************************************

    '--------------------------------------------------------
    ' 明細表示用データを取得
    '--------------------------------------------------------
    If Not afGetFileInfo() Then
        Exit Sub
    End If
    
End Sub


Function afGetFileInfo()
'************************************************************************
'*  関数名      : Function afGetFileInfo
'*  機能概要    : ダウンロード用のファイルパスとファイル名称を取得する
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.11.15 新規作成 by 力久
'************************************************************************
Dim xSql
Dim xParameterList
Dim xDBResult

    afGetFileInfo = False
    
    Set xParameterList = New ParameterList
    
    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [ﾌｧｲﾙ名]"
    xSql = xSql & ",[ﾌｧｲﾙﾊﾟｽ]"
    xSql = xSql & " FROM [WA_POSデータ再取込] WITH(NOLOCK)"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & "   AND [作成日時] = ?"
    xSql = xSql & "   AND [ｻｰﾊﾞｰ名] = ?"
    xSql = xSql & "   AND [処理ID] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    Call xParameterList.AddVarchar(apstrID, 32)             '処理ID, varchar(32)
    
    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afGetFileInfo(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        apstrFileName = CStr(xDBResult.RecordTbl(0, 0))
        apstrFilePath = CStr(xDBResult.RecordTbl(1, 0)) & apstrFileName
    Case SQL_DATA_NONE
        aplngResultCode = G_CON_RESULT_CODE_NG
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

    afGetFileInfo = True
    
End Function


Sub asCreateHtmlDownloadFileChkResult(ByVal vstrFileName, ByVal vstrFilePath)
'************************************************************************
'*  関数名      : Sub asCreateHtmlDownloadFileChkResult()
'*  機能概要    : ダウンロードチェック結果返却
'*  引数        : ByVal vstrFileName : ダウンロードファイル名
'*              : ByVal vstrFilePath : ダウンロードファイルパス
'*  備考        : 
'*  更新履歴    : Rev 16.11.15 新規作成 by 力久
'************************************************************************
    Dim xobjFso
    Set xobjFso = Server.CreateObject("Scripting.FileSystemObject")

    If aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then
        If Not xobjFso.FileExists(vstrFilePath) Then
            aplngResultCode      = G_CON_RESULT_CODE_NO_DATA 
        End If
    End If

    Set xobjFso = Nothing
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
{
 "lngResultCode"    : <% Response.Write aplngResultCode %>
}
<%
End Sub
%>
