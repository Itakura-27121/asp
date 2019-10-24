<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tcf090/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : makeKouteihyoAjax_watching.asp
'*  機能概要    : 公開処理後の公開処理ステータス更新監視ajax処理
'*  備考        : 
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************

    Dim aplngShoriStatus
    Dim apstrErrorTenpoInfo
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
    agstrLogName         = apRequestDataMap.GetStr("strLogName")
    apstrKoukaiLogShoriId = apRequestDataMap.GetStrNullToDefault("strShoriId", "")

    '変数初期化
    aplngShoriStatus     = 0
    apstrErrorTenpoInfo  = ""
    aplngResultCode      = G_CON_RESULT_CODE_NG
    
    Call csCollectOperationLog("調理工程表：L_調理工程表公開処理ログの監視")
    
    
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
    Call asCreateJSON_MeisaiUpdate()
    Set apRequestDataMap = Nothing
    
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
    
    'トランザクションは不要なため、直接Callのみ
    If (Not afSelect_KouteihyoKoukaiLog()) Then
        Exit Sub
    End If
    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
End Sub


Function afSelect_KouteihyoKoukaiLog()
'************************************************************************
'*  関数名      : Function afSelect_KouteihyoKoukaiLog
'*  機能概要    : L_調理工程表公開処理ログのステータスとエラー店舗情報取得
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afSelect_KouteihyoKoukaiLog = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "    [処理ステータス] "
    xSql = xSql & "  , [エラー店舗情報] "
    xSql = xSql & " FROM [L_調理工程表公開処理ログ] WITH(NOLOCK) "
    xSql = xSql & " WHERE "
    xSql = xSql & "   処理ID = ? "
    Call xParameterList.AddNumeric(apstrKoukaiLogShoriId, 32, 0)             '処理ID, numeric(32, 0)
    
    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afSelect_KouteihyoKoukaiLog(makeKouteihyoAjax_watchingExe.asp)")

    Select Case xDBResult.Code
    Case SQL_SUCCESS
        aplngShoriStatus    = CLng(xDBResult.RecordTbl(0, 0))
        apstrErrorTenpoInfo = CStr(xDBResult.RecordTbl(1, 0))
        afSelect_KouteihyoKoukaiLog = True
    Case SQL_NG_TIMEOUT
        'タイムアウトはリトライ対象
        aplngShoriStatus    = SQL_NG_TIMEOUT
        apstrErrorTenpoInfo = "TIMEOUT"
        afSelect_KouteihyoKoukaiLog = True
    Case SQL_NG_DEADLOCK
        'デッドロックはリトライ対象
        aplngShoriStatus    = SQL_NG_DEADLOCK
        apstrErrorTenpoInfo = "DEADLOCK"
        afSelect_KouteihyoKoukaiLog = True
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
End Function
    

Sub asCreateJSON_MeisaiUpdate()
'************************************************************************
'*  関数名      : Sub asCreateJSON_MeisaiUpdate()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************

    Dim xMessage
    Dim wshShell

    '処理ステータスを結果ステータスに載せ替え
    If (aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL) Then
        aplngResultCode = aplngShoriStatus
    End If

    'メッセージの設定
    Select Case aplngResultCode
        Case P_CON_SHORISTATUS_OK 
            xMessage = "公開処理が正常に終了しました。"
        Case P_CON_SHORISTATUS_KOBETSU_TENPO_NG 
            xMessage = "店舗への公開データ作成処理に失敗しました。 <br/>以下の店舗へは公開されていません。再度公開処理を行ってください。"
        Case P_CON_SHORISTATUS_TARGET_NOTHING 
            xMessage = "公開対象が存在しません。（対象のメニューまたは半製品食材が削除された可能性があります）"
        Case P_CON_SHORISTATUS_NG 
            xMessage = "公開処理に失敗しました。再度公開処理を行ってください。"
        Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
            '"処理がタイムアウトになりました。<br>時間をおいて再度実行してください。"
            xMessage = MSG_ERR001
        Case Else
            '"サーバーエラーです。"
            xMessage = MSG_ERR057
    End Select
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
{
 "lngResultCode"     : <% cwStr(aplngResultCode) %>
,"strResultMessage"  : "<% Response.Write xMessage %>"
,"strErrorTenpoInfo" : "<% Response.Write apstrErrorTenpoInfo %>"
}
<%
End Sub
%>
