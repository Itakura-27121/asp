<%@  language="VBScript" %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tcf080/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuAjax_WatchTCP130.asp
'*  機能概要    : 公開処理バッチ監視ajax処理
'*  備考        : 
'*  更新履歴    : Rev 17.2.6 No.16_059 レシピPJ(調理工程表) 新規作成 by 森川
'************************************************************************
    Dim aplngTCP130ShoriStatus
    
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
    agstrLogName                = apRequestDataMap.GetStr("strLogName")
    aplngKoukaiButtonKubun      = apRequestDataMap.GetLng("lngKoukaiButtonKubun",0)
    apstrTCP130ShoriId          = apRequestDataMap.GetStr("strShoriId")

    
    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    aplngTCP130ShoriStatus = 0
    
    
     Call csCollectOperationLog("公開処理監視")
    
    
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
    Call asCreateJSON_WatchTCP130()

    Set apRequestDataMap = Nothing
    
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.6 No.16_059 レシピPJ(調理工程表) 新規作成 by 森川
'************************************************************************
    

    '--------------------------------------------------------
    ' 処理中データのステータスを取得
    '--------------------------------------------------------
    If Not afSelectTCP130Result() Then
        Exit Sub
    End If
    
    
    
    
End Sub

Function afSelectTCP130Result()
'************************************************************************
'*  関数名      : Function afSelectTCP130Result
'*  機能概要    : [L_調理工程表公開処理ログ]の取得
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.2.6 No.16_059 レシピPJ(調理工程表) 新規作成 by 森川
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afSelectTCP130Result = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & " SELECT "
    xSql = xSql & " [L_調理工程表公開処理ログ].[処理ｽﾃｰﾀｽ]"
    xSql = xSql & " FROM [L_調理工程表公開処理ログ] WITH(NOLOCK)"
    xSql = xSql & " WHERE [L_調理工程表公開処理ログ].[処理ID] = ? "
    Call xParameterList.AddNumeric(apstrTCP130ShoriId , 32 , 0)
    
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afSelectTCP130Result(kensakuAjax_WatchTCP130.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        aplngTCP130ShoriStatus = CLng(xDBResult.FirstData)
        afSelectTCP130Result = True
    Case SQL_DATA_NONE
        aplngResultCode = G_CON_RESULT_CODE_NG
        Call csWriteErrorLog("afSelectTCP130Result(kensakuAjax_WatchTCP130.asp)", "[L_調理工程表公開処理ログ]:DATA_NONE 処理ID：" & apstrTCP130ShoriId)
    Case Else
        'SQL_NG
        aplngResultCode = G_CON_RESULT_CODE_NG

    End Select

    Set xParameterList = Nothing
    
End Function


Sub asCreateJSON_WatchTCP130()
'************************************************************************
'*  関数名      : Sub asCreateJSON_WatchTCP130()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.6 No.16_059 レシピPJ(調理工程表) 新規作成 by 森川
'************************************************************************
    Dim xMessage

    xMessage = ""

    '処理メッセージの取得
    If aplngResultCode <> G_CON_RESULT_CODE_SUCCESSFUL Then
        xMessage = afGetMessage(aplngResultCode)
    Else
        Select Case aplngTCP130ShoriStatus
        Case P_CON_TCP130_STATUS_SUCCESS
            xMessage = "処理が正常に終了しました。"
        Case P_CON_TCP130_STATUS_FAILED_PART_TENPO, P_CON_TCP130_STATUS_FAILED
            xMessage = "公開処理に失敗したデータがあります。<br>一覧画面で検索実行し、再度処理を行ってください。"
        Case P_CON_TCP130_STATUS_TARGET_DATA_NONE
            xMessage = "処理対象のデータが存在しませんでした。 "
        End Select
    End If
    

    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
{
 "lngResultCode"        : <% cwStr(aplngResultCode) %>
,"lngShoriStatus"       : <% cwStr(aplngTCP130ShoriStatus) %>
,"strResultMessage"     : "<% Response.Write xMessage  %>"
,"lngKoukaiButtonKubun" : <% cwStr(aplngKoukaiButtonKubun) %>
,"strTCP130_ShoriId"    : "<% cwStr(apstrTCP130ShoriId) %>"
}
<%  
End Sub
%>
