<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../tjr350/include_ajax.asp"-->
<%
'************************************************************************
'*  ファイル名  : kensakuAjax_SearchExecuteHistory_DeleteFlgOn_History.asp
'*  機能概要    : L_受注予定検索実行履歴の指定の履歴IDの削除フラグを立てる
'*  備考        : 
'*  更新履歴    : Rev 16.9.2 新規作成 by 藤本
'************************************************************************
Dim apintKoumokuSelectCnt       '全出力項目リスト件数
Dim apstrShoriId                '処理ID
Dim apstrRirekiId               '履歴ID
Dim apstrMessage
    
    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not cfValidateSessionConnection() Then
        Response.Status = "error"
        Response.End
    End If
    
    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    agstrLogName            = apRequestDataMap.GetStr("strLogName")
    apstrRirekiId           = apRequestDataMap.GetLng("strRirekiId",0)

    apstrMessage = ""    
    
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
        apstrMessage = MSG_ERR001
    End If
    
    
    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
    Response.Write "{""strMessage"" : """ & apstrMessage & """"
    Response.Write ",""strRirekiId"" : """ & apstrRirekiId & """"
    Response.Write "}"
    Set apRequestDataMap = Nothing
    
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.9.2 新規作成 by 藤本
'************************************************************************

    '--------------------------------------------------
    ' 指定の履歴IDの削除フラグを立てる
    '--------------------------------------------------
    If Not afDeleteFlgOn_HistoryData(apstrRirekiId) Then
        apstrMessage = MSG_ERR001
        Exit Sub
    End If    
    
End Sub
    

Function afDeleteFlgOn_HistoryData(ByVal vstrRirekiId)
'************************************************************************
'*  関数名      : Function afDeleteFlgOn_HistoryData
'*  機能概要    : L_受注予定検索実行履歴.削除ﾌﾗｸﾞへのフラグセット処理
'*  引数        : vstrRirekiId : 履歴ID
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.9.2 新規作成 by 藤本
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xRcdCount

    afDeleteFlgOn_HistoryData = False

	Set xParameterList = New ParameterList
	xSql = ""
    
    xSql = xSql & "UPDATE [L_受注予定検索実行履歴] SET [削除ﾌﾗｸﾞ] = 1 "
    xSql = xSql & "WHERE [履歴ID] = ? "
    Call xParameterList.AddNumeric(vstrRirekiId, 32, 0)	'<履歴ID, numeric(32,0)>"
    
    'UPDATE実行
    xDBResult = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afDeleteFlgOn_HistoryData(kensakuAjax_SearchExecuteHistory_DeleteFlgOn_History.asp)", agstrLogName, agblnDebugMode)
    Select Case xDBResult
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xDBResult) Then
        Else
        End If
		apstrMessage = MSG_ERR001
	    Set xParameterList = Nothing
	    Exit Function
    End Select

    Set xParameterList = Nothing  

    afDeleteFlgOn_HistoryData = True

End Function
%>
