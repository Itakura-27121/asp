<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tmfj80/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuAjax_delete.asp
'*  機能概要    : 登録処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 15.01.28 新規作成 by 田中
'************************************************************************

    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not(cfSessionCheck_t) Then
        Response.End
    End If
    
    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    apstrLogName         = apRequestDataMap.GetStr("strLogName")
    apstrKigyoCode       = apRequestDataMap.GetStr("hidKigyoCode_Layer")
    apintResultCode      = G_CON_RESULT_CODE_SUCCESSFUL
    
    '--------------------------------------------------
    ' DB接続
    '--------------------------------------------------
    If cfConnectDatabase = False Then
        Response.End
    End If
    
    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    afMain_Delete()
    
    '--------------------------------------------------
    ' DB接続解除
    '--------------------------------------------------
    Call cfCloseDatabase
    
    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Call asCreateJSON_MeisaiDelete()
    Set apRequestDataMap = Nothing
    
Function afMain_Delete()
'************************************************************************
'*  関数名      : Function afMain_Delete()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.01.28 新規作成 by 田中
'************************************************************************
    
    afMain_Delete = False
    
    '--------------------------------------------------------
    ' 削除処理
    '--------------------------------------------------------
    asDeleteTable()
    
    afMain_Delete = True
    
End Function


Sub asDeleteTable()
'************************************************************************
'*  関数名      : Sub asDeleteTable
'*  機能概要    : 実テーブルから削除
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 15.01.28 新規作成 by 田中
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
    
	Set xParameterList = New ParameterList

   	xSql = ""
   	xSql = xSql & "DELETE FROM M_外部ｻｰﾊﾞｰ連携 "
   	xSql = xSql & "WHERE 企業CD = ? "
   	Call xParameterList.AddNumeric(apstrKigyoCode, 8, 0)

	If Not(cfExecSql_Param(xSql, xParameterList, xRcdCount, "asDeleteTable(kensakuAjax_delete.asp)", apstrLogName, apblnConst_DebugMode)) Then
		'DBアクセスエラー
		call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0)
		Set xParameterList = Nothing   
		    apintResultCode = SQL_NG
		Exit Sub
	End If
	
	call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xRcdCount)
	Set xParameterList = Nothing    
    
End Sub


Sub asCreateJSON_MeisaiDelete()
'************************************************************************
'*  関数名      : Sub asCreateJSON_MeisaiDelete()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.01.28 新規作成 by 田中
'************************************************************************
    Dim xMessage
    Select Case apintResultCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
        '"削除が終了しました。"
        xMessage = MSG_INF002
    Case Else
        '"処理がタイムアウトになりました。<br>時間をおいて再度実行してください。"
        xMessage = MSG_ERR001
    End Select
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
{
 "intResultCode"    : <% cwStr(apintResultCode) %>
,"strResultMessage" : "<% Response.Write xMessage %>"
}
<%
End Sub
%>
