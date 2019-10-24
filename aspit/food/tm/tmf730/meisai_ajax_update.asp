<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tmf730/const.asp"-->
<!--#INCLUDE FILE="../tmf730/default_html.asp"-->
<!--#INCLUDE FILE="../tmf730/default_vbs.asp"-->
<!--#INCLUDE FILE="../tmf730/meisai_ajax_vbs.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisai_ajax_update.asp
'*  機能概要    : 明細更新処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 14.3.5   No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	'■変数宣言
	Dim apintResultCode				'結果コード
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
	'--------------------------------------------------
	'POSTされた値を取得
	'--------------------------------------------------
	apstrLogName				= cfRequestToCStr("strLogName")
	aplngKigyoCd				= cfRequestToCLng("lngKigyoCd", 0)
	apstrWorkCreateDate			= cfRequestToCStr("strWorkCreateDate")
	apintResultCode = 0
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
	'--------------------------------------------------
	' メイン処理
	'--------------------------------------------------
	Call asMain_MeisaiUpdate()
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Call asCreateJSON_MeisaiUpdate()
	
Sub asMain_MeisaiUpdate()
'************************************************************************
'*  関数名      : Sub asMain_MeisaiUpdate()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.3.5   No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	
	'--------------------------------------------------------
	' 画面の内容をワークテーブルに反映
	'--------------------------------------------------------
	If Not afUpdateWork_Input() Then
		apintResultCode = 9999
		Exit Sub
	End If
	
	objConn.BeginTrans
	
	'--------------------------------------------------------
	' 他ユーザにより更新が行われていないかをチェック
	'--------------------------------------------------------
	Select Case afValidate_Exist_UpdateOtherUser()
	Case SQL_NG
		apintResultCode = 9999
		objConn.RollbackTrans
		Exit Sub
	Case SQL_DATA_NONE
		'OK
	Case Else
		'他ユーザによる更新あり
		apintResultCode = 1
		objConn.RollbackTrans
		Exit Sub
	End Select
	
	'--------------------------------------------------------
	' 実テーブルの削除
	'--------------------------------------------------------
	If Not afDeleteMasterTable() Then
		apintResultCode = 9999
		objConn.RollbackTrans
		Exit Sub
	End If
	
	'--------------------------------------------------------
	' 実テーブルの登録
	'--------------------------------------------------------
	apstrLastUpdateDate = cfSetDatetime()
	If Not afInsertMasterTable() Then
		apintResultCode = 9999
		objConn.RollbackTrans
		Exit Sub
	End If
	
	objConn.CommitTrans
	
End Sub


Sub asCreateJSON_MeisaiUpdate()
'************************************************************************
'*  関数名      : Sub asCreateJSON_MeisaiUpdate()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.3.5   No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Dim xMessage
	Dim xstrLastUpdateDate
	Dim xstrLastUpdateDate_R
	
	xstrLastUpdateDate = ""
	xstrLastUpdateDate_R = ""
	Select Case apintResultCode
	Case 0
		'"更新が終了しました。"
		xMessage = MSG_INF003
		xstrLastUpdateDate = xstrLastUpdateDate & cfYear(apstrLastUpdateDate) & "年" & cfMonth(apstrLastUpdateDate) & "月" & cfDay(apstrLastUpdateDate) & "日 "
		xstrLastUpdateDate = xstrLastUpdateDate & cfHour(apstrLastUpdateDate) & ":" & cfMinute(apstrLastUpdateDate)
		xstrLastUpdateDate_R = xstrLastUpdateDate_R & "最終更新日："
		xstrLastUpdateDate_R = xstrLastUpdateDate_R & cfYear(apstrLastUpdateDate) & "年" & cfMonth(apstrLastUpdateDate) & "月" & cfDay(apstrLastUpdateDate) & "日 "
		xstrLastUpdateDate_R = xstrLastUpdateDate_R & cfHour(apstrLastUpdateDate) & ":" & cfMinute(apstrLastUpdateDate)
	Case 1
		'"他ユーザからの更新があったため更新できませんでした。<br />検索処理から再度行ってください。"
		xMessage = MSG_ERR052
	Case Else
		'"処理がタイムアウトになりました。<br>時間をおいて再度実行してください。"
		xMessage = MSG_ERR001
	End Select
	
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
%>
{
"intResultCode"     : <% = apintResultCode %>,
"strResultMessage"  : "<% = xMessage %>",
"strLastUpdateDate"  : "<% = xstrLastUpdateDate %>",
"strLastUpdateDate_R" : "<% = xstrLastUpdateDate_R %>"
}
<%
End Sub
%>
