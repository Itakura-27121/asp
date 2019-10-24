<!-- error.asp -->
<%
'************************************************************************
'*	ファイル名　: error.asp
'*  機能概要　　: エラー画面を表示
'*  備考　　　　:
'*  更新履歴　　: Rev 12.2.6 新規作成 by 神田
'************************************************************************
%>

<%
Sub asMakeHtml_Error(vErrCd)
'************************************************************************
'*  関数名　　: Sub asMakeHtml_Error() 
'*  機能概要　: エラー画面表示
'*  引数　　　: vErrCd :情報CD
'*  備考　　　: 
'*  更新履歴　: Rev 12.2.6 新規作成 by 神田
'************************************************************************
Dim xErrorMessage
	
	xErrorMessage = asGetMessage_Error(vErrCd)
%>

<table border="0" cellspacing="0" cellpadding="0" align="center" height="200px" width="95%">
	<tr valign="center">
		<td nowrap align="center">
			<font color="red"><strong><%= xErrorMessage %></strong></font>
		</td>
	</tr>
<%	Select Case CInt(vErrCd)
		Case P_CON_ERR_START_LOGINDATA_NONE, P_CON_ERR_START_SESSION_NONE
		'「ASPITへログインしてください」%>
	<tr valign="center">
		<td nowrap align="center">
			<input type="button" value="ログイン画面" onclick="document.frmTop.submit();" name="btnLogin">
		</td>
	</tr>
<%		Case P_CON_ERR_TENPO_MASTER_NONE, P_CON_ERR_KINTAI_MASTER_NON, P_CON_ERR_TIMERECORD_MASTER_NONE, P_CON_ERR_SHAIN_MASTER_NONE
		'マスタが無い場合、閉じるボタンを表示%>
	<tr valign="center">
		<td nowrap align="center">
			<input type="button" value="閉じる" onclick="window.close();" name="btnClose">
		</td>
	</tr>
<%	End Select%>
</table>

<%'*** ﾄｯﾌﾟに戻る ***%>
<form action="../../../../<%= PORTAL_TOP_URL%>" method="POST" name="frmTop" target="_parent" onsubmit="return false">
</form>

<script Language="JavaScript">
<!--

//読込処理
$(function () {

<%Select Case CInt(vErrCd)%>

	<%Case P_CON_ERR_START_LOGINDATA_NONE , _
	       P_CON_ERR_START_SESSION_NONE , _
	       P_CON_ERR_START_DOUBLE_LOGIN %>
		//企業名・店舗名・コマンドボタンを非表示
		$('#divHeaderKigyoTenpo').hide();
		$('#divHeaderCommand').hide();

	<%Case P_CON_ERR_KINTAI_MASTER_NON , _
	       P_CON_ERR_TIMERECORD_MASTER_NONE , _
	       P_CON_ERR_SHAIN_MASTER_NONE , _
	       P_CON_ERR_DB_ERROR %>
		//コマンドボタンを非表示
		$('#divHeaderCommand').hide();


<%End Select%>

})

//-->
</script>

<%
End Sub
%>

<%
Function asGetMessage_Error(vErrCd)
'************************************************************************
'*  関数名　　: Function asGetMessage_Error() 
'*  機能概要　: エラーメッセージ取得
'*  引数　　　: vErrCd :情報CD
'*  戻り値　　: エラーメッセージ
'*  備考　　　: 
'*  更新履歴　: Rev 12.2.6 新規作成 by 神田
'************************************************************************
Dim xErrorMessage

	xErrorMessage = ""

	Select Case CInt(vErrCd)

		'●起動時チェックエラー
		Case P_CON_ERR_START_LOGINDATA_NONE, P_CON_ERR_START_SESSION_NONE
		'「ASPITへログインしてください」
			xErrorMessage = "ASPITへログインしてください"

		Case P_CON_ERR_START_DOUBLE_LOGIN
		'「二重ログインされています」
			xErrorMessage = "二重ログインされています"


		'●タイムレコーダー画面エラー
		Case P_CON_ERR_KINTAI_MASTER_NON
		'「勤怠基本マスタに必要なデータが存在しませんでした」
			xErrorMessage = Replace(MSG_INF006,"{0}","勤怠基本マスタ")

		Case P_CON_ERR_TIMERECORD_MASTER_NONE
		'「タイムレコーダーマスタに必要なデータが存在しませんでした」
			xErrorMessage = Replace(MSG_INF006,"{0}","タイムレコーダーマスタ")

		Case P_CON_ERR_SHAIN_MASTER_NONE
		'「社員マスタに必要なデータが存在しませんでした」
			xErrorMessage = Replace(MSG_INF006,"{0}","社員マスタ")


		'●明細部メッセージ●
		Case P_CON_ERR_SHAIN_SEARCH_NONE
		'「該当する従業員は存在しません」
			xErrorMessage = "該当する従業員は存在しません"


		'●パスワード画面●
		Case P_CON_ERR_PASSWORD_NONE
		'「パスワードが正しくありません。」
			xErrorMessage = "パスワードが正しくありません。"


		'●GPS範囲設定画面●
		Case P_CON_ERR_GPS_INFOMATION_NONE
		'「現在地の取得ができませんでした。」
			xErrorMessage = "現在地の取得ができませんでした。"


		'●共通メッセージ
		Case P_CON_ERR_KOUSHIN
		'「更新が終了しました。」
			xErrorMessage = MSG_INF003

		Case P_CON_ERR_DELETE
		'「削除が終了しました。」
			xErrorMessage = MSG_INF002


		'●共通エラー
		Case P_CON_ERR_DB_ERROR
		'「処理がタイムアウトになりました<br>時間をおいて再度実行してください」
			xErrorMessage = MSG_ERR001
	
	End Select

	asGetMessage_Error = xErrorMessage

End Function
%>