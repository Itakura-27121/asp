<!-- error.asp -->
<%
'************************************************************************
'*  ファイル名　　: error.asp
'*  機能概要　　　: エラー画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.8.17 新規作成 by 神田
'*  　　　　      : Rev 15.8.20 No15-035 店舗ごとに部署作成・時間表記対応 by 力久
'************************************************************************
%>

<%
Function afMakeErrorMessage(vErrorCode)
'************************************************************************
'*  関数名　　　: Sub afMakeErrorMessage()
'*  機能概要　　: エラーメッセージの作成
'*  引数　　　　: vErrorCode:エラーコード
'*  戻り値　　　: エラーメッセージ
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.8.17 新規作成 by 神田
'*  　　　　    : Rev 15.8.20 No15-035 店舗ごとに部署作成・時間表記対応 by 力久
'************************************************************************
Dim xMessage

	Select Case CStr(vErrorCode)
	'●●エラーメッセージ●●

		Case P_CON_ERR_M_TENPO_NONE
		'「店舗マスタに必要なデータが存在しませんでした」
			xMessage = Replace(MSG_INF006, "{0}", "店舗マスタ")

		Case P_CON_ERR_M_SHAIN_NONE
		'「社員マスタに必要なデータが存在しませんでした」
			xMessage = Replace(MSG_INF006, "{0}", "社員マスタ")

		Case P_CON_ERR_M_KINTAI
		'「勤怠基本マスタに必要なデータが存在しませんでした」
			xMessage = Replace(MSG_INF006, "{0}", "勤怠基本マスタ")

		Case P_CON_ERR_DATA_NONE
		'「検索データはありませんでした。」
			xMessage = MSG_INF007

		Case P_CON_ERR_TOUROKU
		'「登録が終了しました。」
			xMessage = MSG_INF001

		Case P_CON_ERR_KOUSHIN
		'「更新が終了しました。」
			xMessage = MSG_INF003

		Case P_CON_ERR_SAKUJO
		'「削除が終了しました。」
			xMessage = MSG_INF002

		Case P_CON_ERR_MAIL_SUCCESS
		'「正常に送信されました。」
			xMessage = MSG_INF019


		Case P_CON_ERR_DB_ERROR
		'「処理がタイムアウトになりました<br>時間をおいて再度実行してください」
			xMessage = MSG_ERR001

	End Select


	afMakeErrorMessage = xMessage

End Function
%>

<%
Sub asMakeErrorHtml()
'************************************************************************
'*  関数名　　　: Sub asMakeErrorHtml()
'*  機能概要　　: ｴﾗｰ画面のHTML作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.8.17 新規作成 by 神田
'************************************************************************
Dim xMessage
Dim xMeisaiJoukenFlag

	xMessage = afMakeErrorMessage(apintErrCd)
%>
	<table width="90%" height="200px" align="center">
	<tr>
		<td class="cell_center">
			<span class="forMessage"><%= xMessage %></span>
		</td>
	</tr>
	</table>

<script language="javascript">
<!--

/** 画面ロード時 **/
$(function () {

})

//-->
</script>

<%
End Sub
%>

<%
Sub asMakeErrorHtml_OnlyMessage()
'************************************************************************
'*  関数名　　　: Sub asMakeErrorHtml_OnlyMessage()
'*  機能概要　　: ｴﾗｰ画面のHTML作成(メッセージのみ)
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.8.17 新規作成 by 神田
'************************************************************************
Dim xMessage

	xMessage = afMakeErrorMessage(apintErrCd)

%>
	<table width="90%" align="center">
	<tr>
		<td class="cell_center">
			<span class="forMessage"><%= xMessage %></span>
		</td>
	</tr>
	</table>

<script language="javascript">
<!--

/** 画面ロード時 **/
$(function () {

	$('#divMeisaiForPDF').show();

})

//-->
</script>

<%
End Sub
%>

<%
Sub asMakeErrorHtml_TEF06()
'************************************************************************
'*  関数名　　　: Sub asMakeErrorHtml_TEF06()
'*  機能概要　　: エラー画面のHTML作成
'*  引数　　　　: 無し
'*  備考　　　　: シフト入力からの遷移時のみ使用
'*  更新履歴　　: Rev 12.8.17 新規作成 by 神田
'*  　　　　    : Rev 15.8.20 No15-035 店舗ごとに部署作成・時間表記対応 by 力久
'************************************************************************
Dim xMessage
Dim xMeisaiJoukenFlag

	xMessage = afMakeErrorMessage(apintErrCd)
%>
	<div id="margin-center">
	    <table width="100%" height="400px" align="center">
	        <tr>
		        <td class="cell_center" valign="bottom">
			        <span class="forMessage"><%= xMessage %></span>
		        </td>
	        </tr>
	        <tr>
		        <td class="cell_center" valign="top">
			        <br>
			        <input type="button" name="btnClose" value="閉じる" onclick="window.close(); return false;">
		        </td>
	        </tr>
	    </table>
	</div>
<%
End Sub
%>
