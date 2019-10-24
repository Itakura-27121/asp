<!-- error.asp -->
<%
'************************************************************************
'*  ファイル名　　: error.asp
'*  機能概要　　　: エラー画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.7.20 新規作成 by 神田
'*	              : Rev 15.10.14 【№15_035】店舗ごとに部署作成(部署セレクト対応) by 西野
'************************************************************************
%>

<%
Function asMakeErrorMessage(vErrorCode)
'************************************************************************
'*  関数名　　　: Sub asMakeErrorMessage()
'*  機能概要　　: エラーメッセージの作成
'*  引数　　　　: vErrorCode:エラーコード
'*  戻り値　　　: エラーメッセージ
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.7.20 新規作成 by 神田
'*	            : Rev 15.10.14 【№15_035】店舗ごとに部署作成(部署セレクト対応) by 西野
'************************************************************************
Dim xMessage

	Select Case CStr(vErrorCode)
	'●●エラーメッセージ●●
		Case P_CON_ERR_KESSAN_NONE
		'「企業マスタより決算月・決算日を取得できませんでした」
			xMessage = MSG_INF009

		Case P_CON_ERR_M_KIGYO_NONE
		'「企業マスタに必要なデータが存在しませんでした」
			xMessage = Replace(MSG_INF006, "{0}", "企業マスタ")

		Case P_CON_ERR_M_TENPO_NONE
		'「店舗マスタに必要なデータが存在しませんでした」
			xMessage = Replace(MSG_INF006, "{0}", "店舗マスタ")

		Case P_CON_ERR_M_BUSHO_NONE
		'「部署マスタに必要なデータが存在しませんでした」
			xMessage = Replace(MSG_INF006, "{0}", "部署マスタ")

		Case P_CON_ERR_M_KINTAI_NONE
		'「勤怠基本マスタが登録されていません。」
			xMessage = Replace(MSG_INF005, "{0}", "勤怠基本")


		Case P_CON_ERR_SHAIN_NONE
		'「対象となる社員が存在しません。」
			xMessage = "対象となる社員が存在しません。"

		Case P_CON_ERR_DATA_NONE
		'「検索データはありませんでした。」
			xMessage = MSG_INF007

    	Case P_CON_ERR_M_TENPOBUSHO_NONE
		'「店舗部署設定マスタに必要なデータが存在しませんでした」
			xMessage = Replace(MSG_INF006, "{0}", "店舗部署設定マスタ")

		Case P_CON_ERR_DB_ERROR
		'「処理がタイムアウトになりました<br>時間をおいて再度実行してください」
			xMessage = MSG_ERR001


	End Select


	asMakeErrorMessage = xMessage

End Function
%>

<%
Sub asMakeErrorHtml()
'************************************************************************
'*  関数名　　　: Sub asMakeErrorHtml()
'*  機能概要　　: ｴﾗｰ画面のHTML作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.7.20 新規作成 by 神田
'************************************************************************
Dim xMessage

	xMessage = asMakeErrorMessage(apintErrCd)

	'操作監視履歴(検索終了)
	If PG_KANSHI="ON" Then
		Call cfSrchWriteEndLog(False, apstrCreateDate)
	End If
%>
	<table width="90%" height="200px">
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

	//検索部の氏名をセット
	$('#idJyugyoinName').html('<%= apstrJugyouinName %>');

})

//-->
</script>

<%
End Sub
%>