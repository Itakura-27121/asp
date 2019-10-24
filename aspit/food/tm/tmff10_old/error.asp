<!-- error.asp -->
<%
'************************************************************************
'*	ファイル名　: error.asp
'*  機能概要　　: エラー画面
'*  備考　　　　:
'*  更新履歴　　: Rev 12.7.12 新規作成 by 神田
'************************************************************************
%>

<%
Function afSetErrorMessage(vErrorCode)
'************************************************************************
'*  関数名　　: Function afSetErrorMessage() 
'*  機能概要　: エラーメッセージをセット
'*  引数　　　: vErrorCode:エラーコード
'*  戻り値　　: エラーメッセージ
'*  備考　　　: 
'*  更新履歴　: Rev 12.7.12 新規作成 by 神田
'************************************************************************
Dim xMessage


	Select Case CStr(vErrorCode)
	'●検索部●
		Case P_CON_ERR_DATA_NONE
			'「検索データはありませんでした。」
			xMessage = MSG_INF007

	'●明細部●
		Case P_CON_ERR_DATA_DELETED
			'「{0}コード「{1}」は、他のユーザによりデータが削除されています。」
			xMessage = Replace(MSG_ERR043, "{0}", "パターン")
			xMessage = Replace(xMessage, "{1}", apintPatternCode)

		Case P_CON_ERR_DATA_REGISTERED
			'「{0}コード「{1}」は登録済みです。」
			xMessage = Replace(MSG_ERR042, "{0}", "パターン")
			xMessage = Replace(xMessage, "{1}", apintPatternCode)

		Case P_CON_ERR_DATA_INSERT
			'「登録が終了しました。」
			xMessage = MSG_INF001

		Case P_CON_ERR_DATA_UPDATE
			'「更新が終了しました。」
			xMessage = MSG_INF003

		Case P_CON_ERR_DATA_DELETE
			'「削除が終了しました。」
			xMessage = MSG_INF002

	'●共通●
		Case P_CON_ERR_DB_ERROR
			'「処理がタイムアウトになりました。<br>時間をおいて再度実行してください。」
			xMessage = MSG_ERR001

	End Select

	afSetErrorMessage = xMessage

End Function
%>

<%
Sub asMakeHtml_Error()
'************************************************************************
'*  関数名　　: Sub asMakeHtml_Error() 
'*  機能概要　: エラーメッセージHTMLを作成
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 12.7.12 新規作成 by 神田
'************************************************************************
Dim xMessage

	xMessage = afSetErrorMessage(aplngErrorCd)
%>
	<table width="90%" height="200px">
	<tr>
		<td class="cell_center">
			<span class="forMessage"><%= xMessage %></span>
		</td>
	</tr>
	</table>
<%
End Sub
%>