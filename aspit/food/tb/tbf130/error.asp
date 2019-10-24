<!-- error.asp -->
<%
'************************************************************************
'*	ファイル名　: error.asp
'*  機能概要　　: エラー画面を表示
'*  備考　　　　:
'*  更新履歴　　: Rev 12.7.2 新規作成 by 神田
'************************************************************************
%>

<%
Sub asMakeHtml_Error(vErrCd)
'************************************************************************
'*  関数名　　: Sub asMakeHtml_Error() 
'*  機能概要　: エラー画面表示
'*  引数　　　: vErrCd :情報CD
'*  備考　　　: 
'*  更新履歴　: Rev 12.7.2 新規作成 by 神田
'************************************************************************
Dim xErrorMessage

	Select Case CLng(vErrCd)

		'●アップロード部メッセージ●
		Case P_CON_ERR_NONE_CONTROL_MASTER
		'「コントロールマスタに必要なデータが存在しませんでした。」
			xErrorMessage = Replace(MSG_INF006,"{0}","コントロールマスタ")

		Case P_CON_ERR_UPLOAD_RESULT
		'アップロード結果
			Select Case CInt(apstrUploadResult)
				Case 0
				'「正常に送信されました。」
					xErrorMessage = MSG_INF019
				Case 1
				'「送信に失敗しました。」
					xErrorMessage = MSG_ERR040
				Case 99
				'「データの更新に失敗しました。」
					xErrorMessage = MSG_ERR041
				Case Else
				'「処理がタイムアウトになりました<br>時間をおいて再度実行してください」
					xErrorMessage = MSG_ERR001
			End Select

		'●共通エラー●
		Case P_CON_ERR_DB_ERROR
		'「処理がタイムアウトになりました<br>時間をおいて再度実行してください」
			xErrorMessage = MSG_ERR001
	
	End Select
%>
<table border="0" cellspacing="0" cellpadding="0" align="center" height="200px" width="95%">
	<tr valign="center">
		<td nowrap align="center">
			<font color="red"><strong><%= xErrorMessage %></strong></font>
		</td>
	</tr>
</table>
<%
End Sub
%>