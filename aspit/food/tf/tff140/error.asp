<!-- error.asp -->
<%
'************************************************************************
'*  ファイル名　　: error.asp
'*  機能概要　　　: エラー画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.12.17 新規作成 by 神田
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
'*  更新履歴　　: Rev 12.12.17 新規作成 by 神田
'************************************************************************
Dim xMessage

	Select Case CStr(vErrorCode)
	'●●エラーメッセージ●●

		Case P_CON_ERR_M_KOGUCHI_NONE
		'「小口現金基本マスタが登録されていません。」
			xMessage = Replace(MSG_INF005, "{0}", "小口現金基本")

		Case P_CON_ERR_DATA_NONE
		'「検索データはありませんでした。」
			xMessage = MSG_INF007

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
'*  更新履歴　　: Rev 12.12.17 新規作成 by 神田
'************************************************************************
Dim xMessage

	xMessage = apstrErrMsg
	If CStr(xMessage) = "" Then
		xMessage = asMakeErrorMessage(apintErrCd)
	End If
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

<%
Sub asMakeErrorHtmlForOnlyMessage()
'************************************************************************
'*  関数名　　　: Sub asMakeErrorHtmlForOnlyMessage()
'*  機能概要　　: ｴﾗｰ画面のHTML作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.12.17 新規作成 by 神田
'************************************************************************
Dim xMessage

	xMessage = apstrErrMsg
	If CStr(xMessage) = "" Then
		xMessage = asMakeErrorMessage(apintErrCd)
	End If
%>
	<table id="tblErrorOnlyMessage" width="90%">
	<tr>
		<td class="cell_center">
			<span class="forMessage"><%= xMessage %></span>
		</td>
	</tr>
	</table>
<%
End Sub
%>