<!-- error.asp -->
<%
'************************************************************************
'*  ファイル名　　: error.asp
'*  機能概要　　　: エラー画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.8.3 新規作成 by 神田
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
'*  更新履歴　　: Rev 12.8.3 新規作成 by 神田
'************************************************************************
Dim xMessage

	Select Case CStr(vErrorCode)
	'●●エラーメッセージ●●

		Case P_CON_ERR_M_TENPO_NONE
		'「店舗マスタに必要なデータが存在しませんでした」
			xMessage = Replace(MSG_INF006, "{0}", "店舗マスタ")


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
'*  更新履歴　　: Rev 12.8.3 新規作成 by 神田
'************************************************************************
Dim xMessage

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
Sub asMakeErrorMessageHtml()
'************************************************************************
'*  関数名　　　: Sub asMakeErrorMessageHtml()
'*  機能概要　　: ｴﾗｰ画面のHTML作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.8.3 新規作成 by 神田
'************************************************************************
Dim xMessage

	xMessage = afMakeErrorMessage(apintErrCd)
	xMessage = Replace(xMessage,"<br>","")
%>
	<font color="red"><%= xMessage %></font>

<script language="javascript">
<!--

/** 画面ロード時 **/
$(function () {

	//人員配置ボタンを表示
	$('#imgShift').show();
})

//-->
</script>

<%
End Sub
%>