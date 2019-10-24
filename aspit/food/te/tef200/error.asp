<!-- error.asp -->
<%
'************************************************************************
'*  ファイル名　　: error.asp
'*  機能概要　　　: エラー画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.9.5 新規作成 by 神田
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
'*  更新履歴　　: Rev 12.9.5 新規作成 by 神田
'************************************************************************
Dim xMessage

	Select Case CStr(vErrorCode)
	'●●エラーメッセージ●●

		Case P_CON_ERR_URL_WRONG
		'「URL不正のため、ページを表示できません。」
			xMessage = "URL不正のため、ページを表示できません。"


		Case P_CON_ERR_DATA_NONE
		'「検索データはありませんでした。」
			xMessage = MSG_INF007


		Case P_CON_ERR_KOUSHIN
		'「更新が終了しました。」
			xMessage = MSG_INF003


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
'*  更新履歴　　: Rev 12.9.5 新規作成 by 神田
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

	if ( $('#divKensakuFrame').length ){
	}else{
		//検索画面が表示されていない場合、検索実行ボタン非表示
		$('#imgSearch').hide();
	}

})

//-->
</script>

<%
End Sub
%>
