<!-- error.asp -->
<%
'************************************************************************
'*  ファイル名　　: error.asp
'*  機能概要　　　: エラー画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.12.6 新規作成 by 神田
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
'*  更新履歴　　: Rev 12.12.6 新規作成 by 神田
'************************************************************************
Dim xMessage

	Select Case CStr(vErrorCode)
	'●●エラーメッセージ●●

		Case P_CON_ERR_M_KOGUCHI_NONE
		'「小口現金基本マスタが登録されていません。」
			xMessage = Replace(MSG_INF005, "{0}", "小口現金基本")

		Case P_CON_ERR_M_TENPO_NONE
		'「店舗マスタに必要なデータが存在しませんでした」
			xMessage = Replace(MSG_INF006, "{0}", "店舗マスタ")

		Case P_CON_ERR_M_KAMOKU_NONE
		'「科目マスタに必要なデータが存在しませんでした」
			xMessage = Replace(MSG_INF006, "{0}", "科目マスタ")

		Case P_CON_ERR_DATA_NONE
		'「検索データはありませんでした。」
			xMessage = MSG_INF007

		Case P_CON_ERR_DATA_KAKUTEI, P_CON_ERR_DATA_KOUSHIN
		'「更新が終了しました。」
			xMessage = MSG_INF003

		Case P_CON_ERR_KAKUTEI_ZUMI
			xMessage = "小口現金確認済です。入力および修正はできません。"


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
'*  更新履歴　　: Rev 12.12.6 新規作成 by 神田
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

<script language="javascript">
<!--

/** 画面ロード時 **/
$(function () {

	switch ( $('#idNowPhase').val() ){
	case '<%= P_CON_PHASE_SEARCH %>':
	case '<%= P_CON_PHASE_PREVIEW %>':
		//ボタンの表示
		$('#imgInsert').show();
		$('#imgSearch').show();
		$('#imgPreview').show();
		$('#imgPdfBase').show();
		break;
	case '<%= P_CON_PHASE_MEISAI %>':
	case '<%= P_CON_PHASE_KAKUTEI %>':
		//ボタンの表示
		$('#imgInsert').show();
		$('#imgSearch').show();
		$('#imgPreview').show();
		$('#imgPdfBase').show();
		$('#divMeisai_jouken').html('');
		break;

	case '<%= P_CON_PHASE_NEW %>':
	case '<%= P_CON_PHASE_UPDATE %>':
		$('#imgSearchLayer').hide();
		break;

	default:
		break;
	}

})

//-->
</script>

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
'*  更新履歴　　: Rev 12.12.6 新規作成 by 神田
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

<script language="javascript">
<!--

/** 画面ロード時 **/
$(function () {

	switch ( $('#idNowPhase').val() ){
	case '<%= P_CON_PHASE_PDFALL %>':
	case '<%= P_CON_PHASE_PDFSELECT %>':
		$('#divMeisaiForPDF').show();
		break;

	case '<%= P_CON_PHASE_KOUSHIN %>':
		//ボタンの表示
		$('#divKoushinForTouroku').show();
		$('#imgUpdate').show();
		//テーブルStyle
		$('#tblErrorOnlyMessage').width('auto');
		break;

	default:
		break;
	}
})

//-->
</script>

<%
End Sub
%>