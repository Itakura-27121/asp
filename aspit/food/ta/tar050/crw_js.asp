<!-- crw_js.asp -->
<%
'************************************************************************
'*  ファイル名　  : crw_js.asp
'*  機能概要　　　: 明細画面用JavaScript
'*  備考　　　　　:
'*  更新履歴　　  : Rev 11.6.16 新規作成 by 佐藤
'************************************************************************
%>

<%
Sub asCreateJavascriptForMeisai()
'************************************************************************
'*  関数名　　: Sub asCreateJavascriptForMeisai() 
'*  機能概要　: 明細画面用JavaScript関数
'*  備考　　　:
'*  更新履歴　: Rev 11.6.16 新規作成 by 佐藤
'************************************************************************
%>
<script Language="JavaScript">
<!--



// ==========================================
// 機能概要: PDF(全店舗)出力ボタン押下
// ==========================================
function asjOutPDFOnClick(){

	// 表示制御 - ボタンを非表示に
	asjSetImgKensakuDisplay(0);  // 検索実行ボタン
	asjSetImgPrevDisplay(0);	 // プレビューボタン
	asjSetImgPdfSetDisplay(0);   // 帳票設定ボタン
	asjSetImgBunsekiDisplay(0);	// 詳細分析ボタン

	$("#btnOutPDFTenpo").css("visibility","hidden"); //PDF出力ボタン
	
	// Ajax起動処理呼び出し(PDF出力、Wk作成無)
	asjExecute(2, 0);

}

-->
</script>
<%
End Sub
%>