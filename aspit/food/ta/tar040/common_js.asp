<!-- common_js.asp Rev 11.7.5 -->
<%
'************************************************************************
'*  ファイル名　  : common_js.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 共通JavaScript関数
'*  備考　　　　　:
'*  更新履歴　    : Rev 11.7.5 新規作成 by 江崎
'************************************************************************
%>

<%
Sub asCreateJavascript_common()
'************************************************************************
'*  関数名　　: Sub asCreateJavascript_common() 
'*  版数　　　: 001
'*  機能概要　: JavaScript関数(common.asp固有)
'*  備考　　　:
'*  更新履歴　: Rev 11.7.5 新規作成 by 江崎
'************************************************************************
%>
<script Language="JavaScript">
<!--

/***
 * 機能概要:: 遷移後の検索実行処理
 ***/
 function asjPrepareExecuteForPageMove(){

	// 表示制御 - ボタン、検索条件エリアを非表示に
	asjSetKensakuDisplay(0);		// 条件指定
	asjSetImgKensakuDisplay(0);		// 検索実行ボタン
	asjSetImgPrevDisplay(0);		// プレビューボタン
	asjSetImgGraphDisplay(0);		// グラフ出力ボタン
	asjSetImgBunsekiDisplay(0);		// 詳細分析ボタン
	asjSetImgPdfSetDisplay(0);		// 帳票設定ボタン

	//明細画面をｸﾘｱ
	$("#divMeisai").html('');
	$("#divMeisaiForPDF").html('');
	
	// 処理開始
	asjExecute(1,0);
 }

-->
</script>
<%
End Sub
%>
