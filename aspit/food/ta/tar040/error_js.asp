<!-- error_js.asp Rev 11.7.5 -->
<%
'************************************************************************
'*  ファイル名　  : error_js.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 共通JavaScript関数
'*  備考　　　　　:
'*  更新履歴　    : Rev 11.7.5 新規作成 by 江崎
'************************************************************************
%>

<%
Sub asCreateJavascript_error()
'************************************************************************
'*  関数名　　: Sub asCreateJavascript_error() 
'*  版数　　　: 001
'*  機能概要　: JavaScript関数(error.asp固有)
'*  備考　　　:
'*  更新履歴　: Rev 11.7.5 新規作成 by 江崎
'************************************************************************
%>
<script Language="JavaScript">
<!--

/***
 * 機能概要:: ｴﾗｰ時の表示制御
 ***/
function asjErrorDisplay(jValue,jDisp){
	// jValue ････ ｴﾗｰｺｰﾄﾞ
	// jDisp:1 ････ 明細表示
	// jDisp:2 ････ PDFﾎﾟｯﾌﾟｱｯﾌﾟ
	// jDisp:3 ････ ｸﾞﾗﾌ

	//ﾌﾟﾚﾋﾞｭｰ、検索実行ﾎﾞﾀﾝ、詳細分析ﾎﾞﾀﾝを非表示に
	$("#imgSearch").hide();
	$("#imgPreview").hide();
	if(jValue!=-100){
		if (jValue==3){
			//対象期間の設定ｴﾗｰの場合詳細分析ﾎﾞﾀﾝを表示
			asjSetImgBunsekiDisplay(1);
		}else{
			$("#imgDetail").hide();
		}
	}else{
		// 検索実行時のみ
		if (jDisp==1){
			//詳細分析ﾎﾞﾀﾝを表示
			asjSetImgBunsekiDisplay(1);
		}
	}

	// 「検索データはありませんでした」のﾒｯｾｰｼﾞの場合
	if(jValue==-100 || jValue==3){
		asjSethidItemsForSearch();
		// 検索条件Cookie保存
		asjSetCookieForPageMove();
	}

	// 検索時ｴﾗｰの時のみ出力条件表示ﾎﾞﾀﾝを非表示
	if((jValue==1)||(jValue==2)){
		$("#idSearchLayer").hide();
	}

}

-->
</script>
<%
End Sub
%>
