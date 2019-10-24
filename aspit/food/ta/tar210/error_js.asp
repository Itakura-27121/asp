<!-- error_js.asp Rev 11.7.18 -->
<%
'************************************************************************
'*  ファイル名　  : error_js.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 共通JavaScript関数
'*  備考　　　　　:
'*  更新履歴　    : Rev 11.7.18 新規作成 by T.Yamamura
'************************************************************************
%>

<%
Sub asCreateJavascript_error()
'************************************************************************
'*  関数名　　: Sub asCreateJavascript_error() 
'*  版数　　　: 001
'*  機能概要　: JavaScript関数(error.asp固有)
'*  備考　　　:
'*  更新履歴　: Rev 11.7.18 新規作成 by T.Yamamura
'************************************************************************
%>
<script Language="JavaScript">
<!--

/***
 * 機能概要:: ｴﾗｰ時の表示制御
 ***/
function asjErrorDisplay(jValue){

	//ﾌﾟﾚﾋﾞｭｰ、検索実行ﾎﾞﾀﾝ、詳細分析ﾎﾞﾀﾝを非表示に
	$("#imgSearch").hide();
	$("#imgPreview").hide();
	$("#imgDetail").hide();
	$("#imgGraph").hide();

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
