<!-- kensaku_js.asp -->
<%
'************************************************************************
'*  ファイル名　　: kensaku_js.asp
'*  機能概要　　　: 検索部JavaScript関数
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.7.25 新規作成 by 神田
'************************************************************************
%>

<%
Sub asJavaScript_Kensaku()
'************************************************************************
'*  関数名　　　: Sub asJavaScript_Kensaku()
'*  機能概要　　: 検索画面のJavaScript作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.7.25 新規作成 by 神田
'************************************************************************
%>
<script Language="JavaScript">
<!--

/** 画面ロード時 **/
$(function () {

	//Cookie取得
	asGetCookieData()


	//リセットボタン押下処理
	$("#imgReset").click(function () {
		document.frmKensaku.reset();

		//Cookie取得
		asGetCookieData()
	});
})


//●○●Cookie関連関数●○●

//Cookie保存
function asSaveCookieData(){

	//表示件数
	csSetCookie("selKensu",$('#idselKensu').val());
}

//Cookie取得
function asGetCookieData(){
var jValue

	//表示件数
	jValue = csGetCookie("selKensu");
	if (jValue==""){jValue = 50}
	$('#idselKensu').val([jValue]);
}

//-->
</script>
<%
End Sub
%>