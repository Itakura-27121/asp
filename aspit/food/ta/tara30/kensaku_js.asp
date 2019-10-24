<!-- kensaku_js.asp -->
<%
'************************************************************************
'*  ファイル名　　: kensaku_js.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 検索部JavaScript関数
'*  備考　　　　　:
'*  更新履歴　    : Rev 13.3.6 新規作成 by 福岡
'************************************************************************
%>

<%
Sub asKensakuJavaScript()
'************************************************************************
'*  関数名　　　: Sub asKensakuJavaScript()
'*  機能概要　　: 検索画面のJavaScript作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　    : Rev 13.3.6 新規作成 by 福岡
'************************************************************************
%>
<script Language="JavaScript">
<!--

/** 画面ロード時 **/
$(function () {

	asLoadCookieData();

	//店舗ｾﾚｸﾄを表示する
	if ($("#idTenpoSelector").length > 0){
		$("#idTenpoSelector").css("display","");
	}

})

//入力ﾘｾｯﾄ処理
function afKensakuReset(){

	asLoadCookieData();
}

//検索項目入力ﾁｪｯｸ
function asChkKensaku(vPhase){

	//管理者の場合の年のﾁｪｯｸ
	if (csjCheckYear()==false){return false;}

	//店舗選択ﾁｪｯｸ
    if ($("#idTenpoSelector").is(':visible')){
		if ($("#idTenpoSelector").val() == null){
			alert("店舗名を選択してください");
			return false;
		}
	}
	
	return true;
}

//Cookie取得
function asLoadCookieData() {
var jValue;

	//出力内容
	if ($("input[name=rdoShuturyoku]").is(':visible')){
		jValue = csGetCookie('rdoShuturyoku');
		if (jValue==''){jValue = 2}
		$("#rdoShuturyoku_" + jValue).attr('checked', 'checked');
	}
	//出力種類
	jValue = csGetCookie('rdoOutputType');
	if (jValue==''){jValue = 1}
	$("#rdoOutputType_" + jValue).attr('checked', 'checked');
}

//Cookie保存
function asSaveCookieData() {

	//出力内容
	if ($("input[name=rdoShuturyoku]").is(':visible')){
		csSetCookie('rdoShuturyoku', $("input[name=rdoShuturyoku]:checked").val());
	}
	//出力種類
	csSetCookie('rdoOutputType', $("input[name=rdoOutputType]:checked").val());
}

//-->
</script>
<%
End Sub
%>