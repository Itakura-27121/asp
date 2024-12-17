<!-- kensaku_js.asp -->
<%
'************************************************************************
'*  ファイル名　　: kensaku_js.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 検索部JavaScript関数
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.12.10 新規作成 by 井上
'*          　　　: Rev 24.12.02　V2A9-1014 小口現金管理機能のインボイス対応（s-1301） by 伊藤
'************************************************************************
%>

<%
Sub asKensakuJavaScript()
'************************************************************************
'*  関数名　　　: Sub asKensakuJavaScript()
'*  機能概要　　: 検索画面のJavaScript作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.12.10 新規作成 by 井上
'*          　　: Rev 24.12.02　V2A9-1014 小口現金管理機能のインボイス対応（s-1301） by 伊藤
'************************************************************************
%>
<script Language="JavaScript">
<!--

/** 画面ロード時 **/
$(function () {

	asjLoadCookieData();

	//企業ｾﾚｸﾄを表示する
	if ($("#idKigyoSelector").length > 0){
		$("#idKigyoSelector").css("display","");
	}
	//店舗ｾﾚｸﾄを表示する
	if ($("#idTenpoSelector").length > 0){
		$("#idTenpoSelector").css("display","");
	}

	asjChangeMeisai($("input[name=rdoMeisai]:checked").val());
})

//出力内容画面制御
function asjChangeMeisai(vMeisai) {
	if (vMeisai == 0) {
		$("input[name=rdoShuturyoku]").removeAttr("disabled");
		$("input[name=rdoJigyosha]").attr("disabled","disabled");
	} else {
		$("#rdoShuturyoku_0").attr('checked', 'checked');
		$("input[name=rdoShuturyoku]").attr("disabled","disabled");
		$("input[name=rdoJigyosha]").removeAttr("disabled");
	}
}

//検索項目入力ﾁｪｯｸ
function csjChkKensaku(){

<% If Trim(CStr(Session("ComType"))) = CON_ASPIT Then %>
	//対象月(年)ﾁｪｯｸ
	if ( csjCheckTextYear('idTaisyoYear')==false ){return false;}
<% End If %>

	//店舗選択ﾁｪｯｸ
    if ($("#idTenpoSelector").is(':visible')){
		if ($("#idTenpoSelector").val() == null){
			alert("店舗名を選択してください");
			return false;
		}
	}
	
	return true;
}

//管理者の場合の年のチェック
function csjCheckTextYear(vYearId){

	// 全角から半角へ変更(From)
	cfConvertToHankaku_ById(vYearId)
	// 数値チェック(From)
	if (!cfValidateIsCode_ById(vYearId)){return false;}

	//範囲チェック
	var J_MIN_YEAR = 1900;
	var J_MAX_YEAR = 2999;
	if ($("#" + vYearId).val() < J_MIN_YEAR){
		$("#" + vYearId).focus();
		alert(MSG_ERR012);
		return false;
	}

	if (J_MAX_YEAR < $("#" + vYearId).val()){
		$("#" + vYearId).focus();
		alert(MSG_ERR012);
		return false;
	}
	
	return true;
}

//Cookie取得
function asjLoadCookieData(isReset = false) {
var jValue;

	//明細出力
	jValue = csGetCookie('rdoMeisai');
	if (jValue==''){jValue = 1}
	$("#rdoMeisai_" + jValue).attr('checked', 'checked');

	//事業者情報
	if (isReset) {
		//全てを選択
		$("#rdoJigyosha_9").attr('checked', 'checked');
	} else {
		jValue = csGetCookie("rdoJigyosha");
		if (jValue==""){jValue = 9}
		$("#rdoJigyosha_" + jValue).attr('checked', 'checked');
	}

	//出力内容
	if ($("input[name=rdoShuturyoku]").is(':visible')){
		jValue = csGetCookie('rdoShuturyoku');
		if (jValue==''){jValue = 2}
		$("#rdoShuturyoku_" + jValue).attr('checked', 'checked');
	}
	
	asjChangeMeisai($("input[name=rdoMeisai]:checked").val());
}

//Cookie保存
function asjSaveCookieData() {

	//明細出力
	csSetCookie('rdoMeisai', $("input[name=rdoMeisai]:checked").val());

	//事業者情報
	csSetCookie("rdoJigyosha",$('input[name=rdoJigyosha]:checked').val());

	//出力内容
	if ($("input[name=rdoShuturyoku]").is(':visible')){
		csSetCookie('rdoShuturyoku', $("input[name=rdoShuturyoku]:checked").val());
	}
}

//-->
</script>
<%
End Sub
%>