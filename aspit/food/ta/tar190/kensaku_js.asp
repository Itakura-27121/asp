<!-- kensaku_js.asp -->
<%
'************************************************************************
'*  ファイル名　　: kensaku_js.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 検索部JavaScript関数
'*  備考　　　　　:
'*  更新履歴　　　: Rev 11.7.22 新規作成 by 神田
'************************************************************************
%>

<%
Sub asKensakuJavaScript()
'************************************************************************
'*  関数名　　　: Sub asKensakuJavaScript()
'*  機能概要　　: 検索画面のJavaScript作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 11.7.22 新規作成 by 神田
'************************************************************************
%>
<script Language="JavaScript">
<!--

/** 画面ロード時 **/
$(function () {

	if ($("input[name=nextSearchExecuteFlg]").val() != 1){
		asLoadCookieData();
		//検索条件InnerHtml表示
		afInnerHtml();

		//企業ｾﾚｸﾄを表示する
		if ($("#idKigyoSelector").length > 0){
			$("#idKigyoSelector").css("display","");
		}
		//店舗ｾﾚｸﾄを表示する
		if ($("#idTenpoSelector").length > 0){
			$("#idTenpoSelector").css("display","");
		}
    }else{
	//遷移してきた場合は、遷移Cookieをｾｯﾄ
		asSetDrillDownCookie();
		//検索条件InnerHtml表示
		afInnerHtml();
		asSetDrillDownCookie();

		//検索実行処理
		$("#imgSearch").click()
    }
})

//入力ﾘｾｯﾄ処理
function afKensakuReset(){

	if ("<%= Request("hidDispCount") %>" == ""){
	//遷移してきた場合は、初期設定値のロードを行わない
		asLoadCookieData();
		//検索条件InnerHtml表示
		afInnerHtml();
    }else{
	//遷移してきた場合は、遷移Cookieをｾｯﾄ
		asSetDrillDownCookie();
		//検索条件InnerHtml表示
		afInnerHtml();
		asSetDrillDownCookie();
    }
}

//曜日名表示
function afGetYoubi()
{
	<% csGetDayname "document.frmKensaku.selTaisyoDateY", _
					"document.frmKensaku.selTaisyoDateM", _
					"document.frmKensaku.selTaisyoDateD","ifYoubi" %>
	return true;
}

//検索項目入力ﾁｪｯｸ
function asChkKensaku(){

	//管理者の場合の年のﾁｪｯｸ
	if (csjCheckYear()==false){return false;}

	//日付妥当性ﾁｪｯｸ
	if (document.frmKensaku.selTaisyoDateY){
		<% csChkDate "document.frmKensaku.selTaisyoDateY", _
						"document.frmKensaku.selTaisyoDateM", _
						"document.frmKensaku.selTaisyoDateD"%>
	}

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

	//表示順
	jValue = csGetCookie('rdoSort');
	if (jValue==''){jValue = 1}
	$("#rdoSort_" + jValue).attr('checked', 'checked');
	
	//表示条件
	jValue = csGetCookie('rdoUriage');
	if (jValue==''){jValue = 1}
	$("#rdoUriage_" + jValue).attr('checked', 'checked');
	
	//対象期間
	jValue = csGetCookie('rdoHyoji');
	if (jValue==''){jValue = 1}
	$("#rdoHyoji_" + jValue).attr('checked', 'checked');
	
	//ｸﾞﾗﾌ表示
	jValue = csGetCookie('selWeekPerPage');
	if (jValue==''){jValue = 20}
	$("select[name=selWeekPerPage]").val(jValue);
	
	//出力内容
	if ($("input[name=rdoShuturyoku]").is(':visible')){
		jValue = csGetCookie('rdoShuturyoku');
		if (jValue==''){jValue = 2}
		$("#rdoShuturyoku_" + jValue).attr('checked', 'checked');
	}
}

//Cookie保存
function asSaveCookieData() {

	//表示順
	csSetCookie('rdoSort', $("input[name=rdoSort]:checked").val());
	
	//表示条件
	csSetCookie('rdoUriage', $("input[name=rdoUriage]:checked").val());
	
	//対象期間
	csSetCookie('rdoHyoji', $("input[name=rdoHyoji]:checked").val());
	
	//ｸﾞﾗﾌ表示
	csSetCookie('selWeekPerPage', $("select[name=selWeekPerPage]").val());
	
	//出力内容
	if ($("input[name=rdoShuturyoku]").is(':visible')){
		csSetCookie('rdoShuturyoku', $("input[name=rdoShuturyoku]:checked").val());
	}
}

//画面遷移Cookie値設定
function asSetDrillDownCookie(){

	//表示順
	$("#rdoSort_" + document.frmKensaku.hidCookieRdoSort.value).attr('checked', 'checked');
	
	//表示条件
	$("#rdoUriage_" + document.frmKensaku.hidCookieRdoUriage.value).attr('checked', 'checked');
	
	//対象期間
	$("#rdoHyoji_" + document.frmKensaku.hidCookieRdoHyoji.value).attr('checked', 'checked');
	if ($("select[name=TaisyoYear]").length!=0){
		$("select[name=TaisyoYear]").val(document.frmKensaku.hidCookieYear.value);
	}
	
	if ($("select[name=selTaisyoDateY]").length!=0){
		$("select[name=selTaisyoDateY]").val(document.frmKensaku.hidCookieYear.value);
	}
	if ($("select[name=selTaisyoDateM]").length!=0){
		$("select[name=selTaisyoDateM]").val(document.frmKensaku.hidCookieMonth.value);
	}
	if ($("select[name=selTaisyoDateD]").length!=0){
		$("select[name=selTaisyoDateD]").val(document.frmKensaku.hidCookieDay.value);
	}
	
	//ｸﾞﾗﾌ表示
	$("select[name=selWeekPerPage]").val(document.frmKensaku.hidCookieSelWeekPerPage.value);
	
	//出力内容
	if ($("input[name=rdoShuturyoku]").is(':visible')){
		jValue = csGetCookie('rdoShuturyoku');
		if (jValue==''){jValue = 2}
		$("#rdoShuturyoku_" + document.frmKensaku.hidCookieRdoShuturyoku.value).attr('checked', 'checked');
	}
}

//-->
</script>
<%
End Sub
%>