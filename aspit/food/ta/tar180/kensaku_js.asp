<!-- kensaku_js.asp -->
<%
'************************************************************************
'*  ファイル名　　: kensaku_js.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 検索部JavaScript関数
'*  備考　　　　　:
'*  更新履歴　　　: Rev 11.8.4 新規作成 by 神田
'************************************************************************
%>

<%
Sub asKensakuJavaScript()
'************************************************************************
'*  関数名　　　: Sub asKensakuJavaScript()
'*  機能概要　　: 検索画面のJavaScript作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 11.8.4 新規作成 by 神田
'************************************************************************
%>
<script Language="JavaScript">
<!--

/** 画面ロード時 **/
$(function () {

	if ($("input[name=nextSearchExecuteFlg]").val() != 1){
	//メニューから遷移した場合
		asLoadCookieData();

	//企業ｾﾚｸﾄを表示する
	if ($("#idKigyoSelector").length > 0){
		$("#idKigyoSelector").css("display","");
	}
	//店舗ｾﾚｸﾄを表示する
	if ($("#idTenpoSelector").length > 0){
		$("#idTenpoSelector").css("display","");
	}

    }else{
	//画面遷移してきた場合は、遷移Cookieをｾｯﾄ
		asSetDrillDownCookie();

		//検索実行処理
		$("#imgSearch").click();
    }
})

//入力ﾘｾｯﾄ処理
function afKensakuReset(){

	if ($("input[name=nextSearchExecuteFlg]").val() != 1){
	//メニューから遷移した場合
		asLoadCookieData();
	}else{
	//画面遷移してきた場合は、遷移Cookieをｾｯﾄ
		asSetDrillDownCookie();
	}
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
	
	//ｸﾞﾗﾌ出力時、「累計」が選択されていないかﾁｪｯｸ
	if (vPhase == <%= P_CON_PHASE_GRAPH %>){
		if ($("input[name=rdoGokei]:checked").val() == 1){
			alert("グラフを選択した場合は、表示条件に「日計」を指定してください")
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

	//表示条件(日計・累計)
	jValue = csGetCookie('rdoGokei');
	if (jValue==''){jValue = 0}
	$("#rdoGokei_" + jValue).attr('checked', 'checked');

	//表示条件(純売・総売)
	jValue = csGetCookie('rdoUriage');
	if (jValue==''){jValue = 1}
	$("#rdoUriage_" + jValue).attr('checked', 'checked');

	//対象期間(同日・同曜日)
	jValue = csGetCookie('rdoDay');
	if (jValue==''){jValue = 1}
	$("#rdoDay_" + jValue).attr('checked', 'checked');
	
	//ｸﾞﾗﾌ表示
	jValue = csGetCookie('selDayPerPage');
	if (jValue==''){jValue = 31}
	$("select[name=selDayPerPage]").val(jValue);
	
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

	//表示条件(日計・累計)
	csSetCookie('rdoGokei', $("input[name=rdoGokei]:checked").val());

	//表示条件(純売・総売)
	csSetCookie('rdoUriage', $("input[name=rdoUriage]:checked").val());

	//対象期間(同日・同曜日)
	csSetCookie('rdoDay', $("input[name=rdoDay]:checked").val());
	
	//ｸﾞﾗﾌ表示
	csSetCookie('selDayPerPage', $("select[name=selDayPerPage]").val());
	
	//出力内容
	if ($("input[name=rdoShuturyoku]").is(':visible')){
		csSetCookie('rdoShuturyoku', $("input[name=rdoShuturyoku]:checked").val());
	}
}

//画面遷移Cookie値設定(※初期表示・ﾘｾｯﾄ時使用)
function asSetDrillDownCookie(){

	//表示順
	$("#rdoSort_" + $("input[name=hidCookieRdoSort]").val()).attr('checked', 'checked');

	//表示条件(日計・累計)
	$("#rdoGokei_" + $("input[name=hidCookieRdoGokei]").val()).attr('checked', 'checked');

	//表示条件(純売・総売)
	$("#rdoUriage_" + $("input[name=hidCookieRdoUriage]").val()).attr('checked', 'checked');

	//対象期間(同日・同曜日)
	$("#rdoDay_" + $("input[name=hidCookieRdoDay]").val()).attr('checked', 'checked');

	//対象期間
	$("[name=TaisyoYearFrom]").val( $("input[name=hidCookieYearFrom]").val() );
	$("select[name=TaisyoMonthFrom]").val( $("input[name=hidCookieMonthFrom]").val() );
	
	//ｸﾞﾗﾌ表示
	$("select[name=selDayPerPage]").val( $("input[name=hidCookieSelDayPerPage]").val() );
	
	//出力内容
	if ($("input[name=rdoShuturyoku]").is(':visible')){
		$("#rdoShuturyoku_" + $("input[name=hidCookieRdoShuturyoku]").val()).attr('checked', 'checked');
	}
}

//-->
</script>
<%
End Sub
%>