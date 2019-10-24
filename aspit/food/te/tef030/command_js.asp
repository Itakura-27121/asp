<!-- command_js.asp -->
<%
'************************************************************************
'*  ファイル名　　: command_js.asp
'*  機能概要　　　: コマンドボタンJavaScript関数を作成
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.8.3 新規作成 by 神田
'************************************************************************
%>

<%
Sub asJavaScript_Command()
'************************************************************************
'*  関数名　　　: Sub asJavaScript_Command()
'*  機能概要　　: コマンド画面のJavaScript作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.8.3 新規作成 by 神田
'************************************************************************
%>
<script Language="JavaScript">
<!--

/** 画面ロード時 **/
$(function () {

	//------------------------------------------------
	// 検索実行押下時処理
	//------------------------------------------------
	$("#imgSearch").click(function () {

		//検索条件保存
		asSetToHiddenFromKensaku();

		//処理実行
		asLoadExecute("#divMeisai",<%= P_CON_PHASE_SEARCH %>);
	});


	//------------------------------------------------
	// 人員配置押下時処理
	//------------------------------------------------
	$("#imgShift").click(function () {

		//入力チェック
		if (afInputCheck()==false){return false;}

		//検索条件保存
		asSetToHiddenFromMeisai();

		//処理実行
		asLoadExecute("#divMeisaiSub",<%= P_CON_PHASE_CHECK %>);
	});

	//------------------------------------------------
	// 店舗ログイン時、検索実行処理を行う
	//------------------------------------------------
	<%If Cstr(Session("wk_ComType")) = CON_TENPO Then%>
		setTimeout(function(){
			$("#imgSearch").click();
		}, 10);
	<%End If%>

})


//=================================================
// 検索処理
//=================================================
function asLoadExecute(vTarget, vPhase){

	 //ボタン非表示
	$('#imgSearch').hide();
	$('#imgShift').hide();
	//検索画面非表示
	if ($('#divKensakuFrame').is(':visible')){
		$('#imgSearchLayer').click();
	}
	//明細画面のリセット
	$(vTarget).html('');

	//Wait画像表示
	$("#Ajax_divWait").show();

	// Ajax処理実行  timeoutの設定は3分
	$.ajaxSetup({ timeout: 180000, type: "GET" });

	 //Ajax処理
	 $(vTarget).load("meisai.asp"
	, {
	 processing   : vPhase
	,selTenpo     : $('#idhidSelTenpo').val()	//検索店舗CD(INDEX)
	,hidTenpoCode : $('#idhidTenpoCode').val()	//検索店舗CD(CODE)
	,hidDateFrom  : $('#idhidDateFrom').val()	//対象日付From
	,hidDateTo    : $('#idhidDateTo').val()		//対象日付To
	}
	, function(text, status) {
	    if (asExecute_CallBack(text, status)==true){
		}
	})

}

//検索条件のhidden項目へ保存
function asSetToHiddenFromKensaku(){

	if (document.frmKensaku.selTenpo){
		$('#idhidSelTenpo').val(document.frmKensaku.selTenpo.value);
	}
	//明細項目のリセット
	$('#idhidTenpoCode').val('');
	$('#idhidDateFrom').val('');
	$('#idhidDateTo').val('');
}

//明細条件のhidden項目へ保存
function asSetToHiddenFromMeisai(){

	//検索項目のリセット
	$('#idhidSelTenpo').val('');

var jFrom;
var jTo;

	jFrom = $('#idYearFrom').val() + '/' + $('#idMonthFrom').val() + '/' + $('#idDateFrom').val();
	jTo   = $('#idYearTo').val() + '/' + $('#idMonthTo').val() + '/' + $('#idDateTo').val();
	//明細項目の設定
	$('#idhidTenpoCode').val(document.frmCreate.hidKensakuTenpoCode.value);
	$('#idhidDateFrom').val(jFrom);
	$('#idhidDateTo').val(jTo);
}


//-->
</script>
<%
End Sub
%>