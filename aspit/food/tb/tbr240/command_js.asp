<!-- command_js.asp -->
<%
'************************************************************************
'*  ファイル名　　: command_js.asp
'*  機能概要　　　: コマンドボタンJavaScript関数を作成
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.7.25 新規作成 by 神田
'************************************************************************
%>

<%
Sub asJavaScript_Command()
'************************************************************************
'*  関数名　　　: Sub asJavaScript_Command()
'*  機能概要　　: コマンド画面のJavaScript作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.7.25 新規作成 by 神田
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

		//Cookie保存
		asSaveCookieData();

		//検索条件保存
		asSetToHidden();

		//処理実行
		asLoadExecute("#divMeisai",<%= P_CON_PHASE_SEARCH %>);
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
function asLoadExecute(vTarget,vPhase){

	 //ボタン非表示
	$('#imgSearch').hide();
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
	 $(vTarget).load("../tbr240/meisai.asp"
	, {
	 processing    : vPhase
	,selKensu      : $('#idhidSelKensu').val()		//表示件数
	,selKigyo      : $('#idhidSelKigyo').val()		//検索企業CD
	,selTenpo      : $('#idhidSelTenpo').val()		//検索店舗CD
	,rdoJugyoinKbn : $('#idhidrdoJugyoinKbn').val()	//従業員区分[0:社員/1:PA/2:全員]
	,hidPage       : $('#idhidSelPage').val()		//ページ数
	}
	, function(text, status) {
	    if (asExecute_CallBack(text, status)==true){
		}
	})

}

//検索条件のhidden項目へ保存
function asSetToHidden(){

	$('#idhidSelKensu').val(document.frmKensaku.selKensu.value);
	$('#idhidSelKigyo').val(document.frmKensaku.selKigyo.value);
	$('#idhidSelTenpo').val(document.frmKensaku.selTenpo.value);
	$('#idhidrdoJugyoinKbn').val($('input[name=rdoJugyoinKbn]:checked').val());
	$('#idhidSelPage').val(1);
}

//-->
</script>
<%
End Sub
%>