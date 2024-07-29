<!-- command_js.asp -->
<%
'************************************************************************
'*  ファイル名　　: command_js.asp
'*  機能概要　　　: コマンドボタンJavaScript関数を作成
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.12.3 新規作成 by 福岡
'*                : Rev 24.7.26  V2A9-856 iOS17・Android13対応（s-1248）by 高栁
'************************************************************************
%>

<%
Sub asJavaScript_Command()
'************************************************************************
'*  関数名　　　: Sub asJavaScript_Command()
'*  機能概要　　: コマンド画面のJavaScript作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.12.3 新規作成 by 福岡
'*                : Rev 24.7.26  V2A9-856 iOS17・Android13対応（s-1248）by 高栁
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
		asLoadExecute("#divMeisai_jouken",<%= P_CON_PHASE_SEARCH %>);
	});    

})

//=================================================
// 検索処理
//=================================================
// 引数：vTarget    検索結果表示対象対象DIV
// 　　　vPhase     実行フェーズ
//=================================================
function asLoadExecute(vTarget,vPhase){

var jTenpoCd = $('#idTenpoSelector').val();

	//入力チェック
	if (afKensakuCheck()==false){return false;}

	//Cookie保存
	asSaveCookieData();

	 //ボタン非表示
	$('.imgSearch').hide();
	//検索画面非表示
	if ($('#divKensaku').is(':visible')){
		$('#imgSearchLayer').click();
	}
	//明細画面のリセット
	$('#divMeisai_jouken').html('');
	$('#divMeisai_meisai').html('');

	//Wait画像表示
	$("#Ajax_divWait").show();

	// Ajax処理実行  timeoutの設定は3分
	$.ajaxSetup({ timeout: 180000, type: "GET" });

	 //Ajax処理
	 $(vTarget).load("../tfr180/meisai.asp"
	, {
	 processing      : vPhase
	,rdoTargetDateKubun : $('input[name=rdoTargetDateKubun]:checked').val()	//対象期間区分[0:単日/1:範囲]
	,hidDateFrom     : $('#idhidDateFrom').val()							//対象期間(From)
	,hidDateTo       : $('#idhidDateTo').val()								//対象期間(To)
	,selKigyo        : $('#idKigyoSelector').val()							//選択企業CD
	,selTenpo        : String(jTenpoCd)										//選択店舗INDEX
	,selKamoku       : $('#idKoguchiGenkinKamokuSelector').val().join()		//選択科目
	,rdoOutputOrder  : $('input[name=rdoOutputOrder]:checked').val()		//出力順[1:店舗/2:地区/3:業態/4:企業]
	,chkTotalOnly    : ($("#chkTotalOnly").checked() ? 1 : 0)				//合計のみ
	,hidKamokuNm     : $('#idhidKamokuNm').val()							//選択科目名
	,hidPage         : csGetCookie('hidPage')
	,hidDate         : csGetCookie('hidDate')
	,hidTime         : csGetCookie('hidTime')
	}
	, function(text, status) {
	    if (asExecute_CallBack(text, status)==true){
		}
	})
}
//-->
</script>
<%
End Sub
%>