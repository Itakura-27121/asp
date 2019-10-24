<!-- command_js.asp -->
<%
'************************************************************************
'*  ファイル名　　: command_js.asp
'*  機能概要　　　: コマンドボタンJavaScript関数を作成
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.7.20 新規作成 by 神田
'*	              : Rev 15.10.14 【№15_035】店舗ごとに部署作成(部署セレクト対応) by 西野
'************************************************************************
%>

<%
Sub asJavaScript_Command()
'************************************************************************
'*  関数名　　　: Sub asJavaScript_Command()
'*  機能概要　　: コマンド画面のJavaScript作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.7.20 新規作成 by 神田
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

	//------------------------------------------------
	// プレビュー押下時処理
	//------------------------------------------------
	$("#imgPreview").click(function () {
		asLoadExecute("#divMeisaiForPDF",<%= P_CON_PHASE_PREVIEW %>);
	});
    
})


//=================================================
// 検索処理
//=================================================
function asLoadExecute(vTarget,vPhase){

var jKigyoCd;
var jTenpoCd;
var jShuturyoku;


	//入力チェック
	if (afKensakuCheck()==false){return false;}

	//Cookie保存
	asSaveCookieData();

	 //ボタン非表示
	$('#imgSearch').hide();
	$('#imgPreview').hide();
	//検索画面非表示
	if ($('#divKensaku').is(':visible')){
		$('#imgSearchLayer').click();
	}
	//明細画面のリセット
	$('#divMeisai_jouken').html('');
	$('#divMeisai_meisai').html('');

	//対象年のセット
	var jSelYearFrom  = '';
	var jSelMonthFrom = '';
	if ( $("select[name=TaisyoYearFrom]").val() ) {jSelYearFrom  = $("select[name=TaisyoYearFrom]").val();}
	if ( $("input[name=TaisyoYearFrom]").val() )  {jSelYearFrom  = $("input[name=TaisyoYearFrom]").val();}
	if ( $("select[name=TaisyoMonthFrom]").val() ){jSelMonthFrom = $("select[name=TaisyoMonthFrom]").val();}
	//管理区分名称のセット
	var jKanriKubunName = '';
	if (String($('input[name=rdoKanriKbnType]:checked').val())=='0'){
		//OR
		$('#idKanriKubun2Selector option:selected').each(function()
		{
			jKanriKubunName = jKanriKubunName + $(this).text() + ',';
		});
	}else{
		//AND
		jKanriKubunName = jKanriKubunName + $('#idKanriKubun2Selector1 option:selected').text();
		jKanriKubunName = jKanriKubunName + ',';
		if ( $('#idKanriKubun2Selector1').val()==$('#idKanriKubun2Selector2').val() && $('#idKanriKubun2Selector1 option:selected').text()==$('#idKanriKubun2Selector2 option:selected').text() ){
		}else{
			jKanriKubunName = jKanriKubunName + $('#idKanriKubun2Selector2 option:selected').text();
		}
		jKanriKubunName = jKanriKubunName + ',';
		if ( ( $('#idKanriKubun2Selector1').val()==$('#idKanriKubun2Selector3').val() && $('#idKanriKubun2Selector1 option:selected').text()==$('#idKanriKubun2Selector3 option:selected').text() )
		     ||
		     ( $('#idKanriKubun2Selector2').val()==$('#idKanriKubun2Selector3').val() && $('#idKanriKubun2Selector2 option:selected').text()==$('#idKanriKubun2Selector3 option:selected').text() ) ){
		}else{
			jKanriKubunName = jKanriKubunName + $('#idKanriKubun2Selector3 option:selected').text();
		}
	}

	//Wait画像表示
	$("#Ajax_divWait").show();

	// Ajax処理実行  timeoutの設定は3分
	$.ajaxSetup({ timeout: 180000, type: "GET" });

	 //Ajax処理
	 $(vTarget).load("../tbr180/meisai.asp"
	, {
	 processing      : vPhase
	,rdoKensakuType  : $('input[name=rdoKensakuType]:checked').val()//検索条件[1:実績/2:打刻詳細(エラー含む)]
	,rdoSearch       : $('input[name=rdoSearch]:checked').val()		//日付指定[1:月度指定/2:日付指定範囲]
	,hidDateGatsudo  : $('#idhidDateGatsudo').val()					//対象期間(月度)[yyyy/mm]
	,hidDateFrom     : $('#idhidDateFrom').val()					//対象期間(年月日From)[yyyy/mm/dd]
	,hidDateTo       : $('#idhidDateTo').val()						//対象期間(年月日To)[yyyy/mm/dd]
	,selKigyo        : document.frmKensaku.selKigyo.value			//検索企業CD
	,selTenpo        : document.frmKensaku.selTenpo.value			//検索店舗CD
    ,selBusho        : String($('#idBushoSelector').val())			//検索部署CD
	,rdoJugyoinKbn   : $('input[name=rdoJugyoinKbn]:checked').val()	//従業員区分
	,txtJyugyoin     : $('#txtJyugyoin').val()						//従業員コード
	,rdoKanriKbnType : $('input[name=rdoKanriKbnType]:checked').val()//管理区分条件
	,KanriKubun2Selector  : String($('#idKanriKubun2Selector').val())//管理区分(multi)
	,KanriKubun2Selector1 : $('#idKanriKubun2Selector1').val()		//管理区分(single1)
	,KanriKubun2Selector2 : $('#idKanriKubun2Selector2').val()		//管理区分(single2)
	,KanriKubun2Selector3 : $('#idKanriKubun2Selector3').val()		//管理区分(single3)
	,KanriKubunName       : EscapeSJIS(jKanriKubunName)				//管理区分名称
	,rdoTaishou         : $('input[name=rdoTaishou]:checked').val()	//表示対象データ
	,hidKintaiShuseiKbn : $('#idhidKintaiShuseiKbn').val()			//勤怠修正区分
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