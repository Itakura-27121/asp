<!-- meisai_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Meisai() 
'*  機能概要    : 明細検索・表示画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.25 新規作成 by 藤本
'*              : Rev 15.9.19 No15-035 店舗ごとに部署作成・時間表記対応 by 力久
'*              : Rev 21.12.7  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No21 by 吉村
'************************************************************************
	
	'--------------------------------------------------
	' 明細画面JS関数
	' (必要な関数を追加・削除してください)
	'--------------------------------------------------
	'店舗セレクトボックスを利用
	Call csIncludeTenpoSelectHeader_Param("idTenpoSelector", apblnConst_DebugMode)
	'店舗検索レイヤーを利用
	Call csIncludeTenpoSearchHeader_Param(False, apblnConst_DebugMode)
	'部署セレクトボックスを利用
	Call csIncludeBushoSelectHeader_Param("idBushoSelector", apblnConst_DebugMode)
%>

<script type="text/javascript">
<!--


<%'▼▼▼▼▼ 画面表示時に自動で実行する処理はここに記載して下さい ▼▼▼▼▼'%>

var apKensakuParameter;
var apMeisaiParameter;
var TextIndex;

$(function(){
	<%'ParameterObj取得 '%>
	apKensakuParameter = cfCreateParameterObj("frmKensaku");
	apMeisaiParameter = cfCreateParameterObj();
	
	//---------------------------------------------------
	// 画像ボタン押下イベントに処理をバインド
	//---------------------------------------------------
//	$(document).on("click", "img.img_button", function() {			//IE=Edge
	$("img.img_button").live("click", function(){					//IE=5
		<%'全画像ボタンをdisabled化 '%>
		$(".img_button").prop("disabled", true);
		
		<%'name属性からどの画像ボタンが押下されたかを判断 '%>
		var xName = $(this).attr("name");
		switch (xName) {
			case "imgCmdSearch":	<%'『検索実行』（コマンド） '%>
				<%'一番上にスクロールさせる '%>
				$(window).scrollTop(0);
				
				<%'入力検索条件を検証する '%>
				if (!afValidateInput()) {
					break;
				}
				
				<%'検索実行 '%>
				asMeisaiSearch();
				break;
			case "imgCmdUpdate":	<%'『更新』（コマンド） '%>
				<%'一番上にスクロールさせる '%>
				$(window).scrollTop(0);
				
				<%'入力値を検証する '%>
				if (!afValidateInput_MeisaiSearch()) {
					break;
				}
				if (!confirm(MSG_COMF003)) {
					break;
				}
				
				<%'明細更新実行 '%>
				asUpdate_Meisai();
				break;
		}
		
		<%'全画像ボタンのDisabled解除 '%>
		$(".img_button").prop("disabled", false);
		
	});
	
	TextIndex = 0;
	// ==========================================
	// 機能概要: Enterキー押下時処理(PCのみ)
	// ==========================================
	$(".JinninInput").live("keydown", function(e){
		if(cfIsKeyPressEnter(event)){
			// Enterキー押下時関数へ
			asEnterKeyDownNextText(this);
		}
	});

	<%'表示初期化処理 '%>
	asInitialize(false);
})


<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲'%>


<%'
'************************************************************************
'*  JS関数名    : asInitialize
'*  機能概要    : 表示初期化処理
'*  引数        : vResetFlg : リセットフラグ
'*  備考        : 
'*  更新履歴    : Rev 14.9.25 新規作成 by 藤本
'************************************************************************
%>
function asInitialize(vResetFlg) {
	if (vResetFlg) {
		<%'フォームコンポーネントの初期化(セレクト共通部品も初期化) '%>
		frmKensaku.reset();
	}
	asToggleDivKensaku(true);
	if (!vResetFlg) {
		<%'コマンドボタンの表示制御 '%>
		$("img[name=imgCmdSearch]").show();
		
		<%'コマンド部の横幅調整 '%>
		csSetCommandWidth();
	}
}

<%
'************************************************************************
'*  JS関数名    : afValidateInput
'*  機能概要    : 入力検索条件を検証する(マルチセレクトが選択されているかどうか
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 14.9.25 新規作成 by 藤本
'************************************************************************
%>
function afValidateInput(){
	if( $("#idTenpoSelector").length > 0 && $("#idTenpoSelector").val() == undefined ){
		alert(cfReplaceMessage(MSG_ERR001, '店舗'));
		return false;
	}else if( $("#idBushoSelector").val() == undefined ){
		alert(cfReplaceMessage(MSG_ERR001, '部署'));
		return false;
	}
	return true;
}



<%'
'************************************************************************
'*  JS関数名    : asChangeKensakuDisplay
'*  機能概要    : 検索条件入力部の表示切替
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.9.25 新規作成 by 藤本
'************************************************************************
%>
function asChangeKensakuDisplay() {
	asToggleDivKensaku($("#divKensaku").css("display") !== "block");
}
<%'
'************************************************************************
'*  JS関数名    : asToggleDivKensaku
'*  機能概要    : 検索条件入力部の表示設定
'*  引数        : vFlg：true:表示する、false:非表示にする
'*  備考        : 無し
'*  更新履歴    : Rev 14.9.25 新規作成 by 藤本
'************************************************************************
%>
function asToggleDivKensaku(vFlg) {
	$("#divKensaku").toggle(vFlg);
	<%'画像を変更 '%>
	if (vFlg) {
		$("#idSearchLayer").attr("title","検索条件を閉じる")
						   .attr("alt","検索条件を閉じる")
						   .attr("src","<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TB%>");
						   
	} else {
		$("#idSearchLayer").attr("title","検索条件を開く")
						   .attr("alt","検索条件を開く")
						   .attr("src","<%=G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TB%>");
	}
}


<%'
'************************************************************************
'*  JS関数名    : asMeisaiSearch
'*  機能概要    : 検索実行(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.9.25 新規作成 by 藤本
'************************************************************************
%>
function asMeisaiSearch() {
	<%' 明細Div・コマンドボタンを非表示 '%>
	$("#divMeisai").hide();
	$("img[name=imgCmdUpdate]").hide();
	$("img[name=imgCmdDownload]").hide();
	<%' ajaxWait画像を表示 '%>
	afAjaxWaitShow()
	<%'パラメータ取得 '%>
	var xDataMap = apKensakuParameter.getDataMap();
	asDebugShowMap(xDataMap, "asMeisaiSearch")
	<%' 明細Divをクリア '%>
	$("#divMeisai").html("");
	<%' Ajax実行 '%>
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#divMeisai").load
		(  "../tef170/meisai_ajax_search.asp"
		  , xDataMap
		  , function(text, status) {asMeisaiSearch_CallBack(text, status);}
		);
}
function asMeisaiSearch_CallBack(text, status) {
	<%' セッション切れチェック '%>
	if (!csSessionCheck_Ajax(text)) {return;}
	<%' 処理結果確認 '%>
	if (status === "success") {
		switch ($("#hidMeisaiSearchResult").val() - 0) {
		case <% = G_CON_RESULT_CODE_SUCCESSFUL %>:
			<%'明細Div・コマンドボタンを表示 '%>
			$("#divMeisai").show();
			$("img[name=imgCmdUpdate]").show();
			<%'明細ParameterObjの初期化 '%>
			asConsoleLog("明細ParameterObjの初期化");
			apMeisaiParameter.initialize();
			apMeisaiParameter.addFormDefById("strWorkCreateDate");
			apMeisaiParameter.addFormDefById("strSourceId");
			apMeisaiParameter.addFormDefById("hidBeforeTenpoPageNum");
			if( $("#hidTenpoFlg").val() != "1" ){
				apMeisaiParameter.addFormDefById("idTenpoSelector2");
			}
			apMeisaiParameter.addFormDefById("idBushoSelector");
			apMeisaiParameter.addFormDefById("hidStrTenpoSelect");
			apMeisaiParameter.addFormDefById("hidStrBushoSelect");
			apMeisaiParameter.addFormDefById("lngRecordCnt");
			var xlngRecordCnt = $("#lngRecordCnt").val() - 0;
			for (var xIdx = 0; xIdx < xlngRecordCnt ; xIdx++ ) {
				apMeisaiParameter.addFormDefById("strNinzu2_" + xIdx);
				apMeisaiParameter.addFormDefById("strNinzu3_" + xIdx);
				apMeisaiParameter.addFormDefById("strNinzu4_" + xIdx);
				apMeisaiParameter.addFormDefById("strNinzu5_" + xIdx );
				apMeisaiParameter.addFormDefById("strNinzu6_" + xIdx);
				apMeisaiParameter.addFormDefById("strNinzu7_" + xIdx);
				apMeisaiParameter.addFormDefById("strNinzu1_" + xIdx);
				apMeisaiParameter.addFormDefById("BusyoCd_Row_" + xIdx);
			}
			asConsoleLog("明細ParameterObjの初期化完了");
			//次ページ・前ページボタン表示制御
			asPrevNextPageImageControl();
			document.getElementById("strNinzu2_0").focus();
			document.getElementById("strNinzu2_0").select();
			break;
		case <% = G_CON_RESULT_CODE_NO_DATA %>:
			<%' データ無し '%>
			afShowMessage("<%= MSG_INF007 %>");
			break;
		default:
			<%' エラー '%>
			afShowMessage("<%= MSG_ERR001 %>");
			break;
		}
	} else {
		<%' ajaxエラー '%>
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		<%'エラー内容を明細部に表示 '%>
		$("#divMeisai").html(text);
		$("#divMeisai").show();
		<%End If%>
		<%'F12開発者ツールのコンソールにエラー内容を出力 '%>
		if (window.console) {
			window.console.log(text);
		}
	}
	<%' 検索条件入力部非表示化・ajaxWait画面非表示化 '%>
	asToggleDivKensaku(false);
	afAjaxWaitHide();
}


function asPrevNextPageImageControl(){
<%'
'************************************************************************
'*	JS関数名    : function asPrevNextPageImageControl(){
'*	機能概要    :  次データ・前データボタン  表示・非表示
'*	引数        : 
'*	備考        : 無し
'*  更新履歴    : Rev 14.9.25 新規作成 by 藤本
'************************************************************************
%>
	var TenpoList
	<%' 次データ・前データボタン  表示・非表示 '%>
	TenpoList = $("#hidStrTenpoSelect").val().split(",")
	if($("#idTenpoSelector2 option:first").val() != $("#idTenpoSelector2").val() ){
		$("#imgPagePrev_MeisaiSearch").show();
	}else{
		$("#imgPagePrev_MeisaiSearch").hide();
	}
	if( $("#idTenpoSelector2 option:last").val() != $("#idTenpoSelector2").val() ){
		$("#imgPageNext_MeisaiSearch").show();
	}else{
		$("#imgPageNext_MeisaiSearch").hide();
	}
}

function asEnterKeyDownNextText(vCurrentObj){
<%'
'************************************************************************
'*	JS関数名    : function asEnterKeyDownNextText()
'*	機能概要    : 人員入力欄でEnterキーが押された時の次にフォーカスを進める処理
'*	引数        : vCurrentObj : 現在のフォーカスが当たっているテキスト
'*	備考        : 無し
'*  更新履歴    : Rev 14.9.25 新規作成 by 藤本
'************************************************************************
%>
var xWeekNum = vCurrentObj.id.slice(-3,-2);
var xRowNum  = vCurrentObj.id.slice(-1);
var xAllRowCnt = $("#lngRecordCnt").val() - 0;
	//week :   1:日  2:月  3:火  4:水  5:木  6:金  7:土
	xWeekNum++;
	if( xWeekNum > 7 ){
		xWeekNum = 1;
	}
	
	if( xWeekNum == 2 ){
		xRowNum++;
		if( xRowNum >= xAllRowCnt ){
			xWeekNum = 2;
			xRowNum = 0;
		}
	}
	
	$("#strNinzu" + xWeekNum + "_" + xRowNum).focus();
	$("#strNinzu" + xWeekNum + "_" + xRowNum).select();
}



function asjTxtItemOnBlur(vObjName){
<%'
'************************************************************************
'*	JS関数名    : asjTxtItemOnBlur(vObjName, vShosu, xAvgFlg)
'*	機能概要    : 予測金額テキストからフォーカスロスト時の処理
'*	引数        : vCurrentObj : 現在のフォーカスが当たっているテキスト
'*	備考        : 無し
'*  更新履歴    : Rev 14.9.25 新規作成 by 藤本
'************************************************************************
%>
	// 値が0の場合、0(または0.00)をセットする
	var jVal = vObjName.value;
	
	if (jVal == "") {
		vObjName.value = "0";
	}
}


<%
'************************************************************************
'*  JS関数名    : afValidateInput_MeisaiSearch
'*  機能概要    : 入力検索条件を検証する(明細表示部)
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 14.9.25 新規作成 by 藤本
'************************************************************************
%>
function afValidateInput_MeisaiSearch() {
	var xlngRecordCnt = $("#lngRecordCnt").val() - 0;
	var $xObj;
	for (var xIdx = 0; xIdx < xlngRecordCnt ; xIdx++) {
		<%'数量：数値チェック(8,0) '%>
		$xObj = $("#strNinzu2_" + xIdx);
		if (!cfValidateIsNumeric2_jQueryObj($xObj, 3, 0) || !cfValidateMinus_ById("strNinzu2_" + xIdx)) {
			return false;
		}
		$xObj = $("#strNinzu3_" + xIdx);
		if (!cfValidateIsNumeric2_jQueryObj($xObj, 3, 0) || !cfValidateMinus_ById("strNinzu3_" + xIdx)) {
			return false;
		}
		$xObj = $("#strNinzu4_" + xIdx);
		if (!cfValidateIsNumeric2_jQueryObj($xObj, 3, 0) || !cfValidateMinus_ById("strNinzu4_" + xIdx)) {
			return false;
		}
		$xObj = $("#strNinzu5_" + xIdx);
		if (!cfValidateIsNumeric2_jQueryObj($xObj, 3, 0) || !cfValidateMinus_ById("strNinzu5_" + xIdx)) {
			return false;
		}
		$xObj = $("#strNinzu6_" + xIdx);
		if (!cfValidateIsNumeric2_jQueryObj($xObj, 3, 0) || !cfValidateMinus_ById("strNinzu6_" + xIdx)) {
			return false;
		}
		$xObj = $("#strNinzu7_" + xIdx);
		if (!cfValidateIsNumeric2_jQueryObj($xObj, 3, 0) || !cfValidateMinus_ById("strNinzu7_" + xIdx)) {
			return false;
		}
		$xObj = $("#strNinzu1_" + xIdx);
		if (!cfValidateIsNumeric2_jQueryObj($xObj, 3, 0) || !cfValidateMinus_ById("strNinzu1_" + xIdx)) {
			return false;
		}
	}
	return true;
}

<%'
'************************************************************************
'*  JS関数名    : asReDisplay_MeisaiSearch
'*  機能概要    : 明細再表示処理（明細表示部）
'*  引数        : vObj : イベント発生元オブジェクト
'*  備考        : 無し
'*  更新履歴    : Rev 14.9.25 新規作成 by 藤本
'************************************************************************
%>
function asReDisplay_MeisaiSearch(vObj) {
	var KigyoList
	var CurrentKigyoCdPosition
	var AfterKigyoCd
	<%'入力値を検証する '%>
	if (!afValidateInput_MeisaiSearch()) {
		return;
	}
	if (vObj != undefined) {
		$("#strSourceId").val(vObj.id);
		switch (vObj.id) {
		case "imgPagePrev_MeisaiSearch":	<%'前ページに戻る'%>
			$("#idTenpoSelector2").val($("#idTenpoSelector2 option").eq($("#idTenpoSelector2 option:selected").index()-1).val())
			break;
		case "idTenpoSelector2":			<%'明細セレクト変更'%>
			break;
		case "imgPageNext_MeisaiSearch":	<%'次ページに進む'%>
			$("#idTenpoSelector2").val($("#idTenpoSelector2 option").eq($("#idTenpoSelector2 option:selected").index()+1).val())
			break;
		}
	}
	<%' 明細Div・コマンドボタンを非表示 '%>
	$("#divMeisai").hide();
	$("img[name=imgCmdUpdate]").hide();
	$("img[name=imgCmdDownload]").hide();
	<%' ajaxWait画像を表示 '%>
	asConsoleLog("ajaxWait画像を表示");
	afAjaxWaitShow()
	<%' パラメータ取得 '%>
	<%'apMeisaiParameterの初期化(パラメータ項目探索)は、asMeisaiSearch_CallBack内で実施。'%>
	asConsoleLog("パラメータ取得");
	var xDataMap = apMeisaiParameter.getDataMap();
	asConsoleLog("パラメータ取得完了");
	asDebugShowMap(xDataMap, "asReDisplay_MeisaiSearch");
	<%' 明細Divをクリア '%>
	asConsoleLog("明細Divをクリア");
	$("#divMeisai").html("");
	<%' Ajax実行 '%>
	asConsoleLog("Ajax実行");
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#divMeisai").load
		(  "../tef170/meisai_ajax_search.asp"
		  , xDataMap
		  , function(text, status) {asMeisaiSearch_CallBack(text, status);}
		);
}


<%'
'************************************************************************
'*  JS関数名    : asUpdate_Meisai
'*  機能概要    : 明細更新処理（明細表示部）
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.9.25 新規作成 by 藤本
'************************************************************************
%>
function asUpdate_Meisai() {
	<%' 明細Div・コマンドボタンを非表示 '%>
	$("#divMeisai").hide();
	$("img[name=imgCmdUpdate]").hide();
	$("img[name=imgCmdDownload]").hide();
	<%' ajaxWait画像を表示 '%>
	asConsoleLog("ajaxWait画像を表示");
	afAjaxWaitShow()
	<%' パラメータ取得 '%>
	asConsoleLog("パラメータ取得");
	apMeisaiParameter.addFormDefById("hidStrTenpoSelect");
	apMeisaiParameter.addFormDefById("hidStrBushoSelect");
	var xDataMap = apMeisaiParameter.getDataMap();
	asConsoleLog("パラメータ取得完了");
	asDebugShowMap(xDataMap, "asUpdate_Meisai");
	<%' 明細Divをクリア '%>
	asConsoleLog("明細Divをクリア");
	$("#divMeisai").html("");
	asConsoleLog("Ajax実行");
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#divMeisai").load
		(  "../tef170/meisai_ajax_update.asp"
		  , xDataMap
		  , function(text, status) {asUpdate_Meisai_CallBack(text, status);}
		);
}
function asUpdate_Meisai_CallBack(text, status) {
	<%' セッション切れチェック '%>
	if (!csSessionCheck_Ajax(text)) {return;}
	<%' 処理結果確認 '%>
	if (status === "success") {
		try {
			var xResult = $.parseJSON(text);
			afShowMessage(xResult.strResultMessage);
		} catch (e) {
			afShowMessage("<%= MSG_ERR001%>");
			if (window.console) {
				window.console.log(e);
			}
		}
	} else {
		<%' ajaxエラー '%>
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		<%'エラー内容を明細部に表示 '%>
		$("#divMeisai").html(text);
		$("#divMeisai").show();
		<%End If%>
		<%'F12開発者ツールのコンソールにエラー内容を出力 '%>
		if (window.console) {
			window.console.log(text);
		}
	}
	<%' 検索条件入力部非表示化・ajaxWait画面非表示化 '%>
	asToggleDivKensaku(false);
	afAjaxWaitHide();
}

// -->
</script>
<%
End Sub
%>
