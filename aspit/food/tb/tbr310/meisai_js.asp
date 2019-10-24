<!-- meisai_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Meisai() 
'*  機能概要    : 明細検索・表示画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.4 新規作成 by安田
'************************************************************************
	
	'--------------------------------------------------
	' 明細画面JS関数
	' (必要な関数を追加・削除してください)
	'--------------------------------------------------
	If apintFcMode = G_CON_FC_MODE_SEE Then
	'FCジーログイン
		'企業セレクトを使用
		Call csIncludeKigyoSelectHeader_Param("idKigyoSelector", apblnConst_DebugMode)
	End If
	
	'店舗セレクトボックスを利用
	Call csIncludeTenpoSelectHeader_Param("idTenpoSelector", apblnConst_DebugMode)
	'店舗検索レイヤーを利用
	Call csIncludeTenpoSearchHeader_Param(False, apblnConst_DebugMode)
	'従業員レイヤーを利用
	Call csIncludeJugyoinSearchHeader_Param(False, apblnConst_DebugMode, True, False)
%>

<script type="text/javascript">
<!--
<%'▼▼▼▼▼ 画面表示時に自動で実行する処理はここに記載して下さい ▼▼▼▼▼'%>

var apKensakuParameter;
var apMeisaiParameter;
var apFinishDateFrom;
var apFinishDateTo;

$(function(){
	<%'ParameterObj取得 '%>
	apKensakuParameter = cfCreateParameterObj("frmKensaku");
	apKensakuParameter.addCookieDef("intDisplayCount");
	apMeisaiParameter = cfCreateParameterObj();
	apFinishDateFrom = cfCreateDateObj("FinishDateFrom", "研修完了日(満了日)(From)", null, "<% = P_CON_MIN_YEAR%>", "<% = P_CON_MAX_YEAR%>");
	apFinishDateTo = cfCreateDateObj("FinishDateTo", "研修完了日(満了日)(To)", null, "<% = P_CON_MIN_YEAR%>", "<% = P_CON_MAX_YEAR%>");
	
	//---------------------------------------------------
	// 画像ボタン押下イベントに処理をバインド
	//---------------------------------------------------
	$("img.img_button").live("click", function(){
		
		<%'全画像ボタンをdisabled化 '%>
		$(".img_button").attr("disabled", true);
		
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
				
				<%'表示区分セット(1:完了日設定なし、2:完了日設定あり)%>
				if($("#FinishDateFrom_Y").val() != "" || $("#FinishDateTo_Y").val() != ""){
					$("#intDateHyojiKbn").val(2);
				}else{
					$("#intDateHyojiKbn").val(1);
				}
	
				<%'クッキー値保存 '%>
				apKensakuParameter.saveCookie();
				
				<%'検索実行 '%>
				asMeisaiSearch();
				break;
			
			case "imgCmdKakunin":	<%'『確認』（コマンド） '%>
				<%'一番上にスクロールさせる '%>
				$(window).scrollTop(0);
				
				<%'確認画面 '%>
				asMeisaiConfirm();
				break;
			
			case "imgCmdReturn":	<%'『戻る』（コマンド） '%>
				<%'一番上にスクロールさせる '%>
				$(window).scrollTop(0);
				
				<%'確認画面 '%>
				asReDisplay_MeisaiSearch(this);
				break;
				
			case "imgPreview":	<%'『プレビュー』（コマンド） '%>
				<%'一番上にスクロールさせる '%>
				$(window).scrollTop(0);
				
				<%'入力検索条件を検証する '%>
				if (!afValidateInput()) {
					break;
				}
				
				<%'表示区分セット(1:完了日設定なし、2:完了日設定あり)%>
				if($("#FinishDateFrom_Y").val() != "" || $("#FinishDateTo_Y").val() != ""){
					$("#intDateHyojiKbn").val(2);
				}else{
					$("#intDateHyojiKbn").val(1);
				}
				
				<%'プレビュー実行 '%>
				asPreview();
				break;
			case "imgKensyuEndTaisyoList":	<%'『研修完了処理対象者一覧を出力する』（更新後） '%>
				<%'一番上にスクロールさせる '%>
				$(window).scrollTop(0);
				<%'プレビュー実行 '%>
				asPreview_KensyuEnd();
				break;
				
			case "imgCmdExecute":	<%'『研修完了処理実行』（コマンド） '%>
				<%'一番上にスクロールさせる '%>
				$(window).scrollTop(0);
				
				<%'明細更新実行 '%>
				asUpdate_Meisai();
				break;

			case "imgReset":	<%' 『入力リセット』（ボタン） '%>
				if (confirm(MSG_COMF016)) {
					asInitialize(true);
				}
				break;
			case "imgFinishDateFrom_Calender":	<%' 『研修完了日(満了日)(From)』（カレンダー） '%>
				apFinishDateFrom.showCalendar();
				break;
			case "imgFinishDateTo_Calender":	<%' 『研修完了日(満了日)(To)』（カレンダー） '%>
				apFinishDateTo.showCalendar();
				break;
		}
		
		<%'全画像ボタンのDisabled解除 '%>
		$(".img_button").attr("disabled", false);
		
	});
	
	<%'windowのリサイズ時処理%>
	$(window).resize(function(){
		asSetScrollDivPosition();
	});
	
	<%'カレンダーの設定 '%>
	$("#FinishDateFrom_Y, #FinishDateFrom_M, #FinishDateFrom_D").change(apFinishDateFrom.setWeekName);
	$("#FinishDateTo_Y, #FinishDateTo_M, #FinishDateTo_D").change(apFinishDateTo.setWeekName);
	
	<%'従業員CD変更時処理%>
	$("#txtJyugyoin").change(function(){asEmployeeChange()});
	
	<%'表示初期化処理 '%>
	asInitialize(false);
})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲'%>

<%'
'************************************************************************
'*  JS関数名    : asSetScrollDivPosition
'*  機能概要    : スクロール処理(スクロール部分の高さを求める)
'*  引数        :
'*  備考        : 
'*  更新履歴    : Rev 14.9.4 新規作成 by安田
'************************************************************************
%>
function asSetScrollDivPosition() {
	var xheight = $(".divHeader").height() + $("#frmKensaku").height() + $("#divPageButtons").height() + $("#idFixedMeisaiHedder").height()
  $("#idMeisaiScroll").css("height",$(window).height() - xheight - 30 + "px");
}
<%'
'************************************************************************
'*  JS関数名    : asInitialize
'*  機能概要    : 表示初期化処理
'*  引数        : vResetFlg : リセットフラグ
'*  備考        : 
'*  更新履歴    : Rev 14.9.4 新規作成 by安田
'************************************************************************
%>
function asInitialize(vResetFlg) {
	if (vResetFlg) {
		<%'フォームコンポーネントの初期化(セレクト共通部品も初期化) '%>
		frmKensaku.reset();
		
		<%'従業員名ラベルの非表示%>
		asEmployeeChange();
		
		<%'研修完了日の曜日非表示%>
		$("#FinishDateFrom_W").text("");
		$("#FinishDateTo_W").text("");
	}
	<%'クッキー値の適用 '%>
	$("#intDisplayCount").val(csLoadCookie("intDisplayCount", <% = apintDisplayCount %>));
	<%'表示制御 '%>
	asjToggleSearchLayer(true);
	
	if (!vResetFlg) {
		<%'コマンドボタンの表示制御 '%>
		$("img[name=imgCmdSearch]").show();
		$("img[name=imgPreview]").show();
		$("img[name=imgPdfBase]").show();
		$("img[name=imgKensyuEndTaisyoList]").hide();

		<%'コマンド部の横幅調整 '%>
		csSetCommandWidth();
	}
}

<%'
'************************************************************************
'*  JS関数名    : asEmployeeBlur
'*  機能概要    : 従業員CD変更時の処理
'*  引数        : 
'*  備考        : 
'*  更新履歴    : Rev 14.9.4 新規作成 by安田
'************************************************************************
%>
function asEmployeeChange(){

	//従業員名削除
	$("#idJyugyoinName").text("");
}

<%
'************************************************************************
'*  JS関数名    : afValidateInput
'*  機能概要    : 入力検索条件を検証する
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 14.9.4 新規作成 by安田
'************************************************************************
%>
function afValidateInput(){
	<%'店舗セレクト%>
	//必須チェック
	if ($("#idTenpoSelector").val() == null) {
		alert('店舗名を選択してください');
		$("#idTenpoSelector").focus();
		return false;
	} 
	
	<%'従業員%>
	//桁数チェック
	$xObj = $("#txtJyugyoin");
	cfValidateSQL_jQueryObj($xObj);
	if (!cfValidateHankakuLength_jQueryObj($xObj, 8)) {
	//	$("#txtEmployeeKensaku").focus();
		return false;
	}
	
	//コードチェック(数字のみ許可)
	if (!cfValidateIsCode_ById("txtJyugyoin",0)) {
	//	$("#txtJyugyoin").focus();
		return false;
	}
	
	<%'更新日付：日付妥当性チェック・大小比較チェック '%>
	var $xFromY = $("#FinishDateFrom_Y");
	var $xFromM = $("#FinishDateFrom_M");
	var $xFromD = $("#FinishDateFrom_D");
	var $xToY = $("#FinishDateTo_Y");
	var $xToM = $("#FinishDateTo_M");
	var $xToD = $("#FinishDateTo_D");
	
	if ($xFromY.val() != "" || $xFromM.val() || "" && $xFromD.val() != "") {
		if (!cfValidateIsDate_jQueryObj($xFromY, $xFromM, $xFromD)) {
			return false;
		}
	}
	if ($xToY.val() != "" || $xToM.val() != "" || $xToD.val() != "") {
		if (!cfValidateIsDate_jQueryObj($xToY, $xToM, $xToD)) {
			return false;
		}
		if ($xFromY.val() != "" && $xFromM.val() != "" && $xFromD.val() != "") {
			if (!cfValidateDateCompare_jQueryObj($xFromY,$xFromM,$xFromD,$xToY,$xToM,$xToD)) {
				return false;
			}
		}
	}
	<%'研修完了日(満了日)%>
	return true;
}

<%'
'************************************************************************
'*  JS関数名    : asChangeKensakuDisplay
'*  機能概要    : 検索条件入力部の表示切替
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.9.4 新規作成 by安田
'************************************************************************
%>
function asChangeKensakuDisplay() {
	asjToggleSearchLayer($("#divKensaku").css("display") !== "block");
}
<%'
'************************************************************************
'*  JS関数名    : asjToggleSearchLayer
'*  機能概要    : 検索条件入力部の表示設定
'*  引数        : vFlg：true:表示する、false:非表示にする
'*  備考        : 無し
'*  更新履歴    : Rev 14.9.4 新規作成 by安田
'************************************************************************
%>
function asjToggleSearchLayer(vFlg) {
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
'*  更新履歴    : Rev 14.9.4 新規作成 by安田
'************************************************************************
%>
function asMeisaiSearch() {
	<%' 明細Div・コマンドボタンを非表示 '%>
	$("#divMeisai").hide();
	$("img[name=imgCmdSearch]").hide();
	$("img[name=imgPreview]").hide();
	$("img[name=imgPdfBase]").hide();
	$("img[name=imgCmdExecute]").hide();
	$("img[name=imgCmdReturn]").hide();
	$("img[name=imgCmdKakunin]").hide();
	$("img[name=imgKensyuEndTaisyoList]").hide();
	
	<%' ajaxWait画像を表示 '%>
	afAjaxWaitShow()
	$("#idTenpoSelect_Num").val($("#idTenpoSelector option:selected").length - 1)
	$("#idTenpoSelect_Name").val($("#idTenpoSelector option:selected").eq(0).text())
	<%'パラメータ取得 '%>
	var xDataMap = apKensakuParameter.getDataMap();
	asDebugShowMap(xDataMap, "asMeisaiSearch")
	<%' 明細Divをクリア '%>
	$("#divMeisai").html("");
	<%' Ajax実行 '%>
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#divMeisai").load
		(  "../tbr310/meisai_ajax_search.asp"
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
			$("img[name=imgCmdSearch]").show();
			$("img[name=imgPreview]").show();
			$("img[name=imgPdfBase]").show();
			$("img[name=imgCmdKakunin]").show();
			
			<%'ダミーのワーク作成日時保持項目にセット%>
			$("#strWorkCreateDate_Dummy").val($("#strWorkCreateDate").val())
			
			<%'明細ParameterObjの初期化 '%>
			asConsoleLog("明細ParameterObjの初期化");
			apMeisaiParameter.initialize();
			apMeisaiParameter.addFormDefById("strLogName");
			apMeisaiParameter.addFormDefById("hididKigyoSelector");
			apMeisaiParameter.addFormDefById("hididTenpoSelector");
			apMeisaiParameter.addFormDefById("idTenpoSelect_Name");
			apMeisaiParameter.addFormDefById("idTenpoSelect_Num");
			apMeisaiParameter.addFormDefById("hidJugyoinCD");
			apMeisaiParameter.addFormDefById("hidFinishDateFrom");
			apMeisaiParameter.addFormDefById("hidFinishDateTo");
			apMeisaiParameter.addFormDefById("intDateHyojiKbn");
			apMeisaiParameter.addFormDefById("intDisplayCount");
			apMeisaiParameter.addFormDefById("strWorkCreateDate");
		//	apMeisaiParameter.addFormDefById("hidCurrentPage");
			apMeisaiParameter.addFormDefById("lngRecordCnt");
			apMeisaiParameter.addFormDefById("strSourceId");
			var xlngRecordCnt = $("#lngRecordCnt").val() - 0;
			for (var xIdx = 0; xIdx < xlngRecordCnt ; xIdx++) {
				apMeisaiParameter.addFormDefById("blnKensyuEndFlg_" + xIdx);
				apMeisaiParameter.addFormDefById("lngJugyoinCD_" + xIdx);
				apMeisaiParameter.addFormDefById("strKensyuEndSetting_" + xIdx);
			}
			apMeisaiParameter.addFormDefById("idLinkGatudo_Year");
			apMeisaiParameter.addFormDefById("idLinkGatudo_Month");
			apMeisaiParameter.addFormDefById("idSelect_Common_Mode");
			asConsoleLog("明細ParameterObjの初期化完了");
			
			break;
		case <% = G_CON_RESULT_CODE_NO_DATA %>:
			<%' データ無し '%>
			
			<%'コマンドボタンを表示 '%>
			$("img[name=imgCmdSearch]").show();
			$("img[name=imgPreview]").show();
			$("img[name=imgPdfBase]").show();
			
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
	asjToggleSearchLayer(false);
	asSetScrollDivPosition();
	afAjaxWaitHide();
}

<%'
'************************************************************************
'*  JS関数名    : asMeisaiConfirm
'*  機能概要    : 確認画面(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.9.4 新規作成 by安田
'************************************************************************
%>
function asMeisaiConfirm() {
	<%' 明細Div・コマンドボタンを非表示 '%>
	$("#divMeisai").hide();
	$("img[name=imgCmdExecute]").hide();
	$("img[name=imgCmdKakunin]").hide();
	<%' ajaxWait画像を表示 '%>
	afAjaxWaitShow()
	<%'パラメータ取得 '%>
	var xDataMap = apMeisaiParameter.getDataMap();
	xDataMap["intDisplayCount"] = $("#intMeisaiDisplayCount").val();
	xDataMap["intCurrentPage"]  = $("#hidCurrentPage").val();
	xDataMap["idLinkGatudo_Year"] = $("#idLinkGatudo_Year").val();
	xDataMap["idLinkGatudo_Month"]  = $("#idLinkGatudo_Month").val();
	
	xDataMap["idKigyoSelector"] = xDataMap["hididKigyoSelector"];
	xDataMap["idTenpoSelector"] = xDataMap["hididTenpoSelector"];
	xDataMap["txtJyugyoin"] = xDataMap["hidJugyoinCD"];
	xDataMap["FinishDateFrom"]  = xDataMap["hidFinishDateFrom"];
	xDataMap["FinishDateTo"]    = xDataMap["hidFinishDateTo"];
	asDebugShowMap(xDataMap, "asMeisaiConfirm")
	<%' 明細Divをクリア '%>
	$("#divMeisai").html("");
	<%' Ajax実行 '%>
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#divMeisai").load
		(  "../tbr310/meisai_ajax_confirm.asp"
		  , xDataMap
		  , function(text, status) {asMeisaiConfirm_CallBack(text, status);}
		);
}
function asMeisaiConfirm_CallBack(text, status) {
	<%' セッション切れチェック '%>
	if (!csSessionCheck_Ajax(text)) {return;}
	<%' 処理結果確認 '%>
	if (status === "success") {
		switch ($("#hidMeisaiConfirmResult").val() - 0) {
		case <% = G_CON_RESULT_CODE_SUCCESSFUL %>:
			<%'明細Div・コマンドボタンを表示 '%>
			$("#divMeisai").show();
			$("#imgCmdReturn").show();
			$("img[name=imgCmdExecute]").show();
			
			<%'明細ParameterObjの初期化 '%>
			asConsoleLog("明細ParameterObjの初期化");
			apMeisaiParameter.initialize();
			apMeisaiParameter.addFormDefById("strLogName");
			apMeisaiParameter.addFormDefById("hididKigyoSelector");
			apMeisaiParameter.addFormDefById("hididTenpoSelector");
			apMeisaiParameter.addFormDefById("idTenpoSelect_Name");
			apMeisaiParameter.addFormDefById("idTenpoSelect_Num");
			apMeisaiParameter.addFormDefById("hidJugyoinCD");
			apMeisaiParameter.addFormDefById("hidFinishDateFrom");
			apMeisaiParameter.addFormDefById("hidFinishDateTo");
			apMeisaiParameter.addFormDefById("intDateHyojiKbn");
			apMeisaiParameter.addFormDefById("intDisplayCount");
			apMeisaiParameter.addFormDefById("strWorkCreateDate");
			apMeisaiParameter.addFormDefById("hidCurrentPage");
			apMeisaiParameter.addFormDefById("idLinkGatudo_Year");
			apMeisaiParameter.addFormDefById("idLinkGatudo_Month");
			apMeisaiParameter.addFormDefById("idSelect_Common_Mode");
			
			asConsoleLog("明細ParameterObjの初期化完了");
			break;
		case <% = G_CON_RESULT_CODE_NO_DATA %>:
			<%' データ無し '%>
			$("#imgCmdReturn").show();
			afShowMessage("<%= MSG_UPDATE_NONE %>");
			
			<%'明細ParameterObjの初期化 '%>
			asConsoleLog("明細ParameterObjの初期化");
			apMeisaiParameter.initialize();
			apMeisaiParameter.addFormDefById("strLogName");
			apMeisaiParameter.addFormDefById("hididKigyoSelector");
			apMeisaiParameter.addFormDefById("hididTenpoSelector");
			apMeisaiParameter.addFormDefById("idTenpoSelect_Name");
			apMeisaiParameter.addFormDefById("idTenpoSelect_Num");
			apMeisaiParameter.addFormDefById("hidJugyoinCD");
			apMeisaiParameter.addFormDefById("hidFinishDateFrom");
			apMeisaiParameter.addFormDefById("hidFinishDateTo");
			apMeisaiParameter.addFormDefById("intDateHyojiKbn");
			apMeisaiParameter.addFormDefById("intDisplayCount");
			apMeisaiParameter.addFormDefById("strWorkCreateDate");
			apMeisaiParameter.addFormDefById("hidCurrentPage");
			apMeisaiParameter.addFormDefById("idLinkGatudo_Year");
			apMeisaiParameter.addFormDefById("idLinkGatudo_Month");
			apMeisaiParameter.addFormDefById("idSelect_Common_Mode");

			asConsoleLog("明細ParameterObjの初期化完了");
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
	asjToggleSearchLayer(false);
	afAjaxWaitHide();
}

<%'
'************************************************************************
'*  JS関数名    : asReDisplay_MeisaiSearch
'*  機能概要    : 明細再表示処理（明細表示部）
'*  引数        : vObj : イベント発生元オブジェクト
'*  備考        : 無し
'*  更新履歴    : Rev 14.9.4 新規作成 by安田
'************************************************************************
%>
function asReDisplay_MeisaiSearch(vObj) {

	if (vObj != undefined) {
		$("#strSourceId").val(vObj.id);
		switch (vObj.id) {
		case "imgPagePrev2_MeisaiSearch":	<%'先頭ページに戻る'%>
			$("#hidCurrentPage").val(1);
			break;
		case "imgPagePrev_MeisaiSearch":	<%'前ページに戻る'%>
			$("#hidCurrentPage").val($("#intCurrentPage").val() - 1);
			break;
		case "intCurrentPage":				<%'指定ページへ移動'%>
			$("#hidCurrentPage").val($("#intCurrentPage").val());
			break;
		case "imgPageNext_MeisaiSearch":	<%'次ページに進む'%>
			$("#hidCurrentPage").val($("#intCurrentPage").val() - 0 + 1);
			break;
		case "imgPageNext2_MeisaiSearch":	<%'最終ページに進む'%>
			$("#hidCurrentPage").val($("#hidMaxPage").val());
			break;
		case "intMeisaiDisplayCount":		<%'表示件数変更'%>
			$("#hidCurrentPage").val(1);
		case "imgCmdReturn":		<%'戻るボタン押下'%>
			$("#hidCurrentPage").val();
			break;
		}
	}
	<%' 明細Div・コマンドボタンを非表示 '%>
	$("#divMeisai").hide();
	$("img[name=imgCmdExecute]").hide();
	$("img[name=imgCmdReturn]").hide();

	<%' ajaxWait画像を表示 '%>
	asConsoleLog("ajaxWait画像を表示");
	afAjaxWaitShow()
	<%' パラメータ取得 '%>
	<%'apMeisaiParameterの初期化(パラメータ項目探索)は、asMeisaiSearch_CallBack内で実施。'%>
	asConsoleLog("パラメータ取得");
	var xDataMap = apMeisaiParameter.getDataMap();
	xDataMap["intDisplayCount"] = $("#intMeisaiDisplayCount").val();
	xDataMap["intCurrentPage"] = $("#hidCurrentPage").val();
	xDataMap["strSourceId"] = $("#strSourceId").val();
	xDataMap["idLinkGatudo_Year"] = $("#idLinkGatudo_Year").val();
	xDataMap["idLinkGatudo_Month"]  = $("#idLinkGatudo_Month").val();
	
	xDataMap["idKigyoSelector"] = xDataMap["hididKigyoSelector"];
	xDataMap["idTenpoSelector"] = xDataMap["hididTenpoSelector"];
	xDataMap["txtJyugyoin"] = xDataMap["hidJugyoinCD"];
	xDataMap["FinishDateFrom"]  = xDataMap["hidFinishDateFrom"];
	xDataMap["FinishDateTo"]    = xDataMap["hidFinishDateTo"];
	asConsoleLog("パラメータ取得完了");
	asDebugShowMap(xDataMap, "asReDisplay_MeisaiSearch");
	<%' 明細Divをクリア '%>
	asConsoleLog("明細Divをクリア");
	$("#divMeisai").html("");
	<%' Ajax実行 '%>
	asConsoleLog("Ajax実行");
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#divMeisai").load
		(  "../tbr310/meisai_ajax_search.asp"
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
'*  更新履歴    : Rev 14.9.4 新規作成 by安田
'************************************************************************
%>
function asUpdate_Meisai() {
	<%' 明細Div・コマンドボタンを非表示 '%>
	$("#divMeisai").hide();
	$("img[name=imgCmdExecute]").hide();
	$("img[name=imgCmdReturn]").hide();

	<%' ajaxWait画像を表示 '%>
	asConsoleLog("ajaxWait画像を表示");
	afAjaxWaitShow()
	<%' パラメータ取得 '%>
	asConsoleLog("パラメータ取得");
	var xDataMap = apMeisaiParameter.getDataMap();

	xDataMap["idKigyoSelector"] = xDataMap["hididKigyoSelector"];
	xDataMap["idTenpoSelector"] = xDataMap["hididTenpoSelector"];
	xDataMap["txtJyugyoin"] = xDataMap["hidJugyoinCD"];
	xDataMap["FinishDateFrom"]  = xDataMap["hidFinishDateFrom"];
	xDataMap["FinishDateTo"]    = xDataMap["hidFinishDateTo"];
	
	asConsoleLog("パラメータ取得完了");
	asDebugShowMap(xDataMap, "asUpdate_Meisai");
	<%' 明細Divをクリア '%>
	asConsoleLog("明細Divをクリア");
	$("#divMeisai").html("");
	asConsoleLog("Ajax実行");
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#divMeisai").load
		(  "../tbr310/meisai_ajax_update.asp"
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
			
			if(xResult.intResultCode == <% = G_CON_RESULT_CODE_SUCCESSFUL%> ){
				$("img[name=imgCmdSearch]").show();
				$("img[name=imgPreview]").show();
				$("img[name=imgKensyuEndTaisyoList]").show();
				
				apMeisaiParameter.initialize();
				apMeisaiParameter.addFormDefById("strLogName");
				apMeisaiParameter.addFormDefById("idKigyoSelector");
				apMeisaiParameter.addFormDefById("idTenpoSelector");
				apMeisaiParameter.addFormDefById("idTenpoSelect_Name");
				apMeisaiParameter.addFormDefById("idTenpoSelect_Num");
				apMeisaiParameter.addFormDefById("txtJyugyoin");
				apMeisaiParameter.addFormDefById("FinishDateFrom_Y");
				apMeisaiParameter.addFormDefById("FinishDateFrom_M");
				apMeisaiParameter.addFormDefById("FinishDateFrom_D");
				apMeisaiParameter.addFormDefById("FinishDateTo_Y");
				apMeisaiParameter.addFormDefById("FinishDateTo_M");
				apMeisaiParameter.addFormDefById("FinishDateTo_D");
				apMeisaiParameter.addFormDefById("intDateHyojiKbn");
				apMeisaiParameter.addFormDefById("strWorkCreateDate_Dummy");  //研修完了処理対象者一覧を表示に使用
			}
			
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
		
		<%End If%>
		<%'F12開発者ツールのコンソールにエラー内容を出力 '%>
		if (window.console) {
			window.console.log(text);
		}
	}
	<%' 検索条件入力部非表示化・ajaxWait画面非表示化 '%>
	asjToggleSearchLayer(false);
	afAjaxWaitHide();
}

<%'
'************************************************************************
'*  JS関数名    : asPreview
'*  機能概要    : プレビュー前処理(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.9.4 新規作成 by安田
'************************************************************************
%>
function asPreview() {
	<%' 帳票Divをクリア・非表示 '%>
	$("#divReport").html("");
	$("#divReport").hide();
	$("#divMeisai").html("");
	$("#divMeisai").hide();
	$("img[name=imgCmdSearch]").hide();
	$("img[name=imgPreview]").hide();
	$("img[name=imgPdfBase]").hide();
	$("img[name=imgCmdExecute]").hide();
	$("img[name=imgCmdReturn]").hide();
	$("img[name=imgCmdKakunin]").hide();
	$("img[name=imgKensyuEndTaisyoList]").hide();;

	<%' ajaxWait画像を表示 '%>
	afAjaxWaitShow()
	<%' Ajax実行 '%>
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	<%'パラメータ取得 '%>
	var xDataMap = apKensakuParameter.getDataMap();
	xDataMap["strPdfType"] = "tbr310";
	asDebugShowMap(xDataMap, "asPreview")
	$("#divReport").load
		(  "../tbr310/preview_ajax.asp"
		  , xDataMap
		  , function(text, status) {asPreview_CallBack(text, status);}
		);
}

<%'
'************************************************************************
'*  JS関数名    : asPreview_KensyuEnd
'*  機能概要    : 研修完了処理対象者プレビュー前処理(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.9.4 新規作成 by安田
'************************************************************************
%>
function asPreview_KensyuEnd() {
	<%' 帳票Divをクリア・非表示 '%>
	$("#divReport").html("");
	$("#divReport").hide();
	<%' ajaxWait画像を表示 '%>
	afAjaxWaitShow()
	<%' Ajax実行 '%>
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	<%'パラメータ取得 '%>
	var xDataMap = apMeisaiParameter.getDataMap();
	
	xDataMap["strPdfType"] = "tbr310";
	xDataMap["strSourceId"] = "Preview_KensyuEnd";
	asDebugShowMap(xDataMap, "asPreview_KensyuEnd")
	$("#divReport").load
		(  "../tbr310/preview_ajax.asp"
		  , xDataMap
		  , function(text, status) {asPreview_CallBack(text, status);}
		);
}
<%
'************************************************************************
'*  JS関数名    : asPreview_CallBack
'*  機能概要    : 帳票出力後処理(コールバック)
'*  引数        : text:応答テキスト
'*              : status:結果ステータス
'*  備考        : 無し
'*  更新履歴    : Rev 14.9.4 新規作成 by安田
'************************************************************************
%>
function asPreview_CallBack(text, status) {
	<%' セッション切れチェック '%>
	if (!csSessionCheck_Ajax(text)) {return;}
	<%' 処理結果確認 '%>
	if (status === "success") {
		try {
			var xResult = $.parseJSON(text);
			if (xResult.strMessage === "") {

				<%' 帳票表示 '%>
				var xUrl = "";
				xUrl = xUrl + "../tbr310/pop_pdf.asp";
				xUrl = xUrl + "?hidPdfFileName=" + xResult.strPdfName;
				xUrl = xUrl + "&hidPdfType=" + xResult.strPdfType;
				var xOption = ""
				xOption = xOption + "width=900,height=600,left=50,top=50";
				xOption = xOption + ",menubar=no,toolbar=no,location=no,status=no,resizable=yes,scrollbars=no";
				window.open(xUrl, "", xOption)
			} else {
				<%' エラーメッセージ表示 '%>
				afShowMessage(xResult.strMessage);
				asjToggleSearchLayer(false);
			}
			
			<%'明細Div・コマンドボタンを表示 '%>
			$("img[name=imgCmdSearch]").show();
			$("img[name=imgPreview]").show();
			$("img[name=imgPdfBase]").show();
		} catch (e) {
			afShowMessage("<%= MSG_ERR001%>");
			asjToggleSearchLayer(false);
			if (window.console) {
				window.console.log(e);
			}
		}
	} else {
		<%' ajaxエラー '%>
		afShowMessage("<%= MSG_ERR001%>");
		asjToggleSearchLayer(false);
		<%If apblnConst_DebugMode Then%>
		<%'エラー内容をメッセージ部に表示 '%>
		$("#divReport").html(text);
		$("#divReport").show();
		<%End If%>
		<%'F12開発者ツールのコンソールにエラー内容を出力 '%>
		if (window.console) {
			window.console.log(text);
		}
	}
	<%' ajaxWait画面非表示化 '%>
	afAjaxWaitHide();
}


<%
'************************************************************************
'*  JS関数名    : asOutputPDF_ToTBR02
'*  機能概要    : 氏名押下時遷移帳票出力処理
'*  引数        : 
'*  備考        : 無し
'*  更新履歴    : Rev 14.9.4 新規作成 by安田
'************************************************************************
%>
//氏名リンク押下時処理
function asOutputPDF_ToTBR02(vShainCode){

	var dataMap = {
		 strSessionId           : ""
		,strCreateDate          : ""
		,intSearchJyoken        : 1
		,strKikanFrom           : $("#idLinkGatudo_Year").val() + "/" + $("#idLinkGatudo_Month").val()	//月度の場合[yyyy/mm]
		,strKikanTo             : ''  //月度の場合['']
		,strKigyo               : $("#idKigyoSelector").val()	//企業CD
		,strTenpo               : 0
		,strBusho               : 0
		,intKanriKbnType        : 0
		,strKanriKbn            : 0
		,strKanriKbn1           : 0
		,strKanriKbn2           : 0
		,strKanriKbn3           : 0
		,intHyojiShozoku        : 0
		,intOutTaniBusho        : 0
		,intOutTaniKanriKbn     : 0
		,intShowShainKbn        : 9
		,intDakokuSaiHyoji      : 0
		,intDakokuNashiHyoji    : 0
		,strJyugyoin            : vShainCode	//社員CD
		,strHeitenKitenDay      : $("#idSelect_Common_KitenDay").val()	//閉店起点日
		,intLinkMotoPROCID      : "TBR310"
	}

	//ﾎﾞﾀﾝの制御
	<%' 明細Div・コマンドボタンを非表示 '%>
	$("img[name=imgCmdExecute]").hide();
	$("img[name=imgCmdReturn]").hide();
	<%'検索データなしメッセージ%>
	$("#spanLinkDataNone_Message").hide();
	
	<%' ajaxWait画像を表示 '%>
	afAjaxWaitShow()

	$("#divReport").html("");
	$("#divReport").hide("");
	//Ajax処理実行  timeoutの設定は3分
	$.ajaxSetup({timeout:180000, type:"GET"});
	
	//Ajax処理実行
	$("#divReport").load
		(	"../tbr020/report_pdfAjax.asp"
			, dataMap
			,function(text, status) {asjOutputPdftbr310_CallBack(text, status);}
		);
	}

<%
'************************************************************************
'*  JS関数名    : asjOutputPdftbr310_CallBack
'*  機能概要    : 氏名押下時帳票出力後処理(コールバック)
'*  引数        : text:応答テキスト
'*              : status:結果ステータス
'*  備考        : 無し
'*  更新履歴    : Rev 14.9.4 新規作成 by安田
'************************************************************************
%>
function asjOutputPdftbr310_CallBack(text, status) {

	<%' セッション切れチェック '%>
	if (!csSessionCheck_Ajax(text)) {return;}

	<%' ajaxWait画像を非表示 '%>
	afAjaxWaitHide()
	
	if (status == "success") {
		switch (text) {
		case "<% = G_CON_RESULT_CODE_NG%>":	
			<%' ｴﾗｰ '%>
			$("#divMeisai").html("");
			afShowMessage("<%= MSG_ERR001 %>");
			break;
		case "<% = G_CON_RESULT_CODE_NO_DATA%>":
			<%' データ無し '%>
			$("#spanLinkDataNone_Message").show();
			$("#spanLinkDataNone_Message").text("<% = MSG_LINKDATE_NONE %>")
			
			<%' 明細Div・コマンドボタンを非表示 '%>
			$("img[name=imgCmdSearch]").show();
			$("img[name=imgPreview]").show();
			break;
		default:	
			<%'正常終了%>
			break;
		}
	} else {
		<%' ajaxエラー '%>
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		<%'エラー内容を明細部に表示 '%>
		$("#divMeisai").html(text);
		
		<%End If%>
		<%'F12開発者ツールのコンソールにエラー内容を出力 '%>
		if (window.console) {
			window.console.log(text);
		}
	}
}

// -->
</script>
<%
End Sub
%>
