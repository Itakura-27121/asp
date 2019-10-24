<!-- meisai_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Meisai() 
'*  機能概要    : 明細検索・表示画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.19 業態・店舗ごとの設定機能、設定項目追加（勤怠シフト改善三次） by 安田
'************************************************************************
	
	'--------------------------------------------------
	' 明細画面JS関数
	' (必要な関数を追加・削除してください)
	'--------------------------------------------------	
	'店舗セレクトボックスを利用
	Call csIncludeTenpoSelectHeader_Param("idTenpoSelector", apblnConst_DebugMode)
	'店舗検索レイヤーを利用
	Call csIncludeTenpoSearchHeader_Param(False, apblnConst_DebugMode)
	'業態セレクトボックスを利用
	Call csIncludeGyotaiSelectHeader_Param("idGyotaiSelector", apblnConst_DebugMode)
%>

<script type="text/javascript">
<!--
<%'▼▼▼▼▼ 画面表示時に自動で実行する処理はここに記載して下さい ▼▼▼▼▼'%>

var apKensakuParameter;
var apMeisaiParameter;

$(function(){
	<%'ParameterObj取得 '%>
	apKensakuParameter = cfCreateParameterObj("frmKensaku");
	apKensakuParameter.addCookieDef("intDisplayCount");
	apKensakuParameter.addCookieDef("intPatternNameMethod");
	apMeisaiParameter = cfCreateParameterObj();
	
	//---------------------------------------------------
	// 画像ボタン押下イベントに処理をバインド
	//---------------------------------------------------
	$("img.img_button").live("click", function(){
		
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
				<%'クッキー値保存 '%>
				apKensakuParameter.saveCookie();
				
				<%'検索実行 '%>
				asMeisaiSearch();
				break;
			
			case "imgCmdNew":	<%'『新規登録』（コマンド） '%>
				<%'一番上にスクロールさせる '%>
				$(window).scrollTop(0);
				
				<%'レイヤー '%>
				asOpenPopupInsertLayer();
				break;

			case "imgReset":	<%' 『入力リセット』（ボタン） '%>
				if (confirm(MSG_COMF016)) {
					asInitialize(true);
				}
				break;
		}
		
		<%'全画像ボタンのDisabled解除 '%>
		$(".img_button").prop("disabled", false);
		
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
'*  更新履歴    : Rev 14.9.19 業態・店舗ごとの設定機能、設定項目追加（勤怠シフト改善三次） by 安田
'************************************************************************
%>
function asInitialize(vResetFlg) {
	if (vResetFlg) {
		<%'フォームコンポーネントの初期化(セレクト共通部品も初期化) '%>
		frmKensaku.reset();
	}
	<%'クッキー値の適用 '%>
	$("#intDisplayCount").val(csLoadCookie("intDisplayCount", <% = apintDisplayCount %>));
	$("#intPatternNameMethod_" + csLoadCookie("intPatternNameMethod", <% = apintPatternNameMethod %>)).attr("checked","checked");
	
	<%'表示制御 '%>
	asjToggleSearchLayer(true);
	
	if (!vResetFlg) {
		<%'コマンドボタンの表示制御 '%>
		$("img[name=imgCmdSearch]").show();
		$("img[name=imgCmdNew]").show();
		
		<%'コマンド部の横幅調整 '%>
		csSetCommandWidth();
	}
}

<%
'************************************************************************
'*  JS関数名    : afValidateInput
'*  機能概要    : 入力検索条件を検証する
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 14.9.19 業態・店舗ごとの設定機能、設定項目追加（勤怠シフト改善三次） by 安田
'************************************************************************
%>
function afValidateInput(){
	<%'設定単位%>
	if(!($("#blnAllTenpoCommon:checked").val()==1 || $("#blnGyoutaiCommon:checked").val() == 1 || $("#blnTenpoOnly:checked").val() == 1)){
		alert("<% = MSG_ERRCHECKBOX%>");
		$("#blnAllTenpoCommon").focus();
		return false;
	}
	
	
	<%'店舗セレクト%>
	//必須チェック
	if ($("#idTenpoSelector").val() == null) {
		alert("<% = Replace(MSG_ERR004, "{0}", "店舗")%>");
		$("#idTenpoSelector").focus();
		return false;
	} 
	
	<%'パターン名称%>
	//名称：禁則チェック・全角文字数チェック(30)
	$xObj = $("#strPatternName");
	cfValidateSQL_jQueryObj($xObj);
	if (!cfValidateZenkakuLength_jQueryObj($xObj, 30)) {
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
'*  更新履歴    : Rev 14.9.19 業態・店舗ごとの設定機能、設定項目追加（勤怠シフト改善三次） by 安田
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
'*  更新履歴    : Rev 14.9.19 業態・店舗ごとの設定機能、設定項目追加（勤怠シフト改善三次） by 安田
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
'*  更新履歴    : Rev 14.9.19 業態・店舗ごとの設定機能、設定項目追加（勤怠シフト改善三次） by 安田
'************************************************************************
%>
function asMeisaiSearch() {
	<%' 明細Div・コマンドボタンを非表示 '%>
	$("#divMeisai").hide();
	
	<%' ajaxWait画像を表示 '%>
	afAjaxWaitShow()
	
	$("#idTenpoSelect_Num").val($("#idTenpoSelector option:selected").length - 1)
	$("#idTenpoSelect_Name").val($("#idTenpoSelector option:selected").eq(0).text())
	$("#idGyotaiSelect_Name").val($("#idGyotaiSelector option:selected").eq(0).text())
	<%'パラメータ取得 '%>
	var xDataMap = apKensakuParameter.getDataMap();
	asDebugShowMap(xDataMap, "asMeisaiSearch")
	<%' 明細Divをクリア '%>
	$("#divMeisai").html("");
	<%' Ajax実行 '%>
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#divMeisai").load
		(  "../tmff10/meisai_ajax_search.asp"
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

			<%'ダミーのワーク作成日時保持項目にセット%>
			$("#strWorkCreateDate_Dummy").val($("#strWorkCreateDate").val())
			
			<%'明細ParameterObjの初期化 '%>
			asConsoleLog("明細ParameterObjの初期化");
			apMeisaiParameter.initialize();
			apMeisaiParameter.addFormDefById("strLogName");
			apMeisaiParameter.addFormDefById("hidintDisplayCount");
			apMeisaiParameter.addFormDefById("hidblnAllTenpoCommon");
			apMeisaiParameter.addFormDefById("hidblnGyoutaiCommon");
			apMeisaiParameter.addFormDefById("hidblnTenpoOnly");
			apMeisaiParameter.addFormDefById("hididGyotaiSelector");
			apMeisaiParameter.addFormDefById("hididTenpoSelector");
			apMeisaiParameter.addFormDefById("hidstrPatternName");
			apMeisaiParameter.addFormDefById("hidintPatternNameMethod");
			apMeisaiParameter.addFormDefById("hidintHyojiSeigyoMethod");
			apMeisaiParameter.addFormDefById("lngRecordCnt");
			apMeisaiParameter.addFormDefById("hidMaxPage");
			apMeisaiParameter.addFormDefById("strSourceId");
			apMeisaiParameter.addFormDefById("idTenpoSelect_Name");
			apMeisaiParameter.addFormDefById("idTenpoSelect_Num");
			apMeisaiParameter.addFormDefById("idGyotaiSelect_Name");
			apMeisaiParameter.addFormDefById("idSelect_Common_Mode");
			apMeisaiParameter.addFormDefById("idSelect_Common_LogonKigyoCd");
			apMeisaiParameter.addFormDefById("idSelect_Common_LogonUserId");
			apMeisaiParameter.addFormDefById("idSelect_Common_TenpoKubun");
			apMeisaiParameter.addFormDefById("idSelect_Common_KitenDay");
			
			asConsoleLog("明細ParameterObjの初期化完了");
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
	asjToggleSearchLayer(false);
	afAjaxWaitHide();
}

<%'
'************************************************************************
'*  JS関数名    : asReDisplay_MeisaiSearch
'*  機能概要    : 明細再表示処理（明細表示部）
'*  引数        : vObj : イベント発生元オブジェクト
'*  備考        : 無し
'*  更新履歴    : Rev 14.9.19 業態・店舗ごとの設定機能、設定項目追加（勤怠シフト改善三次） by 安田
'************************************************************************
%>
function asReDisplay_MeisaiSearch(vObj) {

	if (vObj != undefined) {
		$("#strSourceId").val(vObj.id);
		switch (vObj.id) {
		case "imgPagePrev2_MeisaiSearch":	<%'先頭ページに戻る'%>
			$("#hidCurrentPage").val(1);
			$("#hidPageHoukou").val(1);
			$("#hidRcdNumber").val(($("#intMeisaiDisplayCount").val() - 0) * (-1));
			break;
		case "imgPagePrev_MeisaiSearch":	<%'前ページに戻る'%>
			$("#hidCurrentPage").val($("#intCurrentPage").val() - 1);
			$("#hidPageHoukou").val(2);
			break;
		case "intCurrentPage":				<%'指定ページへ移動'%>
			$("#hidCurrentPage").val($("#intCurrentPage").val());
			$("#hidPageHoukou").val(1);
			$("#hidRcdNumber").val(($("#intMeisaiDisplayCount").val() - 0) * (vObj.value - 2));
			break;
		case "imgPageNext_MeisaiSearch":	<%'次ページに進む'%>
			$("#hidCurrentPage").val($("#intCurrentPage").val() - 0 + 1);
			$("#hidPageHoukou").val(1);
			break;
		case "imgPageNext2_MeisaiSearch":	<%'最終ページに進む'%>
			$("#hidCurrentPage").val($("#hidMaxPage").val());
			$("#hidPageHoukou").val(1);
			$("#hidRcdNumber").val(($("#intMeisaiDisplayCount").val() - 0) * ($("#hidMaxPage").val() - 2));
			break;
		case "intMeisaiDisplayCount":		<%'表示件数変更'%>
			$("#hidCurrentPage").val(1);
			$("#hidPageHoukou").val(0);
			$("#hidRcdNumber").val(0);
		}
	}
	<%' 明細Div・コマンドボタンを非表示 '%>
	$("#divMeisai").hide();

	<%' ajaxWait画像を表示 '%>
	asConsoleLog("ajaxWait画像を表示");
	afAjaxWaitShow()
	<%' パラメータ取得 '%>
	<%'apMeisaiParameterの初期化(パラメータ項目探索)は、asMeisaiSearch_CallBack内で実施。'%>
	asConsoleLog("パラメータ取得");
	var xDataMap = apMeisaiParameter.getDataMap();
	xDataMap["intDisplayCount"] = $("#intMeisaiDisplayCount").val();
	xDataMap["intCurrentPage"] = $("#hidCurrentPage").val();
	xDataMap["intPageHoukou"] = $("#hidPageHoukou").val();
	xDataMap["intRcdNumber"] = $("#hidRcdNumber").val();
	xDataMap["strSourceId"] = $("#strSourceId").val();
	
	xDataMap["blnAllTenpoCommon"]    = xDataMap["hidblnAllTenpoCommon"];
	xDataMap["blnGyoutaiCommon"]     = xDataMap["hidblnGyoutaiCommon"];
	xDataMap["blnTenpoOnly"]         = xDataMap["hidblnTenpoOnly"];
	xDataMap["idTenpoSelector"]      = xDataMap["hididTenpoSelector"];
	xDataMap["idGyotaiSelector"]     = xDataMap["hididGyotaiSelector"];
	xDataMap["strPatternName"]       = xDataMap["hidstrPatternName"];
	xDataMap["intPatternNameMethod"] = xDataMap["hidintPatternNameMethod"];
	xDataMap["intHyojiSeigyoMethod"] = xDataMap["hidintHyojiSeigyoMethod"];
	
	asConsoleLog("パラメータ取得完了");
	asDebugShowMap(xDataMap, "asReDisplay_MeisaiSearch");
	<%' 明細Divをクリア '%>
	asConsoleLog("明細Divをクリア");
	$("#divMeisai").html("");
	<%' Ajax実行 '%>
	asConsoleLog("Ajax実行");
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#divMeisai").load
		(  "../tmff10/meisai_ajax_search.asp"
		  , xDataMap
		  , function(text, status) {asMeisaiSearch_CallBack(text, status);}
		);
}


<%'
'************************************************************************
'*  JS関数名    : asOpenPopupInsertLayer
'*  機能概要    : 新規登録レイヤ表示(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.9.19 業態・店舗ごとの設定機能、設定項目追加（勤怠シフト改善三次） by 安田
'************************************************************************
%>
function asOpenPopupInsertLayer() {
	<%' 明細Div・新規登録レイヤ・コマンドボタンを非表示 '%>
	$("#divMeisai").hide();
	$("#idInsertLayer").hide();
	
	<%' ajaxWait画像を表示 '%>
	afAjaxWaitShow()
	
	<%'パラメータ取得 '%>
	var xDataMap = apKensakuParameter.getDataMap();
	xDataMap["strSourceId"] = "InsertLayer";
	asDebugShowMap(xDataMap, "asOpenPopupInsertLayer")
	<%' 明細Div・レイヤ明細Divをクリア '%>
	$("#divMeisai").html("");
	$("#idInsertLayerMeisai").html("");
	<%' Ajax実行 '%>
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#idInsertLayerMeisai").load
		(   "../tmff10/meisaiInsert_layer_ajax.asp"
		  , xDataMap
		  , function(text, status) {asOpenPopupInsertLayer_CallBack(text, status);}
		);
}
function asOpenPopupInsertLayer_CallBack(text, status) {
	<%' セッション切れチェック '%>
	if (!csSessionCheck_Ajax(text)) {return;}
	<%' 処理結果確認 '%>
	if (status === "success") {
		<%' レイヤーを表示 '%>
		afShowLayer("idInsertLayer");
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
	//asjToggleSearchLayer(false);
	afAjaxWaitHide();
}



<%'
'************************************************************************
'*  JS関数名    : asOpenPopupUpdateLayer
'*  機能概要    : 更新レイヤ表示(ajax)
'*  引数        : vPatternCD : ﾊﾟﾀｰﾝCD、vKbn：区分
'*  備考        : 無し
'*  更新履歴    : Rev 14.9.19 業態・店舗ごとの設定機能、設定項目追加（勤怠シフト改善三次） by 安田
'************************************************************************
%>
function asOpenPopupUpdateLayer(vPatternCD, vKbn) {
	<%'新規登録レイヤ・コマンドボタンを非表示 '%>
	$("#idInsertLayer").hide();
	
	<%' ajaxWait画像を表示 '%>
	afAjaxWaitShow()
	
	<%'パラメータ取得 '%>
	var xDataMap = apKensakuParameter.getDataMap();
	xDataMap["strSourceId"] = "UpdateLayer";
	xDataMap["intPatternCD"] = vPatternCD;
	xDataMap["intKbn"] = vKbn;
	asDebugShowMap(xDataMap, "asOpenPopupUpdateLayer")
	<%'レイヤ明細Divをクリア '%>
	$("#idInsertLayerMeisai").html("");
	<%' Ajax実行 '%>
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#idInsertLayerMeisai").load
		(  "../tmff10/meisaiInsert_layer_ajax.asp"
		  , xDataMap
		  , function(text, status) {asOpenPopupInsertLayer_CallBack(text, status);}
		);
}

<%'
'************************************************************************
'*  JS関数名    : asOpenPopupCopyLayer
'*  機能概要    : 複写レイヤ表示(ajax)
'*  引数        : vPatternCD : ﾊﾟﾀｰﾝCD、vKbn：区分
'*  備考        : 無し
'*  更新履歴    : Rev 14.9.19 業態・店舗ごとの設定機能、設定項目追加（勤怠シフト改善三次） by 安田
'************************************************************************
%>
function asOpenPopupCopyLayer(vPatternCD, vKbn) {
	<%'新規登録レイヤ・コマンドボタンを非表示 '%>
	$("#idInsertLayer").hide();
	
	<%' ajaxWait画像を表示 '%>
	afAjaxWaitShow()
	
	<%'パラメータ取得 '%>
	var xDataMap = apKensakuParameter.getDataMap();
	xDataMap["strSourceId"] = "CopyLayer";
	xDataMap["intPatternCD"] = vPatternCD;
	xDataMap["intKbn"] = vKbn;
	asDebugShowMap(xDataMap, "asOpenPopupCopyLayer")
	<%'レイヤ明細Divをクリア '%>
	$("#idInsertLayerMeisai").html("");
	<%' Ajax実行 '%>
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#idInsertLayerMeisai").load
		(  "../tmff10/meisaiInsert_layer_ajax.asp"
		  , xDataMap
		  , function(text, status) {asOpenPopupInsertLayer_CallBack(text, status);}
		);
}
// -->
</script>
<%
End Sub
%>
