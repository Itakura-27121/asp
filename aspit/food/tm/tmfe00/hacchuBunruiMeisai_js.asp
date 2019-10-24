<!-- hacchuBunruiMeisai_js.asp -->
<%
Response.Charset = "Shift_JIS"
%>

<%
Sub asCreateJavascriptHtml_HacchuBunruiMeisai()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_HacchuBunruiMeisai() 
'*  機能概要    : 発注分類明細画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
	
	If apintHacchuBunruiMeisai_ExecuteSupport = P_CON_EXECUTE_SUPPORT_WAIT Then
		'待ち合わせ中のJavascriptを出力する
		Call asCreateJavascriptHtml_HacchuBunruiMeisai_Wait()
		Exit Sub
	End If
	'--------------------------------------------------
	' 発注分類明細画面JS関数
	'--------------------------------------------------
	Call asCreateJavascriptHtml_IncludeCommonSelect()
	Call asCreateJavascriptHtml_IncludeSearch()
	Call asCreateJavascriptHtml_IncludeGuidance()
	Call asCreateJavascriptHtml_HacchuBunruiMeisaiDetail_Layer()
%>
<script type="text/javascript">
<!--

<%'▼▼▼▼▼ 画面表示時に自動で実行する処理はここに記載して下さい ▼▼▼▼▼%>

$(function(){
	
	//---------------------------------------------------
	// 画像ボタン押下イベントに処理をバインド
	//---------------------------------------------------
	$(".img_button").live("click", function(){
	
		// 全画像ボタンをdisabled化
		$(".img_button").attr("disabled", "true");
		
		// name属性からどの画像ボタンが押下されたかを判断
		var xName = $(this).attr("name");
		switch (xName) {
			case "imgCmdSupport": // 『作成支援実行』（コマンド）
				if (!afValidate_HacchuBunruiMeisai_Count("作成支援実行")) {
					break;
				}
				if (!confirm("オーダーブック作成支援を実行します。よろしいですか？")) {
					break;
				}
				asOnClickCmdSupport_HacchuBunruiMeisai();
				break;
			case "imgCmdCsvDownload": // 『ダウンロード』（コマンド）
				if (!afValidate_HacchuBunruiMeisai_Count("ダウンロード")) {
					break;
				}
				asOnClickCmdCsvDownload_HacchuBunruiMeisai();
				break;
			case "imgCmdObRegist": // 『OB反映』（コマンド）
				if (!afValidate_HacchuBunruiMeisai_Count("OB反映")) {
					break;
				}
				if (!confirm("オーダーブックへ反映します。よろしいですか？")) {
					break;
				}
				asOnClickCmdObRegist_HacchuBunruiMeisai();
				break;
			case "imgCmdBackToUrl": // 『戻る』（ボタン）
				asOnClickBackToMenuMeisai();
				break;
			default: <%' 共通コマンド処理（default_js.asp内） %>
				asCommonCommandDispatch(xName);
				break;
		}
		
		// 全画像ボタンのDisabled解除
		$(".img_button").removeAttr("disabled");
		
	});
	
	//---------------------------------------------------
	// ガイダンスリンクとその他divSearch内要素の押下イベントに処理をバインド
	//---------------------------------------------------
	<%' 共通HTMLイベントバインド処理（default_js.asp内） %>
	asBindEventCommonHtml();
	
	// 選択件数の取得
	$("#hidHacchuBunruiMeisai_CountCurrent").val($("input.chkHacchuBunruiMeisaiMain_Flg:checked").length);
	
	// コマンドボタンの表示制御
	$("img[name=imgCmdJyokenRegist]").show();
	$("img[name=imgCmdPatternRegist]").show();
	$("img[name=imgCmdObPattern]").show();
	<% If apintHacchuBunruiMeisai_ObRegistStatus = P_CON_OB_REGIST_STATUS_NONE Then %>
	<%		If apintHacchuBunruiMeisai_ExecuteSupport = P_CON_EXECUTE_SUPPORT_NONE And apintHacchuBunruiMeisai_RcdCount > 0 Then %>
	<%			If cfRequestToCInt("hidFromMenuMeisai", 0) = 1 Then %>
	$("img[name=imgCmdBackToUrl]").show();
	<%			End If %>
	$("img[name=imgCmdSupport]").show();
	<%		End If %>
	<%		If apintHacchuBunruiMeisai_ExecuteSupport = P_CON_EXECUTE_SUPPORT_SUCCESSFUL Then %>
	$("img[name=imgCmdCsvDownload]").show();
	$("img[name=imgCmdObRegist]").show();
	<%		End If %>
	<% End If %>
	$("img[name=imgCmdHistory]").show();
	
	// コマンド部の横幅調整
	csSetCommandWidth();
	
	// タイトル部の表示制御
	asChangeKensakuDisplay(-1);
	
	// divSearch内要素の表示制御
	asReset(false);
	
	// その他要素の表示制御
	asOnChangeCheckbox_HacchuBunruiMeisaiMain();
	$("#divDisplayJyoken").show();
	$("#divHacchuBunruiMeisai").show();
	$("#divPageButtons").show();
	$("#divHacchuBunruiMeisaiMain").show();
})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲%>

<%
'************************************************************************
'*  JS関数名    : asOnChangeCheckbox_HacchuBunruiMeisaiMain
'*  機能概要    : 『選択』チェックボックス押下時の実行処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
%>
function asOnChangeCheckbox_HacchuBunruiMeisaiMain() {
	$(".trHacchuBunruiMeisaiMain").each(function() {
		$(this).find("img[name=imgSubModify]").toggle($(this).find("input.chkHacchuBunruiMeisaiMain_Flg").get(0).checked);
	});
}
<%
'************************************************************************
'*  JS関数名    : afValidate_HacchuBunruiMeisai_Count
'*  機能概要    : 入力チェック処理
'*  引数        : vTargetName : チェック対象名称
'*  備考        : true:入力チェックOK、false:入力チェックNG
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
%>
function afValidate_HacchuBunruiMeisai_Count(vTargetName) {
	<%' 選択件数チェック  %>
	var xCountSelected = $("#hidHacchuBunruiMeisai_CountSelected").val() - $("#hidHacchuBunruiMeisai_CountCurrent").val() + $("input.chkHacchuBunruiMeisaiMain_Flg:checked").length;
	if (xCountSelected <= 0) {
		alert(vTargetName + "対象がありません。");
		return false;
	}
	return true;
}
<%
'************************************************************************
'*  JS関数名    : onChange_HacchuBunruiMeisai_DisplayCount
'*  機能概要    : 明細部の表示件数変更時の実行処理（ajax画面更新）
'*  引数        : vintMaxCount : データ表示件数
'*  備考        : 無し
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
%>
function onChange_HacchuBunruiMeisai_DisplayCount(vintMaxCount) {
	var xstrCheckDataList = new Array();
	$(".chkHacchuBunruiMeisaiMain_Flg").each(function() {
		if ($(this).attr("checked")) {
			xstrCheckDataList.push($(this).val() + ":1");
		} else {
			xstrCheckDataList.push($(this).val() + ":0");
		}
	});
	// divHacchuBunruiMeisaiへのAjax呼出
	var xDataMap = {
		  strLogName          : "<% = apstrLogName %>"
		, intHacchuBunruiTani : <% = apintSearch_HacchuBunruiTani %>
		, intSupportTani      : <% = apintSearch_SupportTani %>
		, intGyotaiTenpoCd    : <% = apintSearch_GyotaiTenpoCd %>
		, intHacchuBunruiCd   : <% = apintSearch_HacchuBunruiCd %>
		, intSupportPattern   : <% = apintSearch_SupportPattern %>
		, strShoriId          : $("#hidHacchuBunruiMeisai_ShoriId").val()
		, strCreateDate       : $("#hidHacchuBunruiMeisai_CreateDate").val()
		, intExecuteSupport   : <% = apintHacchuBunruiMeisai_ExecuteSupport %>
		, intPageHoukou       : 0
		, intMaxCount         : vintMaxCount
		, strMethod           : "onChange_HacchuBunruiMeisai_DisplayCount"
		, lngRcdNumber        : 0
		, strCheckDataList    : xstrCheckDataList.join()
	}
	asReDisplay_HacchuBunruiMeisai(xDataMap);
}
<%
'************************************************************************
'*  JS関数名    : asPageMove_HacchuBunruiMeisai
'*  機能概要    : 明細部のページ遷移時の実行処理（ajax画面更新）
'*  引数        : vObj : ページ遷移アクション起点オブジェクト
'*  備考        : 無し
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
%>
function asPageMove_HacchuBunruiMeisai(vObj) {
	var xintPageHoukou;
	var xlngRcdNumber = $("#hidHacchuBunruiMeisai_RcdNumber").val();
	switch (vObj.id) {
	case "imgHacchuBunruiMeisai_PagePrev2":
		xintPageHoukou = 1;
		xlngRcdNumber = ($("#hidHacchuBunruiMeisai_MaxCount").val() - 0) * (-1);
		break;
	case "imgHacchuBunruiMeisai_PagePrev":
		xintPageHoukou = 2;
		break;
	case "selHacchuBunruiMeisai_Page":
		xintPageHoukou = 1;
		xlngRcdNumber = ($("#hidHacchuBunruiMeisai_MaxCount").val() - 0) * (vObj.value - 2);
		break;
	case "imgHacchuBunruiMeisai_PageNext":
		xintPageHoukou = 1;
		break;
	case "imgHacchuBunruiMeisai_PageNext2":
		xintPageHoukou = 1;
		xlngRcdNumber = ($("#hidHacchuBunruiMeisai_MaxCount").val() - 0) * ($("#hidHacchuBunruiMeisai_PageMax").val() - 2);
		break;
	}
	
	var xstrCheckDataList = new Array();
	$(".chkHacchuBunruiMeisaiMain_Flg").each(function() {
		if ($(this).attr("checked")) {
			xstrCheckDataList.push($(this).val() + ":1");
		} else {
			xstrCheckDataList.push($(this).val() + ":0");
		}
	});
	
	// divHacchuBunruiMeisaiへのAjax呼出
	var xDataMap = {
		  strLogName          : "<% = apstrLogName %>"
		, intHacchuBunruiTani : <% = apintSearch_HacchuBunruiTani %>
		, intSupportTani      : <% = apintSearch_SupportTani %>
		, intGyotaiTenpoCd    : <% = apintSearch_GyotaiTenpoCd %>
		, intHacchuBunruiCd   : <% = apintSearch_HacchuBunruiCd %>
		, intSupportPattern   : <% = apintSearch_SupportPattern %>
		, strShoriId          : $("#hidHacchuBunruiMeisai_ShoriId").val()
		, strCreateDate       : $("#hidHacchuBunruiMeisai_CreateDate").val()
		, intExecuteSupport   : <% = apintHacchuBunruiMeisai_ExecuteSupport %>
		, intPageHoukou       : xintPageHoukou
		, intMaxCount         : $("#hidHacchuBunruiMeisai_MaxCount").val()
		, strMethod           : "asPageMove_HacchuBunruiMeisai"
		, lngRcdNumber        : xlngRcdNumber
		, strCheckDataList    : xstrCheckDataList.join()
	}
	asReDisplay_HacchuBunruiMeisai(xDataMap);
}
<%
'************************************************************************
'*  JS関数名    : asReDisplay_HacchuBunruiMeisai
'*  機能概要    : divHacchuBunruiMeisaiの再表示（ajax画面更新）
'*  引数        : vDataMap : キーと値の組み合わせデータ
'*  備考        : 無し
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
%>
function asReDisplay_HacchuBunruiMeisai(vDataMap) {
	// 明細Divをクリア
	$("#divHacchuBunruiMeisai").html("");
	$("#divHacchuBunruiMeisai").hide();
	// ajaxWait画像を表示
	afAjaxWaitShow()
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#divHacchuBunruiMeisai").load
		(  "../tmfe00/hacchuBunruiMeisai_ajax_redisplay.asp"
		  , vDataMap
		  , function(text, status) {asReDisplay_HacchuBunruiMeisai_CallBack(text, status);}
		);
}
function asReDisplay_HacchuBunruiMeisai_CallBack(text, status) {
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	
	// 処理結果確認
	if (status == "success") {
		switch (text) {
		case 'err':	// エラー
			afShowMessage("<%= MSG_ERR001%>");
			break;
		case 'data_none':	// 検索データ無し
			afShowMessage("<%= MSG_INF007%>");
			break;
		default:	// 正常終了
			$("#hidHacchuBunruiMeisai_CountCurrent").val($("input.chkHacchuBunruiMeisaiMain_Flg:checked").length);
			asOnChangeCheckbox_HacchuBunruiMeisaiMain();
			$("#divHacchuBunruiMeisai").show();
			$("#divPageButtons").show();
			$("#divHacchuBunruiMeisaiMain").show();
			break;
		}
	} else {
		// ajaxエラー
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		// エラー内容をHTML表示
		$("#divHacchuBunruiMeisai").html(text);
		$("#divHacchuBunruiMeisai").show();
		<%End If%>
	}
	// ajaxWait画面非表示化
	afAjaxWaitHide();
}
<%
'************************************************************************
'*  JS関数名    : asOnClickBackToMenuMeisai
'*  機能概要    : 『戻る』押下時の実行処理（submit画面遷移）
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
%>
function asOnClickBackToMenuMeisai() {
	$("#frmHacchuBunrui input.hidHacchuBunrui_Search").each(function() {
		$(this).attr("name", $(this).attr("id").substring(16)); <%' 16 = "hidHacchuBunrui_".length %>
	});
	$("#hidHacchuBunrui_ShoriMode").val("<% = P_CON_SHORI_MODE_MENU_MEISAI %>");
	frmHacchuBunrui.submit();
}
<%
'************************************************************************
'*  JS関数名    : asOnClickCmdSupport_HacchuBunruiMeisai
'*  機能概要    : 『作成支援実行』押下時の実行処理（ajax後submit画面遷移）
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
%>
function asOnClickCmdSupport_HacchuBunruiMeisai() {
	var xstrCheckDataList = new Array();
	$(".chkHacchuBunruiMeisaiMain_Flg").each(function() {
		if ($(this).attr("checked")) {
			xstrCheckDataList.push($(this).val() + ":1");
		} else {
			xstrCheckDataList.push($(this).val() + ":0");
		}
	});
	
	// divHacchuBunruiMeisaiへのAjax呼出
	var xDataMap = {
		  strLogName          : "<% = apstrLogName %>"
		, intHacchuBunruiTani : <% = apintSearch_HacchuBunruiTani %>
		, intSupportTani      : <% = apintSearch_SupportTani %>
		, intGyotaiTenpoCd    : <% = apintSearch_GyotaiTenpoCd %>
		, intHacchuBunruiCd   : <% = apintSearch_HacchuBunruiCd %>
		, intSupportPattern   : <% = apintSearch_SupportPattern %>
		, strShoriId          : $("#hidHacchuBunruiMeisai_ShoriId").val()
		, strCreateDate       : $("#hidHacchuBunruiMeisai_CreateDate").val()
		, intPageHoukou       : 0
		, intMaxCount         : 0
		, strMethod           : "asOnClickCmdSupport_HacchuBunruiMeisai"
		, lngRcdNumber        : 0
		, strCheckDataList    : xstrCheckDataList.join()
	}
	// 明細Divをクリア
	$("#divHacchuBunruiMeisai").html("");
	$("#divHacchuBunruiMeisai").hide();
	// ajaxWait画像を表示
	afAjaxWaitShow()
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#divHacchuBunruiMeisai").load
		(  "../tmfe00/hacchuBunruiMeisai_ajax_redisplay.asp"
		  , xDataMap
		  , function(text, status) {asOnClickCmdSupport_HacchuBunruiMeisai_CallBack(text, status);}
		);
}
function asOnClickCmdSupport_HacchuBunruiMeisai_CallBack(text, status) {
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	
	// 処理結果確認
	if (status == "success") {
		switch (text) {
		case 'ok':	// 作成支援実行してOK
			$("#frmHacchuBunrui input.hidHacchuBunrui_Search").each(function() {
				$(this).attr("name", $(this).attr("id").substring(16)); <%' 16 = "hidHacchuBunrui_".length %>
			});
			$("#hidHacchuBunrui_ShoriMode").val("<% = P_CON_SHORI_MODE_HACCHU_BUNRUI_MEISAI %>");
			$("#hidHacchuBunrui_ExecuteSupport").val("<% = P_CON_EXECUTE_SUPPORT_EXECUTE %>");
			frmHacchuBunrui.submit();
			return;
		default:	// エラーメッセージ表示
			$("#divMenuMeisai").show();
			break;
		}
	} else {
		// ajaxエラー
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		// エラー内容をHTML表示
		$("#divHacchuBunruiMeisai").html(text);
		$("#divHacchuBunruiMeisai").show();
		<%End If%>
	}
	// ajaxWait画面非表示化
	afAjaxWaitHide();
}
<%
'************************************************************************
'*  JS関数名    : asOnClickCmdCsvDownload_HacchuBunruiMeisai
'*  機能概要    : 『ダウンロード』押下時の実行処理（ajax後submit画面遷移）
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
%>
function asOnClickCmdCsvDownload_HacchuBunruiMeisai() {
	var xstrCheckDataList = new Array();
	$(".chkHacchuBunruiMeisaiMain_Flg").each(function() {
		if ($(this).attr("checked")) {
			xstrCheckDataList.push($(this).val() + ":1");
		} else {
			xstrCheckDataList.push($(this).val() + ":0");
		}
	});
	
	// divHacchuBunruiDownloadへのAjax呼出
	var xDataMap = {
		  strLogName          : "<% = apstrLogName %>"
		, intHacchuBunruiTani : <% = apintSearch_HacchuBunruiTani %>
		, intSupportTani      : <% = apintSearch_SupportTani %>
		, intGyotaiTenpoCd    : <% = apintSearch_GyotaiTenpoCd %>
		, intHacchuBunruiCd   : <% = apintSearch_HacchuBunruiCd %>
		, intSupportPattern   : <% = apintSearch_SupportPattern %>
		, strShoriId          : $("#hidHacchuBunruiMeisai_ShoriId").val()
		, strCreateDate       : $("#hidHacchuBunruiMeisai_CreateDate").val()
		, intExecuteSupport   : <% = apintHacchuBunruiMeisai_ExecuteSupport %>
		, intPageHoukou       : 0
		, intMaxCount         : 0
		, strMethod           : "asOnClickCmdCsvDownload_HacchuBunruiMeisai"
		, lngRcdNumber        : 0
		, strCheckDataList    : xstrCheckDataList.join()
	}
	// 明細Divをクリア
	$("#divHacchuBunruiDownload").html("");
	$("#divHacchuBunruiDownload").hide();
	// ajaxWait画像を表示
	afAjaxWaitShow()
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#divHacchuBunruiDownload").load
		(  "../tmfe00/hacchuBunruiMeisai_ajax_redisplay.asp"
		  , xDataMap
		  , function(text, status) {asOnClickCmdCsvDownload_HacchuBunruiMeisai_CallBack(text, status);}
		);
}
function asOnClickCmdCsvDownload_HacchuBunruiMeisai_CallBack(text, status) {
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	
	// 処理結果確認
	if (status == "success") {
		switch (text) {
		case 'ok':	// CSV形式でDL
			frmHacchuBunruiDownload.submit();
			break;
		default:	// エラーメッセージ表示
			afShowMessage("<%= MSG_ERR001%>");
			break;
		}
	} else {
		// ajaxエラー
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		// エラー内容をHTML表示
		$("#divHacchuBunruiDownload").html(text);
		$("#divHacchuBunruiDownload").show();
		<%End If%>
	}
	// ajaxWait画面非表示化
	afAjaxWaitHide();
}
<%
'************************************************************************
'*  JS関数名    : asOnClickCmdObRegist_HacchuBunruiMeisai
'*  機能概要    : 『OB反映』押下時の実行処理（ajax後submit画面遷移）
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
%>
function asOnClickCmdObRegist_HacchuBunruiMeisai() {
	var xstrCheckDataList = new Array();
	$(".chkHacchuBunruiMeisaiMain_Flg").each(function() {
		if ($(this).attr("checked")) {
			xstrCheckDataList.push($(this).val() + ":1");
		} else {
			xstrCheckDataList.push($(this).val() + ":0");
		}
	});
	// divHacchuBunruiMeisaiへのAjax呼出
	var xDataMap = {
		  strLogName          : "<% = apstrLogName %>"
		, intHacchuBunruiTani : <% = apintSearch_HacchuBunruiTani %>
		, intSupportTani      : <% = apintSearch_SupportTani %>
		, intGyotaiTenpoCd    : <% = apintSearch_GyotaiTenpoCd %>
		, intHacchuBunruiCd   : <% = apintSearch_HacchuBunruiCd %>
		, intSupportPattern   : <% = apintSearch_SupportPattern %>
		, strShoriId          : $("#hidHacchuBunruiMeisai_ShoriId").val()
		, strCreateDate       : $("#hidHacchuBunruiMeisai_CreateDate").val()
		, intExecuteSupport   : <% = apintHacchuBunruiMeisai_ExecuteSupport %>
		, intPageHoukou       : 0
		, intMaxCount         : 0
		, strMethod           : "asOnClickCmdObRegist_HacchuBunruiMeisai"
		, lngRcdNumber        : 0
		, strCheckDataList    : xstrCheckDataList.join()
	}
	// 明細Divをクリア
	$("#divHacchuBunruiMeisai").html("");
	$("#divHacchuBunruiMeisai").hide();
	// ajaxWait画像を表示
	afAjaxWaitShow()
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#divHacchuBunruiMeisai").load
		(  "../tmfe00/hacchuBunruiMeisai_ajax_redisplay.asp"
		  , xDataMap
		  , function(text, status) {asOnClickCmdObRegist_HacchuBunruiMeisai_CallBack(text, status);}
		);
}
function asOnClickCmdObRegist_HacchuBunruiMeisai_CallBack(text, status) {
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	
	// 処理結果確認
	if (status == "success") {
		switch (text) {
		case 'ok':	// 作成支援実行してOK
			$("#frmHacchuBunrui input.hidHacchuBunrui_Search").each(function() {
				$(this).attr("name", $(this).attr("id").substring(16)); <%' 16 = "hidHacchuBunrui_".length %>
			});
			$("#hidHacchuBunrui_ShoriMode").val("<% = P_CON_SHORI_MODE_HACCHU_BUNRUI_MEISAI %>");
			$("#hidHacchuBunrui_ObRegistStatus").val("<% = P_CON_OB_REGIST_STATUS_EXECUTE %>");
			frmHacchuBunrui.submit();
			return;
		default:	// エラーメッセージ表示
			$("#divMenuMeisai").show();
			break;
		}
	} else {
		// ajaxエラー
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		// エラー内容をHTML表示
		$("#divHacchuBunruiMeisai").html(text);
		$("#divHacchuBunruiMeisai").show();
		<%End If%>
	}
	// ajaxWait画面非表示化
	afAjaxWaitHide();
}
// -->
</script>
<%
End Sub

Sub asCreateJavascriptHtml_HacchuBunruiMeisai_Wait()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_HacchuBunruiMeisai_Wait() 
'*  機能概要    : 発注分類明細画面のJavascriptを出力する（待ち合わせ中）
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
Dim xInterval
	If apintHacchuBunruiMeisai_WaitCount < P_CON_CHECK_1_COUNT Then
		xInterval = P_CON_CHECK_1_INTERVAL
	Else
		xInterval = P_CON_CHECK_INTERVAL
	End If
%>
<script type="text/javascript">
<!--

<%'▼▼▼▼▼ 画面表示時に自動で実行する処理はここに記載して下さい ▼▼▼▼▼%>

$(function(){
	setTimeout("asCheckExecRate()", <% = xInterval %>);
});
<%
'************************************************************************
'*  JS関数名    : asCheckExecRate
'*  機能概要    : 処理率取得のためのリロード処理(submit)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
%>
function asCheckExecRate() {
	frmCheckExecRate.submit();
}
// -->
</script>
<%
End Sub
%>
