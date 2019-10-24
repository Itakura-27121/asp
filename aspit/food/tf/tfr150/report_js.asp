<!-- report_js.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: report_js.asp
'*	機能概要		: 小口現金支出一覧表：JavaScript出力asp
'*	備考			: 
'*  更新履歴		: Rev 12.12.7  No.12_029 [標準対応] 小口現金管理 by 吉村
'************************************************************************

'************************************************************************
'*	関数名			: Sub asCreateJavascript
'*	機能概要		: 小口現金支出一覧表画面のJavaScript定義
'*	引数			: なし
'*	備考			:
'*  更新履歴		: Rev 12.12.7  No.12_029 [標準対応] 小口現金管理 by 吉村
'************************************************************************
Sub asCreateJavascript()
Dim xIdx
	'JavaScriptライブラリインポート
	Call csIncludeCommonJavascriptHtmlHeader()
	
	If Not(apblnIsError) Then
		'Cookie使用
		Call csSetCookie()
		Call csGetCookie()
		
		If apintFcMode = 1 Or apintFcMode = 2 Then
			'企業セレクトを使用
			Call csIncludeKigyoSelectHeader()
		End If
		'店舗セレクト・店舗検索・小口現金科目セレクトを使用
		Call csIncludeTenpoSelectHeader()
		Call csIncludeTenpoSearchHeader()
		Call csIncludeKoguchiGenkinKamokuSelectHeader()
	End If
%>
<script type="text/javascript" language="JavaScript">
<!--
	history.forward();
<%
	If Not(apblnIsError) Then
		'JavaScript関数定義
		Call asCreateJavascript_Sub()
	End If
%>
//-->
</script>
<%
End Sub

'************************************************************************
'*	関数名			: Sub asCreateJavascript_Sub
'*	機能概要		: 小口現金支出一覧表画面のJavaScript関数定義
'*	引数			: なし
'*	備考			:
'*  更新履歴		: Rev 12.12.7  No.12_029 [標準対応] 小口現金管理 by 吉村
'************************************************************************
Sub asCreateJavascript_Sub()
%>

$(function(){
	<%'定義処理 %>
	asjDefine();
	
	<%'初期読み込み処理 %>
	asjInitLoadMain();
})
<%
'************************************************************************
'*	Javascript関数名: asjDefine
'*	機能概要		: 定義処理
'*	引数			: なし
'*	備考			:
'*  更新履歴		: Rev 12.12.7  No.12_029 [標準対応] 小口現金管理 by 吉村
'************************************************************************
%>
function asjDefine() {
	<%' リセットボタン押下時処理 %>
	$("#imgReset").click(function(){
		asjReset();
	});
	<%' 検索実行ボタン押下時処理 %>
	$("#imgSearchExecute").click(function(){
		asjSearchExecute();
	});
	<%' 出力条件指定ボタン押下時処理 %>
	$("#idSearchLayer").click(function(){
		asjToggleSearchLayer(0);
	});
	<%' 対象期間セレクト変更時処理 %>
	$("#idTargetKikanArea_From select, #idTargetKikanArea_From input").change(function(){
		asjChangeKikanFrom();
	});
	$("#idTargetKikanArea_To select, #idTargetKikanArea_To input").change(function(){
		asjChangeKikanTo();
	});
	
	<%' 検索条件ラジオボタン変更時処理 %>
	$("#idKikanJyokenArea input").click(function(){
		asjChangeKikanJyoken();
	});
	<%' 前のデータボタン押下時処理 %>
	$("#imgSubPrevData").live("click", function() {
		asjPageMoveAjax(-1);
	});
	<%' 次のデータボタン押下時処理 %>
	$("#imgSubNextData").live("click", function() {
		asjPageMoveAjax(1);
	});
	<%' 店舗名セレクト変更時処理
	' ... はここで定義できないので同内容をasjSearchExecuteAjax_CallBackで定義
	'if (cfIsSelectBox("selTenpoName")) {
	'	$("#selTenpoName").change(function(){
	'		asjPageMoveAjax(0);
	'	});
	'}
	%>
	<%	If Not(cfEqDeviceType(G_CON_DEVICE_SMARTPHONE)) Then '帳票関連 %>
	<%' プレビューボタン押下時処理 %>
	$("#imgPreview").click(function(){
		asjPreview();
	});
	<%' 全データ出力ボタン押下時処理 %>
	$("#imgAllDataPdf").live("click", function() {
		asjToggleSearchLayer(2);
		window.scroll(0,0);
		asjOutputAllDataPdf();
	});
	<%' 選択データ出力ボタン押下時処理 %>
	$("#imgSelectDataPdf").live("click", function() {
		asjToggleSearchLayer(2);
		window.scroll(0,0);
		asjOutputSelectDataPdf();
	});
	<%' データ出力ボタン押下時処理 %>
	$("#imgDataPdf").live("click", function() {
		asjToggleSearchLayer(2);
		window.scroll(0,0);
		asjOutputAllDataPdf();
	});
	<%	End If '帳票関連-End If %>
	<%	If cfEqDeviceType(G_CON_DEVICE_ANDROID) Then 'VX-100などに対応 %>
	cfPostOpenPopup = function(xPopupId, xTop, xLeft) {
		$("#divSearch").css("visibility", "hidden");
	};
	cfPreClosePopup = function() {
		$("#divSearch").css("visibility", "visible");
	};
	<%	End If '帳票関連-End If %>
}
<%
'************************************************************************
'*	Javascript関数名: asjInitLoadMain
'*	機能概要		: 初期読み込み処理
'*	引数			: なし
'*	備考			:
'*  更新履歴		: Rev 12.12.7  No.12_029 [標準対応] 小口現金管理 by 吉村
'************************************************************************
%>
function asjInitLoadMain() {
	<%' 検索条件項目の制御 %>
	asjChangeKikanJyoken();
	<%' 検索条件表示 %>
	asjToggleSearchLayer(1);
	<%' ボタン表示 %>
	$("#imgSearchExecute").show();
	<%	If Not(cfEqDeviceType(G_CON_DEVICE_SMARTPHONE)) Then '帳票関連 %>
	$("#imgPreview").show();
	$("#imgPdfBase").show();
	<%	End If '帳票関連-End If %>
	$("#idSearchLayer").show();
}
<%
'************************************************************************
'*-------------------- 操作系コマンド処理関数群 -------------------------
'************************************************************************

'************************************************************************
'*	Javascript関数名: asjReset
'*	機能概要		: リセットボタン押下時処理
'*	引数			: なし
'*	備考			:
'*  更新履歴		: Rev 12.12.7  No.12_029 [標準対応] 小口現金管理 by 吉村
'************************************************************************
%>
function asjReset() {
	var xKikanJyoken = "<% = P_CON_DEFAULT_KIKAN_JYOKEN %>";
	var xMeisaiShutsuryoku = "<% = P_CON_DEFAULT_MEISAISHUTSU_RYOKU %>";
	var xShutsuryokuNaiyou = "<% = P_CON_DEFAULT_SHUTSURYOKU_NAIYOU %>";
	if (csGetCookie("rdoKikanJyoken") != "") {
		xKikanJyoken = csGetCookie("rdoKikanJyoken");
	}
	if (csGetCookie("rdoMeisaiShutsuryoku") != "") {
		xMeisaiShutsuryoku = csGetCookie("rdoMeisaiShutsuryoku");
	}
	if (csGetCookie("rdoShutsuryokuNaiyou") != "") {
		xShutsuryokuNaiyou = csGetCookie("rdoShutsuryokuNaiyou");
	}
	$("input[name=rdoKikanJyoken]").val([xKikanJyoken])
	if (cfIsSelectBox("idKigyoSelector")) {
		$("#idKigyoSelector").val($("#idKigyoSelector>option:first").val());
		$("#idKigyoSelector").trigger("change");
	}
	if (cfIsSelectBox("idTenpoSelector")) {
		$("#idTenpoSelector").val($("#idTenpoSelector>option:first").val());
		$("#idTenpoSelector").trigger("change");
	}
	$("#idKoguchiGenkinKamokuSelector").val($("#idKoguchiGenkinKamokuSelector>option:first").val());
	$("input[name=rdoMeisaiShutsuryoku]").val([xMeisaiShutsuryoku])
	<% If Not(apblnIsTenpo) Then %>
	$("input[name=rdoShutsuryokuNaiyou]").val([xShutsuryokuNaiyou])
	<% End If %>
	<%' 検索条件項目の制御 %>
	asjChangeKikanJyoken();
}
<%
'************************************************************************
'*	Javascript関数名: asjSearchExecute
'*	機能概要		: 検索実行ボタン押下時処理
'*	引数			: なし
'*	備考			:
'*  更新履歴		: Rev 12.12.7  No.12_029 [標準対応] 小口現金管理 by 吉村
'************************************************************************
%>
function asjSearchExecute() {
	<%'入力チェック %>
	if (!asjValidate()) {
		return false;
	}
	<%'クッキー保存 %>
	csSetCookie("rdoKikanJyoken", $("*[name=rdoKikanJyoken]:checked").val());
	csSetCookie("rdoMeisaiShutsuryoku", $("*[name=rdoMeisaiShutsuryoku]:checked").val());
	csSetCookie("rdoShutsuryokuNaiyou", $("*[name=rdoShutsuryokuNaiyou]:checked").val());
	var dataMap = {
		 intKikanJyoken			: $("*[name=rdoKikanJyoken]:checked").val()
		,strKikanFrom			: $("#idFromY").val() + "/" + $("#idFromM").val() + "/" + $("#idFromD").val()
		,strKikanTo				: $("#idToY").val() + "/" + $("#idToM").val() + "/" + $("#idToD").val()
		,strKigyo				: $("#idKigyoSelector").val()
		,strTenpo				: <% = cfIIf(apblnIsTenpo Or cfEqDeviceType(G_CON_DEVICE_SMARTPHONE), "$(""#idTenpoSelector"").val()", "$(""#idTenpoSelector"").val().join()") %>
		,strKamoku				: <% = cfIIf(cfEqDeviceType(G_CON_DEVICE_SMARTPHONE), "$(""#idKoguchiGenkinKamokuSelector"").val()", "$(""#idKoguchiGenkinKamokuSelector"").val().join()") %>
		,intMeisaiShutsuryoku	: $("*[name=rdoMeisaiShutsuryoku]:checked").val()
		,intShutsuryokuNaiyou	: <% = cfIIf(apblnIsTenpo, 1, "$(""*[name=rdoShutsuryokuNaiyou]:checked"").val()") %>
	}
	$("#divResult").html("");
	<%'Ajaxで検索実行処理 %>
	asjSearchExecuteAjax(dataMap);
}
<%	If Not(cfEqDeviceType(G_CON_DEVICE_SMARTPHONE)) Then '帳票関連 %>
<%
'************************************************************************
'*	Javascript関数名: asjPreview
'*	機能概要		: プレビューボタン押下時処理
'*	引数			: なし
'*	備考			:
'*  更新履歴		: Rev 12.12.7  No.12_029 [標準対応] 小口現金管理 by 吉村
'************************************************************************
%>
function asjPreview() {
	<%'入力チェック %>
	if (!asjValidate()) {
		return false;
	}
	<%'クッキー保存 %>
	csSetCookie("rdoKikanJyoken", $("*[name=rdoKikanJyoken]:checked").val());
	csSetCookie("rdoMeisaiShutsuryoku", $("*[name=rdoMeisaiShutsuryoku]:checked").val());
	csSetCookie("rdoShutsuryokuNaiyou", $("*[name=rdoShutsuryokuNaiyou]:checked").val());
	var dataMap = {
		 strSessionId			: ""
		,strCreateDate			: ""
		,intKikanJyoken			: $("*[name=rdoKikanJyoken]:checked").val()
		,strKikanFrom			: $("#idFromY").val() + "/" + $("#idFromM").val() + "/" + $("#idFromD").val()
		,strKikanTo				: $("#idToY").val() + "/" + $("#idToM").val() + "/" + $("#idToD").val()
		,strKigyo				: $("#idKigyoSelector").val()
		,strTenpo				: <% = cfIIf(apblnIsTenpo Or cfEqDeviceType(G_CON_DEVICE_SMARTPHONE), "$(""#idTenpoSelector"").val()", "$(""#idTenpoSelector"").val().join()") %>
		,strKamoku				: <% = cfIIf(cfEqDeviceType(G_CON_DEVICE_SMARTPHONE), "$(""#idKoguchiGenkinKamokuSelector"").val()", "$(""#idKoguchiGenkinKamokuSelector"").val().join()") %>
		,intMeisaiShutsuryoku	: $("*[name=rdoMeisaiShutsuryoku]:checked").val()
		,intShutsuryokuNaiyou	: <% = cfIIf(apblnIsTenpo, 1, "$(""*[name=rdoShutsuryokuNaiyou]:checked"").val()") %>
	}
	$("#divResult").html("");
	<%'Ajaxで帳票出力処理 %>
	asjOutputPdfAjax(dataMap)
}
<%
'************************************************************************
'*	Javascript関数名: asjOutputAllDataPdf
'*	機能概要		: 全データ出力ボタン押下時処理
'*	引数			: なし
'*	備考			:
'*  更新履歴		: Rev 12.12.7  No.12_029 [標準対応] 小口現金管理 by 吉村
'************************************************************************
%>
function asjOutputAllDataPdf() {
	var dataMap = {
		 strSessionId			: $("#report_search_Ajax_SessionId").val()
		,strCreateDate			: $("#report_search_Ajax_CreateDate").val()
		,intKikanJyoken			: ""
		,strKikanFrom			: ""
		,strKikanTo				: ""
		,strKigyo				: ""
		,strTenpo				: "0"
		,intMeisaiShutsuryoku	: $("#report_search_Ajax_MeisaiShutsuryoku").val()
		,intShutsuryokuNaiyou	: $("#report_search_Ajax_ShutsuryokuNaiyou").val()
	}
	asjOutputPdfAjax(dataMap)
}
<%
'************************************************************************
'*	Javascript関数名: asjOutputSelectDataPdf
'*	機能概要		: 選択データ出力ボタン押下時処理
'*	引数			: なし
'*	備考			:
'*  更新履歴		: Rev 12.12.7  No.12_029 [標準対応] 小口現金管理 by 吉村
'************************************************************************
%>
function asjOutputSelectDataPdf() {
	var dataMap = {
		 strSessionId			: $("#report_search_Ajax_SessionId").val()
		,strCreateDate			: $("#report_search_Ajax_CreateDate").val()
		,intKikanJyoken			: ""
		,strKikanFrom			: ""
		,strKikanTo				: ""
		,strKigyo				: ""
		,strTenpo				: $("#selTenpoName").val()
		,intMeisaiShutsuryoku	: $("#report_search_Ajax_MeisaiShutsuryoku").val()
		,intShutsuryokuNaiyou	: $("#report_search_Ajax_ShutsuryokuNaiyou").val()
	}
	asjOutputPdfAjax(dataMap)
}
<%	End If '帳票関連-End If %>
<%
'************************************************************************
'*-------------------- 入力チェック関数 ---------------------------------
'************************************************************************

'************************************************************************
'*	Javascript関数名: asjValidate
'*	機能概要		: 入力チェック処理
'*	引数			: なし
'*	戻り値			: true:チェックOK、false:チェックNG
'*	備考			:
'*  更新履歴		: Rev 12.12.7  No.12_029 [標準対応] 小口現金管理 by 吉村
'************************************************************************
%>
function asjValidate() {
	var xVal = $("input[name=rdoKikanJyoken]:checked").val() - 0;
	switch (xVal) {
	case 0:<%' 単日指定 %>
		<%' 対象期間FROM：日付妥当性チェック %>
		if (!cfValidateIsDate_ById("idFromY","idFromM","idFromD")) {
			return false;
		}
		break;
	case 1:<%' 範囲指定 %>
		<%' 対象期間FROM：日付妥当性チェック %>
		if (!cfValidateIsDate_ById("idFromY","idFromM","idFromD")) {
			return false;
		}
		<%' 対象期間TO：日付妥当性チェック %>
		if (!cfValidateIsDate_ById("idToY","idToM","idToD")) {
			return false;
		}
		<%' 対象期間FROM～対象期間TO：大小チェック・範囲チェック %>
		if (!cfValidateDateCompare_ById("idFromY","idFromM","idFromD","idToY","idToM","idToD")) {
			return false;
		}
		<%'1か月以内チェックをコメントアウト
		'var xDateF = new Date($("#idFromY").val() + "/" + $("#idFromM").val() + "/" + $("#idFromD").val());
		'var xDateT = new Date($("#idToY").val() + "/" + $("#idToM").val() + "/" + $("#idToD").val());
		'xDateF.setMonth(xDateF.getMonth() + 1);
		'xDateF.setDate(xDateF.getDate() - 1);
		'if (xDateF < xDateT) {
		'	alert(MSG_ERR019);
		'	return false;
		'}
		%>
		break;
	}
	<%'店舗選択チェック%>
	if (cfIsSelectBox("idTenpoSelector")) {
		if ($("#idTenpoSelector").val() == null) {
			alert(cfReplaceMessage(MSG_ERR001, "店舗"));
			return false;
		}
	}
	<%'科目選択チェック%>
	if ($("#idKoguchiGenkinKamokuSelector").val() == null) {
		alert(cfReplaceMessage(MSG_ERR001, "科目"));
		return false;
	}
	return true;
}
<%
'************************************************************************
'*-------------------- 画面内アイテム制御関数群 -------------------------
'************************************************************************

'************************************************************************
'*	Javascript関数名: asjToggleSearchLayer
'*	機能概要		: 出力条件指定ボタン押下時処理
'*	引数			: vShowType：0:表示切り替え、1:検索部を表示、2:検索部を非表示
'*	備考			:
'*  更新履歴		: Rev 12.12.7  No.12_029 [標準対応] 小口現金管理 by 吉村
'************************************************************************
%>
function asjToggleSearchLayer(vShowType) {
	if (vShowType == 0) {
		vShowType = ($("#divSearch").css("display") == "block") ? 2 : 1;
	}
	if (vShowType == 1) {
		$("#divSearch").show();
		$(".forMessage").html("");
		$("#divReport").html("");
		$("#idSearchLayer").attr("src", "<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TF%>");
		$("#idSearchLayer").attr("alt", "出力条件を非表示にします");
		<%'iPad(iOS4)とAndroidタブレット向けおまじない(画面がブチ切れる現象の回避策) %>
		<% If cfEqDeviceType(G_CON_DEVICE_TABLET) Then %>
		$(".PopupBackgroundWrapper").show();
		$(".PopupBackgroundWrapper").hide();
		<% End If %>
	} else {
		$("#divSearch").hide();
		$("#idSearchLayer").attr("src", "<%=G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TF%>");
		$("#idSearchLayer").attr("alt", "出力条件を表示します");
	}
}
<%
'************************************************************************
'*	Javascript関数名: asjChangeKikanJyoken
'*	機能概要		: 検索条件ラジオボタン変更時処理
'*	引数			: なし
'*	備考			:
'*  更新履歴		: Rev 12.12.7  No.12_029 [標準対応] 小口現金管理 by 吉村
'************************************************************************
Dim xSingleHeight
	If apintFcMode = 1 Or apintFcMode = 2 Then
		xSingleHeight = 334
	Else
		If apblnIsTenpo Then
			xSingleHeight = 208
		Else
			xSingleHeight = 296
		End If
	End If
%>
function asjChangeKikanJyoken() {
	$("#idTargetKikanArea_From").hide();
	$("#idTargetKikanArea_Span").hide();
	$("#idTargetKikanArea_To").hide();
	var xVal = $("input[name=rdoKikanJyoken]:checked").val() - 0;
	switch (xVal) {
	case 0:<%' 単日指定 %>
		$("#idFromY").val($("#hidSysDate_Y").val());
		$("#idFromM").val($("#hidSysDate_M").val());
		$("#idFromD").val($("#hidSysDate_D").val());
		$("#idTargetKikanArea_From").show();
		<% If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then %>
		$("#divSearch").css("height", "<% = xSingleHeight %>px");
		<% End If %>
		break;
	case 1:<%' 範囲指定 %>
		$("#idFromY").val($("#hidGatsudoF_Y").val());
		$("#idFromM").val($("#hidGatsudoF_M").val());
		$("#idFromD").val($("#hidGatsudoF_D").val());
		$("#idToY").val($("#hidSysDate_Y").val());
		$("#idToM").val($("#hidSysDate_M").val());
		$("#idToD").val($("#hidSysDate_D").val());
		$("#idTargetKikanArea_From").show();
		$("#idTargetKikanArea_Span").show();
		$("#idTargetKikanArea_To").show();
		<% If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then %>
		$("#divSearch").css("height", "<% = xSingleHeight + 56 %>px");
		<% End If %>
		break;
	}
	asjChangeKikanFrom();
	asjChangeKikanTo();
}
<%
'************************************************************************
'*	Javascript関数名: asjSetCalender
'*	機能概要		: カレンダーボタン押下時処理
'*	引数			: vCalenderId:カレンダーボタンのID
'*	備考			:
'*  更新履歴		: Rev 12.12.7  No.12_029 [標準対応] 小口現金管理 by 吉村
'************************************************************************
Dim xCalYearFrom
Dim xCalYearTo
	If Trim(CStr(Session("ComType"))) = "1" Then
		xCalYearFrom = 1900
		xCalYearTo = 2999
	Else
		xCalYearFrom = Year(Now) - 2
		xCalYearTo = Year(Now) + 2
	End If
%>
function asjSetCalender(vCalenderId) {
	if (vCalenderId == "idCalender1") {
		csSetCalender("idFromY", "idFromM", "idFromD", "対象期間From", "", asjChangeKikanFrom, "<% = xCalYearFrom %>", "<% = xCalYearTo %>", 100, 180);
	} else if (vCalenderId == "idCalender3") {
		csSetCalender("idToY", "idToM", "idToD", "対象期間To", "", asjChangeKikanTo, "<% = xCalYearFrom %>", "<% = xCalYearTo %>", 100, 180);
	}
}
<%
'************************************************************************
'*	Javascript関数名: asjChangeKikanFrom
'*	機能概要		: 対象期間Fromセレクト変更時処理
'*	引数			: なし
'*	備考			:
'*  更新履歴		: Rev 12.12.7  No.12_029 [標準対応] 小口現金管理 by 吉村
'************************************************************************
%>
function asjChangeKikanFrom() {
	cfSetWeekdayName_ById("idFromY","idFromM","idFromD","idFromYoubi");
}
<%
'************************************************************************
'*	Javascript関数名: asjChangeKikanTo
'*	機能概要		: 対象期間Toセレクト変更時処理
'*	引数			: なし
'*	備考			:
'*  更新履歴		: Rev 12.12.7  No.12_029 [標準対応] 小口現金管理 by 吉村
'************************************************************************
%>
function asjChangeKikanTo() {
	cfSetWeekdayName_ById("idToY","idToM","idToD","idToYoubi");
}
<%
'************************************************************************
'*-----------------------------------
'************************************************************************

'************************************************************************
'*	Javascript関数名: asjAjaxWait_Start
'*	機能概要		: Ajax待ち状態の開始
'*	引数			: なし
'*	備考			:
'*  更新履歴		: Rev 12.12.7  No.12_029 [標準対応] 小口現金管理 by 吉村
'************************************************************************
%>
function asjAjaxWait_Start() {
	$("#Ajax_divWait").show();
	$("#imgReset").hide();
	$("#imgSearchExecute").hide();
	$("#imgSubPrevData").css("visibility", "hidden");
	$("#imgSubNextData").css("visibility", "hidden");
	<%	If Not(cfEqDeviceType(G_CON_DEVICE_SMARTPHONE)) Then '帳票関連 %>
	$("#imgPreview").hide();
	$("#imgPdfBase").hide();
	$("#imgAllDataPdf").css("visibility", "hidden");
	$("#imgSelectDataPdf").css("visibility", "hidden");
	$("#imgDataPdf").css("visibility", "hidden");
	<%	End If '帳票関連-End If %>
}

<%
'************************************************************************
'*	Javascript関数名: asjAjaxWait_End
'*	機能概要		: Ajax待ち状態の解除
'*	引数			: なし
'*	備考			:
'*  更新履歴		: Rev 12.12.7  No.12_029 [標準対応] 小口現金管理 by 吉村
'************************************************************************
%>
function asjAjaxWait_End() {
	$("#Ajax_divWait").hide();
	$("#imgReset").show();
	$("#imgSearchExecute").show();
	$("#imgSubPrevData").css("visibility", $("#report_searchPage_Ajax_ButtonPrevVisible").val());
	$("#imgSubNextData").css("visibility", $("#report_searchPage_Ajax_ButtonNextVisible").val());
	<%	If Not(cfEqDeviceType(G_CON_DEVICE_SMARTPHONE)) Then '帳票関連 %>
	$("#imgPreview").show();
	$("#imgPdfBase").show();
	$("#imgAllDataPdf").css("visibility", "visible");
	$("#imgSelectDataPdf").css("visibility", "visible");
	$("#imgDataPdf").css("visibility", "visible");
	<%	End If '帳票関連-End If %>
}
<%
'************************************************************************
'*-------------------- Ajax処理関数群 -----------------------------------
'************************************************************************

'************************************************************************
'*	Javascript関数名: asjSearchExecuteAjax
'*	機能概要		: 検索実行処理
'*	引数			: dataMap : 送信データMap
'*	備考			:
'*  更新履歴		: Rev 12.12.7  No.12_029 [標準対応] 小口現金管理 by 吉村
'************************************************************************
%>
function asjSearchExecuteAjax(dataMap) {
	<%'Ajax待ち状態 %>
	asjAjaxWait_Start();
	<%'Ajax処理実行  timeoutの設定は3分%>
	$.ajaxSetup({timeout:180000, type:"GET"});
	$("#divResult").load("../tfr150/report_search_Ajax.asp", dataMap, function(text, status) {asjSearchExecuteAjax_CallBack(text, status);});
}
<%
'************************************************************************
'*	Javascript関数名: asjSearchExecuteAjax_CallBack
'*	機能概要		: 検索実行処理(コールバック)
'*	引数			: text:応答テキスト
'*					: status:結果ステータス
'*	備考			:
'*  更新履歴		: Rev 12.12.7  No.12_029 [標準対応] 小口現金管理 by 吉村
'************************************************************************
%>
function asjSearchExecuteAjax_CallBack(text, status) {
	<%'Ajax用ｾｯｼｮﾝﾁｪｯｸ関数 %>
	if (!csSessionCheck_Ajax(text)) {
		return false;
	}
	<%'Ajax待ち状態解除 %>
	asjAjaxWait_End();
	if (status == "success") {
		<%'通信成功 %>
		if ($("#report_search_Ajax_Result").val() == "true") {
			<%'検索処理成功 %>
			if (cfIsSelectBox("selTenpoName")) {
				$("#selTenpoName").change(function(){
					asjPageMoveAjax(0);
				});
				$("#imgSubNextData").css("visibility", "visible");
				$("#imgAllDataPdf").show();
				$("#imgSelectDataPdf").show();
				$("#divBtnMovePage").show();
			} else {
				$("#imgDataPdf").show();
			}
			$("#divControlArea").show();
		} else {
			<%'データなし等のエラー %>
		}
		asjToggleSearchLayer(2);
	} else if (status == "timeout") {
		<%'タイムアウト %>
		$("#divMeisaiMain").html($("#divTimeout").html());
	} else {
		<%'通信失敗 %>
		alert("非同期通信に失敗しました");
		<%	If apblnDebugMode Then %>
		alert(text.substring(text.length - 1000));
		<%	End If %>
	}
}
<%
'************************************************************************
'*	Javascript関数名: asjPageMoveAjax
'*	機能概要		: ページ遷移処理
'*	引数			: vDirection：0:指定データ遷移、-1:前のデータ、1:次のデータ
'*	備考			:
'*  更新履歴		: Rev 12.12.7  No.12_029 [標準対応] 小口現金管理 by 吉村
'************************************************************************
%>
function asjPageMoveAjax(vDirection) {
	var dataMap = {
		 strSessionId			: $("#report_search_Ajax_SessionId").val()
		,strCreateDate			: $("#report_search_Ajax_CreateDate").val()
		,strTenpo				: $("#selTenpoName").val()
		,intMeisaiShutsuryoku	: $("#report_search_Ajax_MeisaiShutsuryoku").val()
		,intShutsuryokuNaiyou	: $("#report_search_Ajax_ShutsuryokuNaiyou").val()
		,strHeitenKitenDay		: $("#idSelect_Common_KitenDay").val()
		,intDirection			: vDirection
	}
	<%'Ajax待ち状態 %>
	asjAjaxWait_Start();
	<%'Ajax処理実行  timeoutの設定は3分%>
	$.ajaxSetup({timeout:180000, type:"GET"});
	$("#divMeisaiMain").load("../tfr150/report_searchPage_Ajax.asp", dataMap, function(text, status) {asjPageMoveAjax_CallBack(text, status);});
}
<%
'************************************************************************
'*	Javascript関数名: asjPageMoveAjax_CallBack
'*	機能概要		: ページ遷移処理(コールバック)
'*	引数			: text:応答テキスト
'*					: status:結果ステータス
'*	備考			:
'*  更新履歴		: Rev 12.12.7  No.12_029 [標準対応] 小口現金管理 by 吉村
'************************************************************************
%>
function asjPageMoveAjax_CallBack(text, status) {
	<%'Ajax用ｾｯｼｮﾝﾁｪｯｸ関数 %>
	if (!csSessionCheck_Ajax(text)) {
		return false;
	}
	<%'Ajax待ち状態解除 %>
	asjAjaxWait_End();
	if (status == "success") {
		<%'通信成功 %>
		if ($("#report_searchPage_Ajax_Result").val() == "true") {
			<%'検索処理成功 %>
			<% If apintFcMode = 1 Or apintFcMode = 2 Then %>
			$("#lblKigyoName").html($("#report_searchPage_Ajax_KigyoName").val());
			<% End If %>
			$("#selTenpoName").val($("#report_searchPage_Ajax_TenpoName").val());
			$("#imgSubPrevData").css("visibility", $("#report_searchPage_Ajax_ButtonPrevVisible").val());
			$("#imgSubNextData").css("visibility", $("#report_searchPage_Ajax_ButtonNextVisible").val());
		} else {
			<%'データなし等のエラー %>
		}
		asjToggleSearchLayer(2);
	} else if (status == "timeout") {
		<%'タイムアウト %>
		$("#divMeisaiMain").html($("#divTimeout").html());
	} else {
		<%'通信失敗 %>
		alert("非同期通信に失敗しました");
		<%	If apblnDebugMode Then %>
		alert(text.substring(text.length - 1000));
		<%	End If %>
	}
}
<%	If Not(cfEqDeviceType(G_CON_DEVICE_SMARTPHONE)) Then '帳票関連 %>
<%
'************************************************************************
'*	Javascript関数名: asjOutputPdfAjax
'*	機能概要		: 帳票出力処理
'*	引数			: dataMap:キーと値の組み合わせ
'*	備考			:
'*  更新履歴		: Rev 12.12.7  No.12_029 [標準対応] 小口現金管理 by 吉村
'************************************************************************
%>
function asjOutputPdfAjax(dataMap) {
	<%'Ajax待ち状態 %>
	asjAjaxWait_Start();
	<%'Ajax処理実行  timeoutの設定は3分%>
	$.ajaxSetup({timeout:180000, type:"GET"});
	$("#divReport").html("");
	$("#divReport").hide("");
	$("#divReport").load("../tfr150/report_pdf_Ajax.asp", dataMap, function(text, status) {asjOutputPdfAjax_CallBack(text, status);});
}
<%
'************************************************************************
'*	Javascript関数名: asjOutputPdfAjax_CallBack
'*	機能概要		: 帳票出力処理(コールバック)
'*	引数			: text:応答テキスト
'*					: status:結果ステータス
'*	備考			:
'*  更新履歴		: Rev 12.12.7  No.12_029 [標準対応] 小口現金管理 by 吉村
'************************************************************************
%>
function asjOutputPdfAjax_CallBack(text, status) {
	<%'Ajax用ｾｯｼｮﾝﾁｪｯｸ関数 %>
	if (!csSessionCheck_Ajax(text)) {
		return false;
	}
	<%'Ajax待ち状態解除 %>
	asjAjaxWait_End();
	if (status == "success") {
		<%'通信成功 %>
	} else if (status == "timeout") {
		<%'タイムアウト %>
		asjToggleSearchLayer(2);
		$("#divResult").show();
		$("#divReport").show("");
		$("#divReport").html($("#divTimeout").html());
	} else {
		<%'通信失敗 %>
		alert("非同期通信に失敗しました");
		<%	If apblnDebugMode Then %>
		alert(text.substring(text.length - 1000));
		<%	End If %>
	}
}
<%	End If '帳票関連-End If %>
<%
End Sub
%>

