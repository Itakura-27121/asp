<!-- report_js.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: report_js.asp
'*	機能概要		: 勤怠集計表(部署)：JavaScript出力asp
'*	備考			: 
'*  更新履歴		: Rev 12.6.11  No.362 新勤怠管理 ４次 by 吉村
'*  　　　　		: Rev 15.9.18 【№15_035】店舗ごとに部署作成・時間表記対応 by 江崎
'************************************************************************

Sub asCreateJavascript()
'************************************************************************
'*	関数名			: Sub asCreateJavascript
'*	機能概要		: 勤怠集計表(部署)画面のJavaScript定義
'*	引数			: なし
'*	備考			:
'*  更新履歴		: Rev 12.6.11  No.362 新勤怠管理 ４次 by 吉村
'************************************************************************
Dim xIdx
	'JavaScriptライブラリインポート
	Call csIncludeCommonJavascriptHtmlHeader()
	
	'Cookie使用
	Call csSetCookie()
	Call csGetCookie()
	
	If apintFcMode = 1 Or apintFcMode = 2 Then
		'企業セレクトを使用
		Call csIncludeKigyoSelectHeader()
	End If
	'店舗セレクト・店舗検索を使用
	Call csIncludeTenpoSelectHeader()
	Call csIncludeTenpoSearchHeader()
%>
<script type="text/javascript" language="JavaScript">
<!--
	history.forward();
	
<%
	If apblnShowActionBtn Then
	'●●●Javascript関数定義ここから
%>
<%'window.onload %>
$(function(){
	<%' 検索実行ボタン押下時処理 %>
	$("#imgSearchExecute").click(function(){
		asjSearchExecute();
	});
	<%' プレビューボタン押下時処理 %>
	$("#imgPreview").click(function(){
		asjPreview();
	});
	<%' 戻るボタン押下時処理 %>
	$("#imgBackToPreUrl").click(function(){
			//asjBackToPreUrl();
	});
	<%' 出力条件指定ボタン押下時処理 %>
	$("#idSearchLayer").click(function(){
		asjToggleSearchLayer(0);
	});
	<%' 対象期間セレクト変更時処理 %>
	$("#idTargetKikanArea_From select, #idTargetKikanArea_From input").change(function(){
		asjChangeKikanFrom(false);
	});
	$("#idTargetKikanArea_To select, #idTargetKikanArea_To input").change(function(){
		asjChangeKikanTo();
	});
	
	<%' 検索条件ラジオボタン変更時処理 %>
	$("#idKikanJyokenArea input").click(function(){
		asjChangeKikanJyoken(false);
	});
	<%' リセットボタン押下時処理 %>
	$("#imgReset").click(function(){
		asjReset();
	});
	<%' 検索処理成功の場合 %>
	<%	If apblnSearchSuccess Then %>
	<%' 前のデータボタン押下時処理 %>
	$("#imgSubPrevData").click(function(){
		asjShowMeisai_Ajax($("#selTenpoName").val(), -1);
	});
	<%' 次のデータボタン押下時処理 %>
	$("#imgSubNextData").click(function(){
		asjShowMeisai_Ajax($("#selTenpoName").val(), 1);
	});
	<%' 店舗名セレクト変更時処理 %>
	if (cfIsSelectBox("selTenpoName")) {
		$("#selTenpoName").change(function(){
			asjShowMeisai_Ajax($("#selTenpoName").val(), 0);
		});
	}
	<%' 勤怠一覧表リンク押下時処理 %>
	$("#idLinkTBR020").click(function(){
		asjMoveTAR020();
	});
	<%' 勤怠集計表(従業員)リンク押下時処理 %>
	$("#idLinkTBR040").click(function(){
		asjMoveTAR040();
	});
	<%' 全データ出力ボタン押下時処理 %>
	$("#imgAllDataPdf").click(function(){
		asjToggleSearchLayer(2);
		window.scroll(0,0);
		asjOutputAllDataPdf();
	});
	<%' 選択データ出力ボタン押下時処理 %>
	$("#imgSelectDataPdf").click(function(){
		asjToggleSearchLayer(2);
		window.scroll(0,0);
		asjOutputSelectDataPdf();
	});
	<%' データ出力ボタン押下時処理 %>
	$("#imgDataPdf").click(function(){
		asjToggleSearchLayer(2);
		window.scroll(0,0);
		asjOutputAllDataPdf();
	});
	<%	End If %>
	
	// 初期処理
	asjInitialize(true);
})
<%
'************************************************************************
'*	Javascript関数名: asjInitialize
'*	機能概要		: 初期処理
'*	引数			: vFirst：初期表示時フラグ
'*	備考			:
'*  更新履歴		: Rev 12.6.11  No.362 新勤怠管理 ４次 by 吉村
'************************************************************************
%>
function asjInitialize(vFirst) {
	<%' 検索条件項目の制御 %>
	asjChangeKikanJyoken(vFirst)
	if (vFirst) {
		<%	If apintPhase = 1 Then %>
		<%' 検索条件表示 %>
		asjToggleSearchLayer(1);
		<%	End If %>
		
		<%' ボタン表示 %>
		$("#imgSearchExecute").show();
		$("#imgPreview").show();
		$("#imgPdfBase").show();
		$("#idSearchLayer").show();
		
		<%	If apblnSearchSuccess Then %>
		<%' ★Ajaxで明細表示 %>
		var xTenpo = ""
		if (cfIsSelectBox("selTenpoName")) {
			xTenpo = $("#selTenpoName").val();
		}
		asjShowMeisai_Ajax(xTenpo, 0);
		
		<%' 帳票出力関連ボタン・領域表示 %>
		<%		If apblnOutDataSelectable Then '選択が複数 %>
		$("#divBtnMovePage").show();
		$("#imgAllDataPdf").show();
		$("#imgSelectDataPdf").show();
		<%		Else %>
		$("#imgDataPdf").show();
		<%		End If %>
		$("#idLinkTBR020").show();
		$("#idLinkTBR040").show();
		$("#divKensakuInfo").show();
		$("#divControlArea").show();
		<%	End If %>
	}
}
<%
'************************************************************************
'*	Javascript関数名: asjReset
'*	機能概要		: リセットボタン押下時処理
'*	引数			: なし
'*	備考			:
'*  更新履歴		: Rev 12.6.11  No.362 新勤怠管理 ４次 by 吉村
'************************************************************************
%>
function asjReset() {
	var xKikanJyoken = "0";
	if (csGetCookie("rdoKikanJyoken") != "") {
		xKikanJyoken = csGetCookie("rdoKikanJyoken");
	}
	$("input[name=rdoKikanJyoken]").val([xKikanJyoken])
	if (cfIsSelectBox("idKigyoSelector")) {
		$("#idKigyoSelector").val($("#idKigyoSelector>option:first").val());
	}
	if (cfIsSelectBox("idTenpoSelector")) {
		$("#idTenpoSelector").val($("#idTenpoSelector>option:first").val());
	}
	$("input[name=rdoShowShainKbn]").val(["9"])
	$("input[name=rdoTenpoPageBreakKbn]").val(["0"])
	asjInitialize(false);
}
<%
'************************************************************************
'*	Javascript関数名: asjSearchExecute
'*	機能概要		: 検索実行ボタン押下時処理
'*	引数			: なし
'*	備考			:
'*  更新履歴		: Rev 12.6.11  No.362 新勤怠管理 ４次 by 吉村
'************************************************************************
%>
function asjSearchExecute() {
	<%'入力チェック %>
	if (!asjValidate()) {
		return false;
	}
	$("#divMeisai").html("");
	$("#imgSearchExecute").hide();
	$("#imgPreview").hide();
	$("#imgPdfBase").hide();
	<%'クッキー保存 %>
	csSetCookie("rdoKikanJyoken", $("*[name=rdoKikanJyoken]:checked").val());
	frmMain.hidPhase.value = 2;
	frmMain.submit();
}
<%
'************************************************************************
'*	Javascript関数名: asjPreview
'*	機能概要		: プレビューボタン押下時処理
'*	引数			: なし
'*	備考			:
'*  更新履歴		: Rev 12.6.11  No.362 新勤怠管理 ４次 by 吉村
'************************************************************************
%>
function asjPreview() {
	<%'入力チェック %>
	if (!asjValidate()) {
		return false;
	}
	$("#imgSearchExecute").hide();
	$("#imgPreview").hide();
	$("#imgPdfBase").hide();
	$("#divWrapMeisai").hide();
	$("#divWrapMeisai").html("<div id='divReport'></div>");
	<%'クッキー保存 %>
	csSetCookie("rdoKikanJyoken", $("*[name=rdoKikanJyoken]:checked").val());
	asjToggleSearchLayer(1);
	var xintKikanJyoken = $("*[name=rdoKikanJyoken]:checked").val() - 0;
	var xstrKikanFrom = "";
	var xstrKikanTo = "";
	switch (xintKikanJyoken) {
	case 0:
		var xTemp = cfGetGetudoDate($("#idFromY").val() + "/" + $("#idFromM").val() + "/01", $("#hidShimeDay").val(), $("#hidGatsudoFlg").val());
		xstrKikanFrom = xTemp.substring(0, 10);
		xstrKikanTo = xTemp.substring(10, 20);
		break;
	case 1:
		xstrKikanFrom = $("#idFromY").val() + "/" + $("#idFromM").val() + "/" + $("#idFromD").val();
		xstrKikanTo = $("#idToY").val() + "/" + $("#idToM").val() + "/" + $("#idToD").val();
		break;
	}
	var xstrKigyo = frmMain.selKigyo.value;
	var xstrTenpo = "0";
	if ($("#idTenpoSelector").size() > 0) {
		xstrTenpo = "," + $("#idTenpoSelector").val();
		if (xstrTenpo.indexOf(",0,") >= 0) {
			xstrTenpo = "0";
		} else {
			xstrTenpo = xstrTenpo.substring(1);
		}
	} else {
		xstrTenpo = frmMain.selTenpo.value;
	}
	var xintShowShainKbn = $("*[name=rdoShowShainKbn]:checked").val();
	var xintTenpoPageBreakKbn = "0";
	if ($("*[name=hidTenpoPageBreakKbn]:checked").size() > 0) {
		xintTenpoPageBreakKbn = $("*[name=hidTenpoPageBreakKbn]:checked").val();
	}
	var xstrHeitenKitenDay = $("#idSelect_Common_KitenDay").val();
	var dataMap = {
	     strSessionId			: ""
		,strCreateDate			: ""
		,strServerName			: ""
		,intKikanJyoken			: xintKikanJyoken
		,strKikanFrom			: xstrKikanFrom
		,strKikanTo				: xstrKikanTo
		,strKigyo				: xstrKigyo
		,strTenpo				: xstrTenpo
		,intShowShainKbn		: xintShowShainKbn
		,intTenpoPageBreakKbn	: xintTenpoPageBreakKbn
		,strHeitenKitenDay		: xstrHeitenKitenDay
	}
	asjOutputPdf_Ajax(dataMap)
}
<%
'************************************************************************
'*	Javascript関数名: asjValidate
'*	機能概要		: 入力チェック処理
'*	引数			: なし
'*	戻り値			: true:チェックOK、false:チェックNG
'*	備考			:
'*  更新履歴		: Rev 12.6.11  No.362 新勤怠管理 ４次 by 吉村
'************************************************************************
%>
function asjValidate() {
	var xVal = $("input[name=rdoKikanJyoken]:checked").val() - 0;
	switch (xVal) {
	case 0:<%' 月度指定 %>
		if (!cfValidateIsNumeric_ById("idFromY")) {
			return false;
		}
		if ($("#idFromY").val() - 1900 < 0) {
			alert("年度の設定が誤っています");
			return false;
		}
		break;
	case 1:<%' 日付範囲指定 %>
		<%'日付妥当性チェック%>
		if (!cfValidateIsDate_ById("idFromY","idFromM","idFromD")) {
			return false;
		}
		if (!cfValidateIsDate_ById("idToY","idToM","idToD")) {
			return false;
		}
		<%'日付比較チェック%>
		if (!cfValidateDateCompare_ById("idFromY","idFromM","idFromD","idToY","idToM","idToD")) {
			return false;
		}
		<%'1か月チェック%>
		var xDateF = new Date($("#idFromY").val() + "/" + $("#idFromM").val() + "/" + $("#idFromD").val());
		var xDateT = new Date($("#idToY").val() + "/" + $("#idToM").val() + "/" + $("#idToD").val());
		xDateF.setMonth(xDateF.getMonth() + 1);
		xDateF.setDate(xDateF.getDate() - 1);
		if (xDateF < xDateT) {
			alert(MSG_ERR019);
			return false;
		}
		break;
	}
	<%'店舗選択チェック%>
	if (cfIsSelectBox("idTenpoSelector")) {
		if ($("#idTenpoSelector").val() == null) {
			alert(cfReplaceMessage(MSG_ERR001, "店舗"));
			return false;
		}
	}
	return true;
}

<%
'************************************************************************
'*	Javascript関数名: asjToggleSearchLayer
'*	機能概要		: 出力条件指定ボタン押下時処理
'*	引数			: vShowType：0:表示切り替え、1:検索部を表示、2:検索部を非表示
'*	備考			:
'*  更新履歴		: Rev 12.6.11  No.362 新勤怠管理 ４次 by 吉村
'************************************************************************
%>
function asjToggleSearchLayer(vShowType) {
	if (vShowType == 0) {
		vShowType = ($("#divKensaku").css("display") == "block") ? 2 : 1;
	}
	if (vShowType == 1) {
		$("#divKensaku").show();
		$(".divMessageHtmlBlock").html("");
		$("#idSearchLayer").attr("src", "<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TB%>");
		$("#idSearchLayer").attr("alt", "出力条件を非表示にします");
		<%'iPad(iOS4)とAndroidタブレット向けおまじない(画面がブチ切れる現象の回避策) %>
		<% If cfEqDeviceType(G_CON_DEVICE_TABLET) Then %>
		$(".PopupBackgroundWrapper").show();
		$(".PopupBackgroundWrapper").hide();
		<% End If %>
	} else {
		$("#divKensaku").hide();
		$("#idSearchLayer").attr("src", "<%=G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TB%>");
		$("#idSearchLayer").attr("alt", "出力条件を表示します");
	}
}
<%
'************************************************************************
'*	Javascript関数名: asjChangeKikanJyoken
'*	機能概要		: 検索条件ラジオボタン変更時処理
'*	引数			: vFirst：初期表示時フラグ
'*	備考			:
'*  更新履歴		: Rev 12.6.11  No.362 新勤怠管理 ４次 by 吉村
'************************************************************************
%>
function asjChangeKikanJyoken(vFirst) {
	$("#idTargetKikanArea_From").hide();
	$("#idTargetKikanArea_From_Day").hide();
	$("#idTargetKikanArea_From_Gatsudo").hide();
	$("#idTargetKikanArea_To").hide();
	var xVal = $("input[name=rdoKikanJyoken]:checked").val() - 0;
	switch (xVal) {
	case 0:<%' 月度指定 %>
		if (vFirst) {
			<%' 月度算出して設定 %>
			<%'alert("cfGetGetudo("+$("#idFromY").val()+", "+$("#idFromM").val()+", "+$("#idFromD").val()+", "+$("#hidShimeDay").val()+", "+$("#hidGatsudoFlg").val()+");"); %>
			var xGetudo = cfGetGetudo($("#idFromY").val(), $("#idFromM").val(), $("#idFromD").val(), $("#hidShimeDay").val(), $("#hidGatsudoFlg").val());
			<%'alert("xGetudo=[" + xGetudo + "]"); %>
			$("#idFromY").val(xGetudo.substring(0, 4));
			$("#idFromM").val(xGetudo.substring(5, 7));
		} else {
			$("#idFromY").val($("#hidGatsudoY").val());
			$("#idFromM").val($("#hidGatsudoM").val());
		}
		$("#idTargetKikanArea_From").show();
		$("#idTargetKikanArea_From_Gatsudo").show();
		break;
	case 1:<%' 日付範囲指定 %>
		if (!vFirst) {
			$("#idFromY").val($("#hidGatsudoFromY").val());
			$("#idFromM").val($("#hidGatsudoFromM").val());
			$("#idFromD").val($("#hidGatsudoFromD").val());
		}
		asjChangeKikanFrom(vFirst);
		$("#idTargetKikanArea_From").show();
		$("#idTargetKikanArea_From_Day").show();
		$("#idTargetKikanArea_To").show();
		break;
	}
}
<%
'************************************************************************
'*	Javascript関数名: asjSetCalender
'*	機能概要		: カレンダーボタン押下時処理
'*	引数			: vCalenderId:カレンダーボタンのID
'*	備考			:
'*  更新履歴		: Rev 12.6.11  No.362 新勤怠管理 ４次 by 吉村
'************************************************************************
Dim xCalYearFrom
Dim xCalYearTo
	If Trim(CStr(Session("ComType"))) = "1" Then
		xCalYearFrom = 1900
		xCalYearTo = 2999
	Else
		xCalYearFrom = Year(Now) - 1
		xCalYearTo = Year(Now) + 1
	End If
%>
function asjSetCalender(vCalenderId) {
	if (vCalenderId == "idCalender1") {
		csSetCalender("idFromY", "idFromM", "idFromD", "対象期間From", "", asjChangeKikanFrom(false), "<% = xCalYearFrom %>", "<% = xCalYearTo %>", 100, 180);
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
'*  更新履歴		: Rev 12.6.11  No.362 新勤怠管理 ４次 by 吉村
'************************************************************************
%>
function asjChangeKikanFrom(vFirst) {
	cfSetWeekdayName_ById("idFromY","idFromM","idFromD","idFromYoubi");
	if( !vFirst ){
		<%'TO日付をFROM日付を起点とした月末に%>
		var xFromDate = $("#idFromY").val() + "/" + cfRight("0" + $("#idFromM").val(), 2) + "/" + cfRight("0" + $("#idFromD").val(), 2)
		var xDate = cfDateAdd("d", - 1, cfDateAdd("m", 1, xFromDate));
		$("#idToY").val(xDate.substring(0, 4));
		$("#idToM").val(xDate.substring(5, 7));
		$("#idToD").val(xDate.substring(8, 10));
	}
	asjChangeKikanTo();
}
<%
'************************************************************************
'*	Javascript関数名: asjChangeKikanTo
'*	機能概要		: 対象期間Toセレクト変更時処理
'*	引数			: なし
'*	備考			:
'*  更新履歴		: Rev 12.6.11  No.362 新勤怠管理 ４次 by 吉村
'************************************************************************
%>
function asjChangeKikanTo() {
	cfSetWeekdayName_ById("idToY","idToM","idToD","idToYoubi");
}
<%
'************************************************************************
'*	Javascript関数名: asjMoveTAR020
'*	機能概要		: 勤怠一覧表リンク押下時処理
'*	引数			: なし
'*	備考			:
'*  更新履歴		: Rev 12.6.11  No.362 新勤怠管理 ４次 by 吉村
'************************************************************************
%>
function asjMoveTAR020() {
	asjSetCurrentToBackInfo();
	frmMovePage.hidSearchJyoken.value = "2"
	frmMovePage.hidCurrentTenpo.value = $("#selTenpoName").val();
	frmMovePage.action = "../../tb/tbr02<% = apintFcMode %>/default.asp";
	frmMovePage.submit();
}
<%
'************************************************************************
'*	Javascript関数名: asjMoveTAR040
'*	機能概要		: 勤怠集計表(従業員)リンク押下時処理
'*	引数			: なし
'*	備考			:
'*  更新履歴		: Rev 12.6.11  No.362 新勤怠管理 ４次 by 吉村
'************************************************************************
%>
function asjMoveTAR040() {
	asjSetCurrentToBackInfo();
	frmMovePage.hidHizuke.value = "2"
	frmMovePage.hidCurrentTenpo.value = $("#selTenpoName").val();
	frmMovePage.action = "../../tb/tbr04<% = apintFcMode %>/default.asp";
	frmMovePage.submit();
}
<%
'************************************************************************
'*	Javascript関数名: asjSetCurrentToBackInfo
'*	機能概要		: frmMovePage.hidBackInfoの値を更新する
'*	引数			: なし
'*	備考			:
'*  更新履歴		: Rev 12.6.11  No.362 新勤怠管理 ４次 by 吉村
'************************************************************************
%>
function asjSetCurrentToBackInfo() {
	var xArray = frmMovePage.hidBackInfo.value.split("'");
	var xElemList = new Array("TenpoName");
	var xFlg;
	var xValue;
	for (xIdx in xElemList) {
		var xElem = xElemList[xIdx];
		xFlg = true;
		if (cfIsSelectBox("sel" + xElem)) {
			xValue = xElem + "=" + $("#sel" + xElem).val();
			for (i = 0; i < xArray.length; i++) {
				if (xArray[i].indexOf(xElem + "=") == 0) {
					xArray[i] = xValue;
					xFlg = false;
					break;
				}
			}
			if (xFlg) {
				xArray.push(xValue);
			}
		}
	}
	frmMovePage.hidBackInfo.value = xArray.join("'");
}
<%
'************************************************************************
'*	Javascript関数名: asjOutputAllDataPdf
'*	機能概要		: 全データ出力ボタン押下時処理
'*	引数			: なし
'*	備考			:
'*  更新履歴		: Rev 12.6.11  No.362 新勤怠管理 ４次 by 吉村
'*  　　　　		: Rev 15.9.18 【№15_035】店舗ごとに部署作成・時間表記対応 by 江崎
'************************************************************************
%>
function asjOutputAllDataPdf() {
	var dataMap = {
		 strSessionId			: "<% = apstrSessionId %>"
		,strCreateDate			: "<% = apstrCreateDate %>"
		,strServerName			: "<% = apstrServerName %>"
		,intKikanJyoken			: frmMeisai.hidKikanJyoken.value
		,strKikanFrom			: frmMeisai.hidKikanFrom.value
		,strKikanTo				: frmMeisai.hidKikanTo.value
		,strKigyo				: frmMeisai.hidKigyo.value
		,strTenpo				: "0"
		,intShowShainKbn		: frmMeisai.hidShowShainKbn.value
		,intTenpoPageBreakKbn	: frmMeisai.hidTenpoPageBreakKbn.value
		,strHeitenKitenDay		: $("#idSelect_Common_KitenDay").val()
	}
	asjOutputPdf_Ajax(dataMap)
}
<%
'************************************************************************
'*	Javascript関数名: asjOutputSelectDataPdf
'*	機能概要		: 選択データ出力ボタン押下時処理
'*	引数			: なし
'*	備考			:
'*  更新履歴		: Rev 12.6.11  No.362 新勤怠管理 ４次 by 吉村
'*  　　　　		: Rev 15.9.18 【№15_035】店舗ごとに部署作成・時間表記対応 by 江崎
'************************************************************************
%>
function asjOutputSelectDataPdf() {
	var dataMap = {
		 strSessionId			: "<% = apstrSessionId %>"
		,strCreateDate			: "<% = apstrCreateDate %>"
		,strServerName			: "<% = apstrServerName %>"
		,intKikanJyoken			: frmMeisai.hidKikanJyoken.value
		,strKikanFrom			: frmMeisai.hidKikanFrom.value
		,strKikanTo				: frmMeisai.hidKikanTo.value
		,strKigyo				: frmMeisai.hidKigyo.value
		,strTenpo				: $("#selTenpoName").val()
		,intShowShainKbn		: frmMeisai.hidShowShainKbn.value
		,intTenpoPageBreakKbn	: frmMeisai.hidTenpoPageBreakKbn.value
		,strHeitenKitenDay		: $("#idSelect_Common_KitenDay").val()
	}
	asjOutputPdf_Ajax(dataMap)
}
<%

'************************************************************************
'*	Javascript関数名: asjShowMeisai_Ajax
'*	機能概要		: 明細表示処理
'*	引数			: vTenpo：店舗INDEX（初回は""）
'*					: vDirection：0:現在の設定で明細更新、-1:前のデータ、1:次のデータ
'*	備考			:
'*  更新履歴		: Rev 12.6.11  No.362 新勤怠管理 ４次 by 吉村
'*  　　　　		: Rev 15.9.18 【№15_035】店舗ごとに部署作成・時間表記対応 by 江崎
'************************************************************************
%>
function asjShowMeisai_Ajax(vTenpo, vDirection) {
	var dataMap = {
		 strSessionId			: "<% = apstrSessionId %>"
		,strCreateDate			: "<% = apstrCreateDate %>"
		,strServerName			: "<% = apstrServerName %>"
		,intKikanJyoken			: frmMeisai.hidKikanJyoken.value
		,strKikanFrom			: frmMeisai.hidKikanFrom.value
		,strKikanTo				: frmMeisai.hidKikanTo.value
		,strKigyo				: frmMeisai.hidKigyo.value
		,strTenpo				: vTenpo
		,intShowShainKbn		: frmMeisai.hidShowShainKbn.value
		,intTenpoPageBreakKbn	: frmMeisai.hidTenpoPageBreakKbn.value
		,strHeitenKitenDay		: $("#idSelect_Common_KitenDay").val()
		,intDirection			: vDirection
	}
	<%'アクセス抑制 %>
	$("#imgSubPrevData").css("visibility", "hidden");
	$("#imgSubNextData").css("visibility", "hidden");
	$("#divControlArea").css("visibility", "hidden");
	if (cfIsSelectBox("selTenpoName")) {
		$("#selTenpoName").attr("disabled", "disabled");
	}
	<%'Wait画像表示 %>
	$("#Ajax_divWait").show();
	
	<%'Ajax処理実行  timeoutの設定は3分%>
	$("#divMeisaiMain").html("");
	$.ajaxSetup({timeout:180000, type:"GET"});
	$("#divMeisaiMain").load("../tbr100/report_meisaiAjax.asp", dataMap, function(text, status) {asjShowMeisai_CallBack(text, status);});
}
<%
'************************************************************************
'*	Javascript関数名: asjShowMeisai_CallBack
'*	機能概要		: 明細表示後処理(コールバック)
'*	引数			: text:応答テキスト
'*					: status:結果ステータス
'*	備考			:
'*  更新履歴		: Rev 12.6.11  No.362 新勤怠管理 ４次 by 吉村
'************************************************************************
%>
function asjShowMeisai_CallBack(text, status) {
	<%'Ajax用ｾｯｼｮﾝﾁｪｯｸ関数 %>
	if (!csSessionCheck_Ajax(text)) {
		return false;
	}
	<%'Wait画像非表示 %>
	$("#Ajax_divWait").hide();
	if (status == "success") {
		<%'通信成功 %>
		<%'iPad(iOS4)とAndroidタブレット向けおまじない(画面がブチ切れる現象の回避策) %>
		<% If cfEqDeviceType(G_CON_DEVICE_TABLET) Then %>
		$(".PopupBackgroundWrapper").show();
		$(".PopupBackgroundWrapper").hide();
		<% End If %>
		<%'アクセス抑制解除 %>
		if (cfIsSelectBox("selTenpoName")) {
			$("#selTenpoName").removeAttr("disabled");
		}
	} else if (status == "timeout") {
		<%'タイムアウト %>
		$("#divMeisaiMain").html($("#divTimeout").html());
	} else {
		<%'通信失敗 %>
		alert("非同期通信に失敗しました");
		<%	If apblnDegugMode Then %>
		alert(text.substring(text.length - 1000));
		<%	End If %>
	}
}
<%
'************************************************************************
'*	Javascript関数名: asjOutputPdf_Ajax
'*	機能概要		: 帳票出力処理
'*	引数			: dataMap:キーと値の組み合わせ
'*	備考			:
'*  更新履歴		: Rev 12.6.11  No.362 新勤怠管理 ４次 by 吉村
'************************************************************************
%>
function asjOutputPdf_Ajax(dataMap) {
	<%'Wait画像表示 %>
	$("#Ajax_divWait").show();
	
	<%'Ajax処理実行  timeoutの設定は3分%>
	$("#divReport").html("");
	$("#divReport").hide("");
	$.ajaxSetup({timeout:180000, type:"GET"});
	$("#divReport").load("../tbr100/report_pdfAjax.asp", dataMap, function(text, status) {asjOutputPdf_CallBack(text, status);});
}
<%
'************************************************************************
'*	Javascript関数名: asjOutputPdf_CallBack
'*	機能概要		: 帳票出力後処理(コールバック)
'*	引数			: text:応答テキスト
'*					: status:結果ステータス
'*	備考			:
'*  更新履歴		: Rev 12.6.11  No.362 新勤怠管理 ４次 by 吉村
'************************************************************************
%>
function asjOutputPdf_CallBack(text, status, idDiv) {
	<%'Ajax用ｾｯｼｮﾝﾁｪｯｸ関数 %>
	if (!csSessionCheck_Ajax(text)) {
		return false;
	}
	<%'Wait画像非表示 %>
	$("#Ajax_divWait").hide();
	$("#imgSearchExecute").show();
	$("#imgPreview").show();
	$("#imgPdfBase").show();
	if (status == "success") {
		<%'通信成功 %>
	} else if (status == "timeout") {
		<%'タイムアウト %>
		asjToggleSearchLayer(2);
		$("#divWrapMeisai").show();
		$("#divReport").show("");
		$("#divReport").html($("#divTimeout").html());
	} else {
		<%'通信失敗 %>
		alert("非同期通信に失敗しました");
		<%	If apblnDegugMode Then %>
		alert(text.substring(text.length - 1000));
		<%	End If %>
	}
}
<%
	End If
	'●●●Javascript関数定義ここまで
%>
//-->
</script>
<%
End Sub
%>

