<!-- report_js.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: report_js.asp
'*	機能概要		: 週間管理報告書：JavaScript出力asp
'*	備考			: 
'*  更新履歴		: Rev 13.3.6   No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************

'************************************************************************
'*	関数名			: Sub asCreateReportJavascript
'*	機能概要		: 週間管理報告書画面のJavaScript定義
'*	引数			: なし
'*	備考			:
'*  更新履歴		: Rev 13.3.6   No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
Sub asCreateReportJavascript()
	'JavaScriptライブラリインポート
	Call csIncludeCommonJavascriptHtmlHeader()
	
	'Cookie使用
	Call csSetCookie()
	Call csGetCookie()
	
	'店舗セレクトボックスを利用
	Call csIncludeTenpoSelectHeader()
	'店舗検索レイヤーを利用
	Call csIncludeTenpoSearchHeader()
%>
<script type="text/javascript" language="JavaScript">
<!--
	history.forward();
<%
	If Not(apblnIsError) Then
		'JavaScript関数定義
		Call asCreateReportJavascript_Sub()
	End If
%>
//-->
</script>
<%
End Sub

'************************************************************************
'*	関数名			: Sub asCreateReportJavascript_Sub
'*	機能概要		: 週間管理報告書画面のJavaScript関数定義
'*	引数			: なし
'*	備考			:
'*  更新履歴		: Rev 13.3.6   No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
Sub asCreateReportJavascript_Sub()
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
'*  更新履歴		: Rev 13.3.6   No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
%>
function asjDefine() {
	<%'ダウンロードボタン押下時処理 %>
	$("#imgCmdDownload").click(function(){
		asjDownload();
	});
	<%'タイトル右側ボタン %>
	$("#idSearchLayer").click(function () {
		asjToggleSearchLayer(0);
	});
}
<%
'************************************************************************
'*	Javascript関数名: asjInitLoadMain
'*	機能概要		: 初期読み込み処理
'*	引数			: なし
'*	備考			:
'*  更新履歴		: Rev 13.3.6   No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
%>
function asjInitLoadMain() {
	asjReset();
	$("#imgCmdDownload").show();
}

<%
'************************************************************************
'*-------------------- 操作系コマンド処理関数群 -------------------------
'************************************************************************

'************************************************************************
'*	Javascript関数名: asjDownload
'*	機能概要		: ダウンロード処理呼び出し
'*	引数			: なし
'*	備考			:
'*  更新履歴		: Rev 13.3.6   No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
%>
function asjDownload() {
	if (!asjValidate()) {
		return;
	}
	
	<%'hidden項目への設定とクッキー保存 %>
	$("#hidReportFileCreateDate").val("");
	$("#hidReportFilePath").val("");
	$("#hidReportKikanFrom").val($("#selKikanFromY").val() + "/" + $("#selKikanFromM").val() + "/" + $("#selKikanFromD").val());
	$("#hidReportKikanTo").val($("#selKikanToY").val() + "/" + $("#selKikanToM").val() + "/" + $("#selKikanToD").val());
	$("#hidReportDay").val($("input[name=rdoDay]:checked").val());
	csSetCookie("rdoDay", $("*[name=rdoDay]:checked").val());
	$("#hidReportUriage").val($("input[name=rdoUriage]:checked").val());
	csSetCookie("rdoUriage", $("*[name=rdoUriage]:checked").val());
	<%	If apblnIsTenpo Then %>
	$("#hidReportShuturyoku").val(0);
	csSetCookie("rdoShuturyoku", "0");
	$("#hidReportKingakuKbn").val(1);
	csSetCookie("rdoKingakuKbn", "1");
	<%	Else %>
	$("#hidReportShuturyoku").val($("input[name=rdoShuturyoku]:checked").val());
	csSetCookie("rdoShuturyoku", $("*[name=rdoShuturyoku]:checked").val());
	<%		If apblnExistFcTenpo Then %>
	$("#hidReportKingakuKbn").val($("input[name=rdoKingakuKbn]:checked").val());
	csSetCookie("rdoKingakuKbn", $("*[name=rdoKingakuKbn]:checked").val());
	<%		Else %>
	$("#hidReportKingakuKbn").val(0);
	csSetCookie("rdoKingakuKbn", "0");
	<%		End If %>
	<%	End If %>
	$("#hidReportTenpo").val(($("#idTenpoSelector").val() || []).join(","));
	
	<%'Ajax準備 %>
	$("#imgCmdDownload").hide();
	asjToggleSearchLayer(2);
	$("#divReport").hide();
	<%'Wait画像表示 %>
	$("#Ajax_divWait").show();
	<%'ダウンロード完了待ち合わせ%>
	asjDownload_Wait()
}
<%
'************************************************************************
'*	Javascript関数名: asjDownload_Wait
'*	機能概要		: ダウンロード完了待ち合わせ処理
'*	引数			: なし
'*	備考			:
'*  更新履歴		: Rev 13.3.6   No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
%>
function asjDownload_Wait() {
	var dataMap = {
		 strSessionProcID	: "<% = SESSION("PROCID") %>"
		,strFileCreateDate	: $("#hidReportFileCreateDate").val()
		,strFilePath		: $("#hidReportFilePath").val()
		,strKikanFrom		: $("#hidReportKikanFrom").val()
		,strKikanTo			: $("#hidReportKikanTo").val()
		,intDay				: $("#hidReportDay").val()
		,intUriage			: $("#hidReportUriage").val()
		,intShuturyoku		: $("#hidReportShuturyoku").val()
		,intKingakuKbn		: $("#hidReportKingakuKbn").val()
		,strTenpo			: $("#hidReportTenpo").val()
		,intJinkenCount		: $("#hidReportAjaxJinkenCount").val()
		,intJikantaiCount	: $("#hidReportAjaxJikantaiCount").val()
	}
	<%'ajax設定%>
	$.ajaxSetup({timeout:30000, type:"GET"});
	<%'ajax処理開始%>
	$("#divReport").html("");
	$("#divReport").load("../tara10/report_Print_Ajax.asp", dataMap, function(text, status) {asjDownload_CallBack(text, status);});
}

<%
'************************************************************************
'*	Javascript関数名: asjDownload_CallBack
'*	機能概要		: ダウンロード後処理(コールバック)
'*	引数			: text:応答テキスト
'*					: status:結果ステータス
'*	備考			:
'*  更新履歴		: Rev 13.3.6   No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
%>
function asjDownload_CallBack(text, status) {
	<%'Ajax用ｾｯｼｮﾝﾁｪｯｸ関数 %>
	if (!csSessionCheck_Ajax(text)) {
		return false;
	}
	if (status == "success") {
		<%'通信成功 %>
		var xProgress	= $("#hidReportAjaxProgress").val();
		if (xProgress < 100) {
			<%'待ち合わせ続行 %>
			$("#hidReportFileCreateDate").val($("#hidReportAjaxFileCreateDate").val());
			$("#hidReportFilePath").val($("#hidReportAjaxFilePath").val());
			setTimeout("asjDownload_Wait()", <% = P_CON_INTERVAL_MSEC %>);
			return;
		}
		$("#divReport").show();
	} else if (status == "timeout") {
		<%'タイムアウト %>
		asjToggleSearchLayer(2);
		$("#divReport").show();
		$("#divReport").html($("#divTimeout").html());
	} else {
		<%'通信失敗 %>
		alert("非同期通信に失敗しました");
		<%	If apblnDebugMode Then %>
		alert(text.substring(text.length - 1000));
		<%	End If %>
	}
	<%'Wait画像非表示 %>
	$("#Ajax_divWait").hide();
	$("#imgCmdDownload").show();
}
<%
'************************************************************************
'*	Javascript関数名: asjValidate
'*	機能概要		: 入力チェック処理
'*	引数			: なし
'*	戻り値			: 正常時true、エラー時false
'*	備考			:
'*  更新履歴		: Rev 13.3.6   No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
%>
function asjValidate() {
	<%'対象期間：日付妥当性ﾁｪｯｸ、大小ﾁｪｯｸ、範囲ﾁｪｯｸ%>
	if (!cfValidateIsDate_ById("selKikanFromY", "selKikanFromM", "selKikanFromD")) {
		return false;
	}
	if (!cfValidateIsDate_ById("selKikanToY", "selKikanToM", "selKikanToD")) {
		return false;
	}
	if (!cfValidateDateCompare_ById("selKikanFromY","selKikanFromM","selKikanFromD","selKikanToY","selKikanToM","selKikanToD")) {
		return false;
	}
	var xstrKikanFrom = new Date($("#selKikanFromY").val() + "/" + $("#selKikanFromM").val() + "/" + $("#selKikanFromD").val());
	var xstrKikanTo = new Date($("#selKikanToY").val() + "/" + $("#selKikanToM").val() + "/" + $("#selKikanToD").val());
	if (new Date(cfDateAdd("d", 6, xstrKikanFrom)) < xstrKikanTo) {
		alert("設定可能な日付の範囲を超えています。");
		if (!$("#selKikanToY").attr("disabled")) {
			if (cfEqDeviceType(G_CON_DEVICE_ANDROID)){
				setTimeout(function(){$("#selKikanToY").focus();}, 600);
			}else{
				$("#selKikanToY").focus();
			}
		}
		return false;
	}
	<%	If Not(apblnIsTenpo) Then %>
	<%'店舗名：入力ﾁｪｯｸ、選択数ﾁｪｯｸ%>
	var xTenpoValues = $("#idTenpoSelector").val() || [];
	if (xTenpoValues.length == 0) {
		<%'店舗名を選択してください%>
		alert(cfReplaceMessage(MSG_ERR001, "店舗名"));
		$("#idTenpoSelector").focus();
		return false;
	}
	if ($("#idTenpoSelectoeOption_0").attr("selected")) {
		$("#idTenpoSelector > *").attr("selected","true");
		$("#idTenpoSelectoeOption_0").removeAttr("selected");
		xTenpoValues = $("#idTenpoSelector").val() || [];
	}
	if (xTenpoValues.length > <% = P_CON_TENPO_SEL_MAX %>) {
		<%'店舗名は最大50件まで選択できます%>
		alert(cfReplaceMessage(MSG_ERR011, "店舗名", "<% = P_CON_TENPO_SEL_MAX %>"));
		$("#idTenpoSelector").focus();
		return false;
	}
	<%	End If %>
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
'*  更新履歴		: Rev 13.3.6   No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
%>
function asjToggleSearchLayer(vShowType) {
	if (vShowType == 0) {
		vShowType = ($("#divKensaku").css("display") == "block") ? 2 : 1;
	}
	if (vShowType == 1) {
		$("#divKensaku").show();
		$(".divMessageHtmlBlock").html("");
		$("#idSearchLayer").attr("src", "<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA%>");
		$("#idSearchLayer").attr("alt", "出力条件を非表示にします");
		<%'iPad(iOS4)とAndroidタブレット向けおまじない(画面がブチ切れる現象の回避策) %>
		<% If cfEqDeviceType(G_CON_DEVICE_TABLET) Then %>
		$(".PopupBackgroundWrapper").show();
		$(".PopupBackgroundWrapper").hide();
		<% End If %>
	} else {
		$("#divKensaku").hide();
		$("#idSearchLayer").attr("src", "<%=G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TA%>");
		$("#idSearchLayer").attr("alt", "出力条件を表示します");
	}
}

<%
'************************************************************************
'*	Javascript関数名: asjClickCalenderKikanFrom
'*	機能概要		: カレンダー押下時処理
'*	引数			: なし
'*	備考			:
'*  更新履歴		: Rev 13.3.6   No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
%>
function asjClickCalenderKikanFrom() {
	csSetCalender("selKikanFromY", "selKikanFromM", "selKikanFromD", "対象期間FROM", "", asjChangeKikanFrom, "<%=Year(Now)-URIAGE_YEARRANGE_PREV%>", "<%=Year(Now)%>", 100, 180);
}
<%
'************************************************************************
'*	Javascript関数名: asjClickCalenderKikanTo
'*	機能概要		: カレンダー押下時処理
'*	引数			: なし
'*	備考			:
'*  更新履歴		: Rev 13.3.6   No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
%>
function asjClickCalenderKikanTo() {
	csSetCalender("selKikanToY", "selKikanToM", "selKikanToD", "対象期間TO", "", asjChangeKikanTo, "<%=Year(Now)-URIAGE_YEARRANGE_PREV%>", "<%=Year(Now)%>", 100, 180);
}
<%
'************************************************************************
'*	Javascript関数名: asjChangeKikanFrom
'*	機能概要		: 対象期間FROM変更時処理
'*	引数			: なし
'*	備考			:
'*  更新履歴		: Rev 13.3.6   No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
%>
function asjChangeKikanFrom() {
	cfSetWeekdayName_ById("selKikanFromY","selKikanFromM","selKikanFromD","idKikanFromWeekDay");
	var xstrKikanFrom = $("#selKikanFromY").val() + "/" + $("#selKikanFromM").val() + "/" + $("#selKikanFromD").val();
	var xstrKikanTo = cfDateAdd("d", 6, xstrKikanFrom);
	$("#selKikanToY").val(xstrKikanTo.substr(0, 4));
	$("#selKikanToM").val(xstrKikanTo.substr(5, 2));
	$("#selKikanToD").val(xstrKikanTo.substr(8, 2));
	asjChangeKikanTo();
}
<%
'************************************************************************
'*	Javascript関数名: asjChangeKikanTo
'*	機能概要		: 対象期間TO変更時処理
'*	引数			: なし
'*	備考			:
'*  更新履歴		: Rev 13.3.6   No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
%>
function asjChangeKikanTo() {
	cfSetWeekdayName_ById("selKikanToY","selKikanToM","selKikanToD","idKikanToWeekDay");
}
<%
'************************************************************************
'*	Javascript関数名: asjReset
'*	機能概要		: リセットボタン押下時処理
'*	引数			: なし
'*	備考			:
'*  更新履歴		: Rev 13.3.6   No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
%>
function asjReset() {
	var xrdoDay = "2";
	var xrdoUriage = "2";
	var xrdoShuturyoku = "2";
	var xrdoKingakuKbn = "0";
	if (csGetCookie("rdoDay") != "") {
		xrdoDay = csGetCookie("rdoDay");
	}
	if (csGetCookie("rdoUriage") != "") {
		xrdoUriage = csGetCookie("rdoUriage");
	}
	if (csGetCookie("rdoShuturyoku") != "") {
		xrdoShuturyoku = csGetCookie("rdoShuturyoku");
	}
	if (csGetCookie("rdoKingakuKbn") != "") {
		xrdoKingakuKbn = csGetCookie("rdoKingakuKbn");
	}
	frmMain.reset();
	$("input[name=rdoDay]").val([xrdoDay]);
	$("input[name=rdoUriage]").val([xrdoUriage]);
	$("input[name=rdoShuturyoku]").val([xrdoShuturyoku]);
	$("input[name=rdoKingakuKbn]").val([xrdoKingakuKbn]);
	asjChangeKikanFrom();
}

<%
End Sub
%>

