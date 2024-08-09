<!-- report_js.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: report_js.asp
'*	機能概要		: 売上詳細分析：JavaScript出力asp
'*	備考			: 
'*  更新履歴		: Rev 13.3.28  No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************

'************************************************************************
'*	関数名			: Sub asCreateReportJavascript
'*	機能概要		: 売上詳細分析画面のJavaScript定義
'*	引数			: なし
'*	備考			:
'*  更新履歴		: Rev 13.3.28  No.12_043 虎コーポレーション 新規作成 by 吉村
'*                  : Rev 24.8.9   V2A9-856 iOS17・Android13対応（s-1248） by 堺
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

<% 
'****** 
'*----- モジュールグローバル変数の宣言 
'****** 
%> 
    // 除外日選択リセット確認で[キャンセル]選択済みフラグ
    let xCancelConfirmedFlg = false;
//-->
</script>
<%
End Sub

'************************************************************************
'*	関数名			: Sub asCreateReportJavascript_Sub
'*	機能概要		: 売上詳細分析画面のJavaScript関数定義
'*	引数			: なし
'*	備考			:
'*  更新履歴		: Rev 13.3.28  No.12_043 虎コーポレーション 新規作成 by 吉村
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
'*  更新履歴		: Rev 13.3.28  No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
%>
function asjDefine() {
	<%'検索実行ボタン押下時処理 %>
	$("#imgSearchExecute").click(function(){
		asjSearchExecute();
	});
	<%'プレビュー押下時処理 %>
	$("#imgPreview").click(function(){
		asjPreview();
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
'*  更新履歴		: Rev 13.3.28  No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
%>
function asjInitLoadMain() {
	asjReset();
	$("#imgSearchExecute").show();
	$("#imgPreview").show();
	$("#imgPdfBase").show();
}

<%
'************************************************************************
'*-------------------- 操作系コマンド処理関数群 -------------------------
'************************************************************************

'************************************************************************
'*	Javascript関数名: asjSearchExecute
'*	機能概要		: 検索実行ボタン押下時処理
'*	引数			: なし
'*	備考			:
'*  更新履歴		: Rev 13.3.28  No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
%>
function asjSearchExecute() {
	<%'入力チェック %>
	if (!asjValidate()) {
		return false;
	}
	<%'クッキー保存 %>
	asjSaveCookie();
	
	var xZennenDayList = "";
	$("input.chkZennenDayEnable").each(function(){
		if (!$(this).attr("checked")) {
			if (xZennenDayList != "") {
				xZennenDayList += ","
			}
			xZennenDayList += $(this).attr("name");
		}
	});
	
	var xTounenDayList = "";
	$("input.chkTounenDayEnable").each(function(){
		if (!$(this).attr("checked")) {
			if (xTounenDayList != "") {
				xTounenDayList += ","
			}
			xTounenDayList += $(this).attr("name");
		}
	});
	
	
	<%'Ajax呼び出し%>
	var xTenpoList = asjGetTenpoList();
	var dataMap = {
		 strSessionProcID	: "<% = SESSION("PROCID") %>"
		,strTouGatsudo		: $("#selKikanFromY").val() + "/" + $("#selKikanFromM").val()
		,strZenGatsudo		: ($("#selKikanFromY").val() - 1) + "/" + $("#selKikanFromM").val()
		,intUriage			: $("input[name=rdoUriage]:checked").val()
		,strTenpo			: xTenpoList
		,intShuturyoku		: asjGetShuturyoku()
		,strExWkCreateDate	: $("#hidExWkCreateDate").length ? $("#hidExWkCreateDate").val() : ""
		,strZennenDayList	: xZennenDayList
		,strTounenDayList	: xTounenDayList
	}
	asjSearchExecute_Ajax(dataMap)
}
<%
'************************************************************************
'*	Javascript関数名: asjPreview
'*	機能概要		: プレビューボタン押下時処理
'*	引数			: なし
'*	備考			:
'*  更新履歴		: Rev 13.3.28  No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
%>
function asjPreview() {
	if (!asjValidate()) {
		return;
	}
	<%'クッキー保存 %>
	asjSaveCookie();
	
	var xZennenDayList = "";
	$("input.chkZennenDayEnable").each(function(){
		if (!$(this).attr("checked")) {
			if (xZennenDayList != "") {
				xZennenDayList += ","
			}
			xZennenDayList += $(this).attr("name");
		}
	});
	
	var xTounenDayList = "";
	$("input.chkTounenDayEnable").each(function(){
		if (!$(this).attr("checked")) {
			if (xTounenDayList != "") {
				xTounenDayList += ","
			}
			xTounenDayList += $(this).attr("name");
		}
	});
	<%'Ajax呼び出し%>
	var xTenpoList = asjGetTenpoList();
	var dataMap = {
		 strSessionProcID		: "<% = SESSION("PROCID") %>"
		,strTouGatsudo			: $("#selKikanFromY").val() + "/" + $("#selKikanFromM").val()
		,strZenGatsudo			: ($("#selKikanFromY").val() - 1) + "/" + $("#selKikanFromM").val()
		,intUriage				: $("input[name=rdoUriage]:checked").val()
		,strTenpo				: xTenpoList
		,intShuturyoku			: asjGetShuturyoku()
		,strExWkCreateDate		: $("#hidExWkCreateDate").length ? $("#hidExWkCreateDate").val() : ""
		,strZennenDayList		: xZennenDayList
		,strTounenDayList		: xTounenDayList
		,strWorkCreateDate		: ""
		,strWorkKigyoTenpoCd	: ""
	}
	asjOutputPdf_Ajax(dataMap)
}
<%
'************************************************************************
'*	Javascript関数名: asjValidate
'*	機能概要		: 入力チェック処理
'*	引数			: vIsSettingExcludeDay:売上除外日選択ボタン押下時はtrue
'*	戻り値			: 正常時true、エラー時false
'*	備考			:
'*  更新履歴		: Rev 13.3.28  No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
%>
function asjValidate(vIsSettingExcludeDay) {
	<%	If Trim(CStr(Session("ComType"))) = "1" Then %>
	<%'対象月度：必須チェック、入力チェック%>
	if (!cfValidateIsBlank_ById("selKikanFromY", "対象月度")) {
		return false;
	}
	if (!cfValidateIsNumeric2_ById("selKikanFromY", 4, 0)) {
		return false;
	}
	if (($("#selKikanFromY").val() - 0) < 1900 || ($("#selKikanFromY").val() - 0) > 2999){
		alert("対象月度の設定が誤っています");
		if (!$("#selKikanFromY").attr("disabled")) {
			if (cfEqDeviceType(G_CON_DEVICE_ANDROID)){
				setTimeout(function(){$("#selKikanFromY").focus();}, 600);
			}else{
				$("#selKikanFromY").focus();
			}
		}
		return false;
	}
	<%	End If %>
	<%	If Not(apblnIsTenpo) Then %>
	<%'店舗名：必須チェック%>
	var xTenpoValues = $("#idTenpoSelector").val() || [];
	if (xTenpoValues.length == 0) {
		<%'店舗名を選択してください%>
		alert(cfReplaceMessage(MSG_ERR001, "店舗名"));
		$("#idTenpoSelector").focus();
		return false;
	}
	<%	End If %>
	if (vIsSettingExcludeDay) {
		return true;
	} else {
		<%'売上除外日選択：選択チェック%>
		if ($("#hidExcludeSetting").val() == 1) {
			if ($("input.chkZennenDayEnable:checked").length == 0) {
				asjToggleSearchLayer(2);
				$("#divExcludeSetting").show();
				alert("前年の売上日が全て除外対象になっています。最低１日は有効にしてください。");
				$("input.chkZennenDayEnable:first").focus();
				return false;
			}
			if ($("input.chkTounenDayEnable:checked").length == 0) {
				asjToggleSearchLayer(2);
				$("#divExcludeSetting").show();
				alert("当年の売上日が全て除外対象になっています。最低１日は有効にしてください。");
				$("input.chkTounenDayEnable:first").focus();
				return false;
			}
		}
		return true;
	}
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
'*  更新履歴		: Rev 13.3.28  No.12_043 虎コーポレーション 新規作成 by 吉村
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
'*	Javascript関数名: asjChangeKikanFrom
'*	機能概要		: 対象月度変更時処理
'*	引数			: なし
'*	備考			:
'*  更新履歴		: Rev 13.3.28  No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
%>
function asjChangeKikanFrom() {
	return asjCheckChange();
}
<%
'************************************************************************
'*	Javascript関数名: asjChangeUriage
'*	機能概要		: 表示条件変更時処理
'*	引数			: なし
'*	備考			:
'*  更新履歴		: Rev 13.3.28  No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
%>
function asjChangeUriage() {
	if ($("#hidBackupUriage").val() != $("*[name=rdoUriage]:checked").val()) {
		return asjCheckChange();
	}
}
<%
'************************************************************************
'*	Javascript関数名: asjChangeTenpoSelector
'*	機能概要		: 店舗名変更時処理
'*	引数			: なし
'*	備考			:
'*  更新履歴		: Rev 13.3.28  No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
%>
function asjChangeTenpoSelector() {
	return asjCheckChange();
}
<%
'************************************************************************
'*	Javascript関数名: asjOnOpenTenpoSearchArea
'*	機能概要		: 店舗検索ボタン押下時処理
'*	引数			: なし
'*	備考			:
'*  更新履歴		: Rev 13.3.28  No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
%>
var apOnOpenTenpoSearchAreaFlg = true;
function asjOnOpenTenpoSearchArea() {
	if (asjCheckChange()) {
		cfInitializeTenpoSearchArea();
		// レイヤー表示の初期処理
		agOpenPopupHideIdName = agTenpoSearch_HideIdName;
		// 店舗検索レイヤーを表示
		if ((agTenpoSearch_LayerTop != "") && (agTenpoSearch_LayerLeft != "")) {
			cfOpenPopup("idTenpoSearchArea", agTenpoSearch_LayerTop, agTenpoSearch_LayerLeft);
		} else if (agTenpoSearch_LayerTop != "") {
			cfOpenPopup("idTenpoSearchArea", agTenpoSearch_LayerTop);
		} else if (agTenpoSearch_LayerLeft != "") {
			cfOpenPopup("idTenpoSearchArea", undefined, agTenpoSearch_LayerLeft);
		} else {
			cfOpenPopup("idTenpoSearchArea");
		}
	}
}
<%
'************************************************************************
'*	Javascript関数名: asjCheckChange
'*	機能概要		: 変更許可判定処理
'*	引数			: なし
'*	備考			:
'*  更新履歴		: Rev 13.3.28  No.12_043 虎コーポレーション 新規作成 by 吉村
'*                  : Rev 24.8.9   V2A9-856 iOS17・Android13対応（s-1248） by 堺
'************************************************************************
%>
function asjCheckChange() {
	if ($("#divExcludeSetting").html() != "") {
		if (($("#hidExcludeSetting").val() == 0 && $("#divExcludeSetting").css("display") == "none") || ($("#hidExcludeSettingAjax_Result").val() == 1)) {
			$("#hidExcludeSetting").val(0);
			$("#lblExcludeSetting").html("選択なし");
			$("#divExcludeSetting").html("");
		} else {
			if (xCancelConfirmedFlg) {
				xCancelConfirmedFlg = false;
				return false;
			}
			if (confirm("除外日選択をリセットしますがよろしいですか？")) {
				$("#hidExcludeSetting").val(0);
				$("#lblExcludeSetting").html("選択なし");
				$("#divExcludeSetting").html("");
			} else {
				<% If cfEqDeviceType(G_CON_DEVICE_IOS) Then %>
				setTimeout(asjCancelChange, 600);
				<% Else %>
				asjCancelChange();
				<% End If %>
				return false;
			}
		}
	}
	return true;
}
function asjCancelChange() {
	$("#selKikanFromY").val($("#hidBackupKikanFromY").val());
	$("#selKikanFromM").val($("#hidBackupKikanFromM").val());
	$("input[name=rdoUriage]").val([$("#hidBackupUriage").val()])
	<%	If Not(apblnIsTenpo) Then %>
	$("#idTenpoSelector").val($("#hidBackupTenpo").val().split(","));
	xCancelConfirmedFlg = true;
	<%	End If %>
}
<%
'************************************************************************
'*	Javascript関数名: asjSettingExcludeDay
'*	機能概要		: 売上除外日選択ボタン押下時処理
'*	引数			: なし
'*	備考			:
'*  更新履歴		: Rev 13.3.28  No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
%>
function asjSettingExcludeDay() {
	if (!asjValidate(true)) {
		return;
	}
	if ($("#divExcludeSetting").html() != "" && $("#hidExcludeSettingAjax_Result").val() == 0) {
		asjToggleSearchLayer(2);
		$("#divExcludeSetting").show();
		return;
	}
	$("#hidBackupKikanFromY").val($("#selKikanFromY").val());
	$("#hidBackupKikanFromM").val($("#selKikanFromM").val());
	$("#hidBackupUriage").val($("*[name=rdoUriage]:checked").val());
	<%	If Not(apblnIsTenpo) Then %>
	$("#hidBackupTenpo").val($("#idTenpoSelector").val());
	<%	End If %>
	var xTenpoList = asjGetTenpoList();
	var dataMap = {
		 strSessionProcID	: "<% = SESSION("PROCID") %>"
		,strTouGatsudo		: $("#selKikanFromY").val() + "/" + $("#selKikanFromM").val()
		,strZenGatsudo		: ($("#selKikanFromY").val() - 1) + "/" + $("#selKikanFromM").val()
		,intUriage			: $("input[name=rdoUriage]:checked").val()
		,strTenpo			: xTenpoList
	}
	asjShowExcludeDay_Ajax(dataMap);
}
<%
'************************************************************************
'*	Javascript関数名: asjCaluculateExcludeSetting
'*	機能概要		: 売上除外日選択画面再計算処理
'*	引数			: なし
'*	備考			:
'*  更新履歴		: Rev 13.3.28  No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
%>
function asjCaluculateExcludeSetting() {
	$("#hidZennenDayCount0").val($("input.chkZennenDayType0:checked").length);
	$("#hidZennenDayCount1").val($("input.chkZennenDayType1:checked").length);
	$("#hidZennenDayCount2").val($("input.chkZennenDayType2:checked").length);
	var xZennenKingaku = 0;
	$("input.chkZennenDayEnable:checked").each(function(){
		xZennenKingaku += ($(this).val() - 0);
	});
	$("#hidZennenKingaku").val(xZennenKingaku);
	$("#hidTounenDayCount0").val($("input.chkTounenDayType0:checked").length);
	$("#hidTounenDayCount1").val($("input.chkTounenDayType1:checked").length);
	$("#hidTounenDayCount2").val($("input.chkTounenDayType2:checked").length);
	var xTounenKingaku = 0;
	$("input.chkTounenDayEnable:checked").each(function(){
		xTounenKingaku += ($(this).val() - 0);
	});
	$("#hidTounenKingaku").val(xTounenKingaku);
	$("#lblZennenDayCount-a0").html($("#hidZennenDayCount0").val());
	$("#lblZennenDayCount-a1").html($("#hidZennenDayCount1").val());
	$("#lblZennenDayCount-a2").html($("#hidZennenDayCount2").val());
	$("#lblZennenDayCount-b0").html($("#hidZennenDayCount0").val());
	$("#lblZennenDayCount-b1").html($("#hidZennenDayCount1").val());
	$("#lblZennenDayCount-b2").html($("#hidZennenDayCount2").val());
	$("#lblZennenKingaku").html(cfNumericToCommaString($("#hidZennenKingaku").val()));
	$("#lblTounenDayCount-a0").html($("#hidTounenDayCount0").val());
	$("#lblTounenDayCount-a1").html($("#hidTounenDayCount1").val());
	$("#lblTounenDayCount-a2").html($("#hidTounenDayCount2").val());
	$("#lblTounenDayCount-b0").html($("#hidTounenDayCount0").val());
	$("#lblTounenDayCount-b1").html($("#hidTounenDayCount1").val());
	$("#lblTounenDayCount-b2").html($("#hidTounenDayCount2").val());
	$("#lblTounenKingaku").html(cfNumericToCommaString($("#hidTounenKingaku").val()));
	
	if ($("input.chkZennenDayEnable").length + $("input.chkTounenDayEnable").length > $("input.chkZennenDayEnable:checked").length + $("input.chkTounenDayEnable:checked").length) {
		$("#hidExcludeSetting").val(1);
		$("#lblExcludeSetting").html("選択あり");
	} else {
		$("#hidExcludeSetting").val(0);
		$("#lblExcludeSetting").html("選択なし");
	}
}
<%
'************************************************************************
'*	Javascript関数名: asjResetExcludeSetting
'*	機能概要		: 売上除外日選択画面リセット処理
'*	引数			: なし
'*	備考			:
'*  更新履歴		: Rev 13.3.28  No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
%>
function asjResetExcludeSetting() {
	$(".chkZennenDayEnable").attr("checked", "checked");
	$(".chkTounenDayEnable").attr("checked", "checked");
	asjCaluculateExcludeSetting();
}
<%
'************************************************************************
'*	Javascript関数名: asjSubPrevData
'*	機能概要		: 前のデータボタン押下時処理
'*	引数			: なし
'*	備考			:
'*  更新履歴		: Rev 13.3.28  No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
%>
function asjSubPrevData() {
	<%'Ajax呼び出し%>
	asjShowMeisai_Ajax($("#selTenpoName > option:eq(" + ($("#selTenpoName > option:selected").index() - 1) + ")").val())
}
<%
'************************************************************************
'*	Javascript関数名: asjSubNextData
'*	機能概要		: 次のデータボタン押下時処理
'*	引数			: なし
'*	備考			:
'*  更新履歴		: Rev 13.3.28  No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
%>
function asjSubNextData() {
	<%'Ajax呼び出し%>
	asjShowMeisai_Ajax($("#selTenpoName > option:eq(" + ($("#selTenpoName > option:selected").index() + 1) + ")").val())
}
<%
'************************************************************************
'*	Javascript関数名: asjChangeTenpoName
'*	機能概要		: 店舗名セレクト変更時処理
'*	引数			: なし
'*	備考			:
'*  更新履歴		: Rev 13.3.28  No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
%>
function asjChangeTenpoName() {
	<%'Ajax呼び出し%>
	asjShowMeisai_Ajax($("#selTenpoName").val())
}
<%
'************************************************************************
'*	Javascript関数名: asjAllDataPdf
'*	機能概要		: 全データ出力ボタン/データ出力ボタン押下時処理
'*	引数			: なし
'*	備考			:
'*  更新履歴		: Rev 13.3.28  No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
%>
function asjAllDataPdf() {
	<%'Ajax呼び出し%>
	var dataMap = {
		 strSessionProcID		: "<% = SESSION("PROCID") %>"
		,strWorkCreateDate		: $("#hidWorkCreateDate").val()
		,strWorkKigyoTenpoCd	: ""
		,intUriage				: $("#hidWorkUriage").val()
	}
	asjOutputMeisaiPdf_Ajax(dataMap)
}
<%
'************************************************************************
'*	Javascript関数名: asjSelectDataPdf
'*	機能概要		: 選択データ出力ボタン押下時処理
'*	引数			: なし
'*	備考			:
'*  更新履歴		: Rev 13.3.28  No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
%>
function asjSelectDataPdf() {
	<%'Ajax呼び出し%>
	var dataMap = {
		 strSessionProcID		: "<% = SESSION("PROCID") %>"
		,strWorkCreateDate		: $("#hidWorkCreateDate").val()
		,strWorkKigyoTenpoCd	: $("#selTenpoName").val()
		,intUriage				: $("#hidWorkUriage").val()
	}
	asjOutputMeisaiPdf_Ajax(dataMap)
}

<%
'************************************************************************
'*	Javascript関数名: asjReset
'*	機能概要		: リセットボタン押下時処理
'*	引数			: なし
'*	備考			:
'*  更新履歴		: Rev 13.3.28  No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
%>
function asjReset() {
	frmMain.reset();
	var xrdoUriage = "2";
	if (csGetCookie("rdoUriage") != "") {
		xrdoUriage = csGetCookie("rdoUriage");
	}
	$("input[name=rdoUriage]").val([xrdoUriage]);
	<%	If Not(apblnIsTenpo) Then %>
	var xrdoShuturyoku = "2";
	if (csGetCookie("rdoShuturyoku") != "") {
		xrdoShuturyoku = csGetCookie("rdoShuturyoku");
	}
	$("input[name=rdoShuturyoku]").val([xrdoShuturyoku]);
	<%	End If %>
	$("#hidExcludeSetting").val(0);
	$("#lblExcludeSetting").html("選択なし");
	$("#divExcludeSetting").html("");
}
<%
'************************************************************************
'*	Javascript関数名: asjSaveCookie
'*	機能概要		: クッキー保存処理
'*	引数			: なし
'*	備考			:
'*  更新履歴		: Rev 13.3.28  No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
%>
function asjSaveCookie() {
	csSetCookie("rdoUriage", $("*[name=rdoUriage]:checked").val());
	<%	If Not(apblnIsTenpo) Then %>
	csSetCookie("rdoShuturyoku", asjGetShuturyoku());
	<%	End If %>
}
<%
'************************************************************************
'*	Javascript関数名: asjGetTenpoList
'*	機能概要		: 選択店舗リスト取得処理
'*	引数			: なし
'*	戻り値			: 店舗リスト
'*	備考			:
'*  更新履歴		: Rev 13.3.28  No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
%>
function asjGetTenpoList() {
	<%	If apblnIsTenpo Then %>
	return "0";
	<%	Else %>
	var xTenpoList = ($("#idTenpoSelector").val() || []).join(",");
	if (xTenpoList == "0" || xTenpoList.substr(0,2) == "0,") {
		xTenpoList = "";
		$("#idTenpoSelector>option").each(function(){
			if (xTenpoList != "") {
				xTenpoList += ","
			}
			xTenpoList += $(this).val()
		});
		if (xTenpoList.substr(0,2) == "0,") {
			xTenpoList = xTenpoList.substr(2);
		}
		if (xTenpoList == "") {
			xTenpoList == "0"
		}
	}
	return xTenpoList;
	<%	End If %>
}
<%
'************************************************************************
'*	Javascript関数名: asjGetShuturyoku
'*	機能概要		: 出力内容取得処理
'*	引数			: なし
'*	戻り値			: 出力内容
'*	備考			:
'*  更新履歴		: Rev 13.3.28  No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
%>
function asjGetShuturyoku() {
	<%	If apblnIsTenpo Then %>
	return 0;
	<%	Else %>
	return $("input[name=rdoShuturyoku]:checked").val();
	<%	End If %>
}
<%
'************************************************************************
'*--------------------------- Ajax関数群 --------------------------------
'************************************************************************

'************************************************************************
'*	Javascript関数名: asjShowExcludeDay_Ajax
'*	機能概要		: 売上除外日選択画面表示処理
'*	引数			: dataMap:キーと値の組み合わせ
'*	備考			:
'*  更新履歴		: Rev 13.3.28  No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
%>
function asjShowExcludeDay_Ajax(dataMap) {
	<%'Ajax前処理 %>
	asjAjax_PreProcess(false);
	
	<%'Ajax処理実行  timeoutの設定は3分%>
	$("#divExcludeSetting").html("");
	$.ajaxSetup({timeout:180000, type:"GET"});
	$("#divExcludeSetting").load("../tara20/report_ExcludeSetting_Ajax.asp", dataMap, function(text, status) {asjShowExcludeDay_CallBack(text, status);});
}
<%
'************************************************************************
'*	Javascript関数名: asjShowExcludeDay_CallBack
'*	機能概要		: 売上除外日選択画面表示後処理(コールバック)
'*	引数			: text:応答テキスト
'*					: status:結果ステータス
'*	備考			:
'*  更新履歴		: Rev 13.3.28  No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
%>
function asjShowExcludeDay_CallBack(text, status) {
	<%'Ajax用ｾｯｼｮﾝﾁｪｯｸ関数 %>
	if (!csSessionCheck_Ajax(text)) {
		return false;
	}
	if (status == "success") {
		<%'通信成功 %>
		if ($("#hidExcludeSettingAjax_Result").val() == 0) {
			asjCaluculateExcludeSetting();
		}
		<%	If Not(apblnIsTenpo) Then %>
		if (apOnOpenTenpoSearchAreaFlg) {
			$(".TenpoSearchAreaOpener").unbind("click");
			$(".TenpoSearchAreaOpener").click(asjOnOpenTenpoSearchArea);
			apOnOpenTenpoSearchAreaFlg = false;
		}
		<%	End If %>
		$("#divExcludeSetting").show();
	} else if (status == "timeout") {
		<%'タイムアウト %>
		$("#divExcludeSetting").html($("#divTimeout").html());
		$("#divExcludeSetting").show();
	} else {
		<%'通信失敗 %>
		alert("非同期通信に失敗しました");
		<%	If apblnDebugMode Then %>
		alert(text.substring(text.length - 1000));
		<%	End If %>
	}
	<%'Ajax後処理 %>
	asjAjax_PostProcess();
}
<%
'************************************************************************
'*	Javascript関数名: asjSearchExecute_Ajax
'*	機能概要		: 検索実行処理
'*	引数			: dataMap:キーと値の組み合わせ
'*	備考			:
'*  更新履歴		: Rev 13.3.28  No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
%>
function asjSearchExecute_Ajax(dataMap) {
	<%'Ajax前処理 %>
	asjAjax_PreProcess(true);
	
	<%'Ajax処理実行  timeoutの設定は3分%>
	$("#divResult").html("");
	$.ajaxSetup({timeout:180000, type:"GET"});
	$("#divResult").load("../tara20/report_Search_Ajax.asp", dataMap, function(text, status) {asjSearchExecute_CallBack(text, status);});
}
<%
'************************************************************************
'*	Javascript関数名: asjSearchExecute_CallBack
'*	機能概要		: 検索実行後処理(コールバック)
'*	引数			: text:応答テキスト
'*					: status:結果ステータス
'*	備考			:
'*  更新履歴		: Rev 13.3.28  No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
%>
function asjSearchExecute_CallBack(text, status) {
	<%'Ajax用ｾｯｼｮﾝﾁｪｯｸ関数 %>
	if (!csSessionCheck_Ajax(text)) {
		return false;
	}
	if (status == "success") {
		<%'通信成功 %>
		<%'iPad(iOS4)とAndroidタブレット向けおまじない(画面がブチ切れる現象の回避策) %>
		<% If cfEqDeviceType(G_CON_DEVICE_TABLET) Then %>
		$(".PopupBackgroundWrapper").show();
		$(".PopupBackgroundWrapper").hide();
		<% End If %>
		$("#divResult").show();
	} else if (status == "timeout") {
		<%'タイムアウト %>
		$("#divResult").html($("#divTimeout").html());
		$("#divResult").show();
	} else {
		<%'通信失敗 %>
		alert("非同期通信に失敗しました");
		<%	If apblnDebugMode Then %>
		alert(text.substring(text.length - 1000));
		<%	End If %>
	}
	<%'Ajax後処理 %>
	asjAjax_PostProcess();
}
<%
'************************************************************************
'*	Javascript関数名: asjShowMeisai_Ajax
'*	機能概要		: 明細ページ遷移処理
'*	引数			: vKigyoTenpoCd:企業店舗CD
'*	備考			:
'*  更新履歴		: Rev 13.3.28  No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
%>
function asjShowMeisai_Ajax(vKigyoTenpoCd) {
	var dataMap = {
		 strSessionProcID		: "<% = SESSION("PROCID") %>"
		,strWorkCreateDate		: $("#hidWorkCreateDate").val()
		,strWorkKigyoTenpoCd	: vKigyoTenpoCd
		,strWorkExWkCreateDate	: $("#hidWorkExWkCreateDate").val()
		,blnWorkUniticate		: $("#hidWorkUniticate").val()
		,strWorkTouGatsudo		: $("#hidWorkTouGatsudo").val()
		,strWorkZenGatsudo		: $("#hidWorkZenGatsudo").val()
		,intWorkUriage			: $("#hidWorkUriage").val()
	}
	<%'Ajax前処理 %>
	asjAjax_PreProcess(false);
	
	<%'Ajax処理実行  timeoutの設定は3分%>
	$("#divMeisai").html("");
	$.ajaxSetup({timeout:180000, type:"GET"});
	$("#divMeisai").load("../tara20/report_Meisai_Ajax.asp", dataMap, function(text, status) {asjShowMeisai_CallBack(text, status);});
}
<%
'************************************************************************
'*	Javascript関数名: asjShowMeisai_CallBack
'*	機能概要		: 明細ページ遷移後処理(コールバック)
'*	引数			: text:応答テキスト
'*					: status:結果ステータス
'*	備考			:
'*  更新履歴		: Rev 13.3.28  No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
%>
function asjShowMeisai_CallBack(text, status) {
	<%'Ajax用ｾｯｼｮﾝﾁｪｯｸ関数 %>
	if (!csSessionCheck_Ajax(text)) {
		return false;
	}
	if (status == "success") {
		<%'通信成功 %>
		<%'iPad(iOS4)とAndroidタブレット向けおまじない(画面がブチ切れる現象の回避策) %>
		<% If cfEqDeviceType(G_CON_DEVICE_TABLET) Then %>
		$(".PopupBackgroundWrapper").show();
		$(".PopupBackgroundWrapper").hide();
		<% End If %>
		if ($("#hidWorkTouGatsudoName").val() != "") {
			$("#idTouGatsudoName").html($("#hidWorkTouGatsudoName").val());
		}
		if ($("#hidWorkZenGatsudoName").val() != "") {
			$("#idZenGatsudoName").html($("#hidWorkZenGatsudoName").val());
		}
		$("#selTenpoName").val($("#hidWorkKigyoTenpoCd").val());
		$("#divMeisai").show();
	} else if (status == "timeout") {
		<%'タイムアウト %>
		$("#divMeisai").html($("#divTimeout").html());
		$("#divMeisai").show();
	} else {
		<%'通信失敗 %>
		alert("非同期通信に失敗しました");
		<%	If apblnDebugMode Then %>
		alert(text.substring(text.length - 1000));
		<%	End If %>
	}
	<%'Ajax後処理 %>
	asjAjax_PostProcess();
}
<%
'************************************************************************
'*	Javascript関数名: asjOutputPdf_Ajax
'*	機能概要		: 帳票出力処理
'*	引数			: dataMap:キーと値の組み合わせ
'*	備考			:
'*  更新履歴		: Rev 13.3.28  No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
%>
function asjOutputPdf_Ajax(dataMap, vIsMeisai) {
	<%'Ajax前処理 %>
	asjAjax_PreProcess(true);
	
	<%'Ajax処理実行  timeoutの設定は3分%>
	$("#divReport").html("");
	$("#divReportMeisai").html("");
	$.ajaxSetup({timeout:180000, type:"GET"});
	$("#divReport").load("../tara20/report_Print_Ajax.asp", dataMap, function(text, status) {asjOutputPdf_CallBack(text, status);});
}
<%
'************************************************************************
'*	Javascript関数名: asjOutputPdf_CallBack
'*	機能概要		: 帳票出力後処理(コールバック)
'*	引数			: text:応答テキスト
'*					: status:結果ステータス
'*	備考			:
'*  更新履歴		: Rev 13.3.28  No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
%>
function asjOutputPdf_CallBack(text, status) {
	<%'Ajax用ｾｯｼｮﾝﾁｪｯｸ関数 %>
	if (!csSessionCheck_Ajax(text)) {
		return false;
	}
	if (status == "success") {
		<%'通信成功 %>
		if ($("#hidPrintAjax_PdfName").val() != "") {
			var xUrl = "../tara20/pop_pdf.asp?hidPdfName=" + $("#hidPrintAjax_PdfName").val() + "&hidType=0"
			var xName = ""
			var xOption = "width=900,height=600,left=50,top=50,menubar=no,toolbar=no,location=no,status=no,resizable=yes,scrollbars=no"
			var pdfWindow = window.open(xUrl, xName, xOption);
		} else {
			asjToggleSearchLayer(2);
			$("#divResult").html($("#divReport").html());
			$("#divResult").show();
		}
	} else if (status == "timeout") {
		<%'タイムアウト %>
		asjToggleSearchLayer(2);
		$("#divResult").html($("#divTimeout").html());
		$("#divResult").show();
	} else {
		<%'通信失敗 %>
		alert("非同期通信に失敗しました");
		<%	If apblnDebugMode Then %>
		alert(text.substring(text.length - 1000));
		<%	End If %>
	}
	<%'Ajax後処理 %>
	asjAjax_PostProcess();
}
<%
'************************************************************************
'*	Javascript関数名: asjOutputMeisaiPdf_Ajax
'*	機能概要		: 帳票出力処理（検索後データ）
'*	引数			: dataMap:キーと値の組み合わせ
'*	備考			:
'*  更新履歴		: Rev 13.3.28  No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
%>
function asjOutputMeisaiPdf_Ajax(dataMap, vIsMeisai) {
	<%'Ajax前処理 %>
	asjAjax_PreProcess(false);
	
	<%'Ajax処理実行  timeoutの設定は3分%>
	$("#divReport").html("");
	$("#divReportMeisai").html("");
	$.ajaxSetup({timeout:180000, type:"GET"});
	$("#divReportMeisai").load("../tara20/report_Print_Ajax.asp", dataMap, function(text, status) {asjOutputMeisaiPdf_CallBack(text, status);});
}
<%
'************************************************************************
'*	Javascript関数名: asjOutputMeisaiPdf_CallBack
'*	機能概要		: 帳票出力後処理(コールバック)
'*	引数			: text:応答テキスト
'*					: status:結果ステータス
'*	備考			:
'*  更新履歴		: Rev 13.3.28  No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
%>
function asjOutputMeisaiPdf_CallBack(text, status) {
	<%'Ajax用ｾｯｼｮﾝﾁｪｯｸ関数 %>
	if (!csSessionCheck_Ajax(text)) {
		return false;
	}
	if (status == "success") {
		<%'通信成功 %>
		if ($("#hidPrintAjax_PdfName").val() != "") {
			var xUrl = "../tara20/pop_pdf.asp?hidPdfName=" + $("#hidPrintAjax_PdfName").val() + "&hidType=0"
			var xName = ""
			var xOption = "width=900,height=600,left=50,top=50,menubar=no,toolbar=no,location=no,status=no,resizable=yes,scrollbars=no"
			var pdfWindow = window.open(xUrl, xName, xOption);
		} else {
			$("#divReportMeisai").show();
		}
	} else if (status == "timeout") {
		<%'タイムアウト %>
		asjToggleSearchLayer(2);
		$("#divReportMeisai").html($("#divTimeout").html());
		$("#divReportMeisai").show();
	} else {
		<%'通信失敗 %>
		alert("非同期通信に失敗しました");
		<%	If apblnDebugMode Then %>
		alert(text.substring(text.length - 1000));
		<%	End If %>
	}
	<%'Ajax後処理 %>
	asjAjax_PostProcess();
}
<%
'************************************************************************
'*	Javascript関数名: asjAjax_PreProcess
'*	機能概要		: Ajax前処理でボタンを非表示にする
'*	引数			: vHideResult      :検索結果領域を閉じるか否か
'*	備考			:
'*  更新履歴		: Rev 13.3.28  No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
%>
function asjAjax_PreProcess(vHideResult) {
	<%'ボタン非表示 %>
	$("#imgSearchExecute").hide();
	$("#imgPreview").hide();
	$("#imgPdfBase").hide();
	$("#imgSettingExcludeDay").hide();
	$("#imgSubPrevData").css("visibility", "hidden");
	$("#imgSubNextData").css("visibility", "hidden");
	$("#imgAllDataPdf").css("visibility", "hidden");
	$("#imgSelectDataPdf").css("visibility", "hidden");
	$("#imgDataPdf").css("visibility", "hidden");
	<%'店舗プルダウン非表示 %>
	$("#selTenpoName").css("visibility", "hidden");
	<%'領域非表示 %>
	asjToggleSearchLayer(2);
	$("#divReport").hide();
	$("#divExcludeSetting").hide();
	if (vHideResult) {
		$("#divResult").hide();
	}
	<%'Wait画像表示 %>
	$("#Ajax_divWait").show();
}
<%
'************************************************************************
'*	Javascript関数名: asjAjax_PostProcess
'*	機能概要		: Ajax後処理でボタンを再表示する
'*	引数			: なし
'*	備考			:
'*  更新履歴		: Rev 13.3.28  No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
%>
function asjAjax_PostProcess() {
	<%'Wait画像非表示 %>
	$("#Ajax_divWait").hide();
	<%'ボタン再表示 %>
	$("#imgSearchExecute").show();
	$("#imgPreview").show();
	$("#imgPdfBase").show();
	$("#imgSettingExcludeDay").show();
	if ($("#selTenpoName > option").length > 1) {
		$("#imgSubPrevData").css("visibility", ($("#selTenpoName > option:first").attr("selected")) ? "hidden" : "visible");
		$("#imgSubNextData").css("visibility", ($("#selTenpoName > option:last").attr("selected")) ? "hidden" : "visible");
	}
	$("#imgAllDataPdf").css("visibility", "visible");
	$("#imgSelectDataPdf").css("visibility", ($("#hidWorkTotalError").val() == 1) ? "hidden" : "visible");
	$("#imgDataPdf").css("visibility", ($("#hidWorkTotalError").val() == 1) ? "hidden" : "visible");
	<%'店舗プルダウン再表示 %>
	$("#selTenpoName").css("visibility", "visible");
}

<%
End Sub
%>

