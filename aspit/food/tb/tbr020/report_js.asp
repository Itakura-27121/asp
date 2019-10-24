<!-- report_js.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: report_js.asp
'*	機能概要		: 勤怠一覧表：JavaScript出力asp
'*	備考			: 
'*	更新履歴		: Rev 12.2.24 No.303 新勤怠管理 by 吉村
'*          　　    : Rev 12.11.15 iOS6,Android4対応 by 西野、高木
'*					: Rev 15.9.10  №15_035 店舗ごとに部署作成・時間表記対応 by 藤本
'************************************************************************

Sub asCreateJavascript()
'************************************************************************
'*	関数名			: Sub asCreateJavascript
'*	機能概要		: 勤怠一覧表画面のJavaScript定義
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 12.2.24 No.303 新勤怠管理  by 吉村
'*					: Rev 15.9.10  №15_035 店舗ごとに部署作成・時間表記対応 by 藤本
'************************************************************************
Dim xIdx
	'JavaScriptライブラリインポート
	Call csIncludeCommonJavascriptHtmlHeader_FixKeyCookie()
	
	'Cookie使用
	Call csFixKeyCookie()
	
	If apintFcMode = 1 Or apintFcMode = 2 Then
		'企業セレクトを使用
		Call csIncludeKigyoSelectHeader()
	End If
	'店舗セレクト・店舗検索・部署セレクト・管理区分セレクト(企業識別なし版)・従業員検索を使用
	Call csIncludeTenpoSelectHeader()
	Call csIncludeTenpoSearchHeader()
	Call csIncludeBushoSelectHeader_Param("idBushoSelector",False)
	Call csIncludeKanriKubun2SelectHeader()
	Call csIncludeJugyoinSearchHeader_Param(False, apblnDegugMode, True, False)
%>
<script type="text/javascript" src="../../common/javascript/ecl.js"></script>
<script type="text/javascript" src="../../common_t/js_ajax_escape.js"></script>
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
		asjBackToPreUrl();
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
	$("#idSearchJyokenArea input").click(function(){
		asjChangeSearchJyoken(false);
	});
	<%' 管理区分条件ラジオボタン変更時処理 %>
	$("#idKanriKbnTypeArea input").click(function(){
		asjChangeKanriKbnType();
	});
	<%' 打刻差異表示ラジオボタン変更時処理 %>
	$("#idDakokuSaiHyojiArea input").click(function(){
		asjChangeDakokuSaiHyoji();
	});
	<%' リセットボタン押下時処理 %>
	$("#imgReset").click(function(){
		asjReset();
	});
	<%	If apblnSearchSuccess Then %>
	<%' 前のデータボタン押下時処理 %>
	$("#imgSubPrevData").click(function(){
		asjShowMeisai_Ajax($("#selTenpoName").val(), $("#selBushoName").val(), $("#selJyugyoinName").val(), -1);
	});
	<%' 次のデータボタン押下時処理 %>
	$("#imgSubNextData").click(function(){
		asjShowMeisai_Ajax($("#selTenpoName").val(), $("#selBushoName").val(), $("#selJyugyoinName").val(), 1);
	});
	<%' 店舗名セレクト変更時処理 %>
	if (cfIsSelectBox("selTenpoName")) {
		$("#selTenpoName").change(function(){
			asjShowMeisai_Ajax($("#selTenpoName").val(), $("#selBushoName").val(), "", 0);
		});
	}
	<%' 部署名セレクト変更時処理 %>
	if (cfIsSelectBox("selBushoName")) {
		$("#selBushoName").change(function(){
			asjShowMeisai_Ajax($("#selTenpoName").val(), $("#selBushoName").val(), "", 0);
		});
	}
	<%' 従業員セレクト変更時処理 %>
	if (cfIsSelectBox("selJyugyoinName")) {
		$("#selJyugyoinName").change(function(){
			asjShowMeisai_Ajax($("#selTenpoName").val(), "", $("#selJyugyoinName").val(), 0);
		});
	}
	<%' 勤怠入力リンク押下時処理 %>
	$("#idLinkKintaiNyuryoku").click(function(){
		asjMoveKintaiNyuryoku();
	});
	<%' 警告者リンク押下時処理 %>
	$("#idLinkKeikokusha").click(function(){
		asjMoveKeikokusha();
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
'*	更新履歴		: Rev 12.2.24 No.303 新勤怠管理 by 吉村
'************************************************************************
%>
function asjInitialize(vFirst) {
	<%' 検索条件項目の制御 %>
	asjChangeSearchJyoken(vFirst);
	asjChangeKanriKbnType();
	asjChangeDakokuSaiHyoji();
	if (vFirst) {
		<%	If apintPhase = 1 Then %>
		<%' 検索条件表示 %>
		asjToggleSearchLayer(1);
		<%	End If %>
		<%	If apblnSearchSuccess Then %>
		<%' ★Ajaxで明細表示 %>
		<%		If (IsNull(Request("hidCurrentTenpo")) Or Request("hidCurrentTenpo") = "") And (IsNull(apPageInfomation.GetItem("TenpoName")) Or apPageInfomation.GetItem("TenpoName") = "") Then %>
		asjShowMeisai_Ajax("", "", $("#selJyugyoinName").val(), 0);
		<%		Else %>
		asjShowMeisai_Ajax("<% = apTenpoNameSelectVal %>", "", $("#selJyugyoinName").val(), 0);
		<%		End If %>
		<%	End If %>
		
		<%' ボタン表示 %>
		$("#imgSearchExecute").show();
		$("#imgPreview").show();
		$("#imgPdfBase").show();
		<%	If apblnShowBackToPreUrlBtn Then %>
		$("#imgBackToPreUrl").show();
		<%	End If %>
		$("#imgReset").show();
		<%	If apblnSearchSuccess Then %>
		<%		If apblnOutDataSelectable Then '選択が複数 %>
		$("#divBtnMovePage").show();
		$("#imgAllDataPdf").show();
		$("#imgSelectDataPdf").show();
		<%		Else %>
		$("#imgDataPdf").show();
		<%		End If %>
		$("#imgDisplayAll").show();
		<%	End If %>
		$("#idSearchLayer").show();
		<%' 領域表示 %>
		<%	If apblnSearchSuccess Then %>
		$("#divKensakuInfo").show();
		$("#divControlArea").show();
		<%		If (apintFcMode = 0 Or apintFcMode = 1) And (InStr(cfNullToDefault(Request("hidBackUrl"), ""), "tbf05") = 0) Then %>
		$("#idLinkKintaiNyuryoku").show();
		<%		End If %>
		<%		If apintSearchJyoken = 3 And (InStr(cfNullToDefault(Request("hidBackUrl"), ""), "tbr25") = 0) Then %>
		$("#idLinkKeikokusha").show();
		<%		End If %>
		<%	End If %>
	}
}
<%
'************************************************************************
'*	Javascript関数名: asjReset
'*	機能概要		: リセットボタン押下時処理
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 12.2.24 No.303 新勤怠管理 by 吉村
'*					: Rev 15.9.10 №15_035 店舗ごとに部署作成・時間表記対応 by 藤本
'************************************************************************
%>
function asjReset() {
    document.frmMain.reset();
	var xSearchJyoken = "0";
	if (csGetCookie("rdoSearchJyoken") != "") {
		xSearchJyoken = csGetCookie("rdoSearchJyoken");
	}
	if (frmMain.hidSearchJyoken.value != "") {
		xSearchJyoken = frmMain.hidSearchJyoken.value;
	}
	$("input[name=rdoSearchJyoken]").val([xSearchJyoken])
	if (cfIsSelectBox("idKigyoSelector")) {
		if (frmMain.hidKigyoCd.value != "") {
			$("#idKigyoSelector").val(frmMain.hidKigyoCd.value);
		} else {
			$("#idKigyoSelector").val($("#idKigyoSelector>option:first").val());
		}
	}
	if (cfIsSelectBox("idTenpoSelector")) {
		if (frmMain.hidTenpoCd.value != "") {
			if (frmMain.hidTenpoCd.value.indexOf(",") >= 0) {
				$("#idTenpoSelector").val(frmMain.hidTenpoCd.value.split(","));
			} else {
				$("#idTenpoSelector").val(frmMain.hidTenpoCd.value);
			}
		} else {
			$("#idTenpoSelector").val($("#idTenpoSelector>option:first").val());
		}
	}
	if (frmMain.hidBushoCd.value != "") {
		if (frmMain.hidBushoCd.value.indexOf(",") >= 0) {
			$("#idBushoSelector").val(frmMain.hidBushoCd.value.split(","));
		} else {
			$("#idBushoSelector").val(frmMain.hidBushoCd.value);
		}
	} else {
		$("#idBushoSelector").val($("#idBushoSelector>option:first").val());
	}
	if (frmMain.hidKanriKbn.value != "") {
		if (frmMain.hidKanriKbn.value.indexOf(",") >= 0) {
			$("#idKanriKubun2Selector").val(frmMain.hidKanriKbn.value.split(","));
		} else {
			$("#idKanriKubun2Selector").val(frmMain.hidKanriKbn.value);
		}
	} else {
		$("#idKanriKubun2Selector").val($("#idKanriKubun2Selector>option:first").val());
	}
	$("#idKanriKubun2Selector1").val(frmMain.hidKanriKbn1.value);
	$("#idKanriKubun2Selector2").val(frmMain.hidKanriKbn2.value);
	$("#idKanriKubun2Selector3").val(frmMain.hidKanriKbn3.value);
	$("input[name=rdoHyojiShozoku]").val([frmMain.hidHyojiShozoku.value])
	$("#chkOutTani_Busho").attr("checked", false);
	$("#chkOutTani_KanriKbn").attr("checked", false);
	$("input[name=rdoKanriKbnType]").val([frmMain.hidKanriKbnType.value])
	$("input[name=rdoShowShainKbn]").val([frmMain.hidShainKbn.value])
	$("input[name=rdoDakokuSaiHyoji]").val(["0"])
	$("#chkDakokuNashiHyoji").attr("checked", true);
	$("input[name=rdoMeisaiDakokuHyoji]").val(["0"])
	var xJissekiZeroHyoji = "0";
	if (csGetCookie("rdoJissekiZeroHyoji") != "") {
		xJissekiZeroHyoji = csGetCookie("rdoJissekiZeroHyoji");
	}
	$("input[name=rdoJissekiZeroHyoji]").val([xJissekiZeroHyoji]);
	$("#txtJyugyoin").val(frmMain.hidShainCd.value);
	$("#idJyugyoinName").html("");
	asjInitialize(false);
	<%'画面遷移引き継ぎ値で年月日上書き%>
	if (frmMain.hidFromY.value != "") { $("#idFromY").val(frmMain.hidFromY.value); }
	if (frmMain.hidFromM.value != "") { $("#idFromM").val(frmMain.hidFromM.value); }
	if (frmMain.hidFromD.value != "") { $("#idFromD").val(frmMain.hidFromD.value); }
	if (frmMain.hidToY.value != "") { $("#idToY").val(frmMain.hidToY.value); }
	if (frmMain.hidToM.value != "") { $("#idToM").val(frmMain.hidToM.value); }
	if (frmMain.hidToD.value != "") { $("#idToD").val(frmMain.hidToD.value); }
}
<%
'************************************************************************
'*	Javascript関数名: asjSearchExecute
'*	機能概要		: 検索実行ボタン押下時処理
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 12.2.24 No.303 新勤怠管理 by 吉村
'*                  : Rev 15.9.10  №15_035 店舗ごとに部署作成・時間表記対応 by 藤本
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
	csSetCookie("rdoSearchJyoken", $("*[name=rdoSearchJyoken]:checked").val());
	csSetCookie("rdoJissekiZeroHyoji", $("*[name=rdoJissekiZeroHyoji]:checked").val());
	frmMain.hidPhase.value = 2;
	frmMain.submit();
}
<%
'************************************************************************
'*	Javascript関数名: asjPreview
'*	機能概要		: プレビューボタン押下時処理
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 12.2.24   No.303 新勤怠管理  by 吉村
'*          　　    : Rev 12.11.15  iOS6,Android4対応 by 西野、高木
'*                  : Rev 15.9.10   №15_035 店舗ごとに部署作成・時間表記対応 by 藤本
'*                  : Rev 16.12.27  帳票設定不具合対応  by tamura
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
	csSetCookie("rdoSearchJyoken", $("*[name=rdoSearchJyoken]:checked").val());
	csSetCookie("rdoJissekiZeroHyoji", $("*[name=rdoJissekiZeroHyoji]:checked").val());
	asjToggleSearchLayer(1);
	var xintSearchJyoken = $("*[name=rdoSearchJyoken]:checked").val() - 0;
	var xstrKikanFrom = "";
	var xstrKikanTo = "";
	switch (xintSearchJyoken) {
	case 1:
		xstrKikanFrom = $("#idFromY").val() + "/" + $("#idFromM").val();
		break;
	case 2:
		xstrKikanTo = $("#idToY").val() + "/" + $("#idToM").val() + "/" + $("#idToD").val();
	case 3:
		xstrKikanFrom = $("#idFromY").val() + "/" + $("#idFromM").val() + "/" + $("#idFromD").val();
		xstrKikanTo = $("#idToY").val() + "/" + $("#idToM").val() + "/" + $("#idToD").val();
		break;
	case 0:
		xstrKikanFrom = $("#idFromY").val() + "/" + $("#idFromM").val() + "/" + $("#idFromD").val();
		break;
	}
	var xstrTenpo = "0";
	if ($("#idTenpoSelector").size() > 0) {
		xstrTenpo = "," + $("#idTenpoSelector").val();
		if ((xstrTenpo.indexOf(",0,") >= 0)||(xstrTenpo.indexOf("null") >= 0)) {
			xstrTenpo = "0";
			$("#idTenpoSelector").val("0");
		} else {
			xstrTenpo = xstrTenpo.substring(1);
		}
	} else {
		xstrTenpo = frmMain.selTenpo.value;
	}
	var xstrBusho = "," + $("#idBushoSelector").val();
	if (xstrBusho.indexOf(",0,") >= 0) {
		xstrBusho = "0";
	} else {
		xstrBusho = xstrBusho.substring(1);
	}
	var xstrKanriKbn = "," + $("#idKanriKubun2Selector").val();
	if (xstrKanriKbn.indexOf("0,") >= 0) {
		xstrKanriKbn = "0";
	} else {
		xstrKanriKbn = xstrKanriKbn.substring(1);
	}
	
	xHidPage = csGetCookie('hidPage');
	xHidDate = csGetCookie('hidDate');
	xHidTime = csGetCookie('hidTime');
	
	
	var dataMap = {
		 strSessionId			: ""
		,strCreateDate			: ""
		,intSearchJyoken		: xintSearchJyoken
		,strKikanFrom			: xstrKikanFrom
		,strKikanTo				: xstrKikanTo
		,strKigyo				: frmMain.selKigyo.value
		,strTenpo				: xstrTenpo
		,strBusho				: xstrBusho
		,intKanriKbnType		: $("*[name=rdoKanriKbnType]:checked").val()
		,strKanriKbn			: xstrKanriKbn
		,strKanriKbn1			: frmMain.selKanriKbn1.value
		,strKanriKbn2			: frmMain.selKanriKbn2.value
		,strKanriKbn3			: frmMain.selKanriKbn3.value
		,intHyojiShozoku		: $("*[name=rdoHyojiShozoku]:checked").val()
		,intOutTaniBusho		: ($("#chkOutTani_Busho").checked() ? 1 : 0)
		,intOutTaniKanriKbn		: ($("#chkOutTani_KanriKbn").checked() ? 1 : 0)
		,intShowShainKbn		: $("*[name=rdoShowShainKbn]:checked").val()
		,intDakokuSaiHyoji		: $("*[name=rdoDakokuSaiHyoji]:checked").val()
		,intDakokuNashiHyoji	: ($("#chkDakokuNashiHyoji").attr("disabled") == "" && $("#chkDakokuNashiHyoji").checked() ? 1 : 0)
		,strJyugyoin			: frmMain.txtJyugyoin.value
		,strHeitenKitenDay		: $("#idSelect_Common_KitenDay").val()
		,intJissekiZeroHyoji	: $("*[name=rdoJissekiZeroHyoji]:checked").val()
		,hidPage				: xHidPage
		,hidDate				: xHidDate
		,hidTime				: xHidTime
	}
	/*
	alert("intSearchJyoken=[" + xintSearchJyoken + "]" + "\r\n"
		+ "strKikanFrom=[" + xstrKikanFrom + "]" + "\r\n"
		+ "strKikanTo=[" + xstrKikanTo + "]" + "\r\n"
		+ "strKigyo=[" + frmMain.selKigyo.value + "]" + "\r\n"
		+ "strTenpo=[" + xstrTenpo + "]" + "\r\n"
		+ "strBusho=[" + xstrBusho + "]" + "\r\n"
		+ "intKanriKbnType=[" + $("*[name=rdoKanriKbnType]:checked").val() + "]" + "\r\n"
		+ "strKanriKbn=[" + xstrKanriKbn + "]" + "\r\n"
		+ "strKanriKbn1=[" + frmMain.selKanriKbn1.value + "]" + "\r\n"
		+ "strKanriKbn2=[" + frmMain.selKanriKbn2.value + "]" + "\r\n"
		+ "strKanriKbn3=[" + frmMain.selKanriKbn3.value + "]" + "\r\n"
		+ "intHyojiShozoku=[" + $("*[name=rdoHyojiShozoku]:checked").val() + "]" + "\r\n"
		+ "intOutTaniBusho=[" + ($("#chkOutTani_Busho").checked() ? 1 : 0) + "]" + "\r\n"
		+ "intOutTaniKanriKbn=[" + ($("#chkOutTani_KanriKbn").checked() ? 1 : 0) + "]" + "\r\n"
		+ "intShowShainKbn=[" + $("*[name=rdoShowShainKbn]:checked").val() + "]" + "\r\n"
		+ "intHyojiShozoku=[" + $("*[name=rdoDakokuSaiHyoji]:checked").val() + "]" + "\r\n"
		+ "intDakokuSaiHyoji=[" + $("*[name=rdoDakokuSaiHyoji]:checked").val() + "]" + "\r\n"
		+ "intDakokuNashiHyoji=[" + ($("#chkDakokuNashiHyoji").attr("disabled") == "" && $("#chkDakokuNashiHyoji").checked() ? 1 : 0) + "]" + "\r\n"
		+ "strJyugyoin=[" + frmMain.txtJyugyoin.value + "]" + "\r\n"
		+ "hidPage=[" + xHidPage + "]" + "\r\n"
		+ "hidDate=[" + xHidDate + "]" + "\r\n"
		+ "hidTime=[" + xHidTime + "]");
	*/
	
	asjOutputPdf_Ajax(dataMap)
}
<%
'************************************************************************
'*	Javascript関数名: asjValidate
'*	機能概要		: 入力チェック処理
'*	引数			: なし
'*	戻り値			: true:チェックOK、false:チェックNG
'*	備考			:
'*	更新履歴		: Rev 12.2.24 No.303 新勤怠管理 by 吉村
'************************************************************************
%>
function asjValidate() {
	var xSearchJyoken = $("*[name=rdoSearchJyoken]:checked").val() - 0;
	switch (xSearchJyoken){
	case 0:
		<%'日付妥当性チェック%>
		if (!cfValidateIsDate_ById("idFromY","idFromM","idFromD")) {
			return false;
		}
		<%'未来日チェック
		'if (!cfValidateNotFutureDate_ById("idFromY","idFromM","idFromD")) {
		'	return false;
		'}
		%>
		break;
	case 2:
	case 3:
		<%'日付妥当性チェック%>
		if (!cfValidateIsDate_ById("idFromY","idFromM","idFromD")) {
			return false;
		}
		if (!cfValidateIsDate_ById("idToY","idToM","idToD")) {
			return false;
		}
		<%'未来日チェック
		'if (!cfValidateNotFutureDate_ById("idFromY","idFromM","idFromD")) {
		'	return false;
		'}
		%>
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
			alert("設定可能な日付の範囲を超えています。");
			return false;
		}
		break;
	default:
		<%'未来日チェック
		'if (!cfValidateDateCompare_ByVal($("#idFromY").val(),$("#idFromM").val(),1,$("#hidGatsudoY").val(),$("#hidGatsudoM").val(),1)) {
		'	alert("未来データの入力はできません。");
		'	return false;
		'}
		%>
		break;
	}
	if ($("#txtJyugyoin").val() == ""){
		$("#idJyugyoinName").html("")
	} else {
		if ($("#idKigyoSelector").size() > 0) {
			if (cfIsSelectBox("idKigyoSelector") && $("#idKigyoSelector").val() == "0") {
				alert("従業員指定時は企業を選択してください。");
				return false;
			}
		}
		<%'全角から半角へ変更(From)%>
		cfConvertToHankaku_ById("txtJyugyoin");
		<%'数値チェック%>
		if (!cfValidateIsCode_ById("txtJyugyoin")) {
			return false;
		}
		<%'桁数チェック%>
		if (!cfValidateLength_ById("txtJyugyoin", 8)) {
			return false;
		}
	}

    <%'店舗選択必須チェック(店舗ﾛｸﾞｲﾝは除く)'%>
    <% If Not apblnIsTenpo Then %>
        if( $("#idTenpoSelector").val() == null ){
	        alert("店舗を選択してください");
	        return false;
        }
    <% End If %>

	<%'部署選択必須チェック'%>
    if( $("#idBushoSelector").val() == null ){
	    alert("部署を選択してください");
	    return false;
	}

    <%'管理区分選択必須チェック'%>
    if( $("input[name=rdoKanriKbnType]:checked").val() == "0" ){
        if( $("#idKanriKubun2Selector").val() == null ){
            alert("管理区分を選択してください");
            return false;
        }
    }

	return true;
}
<%
'************************************************************************
'*	Javascript関数名: asjBackToPreUrl
'*	機能概要		: 戻るボタン押下時処理
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 12.2.24 No.303 新勤怠管理 by 吉村
'************************************************************************
%>
function asjBackToPreUrl() {
	frmBackToPrePage.submit();
}
<%
'************************************************************************
'*	Javascript関数名: asjToggleSearchLayer
'*	機能概要		: 出力条件指定ボタン押下時処理
'*	引数			: vShowType：0:表示切り替え、1:検索部を表示、2:検索部を非表示
'*	備考			:
'*	更新履歴		: Rev 12.2.24 No.303 新勤怠管理 by 吉村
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
'*	Javascript関数名: asjSetCalender
'*	機能概要		: カレンダーボタン押下時処理
'*	引数			: vCalenderId:カレンダーボタンのID
'*	備考			:
'*	更新履歴		: Rev 12.2.24 No.303 新勤怠管理 by 吉村
'************************************************************************
%>
function asjSetCalender(vCalenderId) {
	if (vCalenderId == "idCalender1") {
		if ($("#rdoSearchJyoken_0").checked()) {
			csSetCalender("idFromY", "idFromM", "idFromD", "対象日", "", asjChangeKikanFrom, "<%=Year(Now)-1%>", "<%=Year(Now)+1%>", 100, 180);
		} else {
			csSetCalender("idFromY", "idFromM", "idFromD", "対象期間From", "", asjChangeKikanFrom, "<%=Year(Now)-1%>", "<%=Year(Now)+1%>", 100, 180);
		}
	} else if (vCalenderId == "idCalender3") {
		csSetCalender("idToY", "idToM", "idToD", "対象期間To", "", asjChangeKikanTo, "<%=Year(Now)-1%>", "<%=Year(Now)+1%>", 100, 180);
	}
}
<%
'************************************************************************
'*	Javascript関数名: asjChangeKikanFrom
'*	機能概要		: 対象期間Fromセレクト変更時処理
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 12.2.24 No.303 新勤怠管理 by 吉村
'************************************************************************
%>
function asjChangeKikanFrom() {
	cfSetWeekdayName_ById("idFromY","idFromM","idFromD","idFromYoubi");
	$("#hidJyugyoinDefaultYear").val($("#idFromY").val());
	$("#hidJyugyoinDefaultMonth").val($("#idFromM").val());
	var xVal = $("input[name=rdoSearchJyoken]:checked").val() - 0;
	switch (xVal) {
	case 0:<%' 日別 %>
	case 2:<%' 従業員別(範囲指定) %>
	case 3:<%' 警告者(範囲指定) %>
		$("#hidJyugyoinDefaultDay").val($("#idFromD").val());
		break;
	default:
		$("#hidJyugyoinDefaultDay").val("01");
	}
}
<%
'************************************************************************
'*	Javascript関数名: asjChangeKikanTo
'*	機能概要		: 対象期間Toセレクト変更時処理
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 12.2.24 No.303 新勤怠管理 by 吉村
'************************************************************************
%>
function asjChangeKikanTo() {
	cfSetWeekdayName_ById("idToY","idToM","idToD","idToYoubi");
}
<%
'************************************************************************
'*	Javascript関数名: asjChangeSearchJyoken
'*	機能概要		: 検索条件ラジオボタン変更時処理
'*	引数			: vFirst：初期表示時フラグ
'*	備考			:
'*	更新履歴		: Rev 12.2.24 No.303 新勤怠管理 by 吉村
'************************************************************************
%>
function asjChangeSearchJyoken(vFirst) {
	$("#idTargetKikanArea_From").hide();
	$("#idTargetKikanArea_From_Day").hide();
	$("#idTargetKikanArea_From_Gatsudo").hide();
	$("#idTargetKikanArea_To").hide();
	$("#idHyojiShozokuArea").hide();
	$("#idOutTaniArea").hide();
	var xVal = $("input[name=rdoSearchJyoken]:checked").val() - 0;
	switch (xVal) {
	case 0:<%' 日別 %>
		if (!vFirst) {
			$("#idFromY").val($("#hidSysDateY").val());
			$("#idFromM").val($("#hidSysDateM").val());
			$("#idFromD").val($("#hidSysDateD").val());
		}
		asjChangeKikanFrom();
		$("#idTargetKikanArea_From").show();
		$("#idTargetKikanArea_From_Day").show();
		$("#lblHyojiShozoku").html("出力単位");
		$("#idOutTaniArea").show();
		$("#idMeisaiDakokuHyojiArea input").removeAttr("disabled");
		break;
	case 1:<%' 従業員別(月度) %>
		if (!vFirst) {
			$("#idFromY").val($("#hidGatsudoY").val());
			$("#idFromM").val($("#hidGatsudoM").val());
		}
		asjChangeKikanFrom();
		$("#idTargetKikanArea_From").show();
		$("#idTargetKikanArea_From_Gatsudo").show();
		$("#lblHyojiShozoku").html("表示所属");
		$("#idHyojiShozokuArea").show();
		$("#idMeisaiDakokuHyojiArea input").attr("disabled", "disabled");
		break;
	case 2:<%' 従業員別(範囲指定) %>
		if (!vFirst) {
			$("#idFromY").val($("#hidGatsudoFromY").val());
			$("#idFromM").val($("#hidGatsudoFromM").val());
			$("#idFromD").val($("#hidGatsudoFromD").val());
			$("#idToY").val($("#hidSysDateY").val());
			$("#idToM").val($("#hidSysDateM").val());
			$("#idToD").val($("#hidSysDateD").val());
		}
		asjChangeKikanFrom();
		asjChangeKikanTo();
		$("#idTargetKikanArea_From").show();
		$("#idTargetKikanArea_From_Day").show();
		$("#idTargetKikanArea_To").show();
		$("#lblHyojiShozoku").html("表示所属");
		$("#idHyojiShozokuArea").show();
		$("#idMeisaiDakokuHyojiArea input").attr("disabled", "disabled");
		break;
	case 3:<%' 警告者(範囲指定) %>
		if (!vFirst) {
			$("#idFromY").val($("#hidGatsudoFromY").val());
			$("#idFromM").val($("#hidGatsudoFromM").val());
			$("#idFromD").val($("#hidGatsudoFromD").val());
			$("#idToY").val($("#hidSysDateY").val());
			$("#idToM").val($("#hidSysDateM").val());
			$("#idToD").val($("#hidSysDateD").val());
		}
		asjChangeKikanFrom();
		asjChangeKikanTo();
		$("#idTargetKikanArea_From").show();
		$("#idTargetKikanArea_From_Day").show();
		$("#idTargetKikanArea_To").show();
		$("#lblHyojiShozoku").html("表示所属");
		$("#idHyojiShozokuArea").show();
		$("#idMeisaiDakokuHyojiArea input").attr("disabled", "disabled");
		break;
	}
}
<%
'************************************************************************
'*	Javascript関数名: asjChangeKanriKbnType
'*	機能概要		: 管理区分条件ラジオボタン変更時処理
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 12.2.24 No.303 新勤怠管理 by 吉村
'************************************************************************
%>
function asjChangeKanriKbnType() {
	$("#idKanriKubunArea").hide();
	$("#tblKanriKubun123").hide();
	var xVal = $("input[name=rdoKanriKbnType]:checked").val() - 0;
	switch (xVal) {
	case 0:<%' OR %>
		$("#idKanriKubunArea").show();
		break;
	case 1:<%' AND %>
		$("#tblKanriKubun123").show();
		break;
	}
}
<%
'************************************************************************
'*	Javascript関数名: asjChangeDakokuSaiHyoji
'*	機能概要		: 打刻差異表示ラジオボタン変更時処理
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 12.2.24 No.303 新勤怠管理 by 吉村
'************************************************************************
%>
function asjChangeDakokuSaiHyoji() {
	var xVal = $("input[name=rdoDakokuSaiHyoji]:checked").val() - 0;
	switch (xVal) {
	case 0:<%' しない %>
		$("#chkDakokuNashiHyoji").attr("disabled", "disabled");
		break;
	case 1:<%' する %>
		$("#chkDakokuNashiHyoji").removeAttr("disabled");
		break;
	}
}
<%	If apblnSearchSuccess Then %>
<%
'************************************************************************
'*	Javascript関数名: asjMoveKintaiNyuryoku
'*	機能概要		: 勤怠入力リンク押下時処理
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 12.2.24 No.303 新勤怠管理 by 吉村
'************************************************************************
%>
function asjMoveKintaiNyuryoku() {
	asjSetCurrentToBackInfo(frmMovePage_KintaiNyuryoku);
	//if (!confirm("frmMovePage_KintaiNyuryoku.hidKigyoCd.value=[" +frmMovePage_KintaiNyuryoku.hidKigyoCd.value+ "] / frmMovePage_KintaiNyuryoku.hidSelTenpo.value=[" +frmMovePage_KintaiNyuryoku.hidSelTenpo.value+ "]")) return false;
	frmMovePage_KintaiNyuryoku.submit();
}
<%
'************************************************************************
'*	Javascript関数名: asjMoveKeikokusha
'*	機能概要		: 警告者リンク押下時処理
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 12.2.24 No.303 新勤怠管理 by 吉村
'************************************************************************
%>
function asjMoveKeikokusha() {
	asjSetCurrentToBackInfo(frmMovePage_Keikokusha);
	frmMovePage_Keikokusha.hidCurrentTenpo.value = $("#selTenpoName").val();
	frmMovePage_Keikokusha.hidCurrentShainCd.value = $("#selJyugyoinName").val();
	frmMovePage_Keikokusha.submit();
}
<%
'************************************************************************
'*	Javascript関数名: asjSetCurrentToBackInfo
'*	機能概要		: hidBackInfoの値を更新する
'*	引数			: vFormObj：フォームオブジェクト
'*	備考			:
'*	更新履歴		: Rev 12.2.24 No.303 新勤怠管理 by 吉村
'************************************************************************
%>
function asjSetCurrentToBackInfo(vFormObj) {
	var xArray = vFormObj.hidBackInfo.value.split("'");
	var xElemList = new Array("TenpoName", "BushoName", "JyugyoinName");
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
	vFormObj.hidBackInfo.value = xArray.join("'");
}
<%
'************************************************************************
'*	Javascript関数名: asjOutputAllDataPdf
'*	機能概要		: 全データ出力ボタン押下時処理
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 12.2.24   No.303 新勤怠管理 by 吉村
'*                  : Rev 16.12.27  帳票設定不具合対応  by tamura
'************************************************************************
%>
function asjOutputAllDataPdf() {
	xHidPage = csGetCookie('hidPage');
	xHidDate = csGetCookie('hidDate');
	xHidTime = csGetCookie('hidTime');
	var dataMap = {
		 strSessionId			: "<% = apstrSessionId %>"
		,strCreateDate			: "<% = apstrCreateDate %>"
		,intSearchJyoken		: frmMeisai.rdoSearchJyoken.value
		,strKikanFrom			: frmMeisai.hidKikanFrom.value
		,strKikanTo				: frmMeisai.hidKikanTo.value
		,strKigyo				: frmMeisai.selKigyo.value
		,strTenpo				: "0"
		,strBusho				: "0"
		,intKanriKbnType		: frmMeisai.rdoKanriKbnType.value
		,strKanriKbn			: frmMeisai.selKanriKbn.value
		,strKanriKbn1			: frmMeisai.selKanriKbn1.value
		,strKanriKbn2			: frmMeisai.selKanriKbn2.value
		,strKanriKbn3			: frmMeisai.selKanriKbn3.value
		,intHyojiShozoku		: frmMeisai.rdoHyojiShozoku.value
		,intOutTaniBusho		: frmMeisai.chkOutTani_Busho.value
		,intOutTaniKanriKbn		: frmMeisai.chkOutTani_KanriKbn.value
		,intShowShainKbn		: frmMeisai.rdoShowShainKbn.value
		,intDakokuSaiHyoji		: frmMeisai.rdoDakokuSaiHyoji.value
		,intDakokuNashiHyoji	: frmMeisai.chkDakokuNashiHyoji.value
		,strJyugyoin			: ""
		,strHeitenKitenDay		: $("#idSelect_Common_KitenDay").val()
		,intJissekiZeroHyoji	: frmMeisai.rdoJissekiZeroHyoji.value
		,hidPage				: xHidPage
		,hidDate				: xHidDate
		,hidTime				: xHidTime
	}
	asjOutputPdf_Ajax(dataMap)
}
<%
'************************************************************************
'*	Javascript関数名: asjOutputSelectDataPdf
'*	機能概要		: 選択データ出力ボタン押下時処理
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 12.2.24 No.303 新勤怠管理 by 吉村
'*                  : Rev 16.12.27  帳票設定不具合対応  by tamura
'************************************************************************
%>
function asjOutputSelectDataPdf() {
	xHidPage = csGetCookie('hidPage');
	xHidDate = csGetCookie('hidDate');
	xHidTime = csGetCookie('hidTime');
	var dataMap = {
		 strSessionId			: "<% = apstrSessionId %>"
		,strCreateDate			: "<% = apstrCreateDate %>"
		,intSearchJyoken		: frmMeisai.rdoSearchJyoken.value
		,strKikanFrom			: frmMeisai.hidKikanFrom.value
		,strKikanTo				: frmMeisai.hidKikanTo.value
		,strKigyo				: frmMeisai.selKigyo.value
		,strTenpo				: $("#selTenpoName").val()
		,strBusho				: $("#selBushoName").val()
		,intKanriKbnType		: frmMeisai.rdoKanriKbnType.value
		,strKanriKbn			: frmMeisai.selKanriKbn.value
		,strKanriKbn1			: frmMeisai.selKanriKbn1.value
		,strKanriKbn2			: frmMeisai.selKanriKbn2.value
		,strKanriKbn3			: frmMeisai.selKanriKbn3.value
		,intHyojiShozoku		: frmMeisai.rdoHyojiShozoku.value
		,intOutTaniBusho		: frmMeisai.chkOutTani_Busho.value
		,intOutTaniKanriKbn		: frmMeisai.chkOutTani_KanriKbn.value
		,intShowShainKbn		: frmMeisai.rdoShowShainKbn.value
		,intDakokuSaiHyoji		: frmMeisai.rdoDakokuSaiHyoji.value
		,intDakokuNashiHyoji	: frmMeisai.chkDakokuNashiHyoji.value
		,strJyugyoin			: $("#selJyugyoinName").val()
		,strHeitenKitenDay		: $("#idSelect_Common_KitenDay").val()
		,intJissekiZeroHyoji	: frmMeisai.rdoJissekiZeroHyoji.value
		,hidPage				: xHidPage
		,hidDate				: xHidDate
		,hidTime				: xHidTime
	}
	asjOutputPdf_Ajax(dataMap)
}
<%
'************************************************************************
'*	Javascript関数名: asjToggleDetailKintai
'*	機能概要		: 勤怠明細開閉処理
'*	引数			: vIdx ：INDEX(0～13)
'*					: vShow：表示する場合true
'*	備考			:
'*	更新履歴		: Rev 12.2.24 No.303 新勤怠管理 by 吉村
'************************************************************************
%>
function asjToggleDetailKintai(vIdx, vShow) {
	$(".cell_KintaiClosable" + vIdx).toggle(vShow);
	<%'クッキー保存 %>
	asjSaveColumnHideInfo(0, vIdx, vShow);
}
<%
'************************************************************************
'*	Javascript関数名: asjToggleDetailOuenIn
'*	機能概要		: 応援（入）明細開閉処理
'*	引数			: vIdx ：INDEX(0～9)
'*					: vShow：表示する場合true
'*	備考			:
'*	更新履歴		: Rev 12.2.24 No.303 新勤怠管理 by 吉村
'************************************************************************
%>
function asjToggleDetailOuenIn(vIdx, vShow) {
	$(".cell_OuenInClosable" + vIdx).toggle(vShow);
	<%'クッキー保存 %>
	asjSaveColumnHideInfo(1, vIdx, vShow);
}
<%
'************************************************************************
'*	Javascript関数名: asjToggleDetailOuenOut
'*	機能概要		: 応援（出）明細開閉処理
'*	引数			: vIdx ：INDEX(0～9)
'*					: vShow：表示する場合true
'*	備考			:
'*	更新履歴		: Rev 12.2.24 No.303 新勤怠管理 by 吉村
'************************************************************************
%>
function asjToggleDetailOuenOut(vIdx, vShow) {
	$(".cell_OuenOutClosable" + vIdx).toggle(vShow);
	<%'クッキー保存 %>
	asjSaveColumnHideInfo(2, vIdx, vShow);
}
<%
'************************************************************************
'*	Javascript関数名: asjSaveColumnHideInfo
'*	機能概要		: 明細項目の非表示制御をクッキーに保存する
'*	引数			: vType：0:勤怠明細、1:応援（入）、2:応援（出）
'*					: vIdx ：INDEX(0～13)
'*					: vShow：表示する場合true
'*	備考			:
'*	更新履歴		: Rev 12.2.24 No.303 新勤怠管理 by 吉村
'************************************************************************
%>
function asjSaveColumnHideInfo(vType, vIdx, vShow) {
	var xValIdx;
	switch (vType) {
	case 0:
		xValIdx = vIdx;
		break;
	case 1:
		xValIdx = vIdx + 15;
		break;
	case 2:
		xValIdx = vIdx + 27;
		break;
	}
	var xVal = csGetCookie("HideDetail");
	if (xVal.length < 38) {
		xVal = "00000000000000-00000000000-00000000000";
	}
	var newVal = "";
	for (var i = 0; i < 38; i++) {
		if (i == xValIdx) {
			newVal = newVal + (vShow ? "0" : "1");
		} else {
			newVal = newVal + xVal.charAt(i);
		}
	}
	<%'クッキー保存 %>
	csSetCookie("HideDetail", newVal);
}
<%
'************************************************************************
'*	Javascript関数名: asjGetColumnHideInfo
'*	機能概要		: 明細項目の非表示制御をクッキーから取得する
'*	引数			: vType：0:勤怠明細、1:応援（入）、2:応援（出）
'*					: vIdx ：INDEX(0～13)
'*	戻り値			: 表示する場合true
'*	備考			:
'*	更新履歴		: Rev 12.2.24 No.303 新勤怠管理 by 吉村
'************************************************************************
%>
function asjGetColumnHideInfo(vType, vIdx) {
	var xValIdx;
	switch (vType) {
	case 0:
		xValIdx = vIdx;
		break;
	case 1:
		xValIdx = vIdx + 15;
		break;
	case 2:
		xValIdx = vIdx + 27;
		break;
	}
	var xVal = csGetCookie("HideDetail");
	if (xVal == null) {
		return true;
	}
	return (xVal.charAt(xValIdx) != "1");
}
<%
'************************************************************************
'*	Javascript関数名: asjShowMeisai_Ajax
'*	機能概要		: 明細表示処理
'*	引数			: vTenpo：店舗INDEX（初回は""）
'*					: vBusho：部署CD（初回とデータなしからのページ遷移時は""）
'*					: vJyugyoin：従業員CD（""の場合あり）
'*					: vDirection：0:現在の設定で明細更新、-1:前のデータ、1:次のデータ
'*	備考			:
'*	更新履歴		: Rev 12.2.24 No.303 新勤怠管理 by 吉村
'************************************************************************
%>
function asjShowMeisai_Ajax(vTenpo, vBusho, vJyugyoin, vDirection) {
	<% If apintFcMode = 3 Then %>
	if (frmMeisai.txtJyugyoin.value != "") {
		vJyugyoin = frmMeisai.txtJyugyoin.value;
	}
	<% End If %>
	var dataMap = {
		 strSessionId			: "<% = apstrSessionId %>"
		,strCreateDate			: "<% = apstrCreateDate %>"
		,intSearchJyoken		: frmMeisai.rdoSearchJyoken.value
		,strTenpo				: vTenpo
		,strBusho				: vBusho
		,intOutTaniBusho		: frmMeisai.chkOutTani_Busho.value
		,intOutTaniKanriKbn		: frmMeisai.chkOutTani_KanriKbn.value
		,intDakokuSaiHyoji		: frmMeisai.rdoDakokuSaiHyoji.value
		,intDakokuNashiHyoji	: frmMeisai.chkDakokuNashiHyoji.value
		,intMeisaiDakokuHyoji	: frmMeisai.rdoMeisaiDakokuHyoji.value
		,intJissekiZeroHyoji	: frmMeisai.rdoJissekiZeroHyoji.value
		,strJyugyoin			: vJyugyoin
		,intDirection			: vDirection
	}
	<%'アクセス抑制 %>
	$("#imgSubPrevData").css("visibility", "hidden");
	$("#imgSubNextData").css("visibility", "hidden");
	$("#divControlArea").css("visibility", "hidden");
	if (cfIsSelectBox("selTenpoName")) {
		$("#selTenpoName").attr("disabled", "disabled");
	}
	if (cfIsSelectBox("selBushoName")) {
		$("#selBushoName").attr("disabled", "disabled");
	}
	if (cfIsSelectBox("selJyugyoinName")) {
		$("#selJyugyoinName").attr("disabled", "disabled");
	}
	<%'Wait画像表示 %>
	$("#Ajax_divWait").show();
	
	<%'Ajax処理実行  timeoutの設定は3分%>
	$("#divMeisaiMain").html("");
	$.ajaxSetup({timeout:180000, type:"GET"});
	$("#divMeisaiMain").load("../tbr020/report_meisaiAjax.asp", dataMap, function(text, status) {asjShowMeisai_CallBack(text, status);});
}
<%
'************************************************************************
'*	Javascript関数名: asjShowMeisai_CallBack
'*	機能概要		: 明細表示後処理(コールバック)
'*	引数			: text:応答テキスト
'*					: status:結果ステータス
'*	備考			:
'*	更新履歴		: Rev 12.2.24 No.303 新勤怠管理 by 吉村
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
		<% For xIdx = 0 To 13 %>
		asjToggleDetailKintai(<% = xIdx %>, asjGetColumnHideInfo(0, <% = xIdx %>));
		<% Next %>
		<% For xIdx = 0 To 10 %>
		asjToggleDetailOuenIn(<% = xIdx %>, asjGetColumnHideInfo(1, <% = xIdx %>));
		<% Next %>
		<% For xIdx = 0 To 10 %>
		asjToggleDetailOuenOut(<% = xIdx %>, asjGetColumnHideInfo(2, <% = xIdx %>));
		<% Next %>
		$("#divKintaiMeisai").show();
		$("#divOuenInMeisai").show();
		$("#divOuenOutMeisai").show();
		<%'iPad(iOS4)とAndroidタブレット向けおまじない(画面がブチ切れる現象の回避策) %>
		<% If cfEqDeviceType(G_CON_DEVICE_TABLET) Then %>
		$(".PopupBackgroundWrapper").show();
		$(".PopupBackgroundWrapper").hide();
		<% End If %>
		<%' 全項目表示ボタン押下時処理 %>
		$("#imgDisplayAll").click(function(){
			<% For xIdx = 0 To 13 %>
			asjToggleDetailKintai(<% = xIdx %>, true);
			<% Next %>
			<% For xIdx = 0 To 10 %>
			asjToggleDetailOuenIn(<% = xIdx %>, true);
			<% Next %>
			<% For xIdx = 0 To 10 %>
			asjToggleDetailOuenOut(<% = xIdx %>, true);
			<% Next %>
		});
		<% For xIdx = 0 To 13 %>
		<%' 勤怠明細閉じるボタン押下時処理 %>
		$(".imgKintaiClose<% = xIdx %>").click(function(){
			asjToggleDetailKintai(<% = xIdx %>, false);
		});
		<% Next %>
		<% For xIdx = 0 To 10 %>
		<%' 応援（入）明細閉じるボタン押下時処理 %>
		$(".imgOuenInClose<% = xIdx %>").click(function(){
			asjToggleDetailOuenIn(<% = xIdx %>, false);
		});
		<% Next %>
		<% For xIdx = 0 To 10 %>
		<%' 応援（出）明細閉じるボタン押下時処理 %>
		$(".imgOuenOutClose<% = xIdx %>").click(function(){
			asjToggleDetailOuenOut(<% = xIdx %>, false);
		});
		<% Next %>
		<%'アクセス抑制解除 %>
		if (cfIsSelectBox("selTenpoName")) {
			$("#selTenpoName").removeAttr("disabled");
		}
		if (cfIsSelectBox("selBushoName")) {
			$("#selBushoName").removeAttr("disabled");
		}
		if (cfIsSelectBox("selJyugyoinName")) {
			$("#selJyugyoinName").removeAttr("disabled");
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
<%	End If %>
<%
'************************************************************************
'*	Javascript関数名: asjOutputPdf_Ajax
'*	機能概要		: 帳票出力処理
'*	引数			: dataMap:キーと値の組み合わせ
'*	備考			:
'*	更新履歴		: Rev 12.2.24 No.303 新勤怠管理 by 吉村
'************************************************************************
%>
function asjOutputPdf_Ajax(dataMap) {
	<%'Wait画像表示 %>
	$("#Ajax_divWait").show();
	
	<%'Ajax処理実行  timeoutの設定は3分%>
	$("#divReport").html("");
	$("#divReport").hide("");
	$.ajaxSetup({timeout:180000, type:"GET"});
	$("#divReport").load("../tbr020/report_pdfAjax.asp", dataMap, function(text, status) {asjOutputPdf_CallBack(text, status);});
}
<%
'************************************************************************
'*	Javascript関数名: asjOutputPdf_CallBack
'*	機能概要		: 帳票出力後処理(コールバック)
'*	引数			: text:応答テキスト
'*					: status:結果ステータス
'*	備考			:
'*	更新履歴		: Rev 12.2.24 No.303 新勤怠管理 by 吉村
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
'************************************************************************
'*  JS関数名    : afAjaxWaitShow
'*  機能概要    : ajaxWait画像の表示
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.9.10 №15_035 店舗ごとに部署作成・時間表記対応 by 藤本
'************************************************************************
%>
function afAjaxWaitShow() {
    $("#Ajax_divWait").show();
}
<%
'************************************************************************
'*  JS関数名    : afAjaxWaitHide
'*  機能概要    : ajaxWait画像の非表示
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.9.10 №15_035 店舗ごとに部署作成・時間表記対応 by 藤本
'************************************************************************
%>
function afAjaxWaitHide() {
    $("#Ajax_divWait").hide();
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

