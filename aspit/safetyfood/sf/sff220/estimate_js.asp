<!-- report_js.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : estimate_js.asp
'*  機能概要    : 見積入力：JavaScript出力asp
'*  備考        : 
'*  更新履歴    : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'*              : Rev 13.9.17  No.13_017 国分(商品検索改修) 見積情報更新後リンクを追加 by 吉村
'*              : Rev 23.3.9   V2A9-419 iOS16・Android12対応(s-1161) by 川上
'*  			: Rev 24.06.17 V2A9-856 iOS17・Android13対応 by メーダーヴィ
'************************************************************************

'************************************************************************
'*	関数名			: Function afIsScrollTopEnabled
'*  機能概要        : JavaScriptでscrollTopを取得できるかどうか判定する。
'*  引数            : なし
'*	戻り値			: scrollTopを取得できる場合True
'*  備考            : iPadでフレームありの場合、スクロールが取れない
'*  更新履歴        : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Function afIsScrollTopEnabled()
	afIsScrollTopEnabled = (cfEqDeviceType(G_CON_DEVICE_PC) Or (cfEqDeviceType(G_CON_DEVICE_TABLET) And Trim(Cstr(Request("hidStartMode"))) <> "1"))
End Function

'************************************************************************
'*	関数名			: Sub asCreateEstimateJavascript
'*  機能概要        : 見積入力画面のJavaScript定義
'*  引数            : なし
'*  備考            :
'*  更新履歴        : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Sub asCreateEstimateJavascript()
	'JavaScriptライブラリインポート
	Call csIncludeCommonJavascriptHtmlHeader()
	
	'得意先検索・量販店検索・メーカー検索・仕入先検索を使用
	Call asIncludeTokuisakiSearchHeader()
	Call asIncludeRyohantenSearchHeader()
	Call asIncludeMakerSearchHeader()
	Call asIncludeShiiresakiSearchHeader()
	
%>
<script type="text/javascript" language="JavaScript">
<!--
	history.forward();
<%
	If Not(apblnIsError) Then
		'JavaScript関数定義
		Call asCreateEstimateJavascript_Sub()
		
		'見積書出力レイヤーJavaScript関数
		Call asCreateEstimateJavascript_PrintEstimate()
		
		'連絡票出力レイヤーJavaScript関数
		Call asCreateEstimateJavascript_PrintRenrakuHyo()
		
		'ダウンロードレイヤー出力JavaScript関数
		Call asCreateEstimateJavascript_PrintDownload()
	End If
%>
//-->
</script>
<%
End Sub

'************************************************************************
'*	関数名			: Sub asCreateEstimateJavascript_Sub
'*  機能概要        : 見積入力画面のJavaScript関数定義
'*  引数            : なし
'*  備考            :
'*  更新履歴        : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Sub asCreateEstimateJavascript_Sub()
%>
var apTmpTop = 0;

$(function(){
	<%'Ajaxエンコーディング用Javascriptの読み込み %>
	var script_tag     = document.createElement("script");
	script_tag.type    = "text/javascript";
	script_tag.src     = "../sff050/ajax.js";
	$("body").append(script_tag);
	
	<%'定義処理 %>
	asjDefine();
	
	<%'初期読み込み処理 %>
	asjInitLoadMain();
})
<%
'************************************************************************
'*  Javascript関数名: asjDefine
'*  機能概要        : 定義処理
'*  引数            : なし
'*  備考            :
'*  更新履歴        : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
%>
function asjDefine() {
	<%' 画像ボタン(img_buttonクラスを保持)押下時処理 %>
	$(".img_button").live("click", function() {
		if ($(this).parent().get(0).className == "divImageBox") {
			asjHideMessage();
		}
		<%'全画像ボタンをdisabled化%>
		$(".img_button").attr("disabled", "true");
		
		<%'name属性からどの画像ボタンが押下されたかを判断%>
		var xName = $(this).attr("name");
		switch (xName) {
		case "imgCmdEstimateInput":
			<%'見積入力ボタン%>
			asjCreateNew();
			break;
		case "imgCmdPrintEstimate":
			<%'見積書発行ボタン%>
			asjOpenPopupPrintEstimateLayer(0, $("#hidEstimateNo").val(), "");
			break;
		case "imgCmdDownload":
			<%'ダウンロードボタン%>
			asjOpenPopupDownloadLayer(0, $("#hidEstimateNo").val(), "");
			break;
		case "imgCmdPrintRenrakuHyo":
			<%'連絡表発行ボタン%>
			asjOpenPopupPrintRenrakuHyoLayer(0, $("#hidEstimateNo").val(), "");
			break;
		case "imgCmdCopy":
			<%'複写登録ボタン%>
			asjCopy();
			break;
		case "imgCmdDelete":
			<%'削除ボタン%>
			asjDelete();
			break;
		case "imgCmdUpdate":
			<%'更新ボタン%>
			asjUpdate();
			break;
		case "imgToggle_H":
		case "imgToggle_M":
			<%'見積情報表示切替ボタン%>
			asjToggleLargeBlock(xName.slice(-1));
			break;
		case "imgClear_H":
			<%'見積ヘッダーのクリアボタン%>
			asjClearHeader();
			break;
		case "imgClear_M":
			<%'見積明細入力レイヤーのクリアボタン%>
			asjClearMeisai();
			break;
		case "imgSaveMeisai":
			<%'見積明細入力レイヤーの一時保存ボタン%>
			asjTempSaveMeisai();
			break;
		}
		
		<%'全画像ボタンのDisabled解除%>
		$(".img_button").removeAttr("disabled");
	});
	
	<%' 見積先選択時処理 %>
	$("*[name=rdoMitsumoriSaki]").live("click", function() {
		asjOnChangeRdoMitsumoriSaki(true);
	});
	
	<%' 採用情報ラジオボタン処理 %>
	$("*[name=rdoSaiyoInfoType]").live("click", function() {
		asjOnChangeSaiyoInfoType();
	});
	
	<%' 担当者検索領域押下時の処理 %>
	$(".TantoSelectAreaOpener").live("click", asjOpenPopupTantoLayer);
	
	<%' cfClosePopupに割り込み %>
	var funcOriginal = cfClosePopup;
	cfClosePopup = function() {
		if ($("#hidInputMeisaiModify").val() == "true") {
			if (!confirm("編集内容は破棄されますがよろしいですか？")) {
				return false;
			}
			$("#hidInputMeisaiModify").val("false");
		}
		funcOriginal();
	}
}
<%
'************************************************************************
'*  Javascript関数名: asjInitLoadMain
'*  機能概要        : 初期読み込み処理
'*  引数            : なし
'*  備考            :
'*  更新履歴        : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
%>
function asjInitLoadMain() {
	if ($("#hidDefaultLastSessionId").val().length > 0 && $("#hidDefaultLastCreateDated").val().length > 0) {
		if (!confirm("前回編集中のデータがあります。続きから編集しますか？")) {
			$("#hidDefaultLastSessionId").val("");
			$("#hidDefaultLastCreateDated").val("");
		}
	}
	var dataMap = {
		 intTransitFlag				: $("#hidDefaultTransitFlag").val()
		,strDefaultEstimateNo		: $("#hidDefaultEstimateNo").val()
		,strDefaultWkCreateDate		: $("#hidDefaultWkCreateDate").val()
		,strDefaultLastSessionId	: $("#hidDefaultLastSessionId").val()
		,strDefaultLastCreateDate	: $("#hidDefaultLastCreateDated").val()
		,strSessionId				: ""
		,strCreateDate				: ""
		,strShiiresakiCd			: ""
		,strEstimateNo				: ""
	}
	asjLoadHeaderData(dataMap);
}

<%
'************************************************************************
'*-------------------- 操作系コマンド処理関数群 -------------------------
'************************************************************************

'************************************************************************
'*  Javascript関数名: asjCreateNew
'*  機能概要        : 新規見積作成開始の処理
'*  引数            : なし
'*  備考            :
'*  更新履歴        : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
%>
function asjCreateNew() {
	if ($("#estimate_Default_Ajax_Result").val() == "true" && ($("#hidIsEditable").val() == "True")) {
		if (!confirm("入力内容が存在する場合、破棄されますがよろしいですか？")) {
			return false;
		}
	}
	var dataMap = {
		 intTransitFlag				: 0
		,strDefaultEstimateNo		: ""
		,strDefaultWkCreateDate		: ""
		,strDefaultLastSessionId	: ""
		,strDefaultLastCreateDate	: ""
		,strSessionId				: ""
		,strCreateDate				: ""
		,strShiiresakiCd			: ""
		,strEstimateNo				: ""
	}
	asjLoadHeaderData(dataMap);
}
<%
'************************************************************************
'*  Javascript関数名: asjDelete
'*  機能概要        : 削除ボタン押下時の処理
'*  引数            : なし
'*  備考            :
'*  更新履歴        : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
%>
function asjDelete() {
	<%'削除してよろしいですか？%>
	if (!confirm(MSG_COMF004)) {
		return false;
	}
	var dataMap = {
		 intTransitFlag				: 8
		,strDefaultEstimateNo		: ""
		,strDefaultWkCreateDate		: ""
		,strDefaultLastSessionId	: ""
		,strDefaultLastCreateDate	: ""
		,strSessionId				: $("#hidSessionId").val()
		,strCreateDate				: $("#hidCreateDate").val()
		,strShiiresakiCd			: $("#hidShiiresakiCd").val()
		,strEstimateNo				: $("#hidEstimateNo").val()
	}
	asjLoadHeaderData(dataMap);
}
<%
'************************************************************************
'*  Javascript関数名: asjUpdate
'*  機能概要        : 更新ボタン押下時の処理
'*  引数            : なし
'*  備考            :
'*  更新履歴        : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
%>
function asjUpdate() {
	if (!asjValidateHeader()) {
		return false;
	}
	asjUpdate_Rest();
}
<%
'*	機能概要: 更新ボタン押下時の処理(残り)
%>
function asjUpdate_Rest() {
	<%'更新してよろしいですか？%>
	if (!confirm(MSG_COMF003)) {
		return false;
	}
	var dataMap = {
		 intTransitFlag				: 9
		,strDefaultEstimateNo		: ""
		,strDefaultWkCreateDate		: ""
		,strDefaultLastSessionId	: ""
		,strDefaultLastCreateDate	: ""
		,strSessionId				: $("#hidSessionId").val()
		,strCreateDate				: $("#hidCreateDate").val()
		,strShiiresakiCd			: $("#hidShiiresakiCd").val()
		,strEstimateNo				: $("#hidEstimateNo").val()
	}
	dataMap = asjAddUpdateHeaderValues(dataMap);
	asjLoadHeaderData(dataMap);
}
<%
'************************************************************************
'*  Javascript関数名: asjCopy
'*  機能概要        : 複写登録ボタン押下時の処理
'*  引数            : なし
'*  備考            :
'*  更新履歴        : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
%>
function asjCopy() {
	var dataMap = {
		 intTransitFlag				: 1
		,strDefaultEstimateNo		: ""
		,strDefaultWkCreateDate		: ""
		,strDefaultLastSessionId	: ""
		,strDefaultLastCreateDate	: ""
		,strSessionId				: $("#hidSessionId").val()
		,strCreateDate				: $("#hidCreateDate").val()
		,strShiiresakiCd			: $("#hidShiiresakiCd").val()
		,strEstimateNo				: $("#hidEstimateNo").val()
		,blnIsEditable				: $("#hidIsEditable").val()
	}
	if ($("#hidIsEditable").val() == "True") {
		if (!confirm("編集内容が存在する場合、破棄されますがよろしいですか？")) {
			return false;
		}
		
		<%'ワークの更新アリ%>
		if (!asjValidateHeaderText()) {
			return false;
		}
		dataMap = asjAddUpdateHeaderValues(dataMap);
	}
	asjLoadHeaderData(dataMap);
}
<%
'*  機能概要        : dataMapへのヘッダ更新情報追加
%>
function asjAddUpdateHeaderValues(dataMap) {
	var xTeishutsuDate = $("#txtTeishutsuYear").val() + "/" + $("#selTeishutsuMonth").val() + "/" + $("#selTeishutsuDay").val();
	var xKijyunDate = $("#txtKijyunYear").val() + "/" + $("#selKijyunMonth").val() + "/" + $("#selKijyunDay").val();
	dataMap["strUpdateHeaderValues_1"]	= $("#selKaikeiTani").val();
	dataMap["strUpdateHeaderValues_2"]	= $("#hidMitsumoriSaki").val();
	dataMap["strUpdateHeaderValues_3"]	= afAjaxSearch_EscapeSJIS($("#txtMitsumoriSakiCd").val());
	dataMap["strUpdateHeaderValues_4"]	= afAjaxSearch_EscapeSJIS($("#txtMitsumoriSakiDispName").val());
	dataMap["strUpdateHeaderValues_5"]	= afAjaxSearch_EscapeSJIS($("#txtTanto").val());
	dataMap["strUpdateHeaderValues_6"]	= afAjaxSearch_EscapeSJIS(xTeishutsuDate);
	dataMap["strUpdateHeaderValues_7"]	= afAjaxSearch_EscapeSJIS(xKijyunDate);
	dataMap["strUpdateHeaderValues_8"]	= afAjaxSearch_EscapeSJIS($("#txtMitsumoriKigen").val());
	dataMap["strUpdateHeaderValues_9"]	= afAjaxSearch_EscapeSJIS($("#txtNouhinBasho").val());
	dataMap["strUpdateHeaderValues_10"] = afAjaxSearch_EscapeSJIS($("#txtShiharaiJyoken").val());
	dataMap["strUpdateHeaderValues_11"] = afAjaxSearch_EscapeSJIS($("#txtJyusho1").val());
	dataMap["strUpdateHeaderValues_12"] = afAjaxSearch_EscapeSJIS($("#txtJyusho2").val());
	dataMap["strUpdateHeaderValues_13"] = afAjaxSearch_EscapeSJIS($("#txtMitsumorishaName").val());
	dataMap["strUpdateHeaderValues_14"] = afAjaxSearch_EscapeSJIS($("#txtMitsumorishaTel").val());
	dataMap["strUpdateHeaderValues_15"] = afAjaxSearch_EscapeSJIS($("#txtMitsumorishaFax").val());
	dataMap["strUpdateHeaderValues_16"] = afAjaxSearch_EscapeSJIS($("#txtMitsumorishaMail").val());
	dataMap["strUpdateHeaderValues_17"] = afAjaxSearch_EscapeSJIS($("#txtTekiyo").val());
	dataMap["strUpdateHeaderValues_18"] = afAjaxSearch_EscapeSJIS($("#txtKeyWord").val());
	dataMap["strUpdateHeaderValues_19"] = ($("#chkHakkoKubun").checked()) ? "1" : "0";
	return dataMap;
}



<%
'************************************************************************
'*-------------------- 明細操作系の処理関数群 ---------------------------
'************************************************************************

'************************************************************************
'*  Javascript関数名: asjUpMeisaiRow
'*  機能概要        : 明細の↑ボタン押下時の処理
'*  引数            : vMeisaiKey：明細行番号
'*  備考            :
'*  更新履歴        : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
%>
function asjUpMeisaiRow(vMeisaiKey) {
	if (!asjValidateHeaderText()) {
		return false;
	}
	var xlngRcdNumber = ($("#hidMeisaiListRcdNumber").val() - <% = P_CON_PAGE_MAX %>);
	var dataMap = {
		 strSessionId		: $("#hidSessionId").val()
		,strCreateDate		: $("#hidCreateDate").val()
		,strShiiresakiCd	: $("#hidShiiresakiCd").val()
		,strEstimateNo		: $("#hidEstimateNo").val()
		,blnIsEditable		: $("#hidIsEditable").val()
		,intEditType		: 1
		,intMeisaiKey		: vMeisaiKey
		,intPageHoukou		: 1
		,lngRcdNumber		: xlngRcdNumber
	}
	dataMap = asjAddUpdateHeaderValues(dataMap);
	asjLoadMeisaiListData(dataMap);
}
<%
'************************************************************************
'*  Javascript関数名: asjDownMeisaiRow
'*  機能概要        : 明細の↓ボタン押下時の処理
'*  引数            : vMeisaiKey：明細行番号
'*  備考            :
'*  更新履歴        : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
%>
function asjDownMeisaiRow(vMeisaiKey) {
	if (!asjValidateHeaderText()) {
		return false;
	}
	var xlngRcdNumber = ($("#hidMeisaiListRcdNumber").val() - <% = P_CON_PAGE_MAX %>);
	var dataMap = {
		 strSessionId		: $("#hidSessionId").val()
		,strCreateDate		: $("#hidCreateDate").val()
		,strShiiresakiCd	: $("#hidShiiresakiCd").val()
		,strEstimateNo		: $("#hidEstimateNo").val()
		,blnIsEditable		: $("#hidIsEditable").val()
		,intEditType		: 2
		,intMeisaiKey		: vMeisaiKey
		,intPageHoukou		: 1
		,lngRcdNumber		: xlngRcdNumber
	}
	dataMap = asjAddUpdateHeaderValues(dataMap);
	asjLoadMeisaiListData(dataMap);
}
<%
'************************************************************************
'*  Javascript関数名: asjDeleteMeisaiRow
'*  機能概要        : 明細の削除ボタン押下時の処理
'*  引数            : vMeisaiKey：明細行番号
'*  備考            :
'*  更新履歴        : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
%>
function asjDeleteMeisaiRow(vMeisaiKey) {
	if (!asjValidateHeaderText()) {
		return false;
	}
	if (!confirm("明細行を削除してよろしいでしょうか？")) {
		return false;
	}
	var xlngRcdNumber = ($("#hidMeisaiListRcdNumber").val() - <% = P_CON_PAGE_MAX %>);
	var dataMap = {
		 strSessionId		: $("#hidSessionId").val()
		,strCreateDate		: $("#hidCreateDate").val()
		,strShiiresakiCd	: $("#hidShiiresakiCd").val()
		,strEstimateNo		: $("#hidEstimateNo").val()
		,blnIsEditable		: $("#hidIsEditable").val()
		,intEditType		: 3
		,intMeisaiKey		: vMeisaiKey
		,intPageHoukou		: 1
		,lngRcdNumber		: xlngRcdNumber
	}
	dataMap = asjAddUpdateHeaderValues(dataMap);
	asjLoadMeisaiListData(dataMap);
}
<%
'************************************************************************
'*  Javascript関数名: asjTempSaveMeisai
'*  機能概要        : 見積明細入力レイヤーの一時保存処理
'*  引数            : なし
'*  備考            :
'*  更新履歴        : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'*                  : Rev 13.9.17  No.13_017 国分(商品検索改修) 配送ロット数を文字型許可に変更 by 吉村
'************************************************************************
%>
function asjTempSaveMeisai() {
	asjHideMessageMeisai();
	if (!asjValidateHeaderText()) {
		return false;
	}
	if (!asjValidateMeisai()) {
		return false;
	}
	asjTempSaveMeisai_Rest();
}
<%
'*	機能概要: 見積明細入力レイヤーの一時保存処理(残り)
%>
function asjTempSaveMeisai_Rest() {
	var xSaiyoDate = "";
	if ($("input[name=rdoSaiyoInfoType]:checked").val() == "1") {
		xSaiyoDate = $("#txtSaiyoDateYear").val() + "/" + $("#selSaiyoDateMonth").val() + "/" + $("#selSaiyoDateDay").val();
	}
	var dataMap = {
		 strSessionId		: $("#hidSessionId").val()
		,strCreateDate		: $("#hidCreateDate").val()
		,strShiiresakiCd	: $("#hidShiiresakiCd").val()
		,strEstimateNo		: $("#hidEstimateNo").val()
		,blnIsEditable		: $("#hidIsEditable").val()
		,intMeisaiKey		: $("#hidMeisaiKey").val()
		,intEditType		: 1
		,intMeisaiKey		: $("#hidMeisaiKey").val()
		,strUpdateValues_0	: $("#txtKKShohinCd").val()
		,strUpdateValues_1	: $("#txtEstimateShohinCd").val()
		,strUpdateValues_2	: $("#txtJANCd").val()
		,strUpdateValues_3	: afAjaxSearch_EscapeSJIS($("#txtShohinName").val())
		,strUpdateValues_4	: afAjaxSearch_EscapeSJIS($("#txtKikaku").val())
		,strUpdateValues_5	: cfNullToDefault($("#txtIrisu").val(), "NULL")
		,strUpdateValues_6	: $("#selTani").val()
		,strUpdateValues_7	: $("#selOndotai").val()
		,strUpdateValues_8	: cfNullToDefault($("#txtShomiKigen").val(), "NULL")
		,strUpdateValues_9	: $("#selShomiKigenTani").val()
		,strUpdateValues_10	: afAjaxSearch_EscapeSJIS($("#txtLot").val())
		,strUpdateValues_11	: $("#selLotTani").val()
		,strUpdateValues_12	: $("#selPbNb").val()
		,strUpdateValues_13	: $("#selHaisouKeitai").val()
		,strUpdateValues_14	: $("#txtMakerCd").val()
		,strUpdateValues_15	: afAjaxSearch_EscapeSJIS($("#txtMakerNm").val())
		,strUpdateValues_16	: $("#txtShiiresakiCd").val()
		,strUpdateValues_17	: afAjaxSearch_EscapeSJIS($("#txtShiiresakiNm").val())
		,strUpdateValues_18	: cfNullToDefault($("#txtTanka").val(), "NULL")
		,strUpdateValues_19	: cfNullToDefault($("#txtNouka").val(), "NULL")
		,strUpdateValues_20	: $("input[name=rdoShiireWarimodoshiType]:checked").val()
		,strUpdateValues_21	: cfNullToDefault($("#txtShiireWarimodoshi").val(), "NULL")
		,strUpdateValues_22	: $("input[name=rdoUriageWarimodoshiType]:checked").val()
		,strUpdateValues_23	: cfNullToDefault($("#txtUriageWarimodoshi").val(), "NULL")
		,strUpdateValues_24	: $("input[name=rdoShiireJyoken1Type]:checked").val()
		,strUpdateValues_25	: cfNullToDefault($("#txtShiireJyoken1").val(), "NULL")
		,strUpdateValues_26	: $("input[name=rdoYakuteiJyoken1Type]:checked").val()
		,strUpdateValues_27	: cfNullToDefault($("#txtYakuteiJyoken1").val(), "NULL")
		,strUpdateValues_28	: $("input[name=rdoShiireJyoken2Type]:checked").val()
		,strUpdateValues_29	: cfNullToDefault($("#txtShiireJyoken2").val(), "NULL")
		,strUpdateValues_30	: $("input[name=rdoYakuteiJyoken2Type]:checked").val()
		,strUpdateValues_31	: cfNullToDefault($("#txtYakuteiJyoken2").val(), "NULL")
		,strUpdateValues_32	: $("input[name=rdoEkimuShuekiType]:checked").val()
		,strUpdateValues_33	: cfNullToDefault($("#txtEkimuShueki").val(), "NULL")
		,strUpdateValues_34	: $("input[name=rdoButsuryuHiType]:checked").val()
		,strUpdateValues_35	: cfNullToDefault($("#txtButsuryuHi").val(), "NULL")
		,strUpdateValues_36	: afAjaxSearch_EscapeSJIS($("#txtBikou").val())
		,strUpdateValues_37	: afAjaxSearch_EscapeSJIS($("#txtKeyword").val())
		,strUpdateValues_38	: afAjaxSearch_EscapeSJIS($("#txtFirstNyuukoBi").val())
		,strUpdateValues_39	: afAjaxSearch_EscapeSJIS($("#txtZaikoSuu").val())
		,strUpdateValues_40	: afAjaxSearch_EscapeSJIS($("#txtZaikoSaki").val())
		,strUpdateValues_41	: afAjaxSearch_EscapeSJIS($("#txtShukkoTani").val())
		,strUpdateValues_42	: $("input[name=rdoHenpinKahiType]:checked").val()
		,strUpdateValues_43	: afAjaxSearch_EscapeSJIS($("#txtHenpinKahi").val())
		,strUpdateValues_44	: $("input[name=rdoKikakushoShutokuUmuType]:checked").val()
		,strUpdateValues_45	: afAjaxSearch_EscapeSJIS($("#txtKikakushoShutokuUmu").val())
		,strUpdateValues_46	: $("input[name=rdoSaiyoInfoType]:checked").val()
		,strUpdateValues_47	: afAjaxSearch_EscapeSJIS($("#txtSaiyoInfo").val())
		,strUpdateValues_48	: xSaiyoDate
	}
	dataMap = asjAddUpdateHeaderValues(dataMap);
	<%'待ち画像表示 %>
	asjShowAjaxWait("idInputMeisaiLayer");
	<%'Ajax処理実行  timeoutの設定は3分%>
	$.ajaxSetup({timeout:180000, type:"GET"});
	
	$("#idInputMeisaiSave").load(
		  "../sff220/estimate_Layer_InputMeisai_Ajax.asp"
		, dataMap
		, function(text, status) {
			<%'Ajax用ｾｯｼｮﾝﾁｪｯｸ関数 %>
			if (!csSessionCheck_Ajax(text)) {
				return false;
			}
			<%'成否判定 %>
			if ($("#estimate_InputMeisai_Ajax_Save_Result").val() == "true") {
				$("#hidInputMeisaiModify").val("false");
				var xlngRcdNumber = ($("#hidMeisaiListRcdNumber").val() - <% = P_CON_PAGE_MAX %>);
				var dataMap = {
					 strSessionId		: $("#hidSessionId").val()
					,strCreateDate		: $("#hidCreateDate").val()
					,strShiiresakiCd	: $("#hidShiiresakiCd").val()
					,strEstimateNo		: $("#hidEstimateNo").val()
					,blnIsEditable		: $("#hidIsEditable").val()
					,intEditType		: 0
					,intMeisaiKey		: 0
					,intPageHoukou		: 1
					,lngRcdNumber		: xlngRcdNumber
				}
				asjLoadMeisaiListData(dataMap);
				alert("編集内容を反映するには更新ボタンを押下してください");
				return;
			} else {
				asjShowMessageMeisai($("#estimate_InputMeisai_Ajax_Save_Message").val());
			}
			<%'待ち画像非表示 %>
			asjHideAjaxWait();
		}
	);
}
<%
'************************************************************************
'*-------------------- 入力チェック関数群 -------------------------------
'************************************************************************

'************************************************************************
'*  Javascript関数名: asjValidateHeaderText
'*  機能概要        : 見積ヘッダー情報のテキスト禁則チェック処理
'*  引数            : なし
'*  備考            : 
'*  更新履歴        : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
%>
function asjValidateHeaderText() {
	cfValidateSQL_ById("txtMitsumoriSakiCd");
	cfValidateSQL_ById("txtMitsumoriSakiDispName");
	cfValidateSQL_ById("txtTanto");
	cfValidateSQL_ById("txtMitsumoriKigen");
	cfValidateSQL_ById("txtNouhinBasho");
	cfValidateSQL_ById("txtShiharaiJyoken");
	cfValidateSQL_ById("txtShiharaiJyoken");
	cfValidateSQL_ById("txtJyusho1");
	cfValidateSQL_ById("txtMitsumorishaName");
	cfValidateSQL_ById("txtMitsumorishaTel");
	cfValidateSQL_ById("txtMitsumorishaFax");
	cfValidateSQL_ById("txtMitsumorishaMail");
	cfValidateSQL_ById("txtTeishutsuYear");
	cfValidateSQL_ById("txtKijyunYear");
	cfValidateSQL_ById("txtTekiyo");
	cfValidateSQL_ById("txtKeyWord");
	cfValidateComma_ById("txtMitsumoriSakiCd");
	cfValidateComma_ById("txtMitsumoriSakiDispName");
	cfValidateComma_ById("txtTanto");
	cfValidateComma_ById("txtMitsumoriKigen");
	cfValidateComma_ById("txtNouhinBasho");
	cfValidateComma_ById("txtShiharaiJyoken");
	cfValidateComma_ById("txtShiharaiJyoken");
	cfValidateComma_ById("txtJyusho1");
	cfValidateComma_ById("txtMitsumorishaName");
	cfValidateComma_ById("txtMitsumorishaTel");
	cfValidateComma_ById("txtMitsumorishaFax");
	cfValidateComma_ById("txtMitsumorishaMail");
	cfValidateComma_ById("txtTeishutsuYear");
	cfValidateComma_ById("txtKijyunYear");
	cfValidateComma_ById("txtTekiyo");
	cfValidateComma_ById("txtKeyWord");
	return true;
}
<%
'************************************************************************
'*  Javascript関数名: asjValidateHeader
'*  機能概要        : 見積ヘッダー情報の入力チェック処理
'*  引数            : なし
'*  備考            : 
'*  更新履歴        : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'*                  : Rev 13.9.17  No.13_017 国分(商品検索改修) iOSでは非同期処理でフォーカス制御できない問題に対処・入力チェックの順序修正 by 吉村
'************************************************************************
%>
function asjValidateHeader() {
	var xMitsumoriSaki = $("#hidMitsumoriSaki").val();
	<%'得意先コード or 量販店コード：必須チェック,禁則文字チェック,全角チェック,桁数チェック(8 or 4),存在チェック%>
	cfValidateComma_ById("txtMitsumoriSakiCd");
	if (!cfValidateIsBlank_ById("txtMitsumoriSakiCd", (xMitsumoriSaki == 1) ? "得意先コード" : "量販店コード")) {
		return false;
	}
	cfValidateSQL_ById("txtMitsumoriSakiCd");
	if (!cfValidateHankakuLength_ById("txtMitsumoriSakiCd", (xMitsumoriSaki == 1) ? 8 : 4)) {
		return false;
	}
	if ($("#hidMitsumoriSakiValid").val() != "true") {
		<% If cfEqDeviceType(G_CON_DEVICE_IOS) Then %>
		<%'iOSでは非同期処理でフォーカス制御できないので、得意先コード存在チェックの前に残りのチェックを実施%>
		if (!asjValidateHeader_Rest()) {
			return false;
		}
		$("#txtMitsumoriSakiCd").focus();
		<% End If %>
		<%'得意先コードの存在チェックを非同期で実施%>
		asjValidateHeader_ValidateMitsumoriSakiCd();
		return false;
	}
	return asjValidateHeader_Rest();
}

<%
'*	機能概要: 見積ヘッダー情報の入力チェック処理(得意先コード or 量販店コードの存在チェック処理)
%>
function asjValidateHeader_ValidateMitsumoriSakiCd() {
	var xMitsumoriSaki = $("#hidMitsumoriSaki").val();
	var xKeyMitsumoriSaki  = (xMitsumoriSaki == 1) ? "Tokuisaki" : "Ryohanten";
	var xNameMitsumoriSaki = (xMitsumoriSaki == 1) ? "得意先" : "量販店";
	var dataMap = {
		 strShiiresakiCd	: $("#hidShiiresakiCd").val()
		,strTokuisakiCd		: $("#txtMitsumoriSakiCd").val()
		,strRyohantenCd		: $("#txtMitsumoriSakiCd").val()
		,strKaikeiTani		: $("#selKaikeiTani").val()
		,strKijunDate		: $("#txtKijyunYear").val() + $("#selKijyunMonth").val() + $("#selKijyunDay").val()
	}
	$("#idMitsumoriSakiName").load(
		  "../sff220/estimate_Get" + xKeyMitsumoriSaki + "Name_Ajax.asp"
		, dataMap
		, function(text, status) {
			if (!csSessionCheck_Ajax(text)) {
				return false;
			}
			if (status == "success") {
				if ($("#estimate_Get" + xKeyMitsumoriSaki + "Name_Ajax_Result").val() == "true") {
					$("#hidMitsumoriSakiValid").val($("#estimate_Get" + xKeyMitsumoriSaki + "Name_Ajax_Valid").val());
					if ($("#hidMitsumoriSakiValid").val() == "true") {
						if (!asjValidateHeader_Rest()) {
							return false;
						}
						asjUpdate_Rest();
						return true;
					} else {
						$("#txtMitsumoriSakiCd").focus();
						alert(xNameMitsumoriSaki + "コードがマスタに見つかりません\r\n" + xNameMitsumoriSaki + "コードを確認してください");
						return false;
					}
				} else {
					$("#txtMitsumoriSakiCd").focus();
					alert(xNameMitsumoriSaki + "コードの確認時にサーバーエラーが発生しました");
					return false;
				}
			} else {
				$("#txtMitsumoriSakiCd").focus();
				alert(xNameMitsumoriSaki + "コードの確認時に通信エラーが発生しました");
				return false;
			}
		}
	);
}
<%
'*	機能概要: 見積ヘッダー情報の入力チェック処理(残り)
%>
function asjValidateHeader_Rest() {
	<%'得意先表示名 or 量販店表示名：必須チェック,禁則文字チェック,桁数チェック(50)%>
	cfValidateComma_ById("txtMitsumoriSakiDispName");
	if (!cfValidateIsBlank_ById("txtMitsumoriSakiDispName", ($("#hidMitsumoriSaki").val() == 1) ? "得意先表示名" : "量販店表示名")) {
		return false;
	}
	cfValidateSQL_ById("txtMitsumoriSakiDispName");
	if (!cfValidateZenkakuLength_ById("txtMitsumoriSakiDispName", 50)) {
		return false;
	}
	<%'担当者：必須チェック,禁則文字チェック,桁数チェック(50)%>
	cfValidateComma_ById("txtTanto");
	if (!cfValidateIsBlank_ById("txtTanto", ($("#hidMitsumoriSaki").val() == 1) ? "得意先担当者" : "量販店担当者")) {
		return false;
	}
	cfValidateSQL_ById("txtTanto");
	if (!cfValidateZenkakuLength_ById("txtTanto", 50)) {
		return false;
	}
	<%'見積有効期限：禁則文字チェック,桁数チェック(100)%>
	cfValidateSQL_ById("txtMitsumoriKigen");
	cfValidateComma_ById("txtMitsumoriKigen");
	if (!cfValidateZenkakuLength_ById("txtMitsumoriKigen", 100)) {
		return false;
	}
	<%'納品場所：禁則文字チェック,桁数チェック(100)%>
	cfValidateSQL_ById("txtNouhinBasho");
	cfValidateComma_ById("txtNouhinBasho");
	if (!cfValidateZenkakuLength_ById("txtNouhinBasho", 100)) {
		return false;
	}
	<%'支払条件：禁則文字チェック,桁数チェック(100)%>
	cfValidateSQL_ById("txtShiharaiJyoken");
	cfValidateComma_ById("txtShiharaiJyoken");
	if (!cfValidateZenkakuLength_ById("txtShiharaiJyoken", 100)) {
		return false;
	}
	<%'見積者会社名/部署名：禁則文字チェック,桁数チェック(100)%>
	cfValidateSQL_ById("txtJyusho2");
	cfValidateComma_ById("txtJyusho2");
	if (!cfValidateZenkakuLength_ById("txtJyusho2", 100)) {
		return false;
	}
	<%'見積者名：禁則文字チェック,桁数チェック(100)%>
	cfValidateSQL_ById("txtMitsumorishaName");
	cfValidateComma_ById("txtMitsumorishaName");
	if (!cfValidateZenkakuLength_ById("txtMitsumorishaName", 100)) {
		return false;
	}
	<%'見積者住所：禁則文字チェック,桁数チェック(100)%>
	cfValidateSQL_ById("txtJyusho1");
	cfValidateComma_ById("txtJyusho1");
	if (!cfValidateZenkakuLength_ById("txtJyusho1", 100)) {
		return false;
	}
	<%'見積者TEL：禁則文字チェック,全角チェック,桁数チェック(15)%>
	cfValidateSQL_ById("txtMitsumorishaTel");
	cfValidateComma_ById("txtMitsumorishaTel");
	if (!cfValidateHankakuLength_ById("txtMitsumorishaTel", 15)) {
		return false;
	}
	<%'見積者FAX：禁則文字チェック,全角チェック,桁数チェック(15)%>
	cfValidateSQL_ById("txtMitsumorishaFax");
	cfValidateComma_ById("txtMitsumorishaFax");
	if (!cfValidateHankakuLength_ById("txtMitsumorishaFax", 15)) {
		return false;
	}
	<%'見積者ﾒｰﾙｱﾄﾞﾚｽ：禁則文字チェック,全角チェック,桁数チェック(100)%>
	cfValidateSQL_ById("txtMitsumorishaMail");
	cfValidateComma_ById("txtMitsumorishaMail");
	if (!cfValidateHankakuLength_ById("txtMitsumorishaMail", 100)) {
		return false;
	}
	<%'提出日(発行日)：日付妥当性チェック%>
	if (!cfValidateIsDate_ById("txtTeishutsuYear", "selTeishutsuMonth", "selTeishutsuDay")) {
		return false;
	}
	<%'単価基準日：日付妥当性チェック%>
	if (!cfValidateIsDate_ById("txtKijyunYear", "selKijyunMonth", "selKijyunDay")) {
		return false;
	}
	<%'摘要：禁則文字チェック,桁数チェック(200)%>
	cfValidateSQL_ById("txtTekiyo");
	cfValidateComma_ById("txtTekiyo");
	if (!cfValidateZenkakuLength_ById("txtTekiyo", 200)) {
		return false;
	}
	<%'キーワード：禁則文字チェック,桁数チェック(100)%>
	cfValidateSQL_ById("txtKeyWord");
	cfValidateComma_ById("txtKeyWord");
	if (!cfValidateZenkakuLength_ById("txtKeyWord", 100)) {
		return false;
	}
	
	return true;
}
<%
'************************************************************************
'*  Javascript関数名: asjValidateMeisai
'*  機能概要        : 見積明細情報の入力チェック処理
'*  引数            : なし
'*  備考            :
'*  更新履歴        : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'*                  : Rev 13.9.17  No.13_017 国分(商品検索改修) 配送ロット数を文字型許可に変更 by 吉村
'************************************************************************
%>
function asjValidateMeisai() {
	<%'KK商品コード：禁則文字チェック,全角チェック,桁数チェック(7)%>
	cfValidateComma_ById("txtKKShohinCd");
	cfValidateSQL_ById("txtKKShohinCd");
	if (!cfValidateHankakuLength_ById("txtKKShohinCd", 7)) {
		return false;
	}
<%'存在チェック処理は破棄
If False Then
%>
//	if ($("#txtKKShohinCd").val() != "") {
//		if ($("#hidKKShohinValid").val() != "true") {
//			//存在チェックは非同期で実施
//			asjValidateMeisai_ValidateKKShohinCd();
//			return false;
//		}
//	}
//	return asjValidateMeisai_Rest();
//}
<%
'	機能概要: 見積明細情報の入力チェック処理(KK商品コードの存在チェック処理)…は破棄
%>
//function asjValidateMeisai_ValidateKKShohinCd() {
//	var dataMap = {
//		 strShiiresakiCd	: $("#hidShiiresakiCd").val()
//		,strKKShohinCd		: $("#txtKKShohinCd").val()
//		,strKaikeiTani		: $("#selKaikeiTani").val()
//	}
//	$("#idShohinInfo").load(
//		  "../sff220/estimate_GetShohinInfo_Ajax.asp"
//		, dataMap
//		, function(text, status) {
//			if (!csSessionCheck_Ajax(text)) {
//				return false;
//			}
//			if (status == "success") {
//				if ($("#estimate_GetShohinInfo_Ajax_Result").val() == "true") {
//					$("#hidKKShohinValid").val($("#estimate_GetShohinInfo_Ajax_Valid").val());
//					if ($("#hidKKShohinValid").val() == "true") {
//						if (!asjValidateMeisai_Rest()) {
//							return false;
//						}
//						asjTempSaveMeisai_Rest();
//						return true;
//					} else {
//						$("#txtKKShohinCd").focus();
//						alert("KK商品コードがマスタに見つかりません\r\nKK商品コードを確認してください");
//						return false;
//					}
//				} else {
//					$("#txtKKShohinCd").focus();
//					alert("KK商品コードの確認時にサーバーエラーが発生しました");
//					return false;
//				}
//			} else {
//				$("#txtKKShohinCd").focus();
//				alert("KK商品コードの確認時に通信エラーが発生しました");
//				return false;
//			}
//		}
//	);
//}
<%
'	機能概要: 見積明細情報の入力チェック処理(残り)
%>
//function asjValidateMeisai_Rest() {
<%'存在チェック処理は破棄
End If
%>
	<%'見積先商品コード：禁則文字チェック,全角チェック,桁数チェック(20)%>
	cfValidateSQL_ById("txtEstimateShohinCd");
	cfValidateComma_ById("txtEstimateShohinCd");
	if (!cfValidateHankakuLength_ById("txtEstimateShohinCd", 20)) {
		return false;
	}
	<%'JANコード：禁則文字チェック,全角チェック,桁数チェック(13)%>
	cfValidateSQL_ById("txtJANCd");
	cfValidateComma_ById("txtJANCd");
	if (!cfValidateHankakuLength_ById("txtJANCd", 13)) {
		return false;
	}
	<%'商品名称：必須チェック,禁則文字チェック,桁数チェック(40)%>
	cfValidateComma_ById("txtShohinName");
	if (!cfValidateIsBlank_ById("txtShohinName", "商品名称")) {
		return false;
	}
	cfValidateSQL_ById("txtShohinName");
	if (!cfValidateZenkakuLength_ById("txtShohinName", 40)) {
		return false;
	}
	<%'規格：禁則文字チェック,桁数チェック(12)%>
	cfValidateSQL_ById("txtKikaku");
	cfValidateComma_ById("txtKikaku");
	if (!cfValidateZenkakuLength_ById("txtKikaku", 12)) {
		return false;
	}
	<%'入数：数値チェック,桁数チェック(4,0),正数チェック%>
	if (!cfValidateIsNumeric2_ById("txtIrisu", 4, 0)) {
		return false;
	}
	if (!cfValidateMinus_ById("txtIrisu")) {
		return false;
	}
	<%'賞味期間：必須チェック(※単位選択時),数値チェック,桁数チェック(4,0),正数チェック%>
	if ($("#selShomiKigenTani").val() != "0") {
		if (!cfValidateIsBlank_ById("txtShomiKigen", "賞味期間")) {
			return false;
		}
	}
	if (!cfValidateIsNumeric2_ById("txtShomiKigen", 4, 0)) {
		return false;
	}
	if (!cfValidateMinus_ById("txtShomiKigen")) {
		return false;
	}
	<%'賞味期間単位：未選択チェック%>
	if ($("#txtShomiKigen").val() != "") {
		if ($("#selShomiKigenTani").val() == "0") {
			alert("賞味期間単位が未選択です");
            csFocus($("#selShomiKigenTani"));
			return false;
		}
	}
	<%'配送ロット：必須チェック(※単位選択時),禁則文字チェック,桁数チェック(30)%>
	cfValidateComma_ById("txtLot");
	if ($("#selLotTani").val() != "0") {
		if (!cfValidateIsBlank_ById("txtLot", "配送ロット")) {
			return false;
		}
	}
	cfValidateSQL_ById("txtLot");
	cfValidateComma_ById("txtLot");
	if (!cfValidateZenkakuLength_ById("txtLot", 30)) {
		return false;
	}
	<%'配送ロット単位：未選択チェック%>
	if ($("#txtLot").val() != "") {
		if ($("#selLotTani").val() == "0") {
			$("#selLotTani").focus();
			alert("配送ロット単位が未選択です");
			return false;
		}
	}
	<%'メーカーコード：禁則文字チェック,全角チェック,桁数チェック(5),存在チェック%>
	cfValidateSQL_ById("txtMakerCd");
	cfValidateComma_ById("txtMakerCd");
	if (!cfValidateHankakuLength_ById("txtMakerCd", 5)) {
		return false;
	}
	if ($("#txtMakerCd").val() != "") {
		if ($("#hidMakerValid").val() != "true") {
			$("#txtMakerCd").focus();
			alert("メーカーコードがマスタに存在しません");
			return false;
		}
	}
	<%'メーカー名称：禁則文字チェック,桁数チェック(50)%>
	cfValidateSQL_ById("txtMakerNm");
	cfValidateComma_ById("txtMakerNm");
	if (!cfValidateZenkakuLength_ById("txtMakerNm", 50)) {
		return false;
	}
	<%'仕入先コード：禁則文字チェック,全角チェック,桁数チェック(6),存在チェック%>
	cfValidateSQL_ById("txtShiiresakiCd");
	cfValidateComma_ById("txtShiiresakiCd");
	if (!cfValidateHankakuLength_ById("txtShiiresakiCd", 6)) {
		return false;
	}
	if ($("#txtShiiresakiCd").val() != "") {
		if ($("#hidShiiresakiValid").val() != "true") {
			$("#txtShiiresakiCd").focus();
			alert("仕入先コードがマスタに存在しません");
			return false;
		}
	}
	<%'仕入先名称：禁則文字チェック,桁数チェック(50)%>
	cfValidateSQL_ById("txtShiiresakiNm");
	cfValidateComma_ById("txtShiiresakiNm");
	if (!cfValidateZenkakuLength_ById("txtShiiresakiNm", 50)) {
		return false;
	}
	<%'生販単価：必須チェック(※採用時のみ),数値チェック,桁数チェック(7, 2),正数チェック%>
	if ($("input[name=rdoSaiyoInfoType]:checked").val() == "1") {
		if (!cfValidateIsBlank_ById("txtTanka", "生販単価")) {
			return false;
		}
	}
	if (!cfValidateIsNumeric2_ById("txtTanka", 7, 2)) {
		return false;
	}
	if (!cfValidateMinus_ById("txtTanka")) {
		return false;
	}
	<%'納価：必須チェック(※採用時のみ),数値チェック,桁数チェック(7, 2),正数チェック%>
	if ($("input[name=rdoSaiyoInfoType]:checked").val() == "1") {
		if (!cfValidateIsBlank_ById("txtNouka", "納価")) {
			return false;
		}
	}
	if (!cfValidateIsNumeric2_ById("txtNouka", 7, 2)) {
		return false;
	}
	if (!cfValidateMinus_ById("txtNouka")) {
		return false;
	}
	<%'仕入割戻：数値チェック,桁数チェック(7, 2)%>
	if (!cfValidateIsNumeric2_ById("txtShiireWarimodoshi", 7, 2)) {
		return false;
	}
	<%'売上割戻：数値チェック,桁数チェック(7, 2)%>
	if (!cfValidateIsNumeric2_ById("txtUriageWarimodoshi", 7, 2)) {
		return false;
	}
	<%'仕入条件①：数値チェック,桁数チェック(7, 2)%>
	if (!cfValidateIsNumeric2_ById("txtShiireJyoken1", 7, 2)) {
		return false;
	}
	<%'約定条件①：数値チェック,桁数チェック(7, 2)%>
	if (!cfValidateIsNumeric2_ById("txtYakuteiJyoken1", 7, 2)) {
		return false;
	}
	<%'仕入条件②：数値チェック,桁数チェック(7, 2)%>
	if (!cfValidateIsNumeric2_ById("txtShiireJyoken2", 7, 2)) {
		return false;
	}
	<%'約定条件②：数値チェック,桁数チェック(7, 2)%>
	if (!cfValidateIsNumeric2_ById("txtYakuteiJyoken2", 7, 2)) {
		return false;
	}
	<%'役務収益：数値チェック,桁数チェック(7, 2)%>
	if (!cfValidateIsNumeric2_ById("txtEkimuShueki", 7, 2)) {
		return false;
	}
	<%'物流費：数値チェック,桁数チェック(7, 2)%>
	if (!cfValidateIsNumeric2_ById("txtButsuryuHi", 7, 2)) {
		return false;
	}
	<%'売上総利益：最大値チェック(7, 2)%>
	if ($("#hidUriageSouRieki").val() >= 10000000 || $("#hidUriageSouRieki").val() <= -10000000 ) {
		alert("計算結果が異常です\r\n入力内容を確認してください");
		$("#txtTanka").focus();
		return false;
	}
	if ($("#hidUriageSouRiekiRate").val() >= 10000000 || $("#hidUriageSouRiekiRate").val() <= -10000000 ) {
		alert("計算結果が異常です\r\n入力内容を確認してください");
		$("#txtTanka").focus();
		return false;
	}
	<%'限界利益：最大値チェック(7, 2)%>
	if ($("#hidGenkaiRieki").val() >= 10000000 || $("#hidGenkaiRieki").val() <= -10000000 ) {
		alert("計算結果が異常です\r\n入力内容を確認してください");
		$("#txtTanka").focus();
		return false;
	}
	if ($("#hidGenkaiRiekiRate").val() >= 10000000 || $("#hidGenkaiRiekiRate").val() <= -10000000 ) {
		alert("計算結果が異常です\r\n入力内容を確認してください");
		$("#txtTanka").focus();
		return false;
	}
	<%'備考：禁則文字チェック,桁数チェック(100)%>
	cfValidateSQL_ById("txtBikou");
	cfValidateComma_ById("txtBikou");
	if (!cfValidateZenkakuLength_ById("txtBikou", 100)) {
		return false;
	}
	<%'キーワード：禁則文字チェック,桁数チェック(100)%>
	cfValidateSQL_ById("txtKeyword");
	cfValidateComma_ById("txtKeyword");
	if (!cfValidateZenkakuLength_ById("txtKeyword", 100)) {
		return false;
	}
	<%'初回入庫日：禁則文字チェック,桁数チェック(30)%>
	cfValidateSQL_ById("txtFirstNyuukoBi");
	cfValidateComma_ById("txtFirstNyuukoBi");
	if (!cfValidateZenkakuLength_ById("txtFirstNyuukoBi", 30)) {
		return false;
	}
	<%'在庫数：禁則文字チェック,桁数チェック(30)%>
	cfValidateSQL_ById("txtZaikoSuu");
	cfValidateComma_ById("txtZaikoSuu");
	if (!cfValidateZenkakuLength_ById("txtZaikoSuu", 30)) {
		return false;
	}
	<%'倉入：在庫先　直送：納品先：禁則文字チェック,桁数チェック(50)%>
	cfValidateSQL_ById("txtZaikoSaki");
	cfValidateComma_ById("txtZaikoSaki");
	if (!cfValidateZenkakuLength_ById("txtZaikoSaki", 50)) {
		return false;
	}
	<%'出庫単位：禁則文字チェック,桁数チェック(30)%>
	cfValidateSQL_ById("txtShukkoTani");
	cfValidateComma_ById("txtShukkoTani");
	if (!cfValidateZenkakuLength_ById("txtShukkoTani", 30)) {
		return false;
	}
	<%'返品可否（コメント）：禁則文字チェック,桁数チェック(50)%>
	cfValidateSQL_ById("txtHenpinKahi");
	cfValidateComma_ById("txtHenpinKahi");
	if (!cfValidateZenkakuLength_ById("txtHenpinKahi", 50)) {
		return false;
	}
	<%'規格書取得有無（コメント）：禁則文字チェック,桁数チェック(50)%>
	cfValidateSQL_ById("txtKikakushoShutokuUmu");
	cfValidateComma_ById("txtKikakushoShutokuUmu");
	if (!cfValidateZenkakuLength_ById("txtKikakushoShutokuUmu", 50)) {
		return false;
	}
	<%'採用情報（コメント）：禁則文字チェック,桁数チェック(50)%>
	cfValidateSQL_ById("txtSaiyoInfo");
	cfValidateComma_ById("txtSaiyoInfo");
	if (!cfValidateZenkakuLength_ById("txtSaiyoInfo", 50)) {
		return false;
	}
	<%'採用日付：日付妥当性チェック(※採用時のみ)%>
	if ($("input[name=rdoSaiyoInfoType]:checked").val() == "1") {
		cfValidateSQL_ById("txtSaiyoDateYear");
		cfValidateComma_ById("txtSaiyoDateYear");
		if (!cfValidateIsDate_ById("txtSaiyoDateYear", "selSaiyoDateMonth", "selSaiyoDateDay")) {
			return false;
		}
	}
	
	return true;
}


<%
'************************************************************************
'*-------------------- 画面内アイテム制御関数群 -------------------------
'************************************************************************

'************************************************************************
'*  Javascript関数名: asjShowAjaxWait
'*  機能概要        : 待ち画像の表示
'*  引数            : vLayerId : 基準となるレイヤのID
'*  備考            :
'*  更新履歴        : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
%>
var apCurrentLayerId = "";
function asjShowAjaxWait(vLayerId) {
	if (apCurrentLayerId != "" && vLayerId != apCurrentLayerId) {
		return;
	}
	var xTop;
	var xLeft;
	if (vLayerId == "" || vLayerId == undefined) {
		<%	If afIsScrollTopEnabled() Then %>
		xTop = (document.documentElement.scrollTop || document.body.scrollTop) + ($("body").attr("clientHeight") / 2);
		xLeft = (document.documentElement.scrollLeft || document.body.scrollLeft) + ($("body").attr("clientWidth") / 2);
		<%	Else %>
		xTop = $("body").offset().top + ($("body").height() / 2) - ($("#imgAjaxWait").height() / 2);
		xLeft = $("body").offset().left + ($("body").width() / 2) - ($("#imgAjaxWait").width() / 2);
		<%	End If %>
		apCurrentLayerId = undefined;
	} else {
		xTop = $("#"+vLayerId).offset().top + ($("#"+vLayerId).height() / 2);
		xLeft = $("#"+vLayerId).offset().left + ($("#"+vLayerId).width() / 2);
		<%	If afIsScrollTopEnabled() Then %>
		if ($("#"+vLayerId).height() > $("body").attr("clientHeight") * 1.3) {
			xTop = (document.documentElement.scrollTop || document.body.scrollTop) + ($("body").attr("clientHeight") / 2);
		}
		<%	End If %>
		apCurrentLayerId = vLayerId;
	}
	$("#imgAjaxWait").css("top", xTop);
	$("#imgAjaxWait").css("left", xLeft);
	$("#imgAjaxWait").show();
	$("#idAjaxWaitBlock").show();
	<%	If cfEqDeviceType(G_CON_DEVICE_PC) Then
	'https環境で警告が出るため表示切替方法を修正
	'$("#idAjaxWaitBlockIFrame").show();
	%>
	$("#idAjaxWaitBlockIFrame").css("display", "block");
	<%	End If %>
	asjHideMessage();
	asjHideMessageMeisai();
	<%	If afIsScrollTopEnabled() Then %>
	var jHeight = ($("body").attr("clientHeight") == $("body").attr("scrollHeight")) ? "100%" : $(document).height();
	var jWidth  = ($("body").attr("scrollWidth")  == $("body").attr("clientWidth"))  ? "100%" : $(document).width();
	$("#idAjaxWaitBlock").css("height",jHeight);
	$("#idAjaxWaitBlock").css("width",jWidth);
	$("#idAjaxWaitBlockIFrame").css("height",jHeight);
	$("#idAjaxWaitBlockIFrame").css("width",jWidth);
	<%	End If %>
}
<%
'************************************************************************
'*  Javascript関数名: asjHideAjaxWait
'*  機能概要        : 待ち画像の非表示
'*  引数            : なし
'*  備考            :
'*  更新履歴        : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
%>
function asjHideAjaxWait() {
	apCurrentLayerId = "";
	$("#imgAjaxWait").hide();
	$("#idAjaxWaitBlock").hide();
	<%	If cfEqDeviceType(G_CON_DEVICE_PC) Then
	'https環境で警告が出るため表示切替方法を修正
	'$("#idAjaxWaitBlockIFrame").show();
	%>
	$("#idAjaxWaitBlockIFrame").css("display", "none");
	<%	End If %>
}


<%
'************************************************************************
'*-----------------------------------
'************************************************************************

'************************************************************************
'*  Javascript関数名: asjShowMessage
'*  機能概要        : メッセージ領域に指定されたメッセージを表示する
'*  引数            : vMessage : メッセージ
'*                  : vLinkFlg : リンクを有効にする場合"True"
'*  備考            :
'*  更新履歴        : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'*                  : Rev 13.9.17  No.13_017 国分(商品検索改修) 見積情報更新後リンクを追加 by 吉村
'************************************************************************
%>
function asjShowMessage(vMessage, vLinkFlg) {
	$("#idMessage").html(vMessage);
	$("#idMessageLink").toggle(vLinkFlg == "True");
	$("#divEstimate_Message").show();
	$("html, body").animate({scrollTop:0},"normal");
	$("html, body").animate({scrollLeft:0},"normal");
}
<%
'************************************************************************
'*  Javascript関数名: asjHideMessage
'*  機能概要        : メッセージをクリアして、メッセージ領域を非表示にする
'*  引数            : なし
'*  備考            :
'*  更新履歴        : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
%>
function asjHideMessage() {
	$("#idMessage").html("");
	$("#divEstimate_Message").hide();
}
<%
'************************************************************************
'*  Javascript関数名: asjShowMessageMeisai
'*  機能概要        : メッセージ領域に指定されたメッセージを表示する(明細入力画面)
'*  引数            : vMessage : メッセージ
'*  備考            :
'*  更新履歴        : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
%>
function asjShowMessageMeisai(vMessage) {
	$("#idMessage_Meisai").html(vMessage);
	$("#divEstimate_Meisai_Message").show();
	$("html, body").animate({scrollTop:$("#idInputMeisaiLayer").offset().top},"normal");
	$("html, body").animate({scrollLeft:0},"normal");
}
<%
'************************************************************************
'*  Javascript関数名: asjHideMessageMeisai
'*  機能概要        : メッセージをクリアして、メッセージ領域を非表示にする(明細入力画面)
'*  引数            : なし
'*  備考            :
'*  更新履歴        : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
%>
function asjHideMessageMeisai() {
	$("#idMessage_Meisai").html("");
	$("#divEstimate_Meisai_Message").hide();
}


<%
'************************************************************************
'*-----------------------------------
'************************************************************************

'************************************************************************
'*  Javascript関数名: asjToggleLargeBlock
'*  機能概要        : 大ブロックの表示切替処理
'*  引数            : xKubun：区分
'*  備考            :
'*  更新履歴        : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
%>
function asjToggleLargeBlock(xKubun) {
	if ($("*[name=imgToggle_" + xKubun + "]").attr("src").indexOf("open") != -1) {
		$("#idLargeSegmentToggleBlock_" + xKubun).css("display", "block");
		$("*[name=imgToggle_" + xKubun + "]").attr("src", "<% = P_CON_IMG_LARGE_TOGGLE_CLOSE %>");
	} else {
		$("#idLargeSegmentToggleBlock_" + xKubun).css("display", "none");
		$("*[name=imgToggle_" + xKubun + "]").attr("src", "<% = P_CON_IMG_LARGE_TOGGLE_OPEN %>");
	}
}
<%
'************************************************************************
'*  Javascript関数名: asjCloseLargeBlock
'*  機能概要        : 大ブロックの表示を閉じる処理
'*  引数            : xKubun：区分
'*  備考            :
'*  更新履歴        : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
%>
function asjCloseLargeBlock(xKubun) {
	if ($("*[name=imgToggle_" + xKubun + "]").attr("src").indexOf("open") == -1) {
		$("#idLargeSegmentToggleBlock_" + xKubun).css("display", "none");
		$("*[name=imgToggle_" + xKubun + "]").attr("src", "<% = P_CON_IMG_LARGE_TOGGLE_OPEN %>");
	}
}


<%
'************************************************************************
'*-----------------------------------
'************************************************************************

'************************************************************************
'*  Javascript関数名: asjClearHeader
'*  機能概要        : 見積ヘッダーのクリア処理
'*  引数            : なし
'*  備考            :
'*  更新履歴        : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
%>
function asjClearHeader() {
	if (!confirm("ヘッダー情報をすべてクリアしますがよろしいですか？")) {
		return false;
	}
	asjHideCommandButtons();
	if ($("#hidMeisaiListRcdCount").val() == 0) {
		$("#selKaikeiTani").val($("#selKaikeiTani option:first").val());
	}
	$("input[name=rdoMitsumoriSaki]").val(["1"]);
	$("#txtMitsumoriSakiCd").val("");
	$("#idMitsumoriSakiName").html("");
	$("#hidMitsumoriSakiValid").val("false");
	$("#txtMitsumoriSakiDispName").val("");
	$("#txtTanto").val("");
	$("#txtTeishutsuYear").val("<% = Left(apstrSysDate, 4) %>");
	$("#selTeishutsuMonth").val("<% = Mid(apstrSysDate, 6, 2) %>");
	$("#selTeishutsuDay").val("<% = Right(apstrSysDate, 2) %>");
	$("#txtKijyunYear").val("<% = Left(apstrSysDate, 4) %>");
	$("#selKijyunMonth").val("<% = Mid(apstrSysDate, 6, 2) %>");
	$("#selKijyunDay").val("<% = Right(apstrSysDate, 2) %>");
	$("#txtMitsumoriKigen").val("");
	$("#txtNouhinBasho").val("");
	$("#txtShiharaiJyoken").val("");
	$("#txtJyusho1").val("");
	$("#txtJyusho2").val("");
	$("#txtMitsumorishaName").val("");
	$("#txtMitsumorishaTel").val("");
	$("#txtMitsumorishaFax").val("");
	$("#txtMitsumorishaMail").val("");
	$("#txtTekiyo").val("");
	$("#txtKeyWord").val("");
	$("input[name=chkHakkoKubun]").val(["0"]);
	asjResetDisplay();
}
<%
'************************************************************************
'*  Javascript関数名: asjClearMeisai
'*  機能概要        : 見積明細入力レイヤーのクリア処理
'*  引数            : なし
'*  備考            :
'*  更新履歴        : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
%>
function asjClearMeisai() {
	if (!confirm("明細入力情報をクリアしますがよろしいですか？")) {
		return false;
	}
	$("#txtKKShohinCd").val("");
	$("#hidKKShohinValid").val("false");
	$("#txtEstimateShohinCd").val("");
	$("#txtJANCd").val("");
	$("#txtShohinName").val("");
	$("#txtKikaku").val("");
	$("#txtIrisu").val("");
	$("#selTani").val("0");
	$("#selOndotai").val("0");
	$("#txtShomiKigen").val("");
	$("#selShomiKigenTani").val("0");
	$("#txtLot").val("");
	$("#selLotTani").val("0");
	$("#selPbNb").val("0");
	$("#selHaisouKeitai").val("0");
	$("#txtMakerCd").val("");
	$("#txtMakerNm").val("");
	$("#hidMakerValid").val("false");
	$("#txtShiiresakiCd").val("");
	$("#txtShiiresakiNm").val("");
	$("#hidShiiresakiValid").val("false");
	$("#txtTanka").val("");
	$("#txtNouka").val("");
	$("#txtShiireWarimodoshi").val("");
	$("input[name=rdoShiireWarimodoshiType]").val(["1"]);
	$("#txtUriageWarimodoshi").val("");
	$("input[name=rdoUriageWarimodoshiType]").val(["1"]);
	$("#txtShiireJyoken1").val("");
	$("input[name=rdoShiireJyoken1Type]").val(["1"]);
	$("#txtYakuteiJyoken1").val("");
	$("input[name=rdoYakuteiJyoken1Type]").val(["1"]);
	$("#txtShiireJyoken2").val("");
	$("input[name=rdoShiireJyoken2Type]").val(["1"]);
	$("#txtYakuteiJyoken2").val("");
	$("input[name=rdoYakuteiJyoken2Type]").val(["1"]);
	$("#txtEkimuShueki").val("");
	$("input[name=rdoEkimuShuekiType]").val(["1"]);
	$("#txtButsuryuHi").val("");
	$("input[name=rdoButsuryuHiType]").val(["1"]);
	$("#txtBikou").val("");
	$("#txtKeyword").val("");
	$("#txtFirstNyuukoBi").val("");
	$("#txtZaikoSuu").val("");
	$("#txtZaikoSaki").val("");
	$("#txtShukkoTani").val("");
	$("input[name=rdoHenpinKahiType]").val(["0"]);
	$("#txtHenpinKahi").val("");
	$("input[name=rdoKikakushoShutokuUmuType]").val(["0"]);
	$("#txtKikakushoShutokuUmu").val("");
	$("input[name=rdoSaiyoInfoType]").val(["0"]);
	$("#txtSaiyoInfo").val("");
	$("#txtSaiyoDateYear").val("<% = Left(apstrSysDate, 4) %>");
	$("#selSaiyoDateMonth").val("<% = Mid(apstrSysDate, 6, 2) %>");
	$("#selSaiyoDateDay").val("<% = Right(apstrSysDate, 2) %>");
	asjResetDisplay_Layer_InputMeisai();
	$("#hidInputMeisaiModify").val("true");
}
<%
'************************************************************************
'*  Javascript関数名: asjHideCommandButtons
'*  機能概要        : コマンドボタン一斉非表示処理（リセット用）
'*  引数            : なし
'*  備考            :
'*  更新履歴        : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
%>
function asjHideCommandButtons() {
	$("#imgCmdEstimateInput").hide();
	$("#imgCmdPrintEstimate").hide();
	$("#imgCmdDownload").hide();
	$("#imgCmdPrintRenrakuHyo").hide();
	$("#imgCmdCopy").hide();
	$("#imgCmdUpdate").hide();
	$("#imgCmdDelete").hide();
}
<%
'************************************************************************
'*  Javascript関数名: asjResetDisplay
'*  機能概要        : 表示制御リセット処理
'*  引数            : なし
'*  備考            :
'*  更新履歴        : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
%>
function asjResetDisplay() {
	if ($("#hidIsEditable").val() == "True") {
		<%'会計単位の制御%>
		asjResetKaikeiTani();
		<%'見積先ラジオボタンの制御%>
		asjOnChangeRdoMitsumoriSaki(false);
		<%'曜日設定処理%>
		cfSetWeekdayName_ById("txtTeishutsuYear","selTeishutsuMonth","selTeishutsuDay","idTeishutsuYoubi");
		cfSetWeekdayName_ById("txtKijyunYear","selKijyunMonth","selKijyunDay","idKijyunYoubi");
	}
	
	<%'ボタン表示制御%>
	if ($("#estimate_Default_Ajax_Result").val() == "true" || $("#estimate_Default_Ajax_TransitFlag").val() != "0") {
		$("#imgCmdEstimateInput").show();
	}
	if ($("#estimate_Default_Ajax_Result").val() == "true") {
		if ($("#hidIsNew").val() != "True") {
			$("#imgCmdPrintEstimate").show();
			if (cfEqDeviceType(G_CON_DEVICE_PC)) {
				$("#imgCmdDownload").show();
				$("#imgCmdPrintRenrakuHyo").show();
			}
			$("#imgCmdCopy").show();
			
		}
		if ($("#hidIsEditable").val() == "True") {
			$("#imgCmdUpdate").show();
			if ($("#hidIsNew").val() != "True") {
				$("#imgCmdDelete").show();
			}
		}
	}
	if ($("#estimate_InputMeisai_Ajax_Result").val() == "true") {
		cfClosePopup();
	}
}
<%
'************************************************************************
'*  Javascript関数名: asjResetDisplay_Layer_InputMeisai
'*  機能概要        : 見積明細入力レイヤーの表示制御リセット処理
'*  引数            : なし
'*  備考            :
'*  更新履歴        : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
%>
function asjResetDisplay_Layer_InputMeisai() {
	<%'仕入割戻～物流費、売上総利益、限界利益の計算%>
	asjCalculate_Layer_InputMeisai(0);
	if ($("#hidIsEditable").val() == "True") {
		<%'採用日付の制御%>
		asjOnChangeSaiyoInfoType();
	}
}
<%
'************************************************************************
'*  Javascript関数名: asjOnChangeKaikeiTani
'*  機能概要        : 会計単位選択時処理
'*  引数            : なし
'*  備考            :
'*  更新履歴        : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
%>
function asjOnChangeKaikeiTani() {
	if ($("#hidMeisaiListRcdCount").val() == 0) {
		<%'得意先(量販店),得意先(量販店)表示名,得意先(量販店)担当者,見積有効期限,納品場所,支払条件をクリア%>
		$("#txtMitsumoriSakiCd").val("");
		$("#idMitsumoriSakiName").html("");
		$("#txtMitsumoriSakiDispName").val("");
		$("#txtTanto").val("");
		$("#txtMitsumoriKigen").val("");
		$("#txtNouhinBasho").val("");
		$("#txtShiharaiJyoken").val("");
		asjOnChangeRdoMitsumoriSaki(false);
	}
	asjResetKaikeiTani();
}
<%
'************************************************************************
'*  Javascript関数名: asjResetKaikeiTani
'*  機能概要        : 会計単位の制御
'*  引数            : なし
'*  備考            :
'*  更新履歴        : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
%>
function asjResetKaikeiTani() {
	if ($("#hidMeisaiListRcdCount").val() == 0) {
		$("#idKaikeiTani").hide();
		$("#selKaikeiTani").show();
	} else {
		$("#selKaikeiTani").hide();
		$("#idKaikeiTani").html($("#selKaikeiTani>option:selected").html());
		$("#idKaikeiTani").show();
	}
}

<%
'************************************************************************
'*  Javascript関数名: asjOnChangeRdoMitsumoriSaki
'*  機能概要        : 見積先選択時処理
'*  引数            : vFlg:見積先名再ロードフラグ
'*  備考            :
'*  更新履歴        : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
%>
function asjOnChangeRdoMitsumoriSaki(vFlg) {
	var xMitsumoriSaki = $("input[name=rdoMitsumoriSaki]:checked").val();
	$("#hidMitsumoriSaki").val(xMitsumoriSaki);
	$((xMitsumoriSaki == "1") ? ".cell_header_Ryohanten" : ".cell_header_Tokuisaki").hide();
	$((xMitsumoriSaki == "1") ? ".cell_header_Tokuisaki" : ".cell_header_Ryohanten").show();
	$("#idHeaderMitsumoriSakiDispName").html((xMitsumoriSaki == "1") ? "得意先表示名" : "量販店表示名");
	$("#idHeaderMitsumoriSakiTanto").html((xMitsumoriSaki == "1") ? "得意先担当者" : "量販店担当者");
	if (vFlg) {
		asjLoadMitsumoriSakiName();
	}
}
<%
'************************************************************************
'*  Javascript関数名: asjOnChangeSaiyoInfoType
'*  機能概要        : 採用情報ラジオボタン選択時処理
'*  引数            : なし
'*  備考            :
'*  更新履歴        : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
%>
function asjOnChangeSaiyoInfoType() {
	switch ($("input[name=rdoSaiyoInfoType]:checked").val()) {
	case "1":
		$("#txtSaiyoDateYear").removeAttr("disabled");
		$("#txtSaiyoDateYear").removeClass("txtDisabled");
		$("#selSaiyoDateMonth").removeAttr("disabled");
		$("#selSaiyoDateMonth").removeClass("txtDisabled");
		$("#selSaiyoDateDay").removeAttr("disabled");
		$("#selSaiyoDateDay").removeClass("txtDisabled");
		$("#idCalenderSaiyoDateDisabled").hide();
		$("#idCalenderSaiyoDate").show();
		cfSetWeekdayName_ById("txtSaiyoDateYear","selSaiyoDateMonth","selSaiyoDateDay","idSaiyoDateYoubi");
		break;
	default:
		$("#txtSaiyoDateYear").attr("disabled", "disabled");
		$("#txtSaiyoDateYear").addClass("txtDisabled");
		$("#selSaiyoDateMonth").attr("disabled", "disabled");
		$("#selSaiyoDateMonth").addClass("txtDisabled");
		$("#selSaiyoDateDay").attr("disabled", "disabled");
		$("#selSaiyoDateDay").addClass("txtDisabled");
		$("#idSaiyoDateYoubi").html("");
		$("#idCalenderSaiyoDate").hide();
		$("#idCalenderSaiyoDateDisabled").show();
		break;
	}
}


<%
'************************************************************************
'*-----------------------------------
'************************************************************************

'************************************************************************
'*  Javascript関数名: asjCalculate_Layer_InputMeisai
'*  機能概要        : 計算処理
'*  引数            : vType:タイプ
'*                  :       0:全て
'*                  :       18:生販単価
'*                  :       19:納価
'*                  :       21:仕入割戻
'*                  :       23:売上割戻
'*                  :       25:仕入条件①
'*                  :       27:約定条件①
'*                  :       29:仕入条件②
'*                  :       31:約定条件②
'*                  :       35:役務収益
'*                  :       33:物流費
'*  備考            :
'*  更新履歴        : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
%>
function asjCalculate_Layer_InputMeisai(vType) {
	if (vType != 0) {
		$("#hidInputMeisaiModify").val("true");
	}
	
	var xTanka = $("#txtTanka").val();
	var xNouka = $("#txtNouka").val();
	
	if (vType == 0 || vType == 18 || vType == 21) {
		<%'仕入割戻		(区分が率の場合、生販単価*(仕入割戻/100))%>
		asjCalculate_Sub(xTanka, "ShiireWarimodoshi");
	}
	if (vType == 0 || vType == 19 || vType == 23) {
		<%'売上割戻		(区分が率の場合、納価*(売上割戻/100))%>
		asjCalculate_Sub(xNouka, "UriageWarimodoshi");
	}
	if (vType == 0 || vType == 18 || vType == 25) {
		<%'仕入条件①	(区分が率の場合、生販単価*(仕入条件①/100))%>
		asjCalculate_Sub(xTanka, "ShiireJyoken1");
	}
	if (vType == 0 || vType == 19 || vType == 27) {
		<%'約定条件①	(区分が率の場合、納価*(約定条件①/100))%>
		asjCalculate_Sub(xNouka, "YakuteiJyoken1");
	}
	if (vType == 0 || vType == 18 || vType == 29) {
		<%'仕入条件②	(区分が率の場合、生販単価*(仕入条件②/100))%>
		asjCalculate_Sub(xTanka, "ShiireJyoken2");
	}
	if (vType == 0 || vType == 19 || vType == 31) {
		<%'約定条件②	(区分が率の場合、納価*(約定条件②/100))%>
		asjCalculate_Sub(xNouka, "YakuteiJyoken2");
	}
	if (vType == 0 || vType == 19 || vType == 33) {
		<%'役務収益		(区分が率の場合、納価*(役務収益/100))%>
		asjCalculate_Sub(xNouka, "EkimuShueki");
	}
	if (vType == 0 || vType == 19 || vType == 35) {
		<%'物流費		(区分が率の場合、納価*(物流費/100))%>
		asjCalculate_Sub(xNouka, "ButsuryuHi");
	}
	<%'売上総利益と限界利益%>
	if (isNaN(xTanka) || xTanka == "" || isNaN(xNouka) || xNouka == "") {
		$("#lblUriageSouRieki").html("");
		$("#lblUriageSouRiekiRate").html("");
		$("#lblGenkaiRieki").html("");
		$("#lblGenkaiRiekiRate").html("");
	} else {
		asjCalculate_Total(xTanka - 0, xNouka - 0);
	}
}
<%
'*  機能概要        : 個別計算処理のサブルーチン
%>
function asjCalculate_Sub(vBaseKingaku, vKeyword) {
	var xCalcType = $("input[name=rdo" + vKeyword + "Type]:checked").val() - 0;
	var xValue = $("#txt" + vKeyword).val();
	var xKingaku = "";
	switch (xCalcType) {
	case 1:<%' 率(%) %>
		if (!isNaN(vBaseKingaku) && vBaseKingaku != "") {
			if (!isNaN(xValue) && xValue != "") {
				xKingaku = Math.round((vBaseKingaku - 0) * (xValue - 0)) / 100;
			}
		}
		break;
	case 2:<%' 固定額 %>
		if (!isNaN(xValue) && xValue != "") {
			xKingaku = Math.round((xValue - 0) * 100) / 100;
		}
	}
	$("#hid" + vKeyword + "Gaku").val(xKingaku);
	if (xKingaku == "") {
		$("#lbl" + vKeyword + "Gaku").html("");
	} else {
		$("#lbl" + vKeyword + "Gaku").html(cfNumericToCommaString(xKingaku) + "円");
		if ($("#lbl" + vKeyword + "Rate").size() > 0) {
			switch (xCalcType) {
			case 1:
				$("#lbl" + vKeyword + "Rate").html("（" + cfNumericToCommaString(xValue) + "％）");
				break;
			case 2:
				if (xKingaku != 0) {
					var xRate = Math.round((xKingaku - 0) * 10000 / vBaseKingaku) / 100;
					$("#lbl" + vKeyword + "Rate").html("（" + cfNumericToCommaString(xRate) + "％）");
				}
				break;
			}
		}
	}
}
<%
'*  機能概要        : 売上総利益と限界利益の計算処理サブルーチン
%>
function asjCalculate_Total(vTanka, vNouka) {
	var xKingaku = 0;
	var xRate = 0;
	<%'売上総利益＜額＞	(（納価 - 売上割戻） - （生販単価 - 仕入割戻 - 仕入条件① - 仕入条件② - 約定条件① - 約定条件②）)%>
	xKingaku += vNouka;
	xKingaku -= (($("#hidUriageWarimodoshiGaku").val() == "") ? 0 : ($("#hidUriageWarimodoshiGaku").val() - 0));
	xKingaku -= vTanka;
	xKingaku += (($("#hidShiireWarimodoshiGaku").val() == "") ? 0 : ($("#hidShiireWarimodoshiGaku").val() - 0));
	xKingaku += (($("#hidShiireJyoken1Gaku").val() == "") ? 0 : ($("#hidShiireJyoken1Gaku").val() - 0));
	xKingaku += (($("#hidShiireJyoken2Gaku").val() == "") ? 0 : ($("#hidShiireJyoken2Gaku").val() - 0));
	xKingaku += (($("#hidYakuteiJyoken1Gaku").val() == "") ? 0 : ($("#hidYakuteiJyoken1Gaku").val() - 0));
	xKingaku += (($("#hidYakuteiJyoken2Gaku").val() == "") ? 0 : ($("#hidYakuteiJyoken2Gaku").val() - 0));
	xKingaku = Math.round((xKingaku - 0) * 100) / 100;
	$("#hidUriageSouRieki").val(xKingaku);
	$("#lblUriageSouRieki").html(cfNumericToCommaString(xKingaku) + "円");
	<%'売上総利益＜率＞	(（売上総利益 / 納価） * 100)%>
	if (vNouka == 0) {
		$("#lblUriageSouRiekiRate").html("");
	} else {
		xRate = Math.round(xKingaku * 10000 / vNouka) / 100;
		$("#hidUriageSouRiekiRate").val(xRate);
		$("#lblUriageSouRiekiRate").html("（" + cfNumericToCommaString(xRate) + "％）");
	}
	<%'限界利益＜額＞	(売上総利益 + 役務収益 - 物流費)%>
	xKingaku += (($("#hidEkimuShuekiGaku").val() == "") ? 0 : ($("#hidEkimuShuekiGaku").val() - 0));
	xKingaku -= (($("#hidButsuryuHiGaku").val() == "") ? 0 : ($("#hidButsuryuHiGaku").val() - 0));
	xKingaku = Math.round((xKingaku - 0) * 100) / 100;
	$("#hidGenkaiRieki").val(xKingaku);
	$("#lblGenkaiRieki").html(cfNumericToCommaString(xKingaku) + "円");
	<%'限界利益＜率＞	(（限界利益 / 納価）)%>
	if (vNouka == 0) {
		$("#lblGenkaiRiekiRate").html("");
	} else {
		xRate = Math.round(xKingaku * 10000 / vNouka) / 100;
		$("#hidGenkaiRiekiRate").val(xRate);
		$("#lblGenkaiRiekiRate").html("（" + cfNumericToCommaString(xRate) + "％）");
	}
}

<%
'************************************************************************
'*  Javascript関数名: asjSetCalender
'*  機能概要        : カレンダーボタン押下時処理
'*  引数            : vIdName：カレンダーIDの固有名部分
'*                  : vName：カレンダー名称
'*                  : vIsSecond：レイヤー上の場合true
'*  備考            :
'*  更新履歴        : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
%>
function asjSetCalender(vIdName, vName, vIsSecond) {
	var xTop;
	var xLeft;
	if (vIsSecond) {
		xTop = $("#idCalender"+vIdName).position().top + $(window).scrollTop() - 800;
		xLeft = 100;
		<%	If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
		csSetCalender("txt"+vIdName+"Year", "sel"+vIdName+"Month", "sel"+vIdName+"Day", vName, "", asjGetFunc_SetWeekdayName(vIdName), "0", "9999", xTop , xLeft);
		<%	Else %>
		csSetCalender("txt"+vIdName+"Year", "sel"+vIdName+"Month", "sel"+vIdName+"Day", vName, "", asjGetFunc_SetWeekdayName(vIdName), "0", "9999", 0 , 0);
		agTopPosition = apTmpTop + 460;
		agLeftPosition = xLeft;
		csSetPosition();
		<%	End If %>
		csSetPopupSizeSecond();
	} else {
		xTop = $("#idCalender"+vIdName).position().top - 100;
		xLeft = 400;
		<%	If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
		csSetCalender("txt"+vIdName+"Year", "sel"+vIdName+"Month", "sel"+vIdName+"Day", vName, "", asjGetFunc_SetWeekdayName(vIdName), "0", "9999", xTop, xLeft);
		<%	Else %>
		csSetCalender("txt"+vIdName+"Year", "sel"+vIdName+"Month", "sel"+vIdName+"Day", vName, "", asjGetFunc_SetWeekdayName(vIdName), "0", "9999", 0, 0);
		agTopPosition = xTop;
		agLeftPosition = xLeft
		csSetPosition();
		<%	End If %>
	}
}
<%
'************************************************************************
'*  Javascript関数名: asjGetFunc_SetWeekdayName
'*  機能概要        : 曜日設定関数取得処理
'*  引数            : vIdName：カレンダーIDの固有名部分
'*	戻り値			: 曜日を設定する関数
'*  備考            :
'*  更新履歴        : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
%>
function asjGetFunc_SetWeekdayName(vIdName) {
	if (vIdName == "Teishutsu") {
		return function () {cfSetWeekdayName_ById("txtTeishutsuYear","selTeishutsuMonth","selTeishutsuDay","idTeishutsuYoubi");};
	} else if (vIdName == "Kijyun") {
		return function () {cfSetWeekdayName_ById("txtKijyunYear","selKijyunMonth","selKijyunDay","idKijyunYoubi");};
	} else if (vIdName == "SaiyoDate") {
		return function () {cfSetWeekdayName_ById("txtSaiyoDateYear","selSaiyoDateMonth","selSaiyoDateDay","idSaiyoDateYoubi");$("#hidInputMeisaiModify").val("true");};
	}
}


<%
'************************************************************************
'*-------------------- 名称取得関連Ajax呼び出し関数群 -------------------
'************************************************************************

'************************************************************************
'*  Javascript関数名: asjLoadMitsumoriSakiName
'*  機能概要        : 得意先名称または量販店名称の取得
'*  引数            : vNewValue：得意先CDまたは量販店CDの現在値(変更がなければ名称取得しない)
'*  備考            :
'*  更新履歴        : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
%>
var apSavedMitsumoriSakiCd;
function asjLoadMitsumoriSakiName(vNewValue) {
	if (vNewValue == undefined || apSavedMitsumoriSakiCd != vNewValue) {
		apSavedMitsumoriSakiCd = $("#txtMitsumoriSakiCd").val();
		if ($("input[name=rdoMitsumoriSaki]:checked").val() == "1") {
			asjLoadTokuisakiName("txtMitsumoriSakiCd", "idMitsumoriSakiName");
		} else {
			asjLoadRyohantenName("txtMitsumoriSakiCd", "idMitsumoriSakiName");
		}
	}
}


<%
'************************************************************************
'*  Javascript関数名: asjLoadTokuisakiName
'*  機能概要        : 得意先名称の取得
'*  引数            : xTokuisakiId：得意先CDのID
'*                  : vTargetId：名称設定先spanのID
'*  備考            :
'*  更新履歴        : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
%>
function asjLoadTokuisakiName(xTokuisakiId, vTargetId) {
	cfValidateSQL_ById("txtKijyunYear");
	cfValidateSQL_ById(xTokuisakiId);
	$("#hidMitsumoriSakiValid").val("false");
	var xTokuisakiCd = $("#" + xTokuisakiId).val();
	if (xTokuisakiCd == "") {
		$("#" + vTargetId).html("");
	} else {
		var xShiiresakiCd = $("#hidShiiresakiCd").val();
		var xKaikeiTani = $("#selKaikeiTani").val();
		var xKijyunDateYYYYMMDD = $("#txtKijyunYear").val() + $("#selKijyunMonth").val() + $("#selKijyunDay").val();
		<%'[UM_K得意先マスタ].[新 適用開始日]はvarchar(8)なので上記のとおり'/'なしの年月日 %>
		$("#" + vTargetId).load(
			  "../sff220/estimate_GetTokuisakiName_Ajax.asp"
			, {strShiiresakiCd	: xShiiresakiCd
			 , strTokuisakiCd	: xTokuisakiCd
			 , strKaikeiTani	: xKaikeiTani
			 , strKijunDate		: xKijyunDateYYYYMMDD
			 }
			, function(text, status) {
				<%'Ajax用ｾｯｼｮﾝﾁｪｯｸ関数 %>
				if (!csSessionCheck_Ajax(text)) {
					return false;
				}
				if (status == "success") {
					if ($("#estimate_GetTokuisakiName_Ajax_Result").val() == "true") {
						$("#hidMitsumoriSakiValid").val($("#estimate_GetTokuisakiName_Ajax_Valid").val());
						if (vTargetId == "idMitsumoriSakiName" && $("#estimate_GetTokuisakiName_Ajax_DispName").val() != "") {
							$("#txtMitsumoriSakiDispName").val($("#estimate_GetTokuisakiName_Ajax_DispName").val());
						}
					} else {
						alert("得意先名称取得に失敗しました");
					}
				} else {
					alert("得意先名称取得に失敗しました");
					<%	If apblnDebugMode Then %>
					alert(text.substring(text.length - 1000));
					<%	End If %>
				}
			}
		);
	}
}
<%
'************************************************************************
'*  Javascript関数名: asjLoadRyohantenName
'*  機能概要        : 量販店名称の取得
'*  引数            : xRyohantenId：量販店CDのID
'*                  : vTargetId：名称設定先spanのID
'*  備考            :
'*  更新履歴        : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
%>
function asjLoadRyohantenName(xRyohantenId, vTargetId) {
	cfValidateSQL_ById(xRyohantenId);
	$("#hidMitsumoriSakiValid").val("false");
	var xRyohantenCd = $("#" + xRyohantenId).val();
	if (xRyohantenCd == "") {
		$("#" + vTargetId).html("");
	} else {
		var xShiiresakiCd = $("#hidShiiresakiCd").val();
		var xKaikeiTani = $("#selKaikeiTani").val();
		$("#" + vTargetId).load(
			  "../sff220/estimate_GetRyohantenName_Ajax.asp"
			, {strShiiresakiCd	: xShiiresakiCd
			 , strRyohantenCd	: xRyohantenCd
			 , strKaikeiTani	: xKaikeiTani
			 }
			, function(text, status) {
				<%'Ajax用ｾｯｼｮﾝﾁｪｯｸ関数 %>
				if (!csSessionCheck_Ajax(text)) {
					return false;
				}
				if (status == "success") {
					if ($("#estimate_GetRyohantenName_Ajax_Result").val() == "true") {
						$("#hidMitsumoriSakiValid").val($("#estimate_GetRyohantenName_Ajax_Valid").val());
						if (vTargetId == "idMitsumoriSakiName" && $("#estimate_GetRyohantenName_Ajax_DispName").val() != "") {
							$("#txtMitsumoriSakiDispName").val($("#estimate_GetRyohantenName_Ajax_DispName").val());
						}
					} else {
						alert("量販店名称取得に失敗しました");
					}
				} else {
					alert("量販店名称取得に失敗しました");
					<%	If apblnDebugMode Then %>
					alert(text.substring(text.length - 1000));
					<%	End If %>
				}
			}
		);
	}
}
<%
'************************************************************************
'*  Javascript関数名: asjLoadShohinInfo
'*  機能概要        : 商品情報の取得（KK商品コード妥当性チェック）
'*  引数            : なし
'*  備考            :
'*  更新履歴        : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
%>
function asjLoadShohinInfo() {
	$("#hidKKShohinValid").val("");
	cfValidateSQL_ById("txtKKShohinCd");
	var xKKShohinCd = $("#txtKKShohinCd").val();
	if (xKKShohinCd == "") {
		$("#hidKKShohinValid").val("false");
	} else {
		var dataMap = {
			 strShiiresakiCd	: $("#hidShiiresakiCd").val()
			,strKKShohinCd		: $("#txtKKShohinCd").val()
			,strKaikeiTani		: $("#selKaikeiTani").val()
		}
		$("#idShohinInfo").load(
			  "../sff220/estimate_GetShohinInfo_Ajax.asp"
			, dataMap
			, function(text, status) {
				<%'Ajax用ｾｯｼｮﾝﾁｪｯｸ関数 %>
				if (!csSessionCheck_Ajax(text)) {
					return false;
				}
				if (status == "success") {
					if ($("#estimate_GetShohinInfo_Ajax_Result").val() == "true") {
						$("#hidKKShohinValid").val($("#estimate_GetShohinInfo_Ajax_Valid").val());
					}
				} else {
					<%	If apblnDebugMode Then %>
					alert(text.substring(text.length - 1000));
					<%	End If %>
				}
			}
		);
	}
}
<%
'************************************************************************
'*  Javascript関数名: asjLoadMakerName
'*  機能概要        : メーカー名称の取得
'*  引数            : なし
'*  備考            :
'*  更新履歴        : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
%>
var apSavedMakerCd;
function asjLoadMakerName() {
	cfValidateSQL_ById("txtMakerCd");
	var xMakerCd = $("#txtMakerCd").val();
	if (xMakerCd == "") {
		$("#txtMakerNm").val("");
		$("#hidMakerValid").val("false");
	} else {
		var xShiiresakiCd = $("#hidShiiresakiCd").val();
		$("#idMakerName").load(
			  "../sff220/estimate_GetMakerName_Ajax.asp"
			, {strShiiresakiCd	: xShiiresakiCd
			 , strMakerCd		: xMakerCd
			 }
			, function(text, status) {
				<%'Ajax用ｾｯｼｮﾝﾁｪｯｸ関数 %>
				if (!csSessionCheck_Ajax(text)) {
					return false;
				}
				if (status == "success") {
					if ($("#estimate_GetMakerName_Ajax_Result").val() == "true") {
						$("#txtMakerNm").val($("#estimate_GetMakerName_Ajax_Name").val());
						$("#hidMakerValid").val($("#estimate_GetMakerName_Ajax_Valid").val());
					} else {
						alert("メーカー名称取得に失敗しました");
					}
				} else {
					alert("メーカー名称取得に失敗しました");
					<%	If apblnDebugMode Then %>
					alert(text.substring(text.length - 1000));
					<%	End If %>
				}
			}
		);
	}
}
<%
'************************************************************************
'*  Javascript関数名: asjLoadShiiresakiName
'*  機能概要        : 仕入先名称の取得
'*  引数            : なし
'*  備考            :
'*  更新履歴        : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
%>
var apSavedShiiresakiCd;
function asjLoadShiiresakiName() {
	cfValidateSQL_ById("txtShiiresakiCd");
	var xShiiresakiCode = $("#txtShiiresakiCd").val();
	if (xShiiresakiCode == "") {
		$("#txtShiiresakiNm").val("");
		$("#hidShiiresakiValid").val("false");
	} else {
		var xShiiresakiCd = $("#hidShiiresakiCd").val();
		var xKaikeiTani = $("#selKaikeiTani").val();
		var xKijyunDateYYYYMMDD = $("#txtKijyunYear").val() + $("#selKijyunMonth").val() + $("#selKijyunDay").val();
		$("#idShiiresakiName").load(
			  "../sff220/estimate_GetShiiresakiName_Ajax.asp"
			, {strShiiresakiCd		: xShiiresakiCd
			 , strShiiresakiCode	: xShiiresakiCode
			 , strKaikeiTani		: xKaikeiTani
			 , strKijunDate			: xKijyunDateYYYYMMDD
			 }
			, function(text, status) {
				<%'Ajax用ｾｯｼｮﾝﾁｪｯｸ関数 %>
				if (!csSessionCheck_Ajax(text)) {
					return false;
				}
				if (status == "success") {
					if ($("#estimate_GetShiiresakiName_Ajax_Result").val() == "true") {
						$("#txtShiiresakiNm").val($("#estimate_GetShiiresakiName_Ajax_Name").val());
						$("#hidShiiresakiValid").val($("#estimate_GetShiiresakiName_Ajax_Valid").val());
					} else {
						alert("仕入先名称取得に失敗しました");
					}
				} else {
					alert("仕入先名称取得に失敗しました");
					<%	If apblnDebugMode Then %>
					alert(text.substring(text.length - 1000));
					<%	End If %>
				}
			}
		);
	}
}
<%

'************************************************************************
'*-------------------- レイヤ呼び出しAjax関数と関連関数群 ---------------
'************************************************************************

'************************************************************************
'*  Javascript関数名: asjLoadHeaderData
'*  機能概要        : ヘッダデータのロード処理
'*  引数            : dataMap：パラメータ連想配列
'*  備考            :
'*  更新履歴        : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
%>
function asjLoadHeaderData(dataMap) {
	asjHideCommandButtons();
	<%'待ち画像表示 %>
	asjShowAjaxWait();
	
	<%'Ajax処理実行  timeoutの設定は3分%>
	asjHideMessage();
	$("#divMain").html("");
	$.ajaxSetup({timeout:180000, type:"GET"});
	$("#divMain").load("../sff220/estimate_Default_Ajax.asp", dataMap, function(text, status) {asjLoadHeaderData_CallBack(text, status);});
}
<%
'************************************************************************
'*  Javascript関数名: asjLoadHeaderData_CallBack
'*  機能概要        : ヘッダデータのロード処理(コールバック)
'*  引数            : text:応答テキスト
'*                  : status:結果ステータス
'*  備考            :
'*  更新履歴        : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'*                  : Rev 13.9.17  No.13_017 国分(商品検索改修) 見積情報更新後リンクを追加 by 吉村
'************************************************************************
%>
function asjLoadHeaderData_CallBack(text, status) {
	<%'Ajax用ｾｯｼｮﾝﾁｪｯｸ関数 %>
	if (!csSessionCheck_Ajax(text)) {
		return false;
	}
	<%'待ち画像非表示 %>
	asjHideAjaxWait();
	if (status == "success") {
		<%'通信成功 %>
		<%'iPad(iOS4)とAndroidタブレット向けおまじない(画面がブチ切れる現象の回避策) %>
		<% If cfEqDeviceType(G_CON_DEVICE_TABLET) Then %>
		$(".PopupBackgroundWrapper").show();
		$(".PopupBackgroundWrapper").hide();
		<% End If %>
		if ($("#estimate_Default_Ajax_Result").val() == "true") {
			var xMessage = $("#estimate_Default_Ajax_Message").val();
			if (xMessage != "") {
				asjShowMessage(xMessage, $("#estimate_Default_Ajax_ExistLimitedPutput").val());
			}
		} else {
			asjShowMessage(cfNullToDefault($("#estimate_Default_Ajax_Message").val(), "初期処理でエラーが発生しました"));
		}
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
	asjResetDisplay();
}

<%
'************************************************************************
'*  Javascript関数名: asjMovePageMeisai
'*  機能概要        : 明細のページ遷移時の処理
'*  引数            : vHoukou：検索方向（1:次へ、2:前へ）
'*                  : vRecordNumber：レコードナンバー
'*  備考            :
'*  更新履歴        : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
%>
function asjMovePageMeisai(vHoukou, vRecordNumber) {
	var moveType = 0;
	var dataMap = {
		 strSessionId		: $("#hidSessionId").val()
		,strCreateDate		: $("#hidCreateDate").val()
		,strShiiresakiCd	: $("#hidShiiresakiCd").val()
		,strEstimateNo		: $("#hidEstimateNo").val()
		,blnIsEditable		: $("#hidIsEditable").val()
		,intEditType		: 0
		,intMeisaiKey		: 0
		,intPageHoukou		: vHoukou
		,lngRcdNumber		: vRecordNumber
	}
	asjLoadMeisaiListData(dataMap);
}
<%
'************************************************************************
'*  Javascript関数名: asjLoadMeisaiListData
'*  機能概要        : 明細データのロード処理
'*  引数            : dataMap：パラメータ連想配列
'*  備考            :
'*  更新履歴        : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
%>
function asjLoadMeisaiListData(dataMap) {
	asjHideCommandButtons();
	<%'待ち画像表示 %>
	asjShowAjaxWait();
	
	<%'Ajax処理実行  timeoutの設定は3分%>
	asjHideMessage();
	$.ajaxSetup({timeout:180000, type:"GET"});
	$("#divMeisai").load("../sff220/estimate_Meisai_Ajax.asp", dataMap, function(text, status) {asjLoadMeisaiListData_CallBack(text, status);});
}
<%
'************************************************************************
'*  Javascript関数名: asjLoadMeisaiListData_CallBack
'*  機能概要        : 明細データのロード処理(コールバック)
'*  引数            : text:応答テキスト
'*                  : status:結果ステータス
'*  備考            :
'*  更新履歴        : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
%>
function asjLoadMeisaiListData_CallBack(text, status) {
	<%'Ajax用ｾｯｼｮﾝﾁｪｯｸ関数 %>
	if (!csSessionCheck_Ajax(text)) {
		return false;
	}
	<%'待ち画像非表示 %>
	asjHideAjaxWait();
	if (status == "success") {
		<%'通信成功 %>
		<%'iPad(iOS4)とAndroidタブレット向けおまじない(画面がブチ切れる現象の回避策) %>
		<% If cfEqDeviceType(G_CON_DEVICE_TABLET) Then %>
		$(".PopupBackgroundWrapper").show();
		$(".PopupBackgroundWrapper").hide();
		<% End If %>
		if ($("#estimate_Meisai_Ajax_Result").val() == "true") {
		} else {
			$("#idMessage").html($("#estimate_Meisai_Ajax_Message").val());
			$("#divMeisaiMain").html($("#divEstimate_Message").html());
		}
	} else if (status == "timeout") {
		<%'タイムアウト %>
		$("#divMeisaiMain").html($("#divTimeout").html());
	} else {
		<%'通信失敗 %>
		$("#idMessage").html("通信エラーが発生しました");
		$("#divMeisaiMain").html($("#divEstimate_Message").html());
		<%	If apblnDebugMode Then %>
		alert(text.substring(text.length - 1000));
		<%	End If %>
	}
	asjResetDisplay();
}
<%
'************************************************************************
'*  Javascript関数名: asjOpenPopupTantoLayer
'*  機能概要        : 担当者選択レイヤー表示処理
'*  引数            : なし
'*  備考            :
'*  更新履歴        : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
%>
function asjOpenPopupTantoLayer() {
	apTmpTop = $(this).position().top;
	
	if (!cfValidateIsBlank_ById("txtMitsumoriSakiCd", ($("#hidMitsumoriSaki").val() == 1) ? "得意先コード" : "量販店コード")) {
		return false;
	}
	var dataMap = {
		 strShiiresakiCd		: $("#hidShiiresakiCd").val()
		,strKaikeiTani			: $("#selKaikeiTani").val()
		,intMitsumoriSaki		: $("#hidMitsumoriSaki").val()
		,strMitsumoriSakiCd		: $("#txtMitsumoriSakiCd").val()
		,strMitsumoriSakiName	: afAjaxSearch_EscapeSJIS($("#idMitsumoriSakiName").html())
	}
	<%'待ち画像表示 %>
	asjShowAjaxWait();
	<%'Ajax処理実行  timeoutの設定は3分%>
	$.ajaxSetup({timeout:180000, type:"GET"});
	
	$("#idTantoLayerMeisai").load("../sff220/estimate_Layer_Tanto_Ajax.asp", dataMap, function(text, status) {asjOpenPopupTantoLayer_CallBack(text, status);});
}
<%
'************************************************************************
'*  Javascript関数名: asjOpenPopupTantoLayer_CallBack
'*  機能概要        : 担当者選択レイヤー表示処理(コールバック)
'*  引数            : text:応答テキスト
'*                  : status:結果ステータス
'*  備考            :
'*  更新履歴        : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
%>
function asjOpenPopupTantoLayer_CallBack(text, status) {
	<%'Ajax用ｾｯｼｮﾝﾁｪｯｸ関数 %>
	if (!csSessionCheck_Ajax(text)) {
		return false;
	}
	<%'待ち画像非表示 %>
	asjHideAjaxWait();
	if (status == "success") {
		<%'通信成功 %>
		if ($("#estimate_Layer_Tanto_Ajax_Result").val() == "true") {
			<%'担当者選択レイヤー表示 %>
			<%	If afIsScrollTopEnabled() Then %>
			cfOpenPopup("idTantoLayer", (document.documentElement.scrollTop || document.body.scrollTop) + 30, 30);
			<%	Else %>
			cfOpenPopup("idTantoLayer", apTmpTop - 80, 150);
			<%	End If %>
		} else {
			asjShowMessage($("#estimate_Layer_Tanto_Ajax_Message").val());
		}
	} else if (status == "timeout") {
		<%'タイムアウト %>
		asjShowMessage($("#divTimeout").html());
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
'*  Javascript関数名: asjSetTantoInfoValue
'*  機能概要        : 担当者選択時の処理
'*  引数            : vTanto          : 得意先担当者名
'*                  : vMitsumoriKigen : 見積有効期限
'*                  : vNouhinBasho    : 納品場所
'*                  : vShiharaiJyoken : 支払条件
'*  備考            :
'*  更新履歴        : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
%>
function asjSetTantoInfoValue(vTanto, vMitsumoriKigen, vNouhinBasho, vShiharaiJyoken) {
	<%'得意先(量販店)担当者%>
	$("#txtTanto").val(vTanto);
	<%'見積有効期限%>
	$("#txtMitsumoriKigen").val(vMitsumoriKigen);
	<%'納品場所%>
	$("#txtNouhinBasho").val(vNouhinBasho);
	<%'支払条件%>
	$("#txtShiharaiJyoken").val(vShiharaiJyoken);
	cfClosePopup();
}

<%
'************************************************************************
'*  Javascript関数名: asjOpenPopupInputMeisaiLayer
'*  機能概要        : 明細情報入力レイヤー表示処理
'*  引数            : vMeisaiKey：明細行番号
'*  備考            :
'*  更新履歴        : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
%>
function asjOpenPopupInputMeisaiLayer(vMeisaiKey) {
	var dataMap = {
		 strSessionId		: $("#hidSessionId").val()
		,strCreateDate		: $("#hidCreateDate").val()
		,strShiiresakiCd	: $("#hidShiiresakiCd").val()
		,strEstimateNo		: $("#hidEstimateNo").val()
		,blnIsEditable		: $("#hidIsEditable").val()
		,intMeisaiKey		: vMeisaiKey
		,intEditType		: 0
	}
	<%'待ち画像表示 %>
	asjShowAjaxWait();
	<%'Ajax処理実行  timeoutの設定は3分%>
	$.ajaxSetup({timeout:180000, type:"GET"});
	
	$("#idInputMeisaiLayerMeisai").load("../sff220/estimate_Layer_InputMeisai_Ajax.asp", dataMap, function(text, status) {asjOpenPopupInputMeisaiLayer_CallBack(text, status);});
}
<%
'************************************************************************
'*  Javascript関数名: asjOpenPopupInputMeisaiLayer_CallBack
'*  機能概要        : 明細情報入力レイヤー表示処理(コールバック)
'*  引数            : text:応答テキスト
'*                  : status:結果ステータス
'*  備考            :
'*  更新履歴        : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
%>
function asjOpenPopupInputMeisaiLayer_CallBack(text, status) {
	<%'Ajax用ｾｯｼｮﾝﾁｪｯｸ関数 %>
	if (!csSessionCheck_Ajax(text)) {
		return false;
	}
	<%'待ち画像非表示 %>
	asjHideAjaxWait();
	if (status == "success") {
		<%'通信成功 %>
		if ($("#estimate_InputMeisai_Ajax_Result").val() == "true") {
			<%'明細情報入力レイヤー表示 %>
			asjResetDisplay_Layer_InputMeisai();
			<%	If afIsScrollTopEnabled() Then %>
			cfOpenPopup("idInputMeisaiLayer", (document.documentElement.scrollTop || document.body.scrollTop) + 30, 30);
			<%	Else %>
			cfOpenPopup("idInputMeisaiLayer", apTmpTop - 800, 0);
			<%	End If %>
		} else {
			asjShowMessage($("#estimate_InputMeisai_Ajax_Message").val());
			asjCloseLargeBlock("H");
		}
	} else if (status == "timeout") {
		<%'タイムアウト %>
		asjShowMessage($("#divTimeout").html());
		asjCloseLargeBlock("H");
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
'*  Javascript関数名: asjOpenPopupShohinInfoLayer
'*  機能概要        : 商品情報確認レイヤー表示処理
'*  引数            : なし
'*  備考            :
'*  更新履歴        : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
%>
function asjOpenPopupShohinInfoLayer() {
	asjHideMessageMeisai();
	cfValidateSQL_ById("txtKKShohinCd");
	if ($("#txtKKShohinCd").val() == "") {
		alert("ＫＫ商品コードが未入力です");
		return false;
	}
	cfValidateSQL_ById("txtKijyunYear");
	cfValidateSQL_ById("txtShohinName");
	cfValidateSQL_ById("txtKikaku");
	cfValidateSQL_ById("txtIrisu");
	cfValidateSQL_ById("txtMakerCd");
	cfValidateSQL_ById("txtMakerNm");
	cfValidateSQL_ById("txtShiiresakiCd");
	cfValidateSQL_ById("txtShiiresakiNm");
	cfValidateSQL_ById("txtTanka");
	var xKijyunDateYYYYMMDD = $("#txtKijyunYear").val() + $("#selKijyunMonth").val() + $("#selKijyunDay").val();
	<%'[UM_K商品マスタ仕入先別属性部].[新_適用開始日]はvarchar(8)なので上記のとおり'/'なしの年月日 %>
	var dataMap = {
		 strShiiresakiCd	: $("#hidShiiresakiCd").val()
		,strKaikeiTani		: $("#selKaikeiTani").val()
		,strKKShohinCd		: $("#txtKKShohinCd").val()
		,strKijunDate		: xKijyunDateYYYYMMDD
		,strLayerShohinName		: afAjaxSearch_EscapeSJIS($("#txtShohinName").val())
		,strLayerKikaku			: afAjaxSearch_EscapeSJIS($("#txtKikaku").val())
		,strLayerIrisu			: afAjaxSearch_EscapeSJIS($("#txtIrisu").val())
		,strLayerMakerCd		: afAjaxSearch_EscapeSJIS($("#txtMakerCd").val())
		,strLayerMakerNm		: afAjaxSearch_EscapeSJIS($("#txtMakerNm").val())
		,strLayerShiiresakiCd	: afAjaxSearch_EscapeSJIS($("#txtShiiresakiCd").val())
		,strLayerShiiresakiNm	: afAjaxSearch_EscapeSJIS($("#txtShiiresakiNm").val())
		,strLayerTanka			: afAjaxSearch_EscapeSJIS($("#txtTanka").val())
	}
	<%'待ち画像表示 %>
	asjShowAjaxWait("idInputMeisaiLayer")
	<%'Ajax処理実行  timeoutの設定は3分%>
	$.ajaxSetup({timeout:180000, type:"GET"});
	
	$("#idShohinInfoLayerMeisai").load("../sff220/estimate_Layer_ShohinInfo_Ajax.asp", dataMap, function(text, status) {asjOpenPopupShohinInfoLayer_CallBack(text, status);});
}
<%
'************************************************************************
'*  Javascript関数名: asjOpenPopupShohinInfoLayer_CallBack
'*  機能概要        : 商品情報確認レイヤー表示処理(コールバック)
'*  引数            : text:応答テキスト
'*                  : status:結果ステータス
'*  備考            :
'*  更新履歴        : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
%>
function asjOpenPopupShohinInfoLayer_CallBack(text, status) {
	<%'Ajax用ｾｯｼｮﾝﾁｪｯｸ関数 %>
	if (!csSessionCheck_Ajax(text)) {
		return false;
	}
	<%'待ち画像非表示 %>
	asjHideAjaxWait();
	if (status == "success") {
		<%'通信成功 %>
		if ($("#estimate_Layer_ShohinInfo_Ajax_Result").val() == "true") {
			<%'商品情報確認レイヤー表示 %>
			<%	If afIsScrollTopEnabled() Then %>
			cfOpenPopupSecond("idShohinInfoLayer", ((document.documentElement.scrollTop || document.body.scrollTop) + 30), 230);
			<%	Else %>
			cfOpenPopupSecond("idShohinInfoLayer", apTmpTop - 70, 200);
			<%	End If %>
			$("#hidKKShohinValid").val($("#estimate_Layer_ShohinInfo_Ajax_Valid").val());
		} else {
			asjShowMessageMeisai($("#estimate_Layer_ShohinInfo_Ajax_Message").val());
		}
	} else if (status == "timeout") {
		<%'タイムアウト %>
		asjShowMessageMeisai($("#divTimeout").html());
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
'*  Javascript関数名: asjSetShohinMasterValue
'*  機能概要        : 商品情報確認レイヤーの反映ボタン押下時の処理
'*  引数            : vType:タイプ（0:全て、1:商品名称、2:規格、3:入数、4:メーカー、5:仕入先、6:生販単価）
'*  備考            :
'*  更新履歴        : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
%>
function asjSetShohinMasterValue(vType) {
	if (vType == 0 || vType == 1) {
		<%'商品名称%>
		$("#txtShohinName").val($("#txtLayer_ShohinInfo_ShohinName").val());
		$("#idLayer_ShohinInfo_ShohinName").html($("#txtLayer_ShohinInfo_ShohinName").val());
		$("#btntLayer_Hanei_1").addClass("img_hidden");
	}
	if (vType == 0 || vType == 2) {
		<%'規格%>
		$("#txtKikaku").val($("#txtLayer_ShohinInfo_Kikaku").val());
		$("#idLayer_ShohinInfo_Kikaku").html($("#txtLayer_ShohinInfo_Kikaku").val());
		$("#btntLayer_Hanei_2").addClass("img_hidden");
	}
	if (vType == 0 || vType == 3) {
		<%'入数%>
		$("#txtIrisu").val($("#txtLayer_ShohinInfo_Irisu").val());
		$("#idLayer_ShohinInfo_Irisu").html($("#txtLayer_ShohinInfo_Irisu").val());
		$("#btntLayer_Hanei_3").addClass("img_hidden");
	}
	if (vType == 0 || vType == 4) {
		<%'メーカー%>
		$("#txtMakerCd").val($("#txtLayer_ShohinInfo_MakerCd").val());
		$("#txtMakerNm").val($("#txtLayer_ShohinInfo_MakerNm").val());
		if ($("#txtLayer_ShohinInfo_MakerCd").val() == "" && $("#txtLayer_ShohinInfo_MakerNm").val() == "") {
			$("#idLayer_ShohinInfo_Maker").html("");
		} else {
			$("#idLayer_ShohinInfo_Maker").html($("#txtLayer_ShohinInfo_MakerCd").val() + "：" + $("#txtLayer_ShohinInfo_MakerNm").val());
		}
		if ($("#txtLayer_ShohinInfo_MakerNm").val() == "") {
			asjLoadMakerName();
		} else {
			$("#hidMakerValid").val("true");
		}
		$("#btntLayer_Hanei_4").addClass("img_hidden");
	}
	if (vType == 0 || vType == 5) {
		<%'仕入先%>
		$("#txtShiiresakiCd").val($("#txtLayer_ShohinInfo_ShiiresakiCd").val());
		$("#txtShiiresakiNm").val($("#txtLayer_ShohinInfo_ShiiresakiNm").val());
		if ($("#txtLayer_ShohinInfo_ShiiresakiCd").val() == "" && $("#txtLayer_ShohinInfo_ShiiresakiNm").val() == "") {
			$("#idLayer_ShohinInfo_Shiiresaki").html("");
		} else {
			$("#idLayer_ShohinInfo_Shiiresaki").html($("#txtLayer_ShohinInfo_ShiiresakiCd").val() + "：" + $("#txtLayer_ShohinInfo_ShiiresakiNm").val());
		}
		if ($("#txtLayer_ShohinInfo_ShiiresakiNm").val() == "") {
			asjLoadShiiresakiName();
		} else {
			$("#hidShiiresakiValid").val("true");
		}
		$("#btntLayer_Hanei_5").addClass("img_hidden");
	}
	if (vType == 0 || vType == 6) {
		<%'生販単価%>
		$("#txtTanka").val($("#txtLayer_ShohinInfo_Tanka").val());
		$("#txtTanka").trigger("change");
		$("#idLayer_ShohinInfo_Tanka").html($("#txtLayer_ShohinInfo_Tanka").val());
		$("#btntLayer_Hanei_6").addClass("img_hidden");
	}
	for (var xIdx = 1; xIdx <= 6; xIdx++) {
		if ($("#btntLayer_Hanei_" + xIdx).attr("class").indexOf("img_hidden") == -1) {
			return;
		}
	}
	$("#btntLayer_Hanei_0").addClass("img_hidden");
}
<%
'************************************************************************
'*  Javascript関数名: asjOpenPopupShohinInfoPrintWindow
'*  機能概要        : 商品情報印刷用ウィンドウ表示処理
'*  引数            : なし
'*  備考            :
'*  更新履歴        : Rev 13.9.17  No.13_017 国分(商品検索改修) 商品情報確認レイヤーに印刷用ウィンドウへのリンク追加 by 吉村
'************************************************************************
%>
var apShohinInfoPrintWindow;
function asjOpenPopupShohinInfoPrintWindow() {
	var xUrl = "../../../food/common_t/vbs_null.asp"
	var xName = "sff220ShohinInfoPrintWindow_" + $("#hidEstimateNo").val() + "_" + $("#hidMeisaiDispNo").val();
	var xOption = "width=600,height=500,menubar=yes,toolbar=no,scrollbar=no,status=no,location=no,resizable=yes"
	apShohinInfoPrintWindow = window.open(xUrl,xName,xOption);
	frmShohinInfoPrintWindow.hidShohinName.value = $("#idLayer_ShohinInfo_ShohinName").html();
	frmShohinInfoPrintWindow.hidKikaku.value = $("#idLayer_ShohinInfo_Kikaku").html();
	frmShohinInfoPrintWindow.hidIrisu.value = $("#idLayer_ShohinInfo_Irisu").html();
	frmShohinInfoPrintWindow.hidMaker.value = $("#idLayer_ShohinInfo_Maker").html();
	frmShohinInfoPrintWindow.hidShiiresaki.value = $("#idLayer_ShohinInfo_Shiiresaki").html();
	frmShohinInfoPrintWindow.hidTanka.value = $("#idLayer_ShohinInfo_Tanka").html();
	frmShohinInfoPrintWindow.target = xName;
	frmShohinInfoPrintWindow.submit();
	apShohinInfoPrintWindow.focus();
}
<%
'************************************************************************
'*  Javascript関数名: asjOpenPopupSankouKakakuLayer
'*  機能概要        : 参考価格表示レイヤー表示
'*  引数            : なし
'*  備考            :
'*  更新履歴        : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
%>
function asjOpenPopupSankouKakakuLayer() {
	cfValidateComma_ById("txtKKShohinCd");
	cfValidateSQL_ById("txtKKShohinCd");
	if ($("#txtKKShohinCd").val() == "") {
		alert("KK商品コードが未入力です");
		return false;
	}
	if ($("#hidKKShohinValid").val() != "true") {
		asjOpenPopupSankouKakakuLayer_ValidateKKShohinCd();
		return false;
	}
	return asjOpenPopupSankouKakakuLayer_Rest();
}
<%
'*	機能概要: KK商品コードの存在チェック処理
%>
function asjOpenPopupSankouKakakuLayer_ValidateKKShohinCd() {
	var dataMap = {
		 strShiiresakiCd	: $("#hidShiiresakiCd").val()
		,strKKShohinCd		: $("#txtKKShohinCd").val()
		,strKaikeiTani		: $("#selKaikeiTani").val()
	}
	$("#idShohinInfo").load(
		  "../sff220/estimate_GetShohinInfo_Ajax.asp"
		, dataMap
		, function(text, status) {
			if (!csSessionCheck_Ajax(text)) {
				return false;
			}
			if (status == "success") {
				if ($("#estimate_GetShohinInfo_Ajax_Result").val() == "true") {
					$("#hidKKShohinValid").val($("#estimate_GetShohinInfo_Ajax_Valid").val());
					if ($("#hidKKShohinValid").val() == "true") {
						return asjOpenPopupSankouKakakuLayer_Rest();
					} else {
						$("#txtKKShohinCd").focus();
						alert("KK商品コードがマスタに見つかりません\r\nKK商品コードを確認してください");
						return false;
					}
				} else {
					$("#txtKKShohinCd").focus();
					alert("KK商品コードの確認時にサーバーエラーが発生しました");
					return false;
				}
			} else {
				$("#txtKKShohinCd").focus();
				alert("KK商品コードの確認時に通信エラーが発生しました");
				return false;
			}
		}
	);
}
<%
'*	機能概要: 参考価格表示レイヤー表示(残り)
%>
function asjOpenPopupSankouKakakuLayer_Rest() {
	var dataMap = {
		 strShiiresakiCd	: $("#hidShiiresakiCd").val()
		,strKKShohinCd		: $("#txtKKShohinCd").val()
		,strKaikeiTani		: $("#selKaikeiTani").val()
		,intRequestType		: 0
	}
	<%'待ち画像表示 %>
	asjShowAjaxWait("idInputMeisaiLayer");
	<%'Ajax処理実行  timeoutの設定は3分%>
	$.ajaxSetup({timeout:180000, type:"GET"});
	
	$("#idSankouKakakuLayerMeisai").load("../sff220/estimate_Layer_SankouKakaku_Ajax.asp", dataMap, function(text, status) {asjOpenPopupSankouKakakuLayer_CallBack(text, status);});
}
<%
'************************************************************************
'*  Javascript関数名: asjOpenPopupSankouKakakuLayer_CallBack
'*  機能概要        : 参考価格表示レイヤー表示(コールバック)
'*  引数            : text:応答テキスト
'*                  : status:結果ステータス
'*  備考            :
'*  更新履歴        : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
%>
function asjOpenPopupSankouKakakuLayer_CallBack(text, status) {
	<%'Ajax用ｾｯｼｮﾝﾁｪｯｸ関数 %>
	if (!csSessionCheck_Ajax(text)) {
		return false;
	}
	<%'待ち画像非表示 %>
	asjHideAjaxWait();
	if (status == "success") {
		<%'通信成功 %>
		if ($("#estimate_Layer_SankouKakaku_Ajax_Result").val() == "true") {
			<%'参考価格表示レイヤー表示 %>
			<%	If afIsScrollTopEnabled() Then %>
			cfOpenPopupSecond("idSankouKakakuLayer", (document.documentElement.scrollTop || document.body.scrollTop) + 30, 30);
			<%	Else %>
			cfOpenPopupSecond("idSankouKakakuLayer", apTmpTop + 240, 0);
			<%	End If %>
		} else {
			asjShowMessageMeisai($("#estimate_Layer_SankouKakaku_Ajax_Message").val());
		}
	} else if (status == "timeout") {
		<%'タイムアウト %>
		asjShowMessageMeisai($("#divTimeout").html());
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
'*  Javascript関数名: asjRefleshSankouKakakuLayer
'*  機能概要        : 参考価格表示レイヤーの再表示処理
'*  引数            : なし
'*  備考            :
'*  更新履歴        : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
%>
function asjRefleshSankouKakakuLayer() {
	var dataMap = {
		 strShiiresakiCd	: $("#hidShiiresakiCd").val()
		,strKKShohinCd		: $("#txtKKShohinCd").val()
		,strKaikeiTani		: $("#selSankouKakaku_KaikeiTani").val()
		,intRequestType		: 1
	}
	<%'待ち画像表示 %>
	asjShowAjaxWait("idSankouKakakuLayer");
	<%'Ajax処理実行  timeoutの設定は3分%>
	$.ajaxSetup({timeout:180000, type:"GET"});
	
	$("#idSankouKakakuLayerMeisai_Detail").load(
		  "../sff220/estimate_Layer_SankouKakaku_Ajax.asp"
		, dataMap
		, function(text, status) {
			<%'Ajax用ｾｯｼｮﾝﾁｪｯｸ関数 %>
			if (!csSessionCheck_Ajax(text)) {
				return false;
			}
			<%'待ち画像非表示 %>
			asjHideAjaxWait();
			if (status == "success") {
				<%'通信成功 %>
			} else {
				<%'通信失敗 %>
				alert("非同期通信に失敗しました");
				<%	If apblnDebugMode Then %>
				alert(text.substring(text.length - 1000));
				<%	End If %>
			}
		  }
	);
}
<%
End Sub


'************************************************************************
'*-------------------- 見積書出力レイヤー用関数群 -----------------------
'************************************************************************

'************************************************************************
'*	関数名			: Sub asCreateEstimateJavascript_PrintEstimate
'*  機能概要        : 見積書出力レイヤーJavaScript関数の定義
'*  引数            : なし
'*  備考            :
'*  更新履歴        : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Sub asCreateEstimateJavascript_PrintEstimate()

'************************************************************************
'*  Javascript関数名: asjOpenPopupPrintEstimateLayer
'*  機能概要        : 見積書出力レイヤー表示処理
'*  引数            : vPrintMode    : 処理モード（0:見積入力、1:見積検索(見積一覧)、2:見積検索(商品一覧)）
'*                  : vEstimateNo   : 見積書番号（処理モード0の場合に使用）
'*                  : vWkCreateDate : ワーク作成日時（処理モード1,2の場合に使用）
'*  備考            :
'*  更新履歴        : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
%>
function asjOpenPopupPrintEstimateLayer(vPrintMode, vEstimateNo, vWkCreateDate) {
	asjHideMessage();
	var dataMap = {
		 intPrintMode		: vPrintMode
		,strEstimateNo		: vEstimateNo
		,hidWkCreateDate	: vWkCreateDate
	}
	<%'待ち画像表示 %>
	asjShowAjaxWait();
	<%'Ajax処理実行  timeoutの設定は3分%>
	$.ajaxSetup({timeout:180000, type:"GET"});
	
	$("#idPrintEstimateLayerMeisai").load("../sff220/estimate_Layer_PrintEstimate_Ajax.asp", dataMap, function(text, status) {asjOpenPopupPrintEstimateLayer_CallBack(text, status);});
}
<%
'************************************************************************
'*  Javascript関数名: asjOpenPopupPrintEstimateLayer_CallBack
'*  機能概要        : 見積書出力レイヤー表示処理(コールバック)
'*  引数            : text:応答テキスト
'*                  : status:結果ステータス
'*  備考            :
'*  更新履歴        : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
%>
function asjOpenPopupPrintEstimateLayer_CallBack(text, status) {
	<%'Ajax用ｾｯｼｮﾝﾁｪｯｸ関数 %>
	if (!csSessionCheck_Ajax(text)) {
		return false;
	}
	<%'待ち画像非表示 %>
	asjHideAjaxWait();
	if (status == "success") {
		<%'通信成功 %>
		if ($("#estimate_Layer_PrintEstimate_Ajax_Result").val() == "true") {
			<%'見積書出力レイヤー表示 %>
			cfOpenPopup("idPrintEstimateLayer", (document.documentElement.scrollTop || document.body.scrollTop) + 30, 30);
		} else {
			asjShowMessage($("#estimate_Layer_PrintEstimate_Ajax_Message").val());
		}
	} else if (status == "timeout") {
		<%'タイムアウト %>
		asjShowMessage("<% = MSG_ERR001 %>");
	} else {
		<%'通信失敗 %>
		alert("サーバからの応答がありません。しばらくお待ちの上、再度実行してください。");
		<%	If (Request.ServerVariables("SERVER_NAME") = "cos100" And (DB_CONNECTSTRING_MSSQL = "User ID=sa;Password=sa;Database=aspit;Server=aspitdbdev")) Then %>
		alert(text.substring(text.length - 1000));
		<%	End If %>
	}
}
<%
'************************************************************************
'*  Javascript関数名: asjPrintEstimate_Start
'*  機能概要        : 見積書出力処理
'*  引数            : なし
'*  備考            :
'*  更新履歴        : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
%>
var apPrintEstimateReloadCount = 0;
function asjPrintEstimate_Start() {
	apPrintEstimateReloadCount = 0;
	var dataMap = {
		 intExecType		: 1
		,intPrintMode		: $("#estimate_Layer_PrintEstimate_Ajax_PrintMode").val()
		,strEstimateNo		: $("#estimate_Layer_PrintEstimate_Ajax_EstimateNo").val()
		,hidWkCreateDate	: $("#estimate_Layer_PrintEstimate_Ajax_WkCreateDate").val()
		,intTemplateId		: $("#estimate_Layer_PrintEstimate_Ajax_selTemplateId").val()
	}
	<%'待ちメッセージ表示 %>
	$("#idPrintEstimateLayerMeisai_main").hide();
	$("#divPrintEstimateLayerMeisai_Message").show();
	<%'待ち画像表示 %>
	asjShowAjaxWait("idPrintEstimateLayer");
	<%'Ajax処理実行  timeoutの設定は3分%>
	$.ajaxSetup({timeout:180000, type:"GET"});
	
	$("#idPrintEstimateLayerMeisai_main").load("../sff220/estimate_Layer_PrintEstimate_Ajax.asp", dataMap, function(text, status) {asjPrintEstimate_CallBack(text, status);});
}
<%
'************************************************************************
'*  Javascript関数名: asjPrintEstimate_Wait
'*  機能概要        : 見積書出力完了待ち合わせ処理
'*  引数            : なし
'*  備考            :
'*  更新履歴        : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
%>
function asjPrintEstimate_Wait() {
	var dataMap = {
		 intExecType		: 2
		,intPrintMode		: $("#estimate_Layer_PrintEstimate_Ajax_PrintMode").val()
		,strEstimateNo		: $("#estimate_Layer_PrintEstimate_Ajax_EstimateNo").val()
		,hidWkCreateDate	: $("#estimate_Layer_PrintEstimate_Ajax_WkCreateDate").val()
		,intTemplateId		: $("#estimate_Layer_PrintEstimate_Ajax_Print_TemplateId").val()
		,strPrintDateTime	: $("#estimate_Layer_PrintEstimate_Ajax_Print_PrintDateTime").val()
		,strFileName		: $("#estimate_Layer_PrintEstimate_Ajax_Print_FileName").val()
		,strErrorFileName	: $("#estimate_Layer_PrintEstimate_Ajax_Print_ErrorFileName").val()
	}
	<%'待ちメッセージ表示 %>
	$("#idPrintEstimateLayerMeisai_main").hide();
	$("#divPrintEstimateLayerMeisai_Message").show();
	<%'待ち画像表示 %>
	asjShowAjaxWait("idPrintEstimateLayer");
	<%'Ajax処理実行  timeoutの設定は3分%>
	$.ajaxSetup({timeout:180000, type:"GET"});
	
	$("#idPrintEstimateLayerMeisai_main").load("../sff220/estimate_Layer_PrintEstimate_Ajax.asp", dataMap, function(text, status) {asjPrintEstimate_CallBack(text, status);});
}
<%
'************************************************************************
'*  Javascript関数名: asjPrintEstimate_CallBack
'*  機能概要        : 見積書出力処理(コールバック)
'*  引数            : text:応答テキスト
'*                  : status:結果ステータス
'*  備考            :
'*  更新履歴        : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
%>
function asjPrintEstimate_CallBack(text, status) {
	<%'Ajax用ｾｯｼｮﾝﾁｪｯｸ関数 %>
	if (!csSessionCheck_Ajax(text)) {
		return false;
	}
	if (status == "success") {
		<%'通信成功 %>
		if ($("#estimate_Layer_PrintEstimate_Ajax_Print_Result").val() == "true") {
			if ($("#estimate_Layer_PrintEstimate_Ajax_Print_Finished").val() == "true") {
				var xMessage = "見積書出力が完了しました。<br />";
				xMessage = xMessage + "<span style='color: black; font-weight: normal;'>";
				xMessage = xMessage + "<% = cfIIf(cfEqDeviceType(G_CON_DEVICE_PC), "ダウンロードが開始されない場合、", "新しいウィンドウが開かない場合、") %>";
				xMessage = xMessage + "<span class='forLinkText' onclick='frmPrintEstimate.submit()'>こちら</span>を押してください。";
				xMessage = xMessage + "</span>";
				$("#idPrintEstimateLayerMeisai_Message").html(xMessage);
				<%'ファイル取得フォームをサブミット %>
				frmPrintEstimate.submit();
			} else {
				apPrintEstimateReloadCount++;
				if (apPrintEstimateReloadCount < <% = P_CON_BATCH_CHECK_COUNT %>) {
					<%'3秒後(?)待ち合わせ処理をCall %>
					setTimeout("asjPrintEstimate_Wait()", <% = P_CON_BATCH_CHECK_RANGE %>);
					return;
				} else {
					$("#idPrintEstimateLayerMeisai_Message").html("<% = MSG_ERR001 %>");
				}
			}
		} else {
			$("#idPrintEstimateLayerMeisai_Message").html($("#estimate_Layer_PrintEstimate_Ajax_Print_Message").val());
		}
	} else {
		<%'通信失敗 %>
		$("#idPrintEstimateLayerMeisai_Message").html("サーバからの応答がありません。しばらくお待ちの上、再度実行してください。");
		<%	If (Request.ServerVariables("SERVER_NAME") = "cos100" And (DB_CONNECTSTRING_MSSQL = "User ID=sa;Password=sa;Database=aspit;Server=aspitdbdev")) Then %>
		alert(text.substring(text.length - 1000));
		<%	End If %>
	}
	<%'待ち画像非表示 %>
	asjHideAjaxWait();
}
<%
End Sub


'************************************************************************
'*-------------------- 連絡票出力レイヤー用関数群 -----------------------
'************************************************************************

'************************************************************************
'*	関数名			: Sub asCreateEstimateJavascript_PrintEstimate
'*  機能概要        : 連絡票出力レイヤーJavaScript関数の定義
'*  引数            : なし
'*  備考            :
'*  更新履歴        : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Sub asCreateEstimateJavascript_PrintRenrakuHyo()

'************************************************************************
'*  Javascript関数名: asjOpenPopupPrintRenrakuHyoLayer
'*  機能概要        : 連絡票出力レイヤー表示処理
'*  引数            : vPrintMode    : 処理モード（0:見積入力、1:見積検索(見積一覧)、2:見積検索(商品一覧)、3:見積入力(連絡票絞り込みあり)）
'*                  : vEstimateNo   : 見積書番号（処理モード0の場合に使用）
'*                  : vWkCreateDate : ワーク作成日時（処理モード1,2の場合に使用）
'*  備考            :
'*  更新履歴        : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'*                  : Rev 13.9.17  No.13_017 国分(商品検索改修) 見積情報更新後リンクを追加 by 吉村
'************************************************************************
%>
var apPrintRenrakuHyoReloadCount = 0;
function asjOpenPopupPrintRenrakuHyoLayer(vPrintMode, vEstimateNo, vWkCreateDate) {
	asjHideMessage();
	apPrintRenrakuHyoReloadCount = 0;
	var dataMap = {
		 intExecType		: 1
		,intPrintMode		: vPrintMode
		,strEstimateNo		: vEstimateNo
		,hidWkCreateDate	: vWkCreateDate
	}
	<%'待ち画像表示 %>
	asjShowAjaxWait();
	<%'Ajax処理実行  timeoutの設定は3分%>
	$.ajaxSetup({timeout:180000, type:"GET"});
	
	$("#idPrintRenrakuHyoLayerMeisai").load("../sff220/estimate_Layer_PrintRenrakuHyo_Ajax.asp", dataMap, function(text, status) {asjOpenPopupPrintRenrakuHyoLayer_CallBack(text, status);});
}
<%
'************************************************************************
'*  Javascript関数名: asjOpenPopupPrintRenrakuHyoLayer_CallBack
'*  機能概要        : 連絡票出力レイヤー表示処理(コールバック)
'*  引数            : text:応答テキスト
'*                  : status:結果ステータス
'*  備考            :
'*  更新履歴        : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
%>
function asjOpenPopupPrintRenrakuHyoLayer_CallBack(text, status) {
	<%'Ajax用ｾｯｼｮﾝﾁｪｯｸ関数 %>
	if (!csSessionCheck_Ajax(text)) {
		return false;
	}
	if (status == "success") {
		<%'通信成功 %>
		if ($("#estimate_Layer_PrintRenrakuHyo_Ajax_Result").val() == "true") {
			<%'連絡票出力レイヤー表示 %>
			cfOpenPopup("idPrintRenrakuHyoLayer", (document.documentElement.scrollTop || document.body.scrollTop) + 30, 30);
			asjPrintRenrakuHyo_Wait();
			return;
		} else {
			asjShowMessage($("#estimate_Layer_PrintRenrakuHyo_Ajax_Message").val());
		}
	} else if (status == "timeout") {
		<%'タイムアウト %>
		asjShowMessage("<% = MSG_ERR001 %>");
	} else {
		<%'通信失敗 %>
		alert("サーバからの応答がありません。しばらくお待ちの上、再度実行してください。");
		<%	If (Request.ServerVariables("SERVER_NAME") = "cos100" And (DB_CONNECTSTRING_MSSQL = "User ID=sa;Password=sa;Database=aspit;Server=aspitdbdev")) Then %>
		alert(text.substring(text.length - 1000));
		<%	End If %>
	}
	<%'待ち画像非表示 %>
	asjHideAjaxWait();
}
<%
'************************************************************************
'*  Javascript関数名: asjPrintRenrakuHyo_Wait
'*  機能概要        : 連絡票出力完了待ち合わせ処理
'*  引数            : なし
'*  備考            :
'*  更新履歴        : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
%>
function asjPrintRenrakuHyo_Wait() {
	var dataMap = {
		 intExecType		: 2
		,intPrintMode		: $("#estimate_Layer_PrintRenrakuHyo_Ajax_PrintMode").val()
		,strEstimateNo		: $("#estimate_Layer_PrintRenrakuHyo_Ajax_EstimateNo").val()
		,hidWkCreateDate	: $("#estimate_Layer_PrintRenrakuHyo_Ajax_WkCreateDate").val()
		,strFileName		: $("#estimate_Layer_PrintRenrakuHyo_Ajax_FileName").val()
		,strErrorFileName	: $("#estimate_Layer_PrintRenrakuHyo_Ajax_ErrorFileName").val()
	}
	<%'待ち画像表示 %>
	asjShowAjaxWait("idPrintRenrakuHyoLayer");
	<%'Ajax処理実行  timeoutの設定は3分%>
	$.ajaxSetup({timeout:180000, type:"GET"});
	
	$("#idPrintRenrakuHyoLayerMeisai_main").load("../sff220/estimate_Layer_PrintRenrakuHyo_Ajax.asp", dataMap, function(text, status) {asjPrintRenrakuHyo_CallBack(text, status);});
}
<%
'************************************************************************
'*  Javascript関数名: asjPrintRenrakuHyo_CallBack
'*  機能概要        : 連絡票出力処理(コールバック)
'*  引数            : text:応答テキスト
'*                  : status:結果ステータス
'*  備考            :
'*  更新履歴        : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
%>
function asjPrintRenrakuHyo_CallBack(text, status) {
	<%'Ajax用ｾｯｼｮﾝﾁｪｯｸ関数 %>
	if (!csSessionCheck_Ajax(text)) {
		return false;
	}
	if (status == "success") {
		<%'通信成功 %>
		if ($("#estimate_Layer_PrintRenrakuHyo_Ajax_Print_Result").val() == "true") {
			if ($("#estimate_Layer_PrintRenrakuHyo_Ajax_Print_Finished").val() == "true") {
				$("#idPrintRenrakuHyoLayerMeisai_Message").html("連絡票出力が完了しました。");
				<%'ファイル取得フォームをサブミット %>
				frmPrintRenrakuHyo.submit();
			} else {
				apPrintRenrakuHyoReloadCount++;
				if (apPrintRenrakuHyoReloadCount < <% = P_CON_BATCH_CHECK_COUNT %>) {
					<%'3秒後(?)待ち合わせ処理をCall %>
					setTimeout("asjPrintRenrakuHyo_Wait()", <% = P_CON_BATCH_CHECK_RANGE %>);
					return;
				} else {
					$("#idPrintRenrakuHyoLayerMeisai_Message").html("<% = MSG_ERR001 %>");
				}
			}
		} else {
			$("#idPrintRenrakuHyoLayerMeisai_Message").html($("#estimate_Layer_PrintRenrakuHyo_Ajax_Print_Message").val());
		}
	} else {
		<%'通信失敗 %>
		$("#idPrintRenrakuHyoLayerMeisai_Message").html("サーバからの応答がありません。しばらくお待ちの上、再度実行してください。");
		<%	If (Request.ServerVariables("SERVER_NAME") = "cos100" And (DB_CONNECTSTRING_MSSQL = "User ID=sa;Password=sa;Database=aspit;Server=aspitdbdev")) Then %>
		alert(text.substring(text.length - 1000));
		<%	End If %>
	}
	<%'待ち画像非表示 %>
	asjHideAjaxWait();
}
<%
End Sub


'************************************************************************
'*-------------------- ダウンロードレイヤー用関数群 ---------------------
'************************************************************************

'************************************************************************
'*	関数名			: Sub asCreateEstimateJavascript_PrintEstimate
'*  機能概要        : ダウンロードレイヤーJavaScript関数の定義
'*  引数            : なし
'*  備考            :
'*  更新履歴        : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Sub asCreateEstimateJavascript_PrintDownload()

'************************************************************************
'*  Javascript関数名: asjOpenPopupDownloadLayer
'*  機能概要        : ダウンロードレイヤー表示処理
'*  引数            : vPrintMode    : 処理モード（0:見積入力、1:見積検索）
'*                  : vEstimateNo   : 見積書番号（処理モード0の場合に使用）
'*                  : vWkCreateDate : ワーク作成日時（処理モード1,2の場合に使用）
'*  備考            :
'*  更新履歴        : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
%>
function asjOpenPopupDownloadLayer(vPrintMode, vEstimateNo, vWkCreateDate) {
	asjHideMessage();
	var dataMap = {
		 intPrintMode		: vPrintMode
		,strEstimateNo		: vEstimateNo
		,hidWkCreateDate	: vWkCreateDate
	}
	<%'待ち画像表示 %>
	asjShowAjaxWait();
	<%'Ajax処理実行  timeoutの設定は3分%>
	$.ajaxSetup({timeout:180000, type:"GET"});
	
	$("#idDownloadLayerMeisai").load("../sff220/estimate_Layer_Download_Ajax.asp", dataMap, function(text, status) {asjOpenPopupDownloadLayer_CallBack(text, status);});
}
<%
'************************************************************************
'*  Javascript関数名: asjOpenPopupDownloadLayer_CallBack
'*  機能概要        : ダウンロードレイヤー表示処理(コールバック)
'*  引数            : text:応答テキスト
'*                  : status:結果ステータス
'*  備考            :
'*  更新履歴        : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
%>
function asjOpenPopupDownloadLayer_CallBack(text, status) {
	<%'Ajax用ｾｯｼｮﾝﾁｪｯｸ関数 %>
	if (!csSessionCheck_Ajax(text)) {
		return false;
	}
	<%'待ち画像非表示 %>
	asjHideAjaxWait();
	if (status == "success") {
		<%'通信成功 %>
		if ($("#estimate_Layer_Download_Ajax_Result").val() == "true") {
			<%'ダウンロードレイヤー表示 %>
			asjDownloadSelectOnChange($("#estimate_Layer_Download_Ajax_selTemplateId").val());
			cfOpenPopup("idDownloadLayer", (document.documentElement.scrollTop || document.body.scrollTop) + 30, 30);
		} else {
			asjShowMessage($("#estimate_Layer_Download_Ajax_Message").val());
		}
	} else if (status == "timeout") {
		<%'タイムアウト %>
		asjShowMessage("<% = MSG_ERR001 %>");
	} else {
		<%'通信失敗 %>
		alert("サーバからの応答がありません。しばらくお待ちの上、再度実行してください。");
		<%	If (Request.ServerVariables("SERVER_NAME") = "cos100" And (DB_CONNECTSTRING_MSSQL = "User ID=sa;Password=sa;Database=aspit;Server=aspitdbdev")) Then %>
		alert(text.substring(text.length - 1000));
		<%	End If %>
	}
}
<%
'************************************************************************
'*  Javascript関数名: asjDownload_Start
'*  機能概要        : ダウンロード処理
'*  引数            : なし
'*  備考            :
'*  更新履歴        : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
%>
var apDownloadReloadCount = 0;
function asjDownload_Start() {
	apDownloadReloadCount = 0;
	var dataMap = {
		 intExecType		: 1
		,intPrintMode		: $("#estimate_Layer_Download_Ajax_PrintMode").val()
		,strEstimateNo		: $("#estimate_Layer_Download_Ajax_EstimateNo").val()
		,hidWkCreateDate	: $("#estimate_Layer_Download_Ajax_WkCreateDate").val()
		,intTemplateId		: $("#estimate_Layer_Download_Ajax_selTemplateId").val()
		<%'sff230個別の引数%>
		, hidMeisaiKubun    : $("#hidMeisaiKubun" ).val()
		, hidSearchTarget   : $("#hidSearchTarget").val()
		, hidOutputTanni    : $("#hidOutputTanni").val()
		, hidOutputOrder    : $("#hidOutputOrder").val()
		, hidOrderKubun     : $("#idselOrderKubun").val()
		, hidJyokenId       : $("#hidWorkJokenId_sff230").val()
		, hidWorkDeleteFlag : $("#hidWorkDeleteFlag_sff230").val()
		<%If LCase(CStr(SESSION("PROCID"))) = "sff230" Then
			Call asCreateHtml_AjaxPost_AllJyoken()
		End If%>
	}
	<%'待ちメッセージ表示 %>
	$("#idDownloadLayerMeisai_main").hide();
	$("#divDownloadLayerMeisai_Message").show();
	<%'待ち画像表示 %>
	asjShowAjaxWait("idDownloadLayer");
	<%'Ajax処理実行  timeoutの設定は3分%>
	$.ajaxSetup({timeout:180000, type:"GET"});
	
	$("#idDownloadLayerMeisai_main").load("../sff220/estimate_Layer_Download_Ajax.asp", dataMap, function(text, status) {asjDownload_CallBack(text, status);});
}
<%
'************************************************************************
'*  Javascript関数名: asjDownload_Wait
'*  機能概要        : ダウンロード完了待ち合わせ処理
'*  引数            : なし
'*  備考            :
'*  更新履歴        : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
%>
function asjDownload_Wait() {
	var dataMap = {
		 intExecType		: 2
		,hidWkCreateDate	: $("#estimate_Layer_Download_Ajax_Print_WkCreateDate").val()
		,intTemplateId		: $("#estimate_Layer_Download_Ajax_Print_TemplateId").val()
	}
	<%'待ちメッセージ表示 %>
	$("#idDownloadLayerMeisai_main").hide();
	$("#divDownloadLayerMeisai_Message").show();
	<%'待ち画像表示 %>
	asjShowAjaxWait("idDownloadLayer");
	<%'Ajax処理実行  timeoutの設定は3分%>
	$.ajaxSetup({timeout:180000, type:"GET"});
	
	$("#idDownloadLayerMeisai_main").load("../sff220/estimate_Layer_Download_Ajax.asp", dataMap, function(text, status) {asjDownload_CallBack(text, status);});
}
<%
'************************************************************************
'*  Javascript関数名: asjDownload_CallBack
'*  機能概要        : ダウンロード処理(コールバック)
'*  引数            : text:応答テキスト
'*                  : status:結果ステータス
'*  備考            :
'*  更新履歴        : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
%>
function asjDownload_CallBack(text, status) {
	<%'Ajax用ｾｯｼｮﾝﾁｪｯｸ関数 %>
	if (!csSessionCheck_Ajax(text)) {
		return false;
	}
	if (status == "success") {
		<%'通信成功 %>
		if ($("#estimate_Layer_Download_Ajax_Print_Result").val() == "true") {
			if ($("#estimate_Layer_Download_Ajax_Print_Finished").val() == "true") {
				$("#idDownloadLayerMeisai_Message").html("ファイル作成処理終了。");
				<%'ファイル取得フォームをサブミット %>
				frmDownload.submit();
			} else {
				apDownloadReloadCount++;
				if (apDownloadReloadCount < <% = P_CON_BATCH_CHECK_COUNT %>) {
					<%'3秒後(?)待ち合わせ処理をCall %>
					setTimeout("asjDownload_Wait()", <% = P_CON_BATCH_CHECK_RANGE %>);
					return;
				} else {
					$("#idDownloadLayerMeisai_Message").html("<% = MSG_ERR001 %>");
				}
			}
		} else {
			$("#idDownloadLayerMeisai_Message").html($("#estimate_Layer_Download_Ajax_Print_Message").val());
		}
	} else {
		<%'通信失敗 %>
		$("#idDownloadLayerMeisai_Message").html("サーバからの応答がありません。しばらくお待ちの上、再度実行してください。");
		<%	If (Request.ServerVariables("SERVER_NAME") = "cos100" And (DB_CONNECTSTRING_MSSQL = "User ID=sa;Password=sa;Database=aspit;Server=aspitdbdev")) Then %>
		alert(text.substring(text.length - 1000));
		<%	End If %>
	}
	<%'待ち画像非表示 %>
	asjHideAjaxWait();
}
<%
'************************************************************************
'*  Javascript関数名: asjDownloadSelectOnChange
'*  機能概要        : ダウンロードセレクトの変更時処理
'*  引数            : 
'*  備考            : 
'*  更新履歴        : Rev 12.11.6 新規作成 by 神田
'*                  : Rev 13.9.17  No.13_017 国分(商品検索改修) 見積情報更新後リンクを追加 by 吉村
'************************************************************************
%>
function asjDownloadSelectOnChange(vValue){
	$('#idDownloadSelectMessage').css('visibility','hidden');
	if (vValue=='5' || vValue=='15') {
		$('#idDownloadSelectMessage').css('visibility','visible');
	}
}
<%
End Sub
%>

