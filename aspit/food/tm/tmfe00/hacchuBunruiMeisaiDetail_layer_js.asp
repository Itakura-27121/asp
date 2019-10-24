<!-- hacchuBunruiMeisaiDetail_layer_js.asp -->
<%
Response.Charset = "Shift_JIS"
%>

<%
Sub asCreateJavascriptHtml_HacchuBunruiMeisaiDetail_Layer()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_HacchuBunruiMeisaiDetail_Layer() 
'*  機能概要    : オーダーブック反映詳細レイヤのJavascriptを出力する
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
%>
<script type="text/javascript">
<!--
var apblnIsModify_HacchuBunruiMeisaiDetailLayer = false;
<%
'************************************************************************
'*  JS関数名    : asChangeHacchuBunruiMeisaiDetailLayer_Item
'*  機能概要    : 入力項目変更時の処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
%>
function asChangeHacchuBunruiMeisaiDetailLayer_Item() {
	apblnIsModify_HacchuBunruiMeisaiDetailLayer = true;
}
<%
'************************************************************************
'*  JS関数名    : asOpenPopupHacchuBunruiMeisaiDetailLayer
'*  機能概要    : 『編集』ボタン押下時の実行処理（レイヤ表示・ajax）
'*  引数        : vIdx            : 行INDEX
'*              : vGyotaiCd       : 業態CD
'*              : vTenpoCd        : 店舗CD
'*              : vHacchuBunruiCd : 発注分類CD
'*  備考        : 無し
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
%>
function asOpenPopupHacchuBunruiMeisaiDetailLayer(vIdx, vGyotaiCd, vTenpoCd, vHacchuBunruiCd) {
	// 明細Divをクリア
	$("#idHacchuBunruiMeisaiDetailLayerMeisai").html("");
	$("#idHacchuBunruiMeisaiDetailLayer").hide();
	// ajaxWait画像を表示
	afAjaxWaitShow();
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	<% If apintSearch_HacchuBunruiTani = P_CON_HACCHU_BUNRUI_TANI_GYOTAI Then %>
	var xstrGyotaiTenpo = afAjaxSearch_EscapeSJIS("業態：" + vGyotaiCd + "　" + $("#hidHacchuBunrui_GyotaiTenpoName_" + vIdx).val())
	<% Else %>
	var xstrGyotaiTenpo = afAjaxSearch_EscapeSJIS("店舗：" + vTenpoCd + "　" + $("#hidHacchuBunrui_GyotaiTenpoName_" + vIdx).val())
	<% End If %>
	var xstrHacchuBunrui = afAjaxSearch_EscapeSJIS("発注分類：" + vHacchuBunruiCd + "　" + $("#hidHacchuBunrui_HacchuBunruiName_" + vIdx).val())
	var xDataMap = {
		  strLogName          : "<% = apstrLogName %>"
		, intHacchuBunruiTani : <% = apintSearch_HacchuBunruiTani %>
		, strShoriId          : <% = apstrHacchuBunruiMeisai_ShoriId %>
		, intIdx              : vIdx
		, intGyotaiCd         : vGyotaiCd
		, intTenpoCd          : vTenpoCd
		, intHacchuBunruiCd   : vHacchuBunruiCd
		, intPageHoukou       : 0
		, intMaxCount         : $("#hidHacchuBunruiMeisai_MaxCount").val()
		, lngRcdNumber        : 0
		, strGyotaiTenpo      : xstrGyotaiTenpo
		, strHacchuBunrui     : xstrHacchuBunrui
		, strCheckDataList    : ""
	}
	//asDebugShowMap(xDataMap);
	$("#idHacchuBunruiMeisaiDetailLayerMeisai").load
		(  "../tmfe00/hacchuBunruiMeisaiDetail_layer_ajax.asp"
		  , xDataMap
		  , function(text, status) {asOpenPopupHacchuBunruiMeisaiDetailLayer_CallBack(text, status);}
		);
}
function asOpenPopupHacchuBunruiMeisaiDetailLayer_CallBack(text, status) {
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
		default:
			// 正常終了・セルの色合わせを実行
			asOnChangeCheckbox_HacchuBunruiMeisaiDetailLayer();
			// レイヤーを表示
			apblnIsModify_HacchuBunruiMeisaiDetailLayer = false;
			afConfirmClosePopup = function() {
				if (apblnIsModify_HacchuBunruiMeisaiDetailLayer) {
					return confirm("編集内容は破棄されますがよろしいですか？");
				}
				return true;
			};
			afShowLayer("idHacchuBunruiMeisaiDetailLayer");
			break;
		}
	} else {
		// ajaxエラー
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		// エラー内容をHTML表示
		$("#idHacchuBunruiMeisaiDetailLayerMeisai").html(text);
		$("#idHacchuBunruiMeisaiDetailLayerMeisai").show();
		afShowLayer("idHacchuBunruiMeisaiDetailLayer");
		<%End If%>
	}
	// ajaxWait画面非表示化
	afAjaxWaitHide();
}
<%
'************************************************************************
'*  JS関数名    : asPageMove_HacchuBunruiMeisaiDetailLayer
'*  機能概要    : オーダーブック反映詳細レイヤのページ遷移時の実行処理（ajax画面更新）
'*  引数        : vObj : ページ遷移アクション起点オブジェクト
'*  備考        : 無し
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
%>
function asPageMove_HacchuBunruiMeisaiDetailLayer(vObj) {
	var xintPageHoukou;
	var xlngRcdNumber = $("#hidHacchuBunruiMeisaiDetailLayer_RcdNumber").val();
	switch (vObj.id) {
	case "imgHacchuBunruiMeisaiDetailLayer_PagePrev2":
		xintPageHoukou = 1;
		xlngRcdNumber = ($("#hidHacchuBunruiMeisaiDetailLayer_MaxCount").val() - 0) * (-1);
		break;
	case "imgHacchuBunruiMeisaiDetailLayer_PagePrev":
		xintPageHoukou = 2;
		break;
	case "selHacchuBunruiMeisaiDetailLayer_Page":
		xintPageHoukou = 1;
		xlngRcdNumber = ($("#hidHacchuBunruiMeisaiDetailLayer_MaxCount").val() - 0) * (vObj.value - 2);
		break;
	case "imgHacchuBunruiMeisaiDetailLayer_PageNext":
		xintPageHoukou = 1;
		break;
	case "imgHacchuBunruiMeisaiDetailLayer_PageNext2":
		xintPageHoukou = 1;
		xlngRcdNumber = ($("#hidHacchuBunruiMeisaiDetailLayer_MaxCount").val() - 0) * ($("#hidHacchuBunruiMeisaiDetailLayer_PageMax").val() - 2);
		break;
	}
	
	var xstrCheckDataList = new Array();
	var xFlg = true;
	$(".chkHacchuBunruiMeisaiDetailLayer_Flg").each(function() {
		if (xFlg) {
			var xShokunzaiCd = $("#hidHacchuBunruiMeisaiDetailLayer_ShokunzaiCd_" + $(this).val()).val();
			var xPriority = 9999;
			if ($("#txtHacchuBunruiMeisaiDetailLayer_Priority_" + $(this).val()).size()) {
				if (!cfValidateIsCode_ById("txtHacchuBunruiMeisaiDetailLayer_Priority_" + $(this).val(), 1)) {
					xFlg = false;
					return;
				}
				if (!cfValidateIsNumeric2_ById("txtHacchuBunruiMeisaiDetailLayer_Priority_" + $(this).val(), 4, 0)) {
					xFlg = false;
					return;
				}
				xPriority = $("#txtHacchuBunruiMeisaiDetailLayer_Priority_" + $(this).val()).val();
			}
			if ($(this).attr("checked")) {
				xstrCheckDataList.push(xShokunzaiCd + ":1:" + xPriority);
			} else {
				xstrCheckDataList.push(xShokunzaiCd + ":0:" + xPriority);
			}
		}
	});
	if (!xFlg) {
		if (vObj.id == "selHacchuBunruiMeisaiDetailLayer_Page") {
			vObj.value = $("#hidHacchuBunruiMeisaiDetailLayer_Page").val();
		}
		return;
	}
	
	// idHacchuBunruiMeisaiDetailLayerMeisaiへのAjax呼出
	var xDataMap = {
		  strLogName          : "<% = apstrLogName %>"
		, intHacchuBunruiTani : <% = apintSearch_HacchuBunruiTani %>
		, strShoriId          : <% = apstrHacchuBunruiMeisai_ShoriId %>
		, intIdx              : $("#hidHacchuBunruiMeisaiDetailLayer_Idx").val()
		, intGyotaiCd         : $("#hidHacchuBunruiMeisaiDetailLayer_GyotaiCd").val()
		, intTenpoCd          : $("#hidHacchuBunruiMeisaiDetailLayer_TenpoCd").val()
		, intHacchuBunruiCd   : $("#hidHacchuBunruiMeisaiDetailLayer_HacchuBunruiCd").val()
		, strCreateDate       : $("#hidHacchuBunruiMeisaiDetailLayer_CreateDate").val()
		, intPageHoukou       : xintPageHoukou
		, intMaxCount         : $("#hidHacchuBunruiMeisaiDetailLayer_MaxCount").val()
		, lngRcdNumber        : xlngRcdNumber
		, strGyotaiTenpo      : afAjaxSearch_EscapeSJIS($("#hidHacchuBunruiMeisaiDetailLayer_GyotaiTenpo").val())
		, strHacchuBunrui     : afAjaxSearch_EscapeSJIS($("#hidHacchuBunruiMeisaiDetailLayer_HacchuBunrui").val())
		, strCheckDataList    : xstrCheckDataList.join()
	}
	asReDisplay_HacchuBunruiMeisaiDetailLayer(xDataMap);
}
<%
'************************************************************************
'*  JS関数名    : asReDisplay_HacchuBunruiMeisaiDetailLayer
'*  機能概要    : idHacchuBunruiMeisaiDetailLayerMeisaiの再表示（ajax画面更新）
'*  引数        : vDataMap : キーと値の組み合わせデータ
'*  備考        : 無し
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
%>
function asReDisplay_HacchuBunruiMeisaiDetailLayer(vDataMap) {
	// 明細Divをクリア
	$("#idHacchuBunruiMeisaiDetailLayerMeisai").html("");
	// ajaxWait画像を表示
	afAjaxWaitShow()
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#idHacchuBunruiMeisaiDetailLayerMeisai").load
		(  "../tmfe00/hacchuBunruiMeisaiDetail_layer_ajax.asp"
		  , vDataMap
		  , function(text, status) {asReDisplay_HacchuBunruiMeisaiDetailLayer_CallBack(text, status);}
		);
}
function asReDisplay_HacchuBunruiMeisaiDetailLayer_CallBack(text, status) {
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	
	// 処理結果確認
	if (status == "success") {
		// 正常終了・セルの色合わせを実行
		asOnChangeCheckbox_HacchuBunruiMeisaiDetailLayer();
	} else {
		// ajaxエラー
		$("#idHacchuBunruiMeisaiDetailLayerMeisai").html(afDecorateMessage("<%= MSG_ERR001%>"));
		<%If apblnConst_DebugMode Then%>
		// エラー内容をHTML表示
		$("#idHacchuBunruiMeisaiDetailLayerMeisai").html(afDecorateMessage("<%= MSG_ERR001%>") + "<br>" + text);
		<%End If%>
	}
	// ajaxWait画面非表示化
	afAjaxWaitHide();
}

<%
'************************************************************************
'*  JS関数名    : asSave_HacchuBunruiMeisaiDetailLayer
'*  機能概要    : 『保存』ボタン押下時の実行処理（ajax）
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
%>
function asSave_HacchuBunruiMeisaiDetailLayer() {
	
	var xstrCheckDataList = new Array();
	var xFlg = true;
	$(".chkHacchuBunruiMeisaiDetailLayer_Flg").each(function() {
		if (xFlg) {
			var xShokunzaiCd = $("#hidHacchuBunruiMeisaiDetailLayer_ShokunzaiCd_" + $(this).val()).val();
			var xPriority = 9999;
			if ($("#txtHacchuBunruiMeisaiDetailLayer_Priority_" + $(this).val()).size()) {
				if (!cfValidateIsCode_ById("txtHacchuBunruiMeisaiDetailLayer_Priority_" + $(this).val(), 1)) {
					xFlg = false;
					return;
				}
				if (!cfValidateIsNumeric2_ById("txtHacchuBunruiMeisaiDetailLayer_Priority_" + $(this).val(), 4, 0)) {
					xFlg = false;
					return;
				}
				xPriority = $("#txtHacchuBunruiMeisaiDetailLayer_Priority_" + $(this).val()).val();
			}
			if ($(this).attr("checked")) {
				xstrCheckDataList.push(xShokunzaiCd + ":1:" + xPriority);
			} else {
				xstrCheckDataList.push(xShokunzaiCd + ":0:" + xPriority);
			}
		}
	});
	if (!xFlg) {
		return;
	}
	
	// idHacchuBunruiMeisaiDetailLayerMeisaiへのAjax呼出
	var xDataMap = {
		  strLogName          : "<% = apstrLogName %>"
		, intHacchuBunruiTani : <% = apintSearch_HacchuBunruiTani %>
		, strShoriId          : <% = apstrHacchuBunruiMeisai_ShoriId %>
		, intIdx              : $("#hidHacchuBunruiMeisaiDetailLayer_Idx").val()
		, intGyotaiCd         : $("#hidHacchuBunruiMeisaiDetailLayer_GyotaiCd").val()
		, intTenpoCd          : $("#hidHacchuBunruiMeisaiDetailLayer_TenpoCd").val()
		, intHacchuBunruiCd   : $("#hidHacchuBunruiMeisaiDetailLayer_HacchuBunruiCd").val()
		, strCreateDate       : $("#hidHacchuBunruiMeisaiDetailLayer_CreateDate").val()
		, intPageHoukou       : 9
		, intMaxCount         : $("#hidHacchuBunruiMeisaiDetailLayer_MaxCount").val()
		, lngRcdNumber        : 0
		, strGyotaiTenpo      : afAjaxSearch_EscapeSJIS($("#hidHacchuBunruiMeisaiDetailLayer_GyotaiTenpo").val())
		, strHacchuBunrui     : afAjaxSearch_EscapeSJIS($("#hidHacchuBunruiMeisaiDetailLayer_HacchuBunrui").val())
		, strCheckDataList    : xstrCheckDataList.join()
	}
	// 一番上にScrollTopさせる
	$(window).scrollTop(0);
	// 明細Divをクリア
	$("#idHacchuBunruiMeisaiDetailLayerMeisai").html("");
	// ajaxWait画像を表示
	afAjaxWaitShow()
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	//asDebugShowMap(xDataMap);
	$("#idHacchuBunruiMeisaiDetailLayerMeisai").load
		(  "../tmfe00/hacchuBunruiMeisaiDetail_layer_ajax.asp"
		  , xDataMap
		  , function(text, status) {asSave_HacchuBunruiMeisaiDetailLayer_CallBack(text, status);}
		);
}
function asSave_HacchuBunruiMeisaiDetailLayer_CallBack(text, status) {
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status == "success") {
		afShowMessage($("#hidHacchuBunruiMeisaiDetail_layer_ajax_save_Message").val());
		if ($("#hidHacchuBunruiMeisaiDetail_layer_ajax_save_Result").val() == "<% = SQL_SUCCESS %>") {
			var xIdx = $("#hidHacchuBunruiMeisaiDetail_layer_ajax_save_Idx").val() - 0;
			var xAddCount = $("#hidHacchuBunruiMeisaiDetail_layer_ajax_save_AddCount").val() - 0;
			var xDelCount = $("#hidHacchuBunruiMeisaiDetail_layer_ajax_save_DelCount").val() - 0;
			var xAfterCount = $("#idHacchuBunrui_BeforeCount_" + xIdx).html() - 0 + xAddCount - xDelCount;
			$("#idHacchuBunrui_AddCount_" + xIdx).html(xAddCount);
			$("#idHacchuBunrui_DelCount_" + xIdx).html(xDelCount);
			$("#idHacchuBunrui_AfterCount_" + xIdx).html(xAfterCount);
			if (xAddCount == 0 && xDelCount == 0) {
				$("#chkHacchuBunruiMeisaiMain_Flg_" + xIdx).removeAttr("checked");
			}
		}
		apblnIsModify_HacchuBunruiMeisaiDetailLayer = false;
		cfClosePopup();
	} else {
		// ajaxエラー
		$("#idHacchuBunruiMeisaiDetailLayerMeisai").html(afDecorateMessage("<%= MSG_ERR001%>"));
		<%If apblnConst_DebugMode Then%>
		// エラー内容をHTML表示
		$("#idHacchuBunruiMeisaiDetailLayerMeisai").html(afDecorateMessage("<%= MSG_ERR001%>") + "<br>" + text);
		<%End If%>
	}
	// ajaxWait画面非表示化
	afAjaxWaitHide();
}
<%
'************************************************************************
'*  JS関数名    : asOnChangeCheckbox_HacchuBunruiMeisaiDetailLayer
'*  機能概要    : 『選択』チェックボックス押下時の実行処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
%>
function asOnChangeCheckbox_HacchuBunruiMeisaiDetailLayer() {
	$(".trHacchuBunruiMeisaiDetail_Add").each(function() {
		$(this).find("td").toggleClass("cell_field_orange", $(this).find("input.chkHacchuBunruiMeisaiDetailLayer_Flg").get(0).checked);
	});
	$(".trHacchuBunruiMeisaiDetail_Delete").each(function() {
		$(this).find("td").toggleClass("cell_field_gray", ! $(this).find("input.chkHacchuBunruiMeisaiDetailLayer_Flg").get(0).checked);
	});
	asChangeHacchuBunruiMeisaiDetailLayer_Item();
}
// -->
</script>
<%
End Sub
%>
