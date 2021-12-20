<!-- sub_travel_cost_main -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<%
'************************************************************************
'*  ファイル名  : sub_travel_cost_main.asp
'*  機能概要    : 交通費上限店舗個別設定画面表示
'*  備考        :
'*  更新履歴    : 2011/04/28 Rev 11.4.28  版数を001とする by 吉村
'*              : 2011/09/02 Rev 11.9.2   勤怠応援先人件費対応 by 橋本
'*              : Rev 15.8.10  部署管理単位項目と時間表示方法項目の追加 by 力久
'*              : Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'*              : Rev 21.12.20 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114） by 吉村
'************************************************************************
Dim xIdx
%>
<script type="text/javascript" language="JavaScript">
<!--
// 件数
var xTravelCostTenpoCnt = <% = apTravelCostTenpoCnt %>;

/**
 *機能概要：コマンドボタン定義
 */
$(function() {
	// 閉じる押下時処理
	$("#imgSubTravelCostClose").click(function(){
		cfClosePopup();
	});
	
	// クリアボタン押下時処理
	$("#imgSubTravelCostClear").click(function(){
		$(".txtTravelCost").val("");
	});
	
	// 保存ボタン押下時処理
	$("#imgSubTravelCostSave").click(function(){
		asjSaveSubTravelCost();
	});
})

/**
 *機能概要：入力チェック後、保存処理画面呼び出し
 */
function asjSaveSubTravelCost() {
var xIdx;
var xObj;
var xTenpoCd;
var xValue;
var xDataSetList;
	for (xIdx = 0; xIdx < xTravelCostTenpoCnt; xIdx++) {
		// 整数8ケタチェック
		xObj = document.getElementById("txtTravelCost_" + xIdx);
		if (!csFuncIsNumeric2(xObj, 8, 0)) {
			return false;
		}
		// マイナスチェック
		if (xObj.value < 0) {
			alert(MSG_ERR003_1);
			xObj.focus();
			return false;
		}
	}
	
	xDataSetList = new Array();
	for (xIdx = 0; xIdx < xTravelCostTenpoCnt; xIdx++) {
		xTenpoCd = $("#hidTravelCostTenpoCd_" + xIdx).val();
		xValue = $("#txtTravelCost_" + xIdx).val();
		xDataSetList.push(xTenpoCd + ":" + xValue);
	}
	
	// Wait画像表示
	$("#Ajax_divWait").show();
	// 明細クリア
	$("#config_travel_cost_divMain").html("");
	// クリアボタンを使用不可に
	$("#imgSubTravelCostClear").toggle(false);

	var xDataMap = {DataSetList	: xDataSetList.join(",")}
	csAspitLoad({
	    selector   : "#config_travel_cost_divMain"
        ,name       : "asjSaveSubTravelCost"
        ,url        : "../tmf590/sub_travel_cost_save.asp"
        ,data       : xDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
	    }
        ,error      : function(responseText, textStatus, jqXHR) { // Ajaxエラー時処理
            alert(MSG_ERR010);
        }
        ,complete   : function(responseText, textStatus, jqXHR) { // 共通後処理
            // Wait画像非表示
            $("#Ajax_divWait").hide();
        }
    });
}

/**
 *機能概要：非同期通信終了時処理(loadのコールバック)
 *
 * @param text 応答テキスト
 * @param status 結果ステータス
 */
function asjSaveSubTravelCost_CallBack(text, status) {
	// セッションチェック
	if (!csSessionCheck_Ajax(text)) {
        return;
    }
	// Wait画像非表示
	$("#Ajax_divWait").hide();
	if (status == "success") {
		// 通信成功
	} else {
		// 通信失敗
		alert(MSG_ERR010);
	}
}
//-->
</script>
<form name="frmConfigTravelCost">
	<div id="config_travel_cost_div_title" class="common_search_div_title">
		<div class="common_search_divArrow" style="float: left;">&gt;&gt;</div>
		<div style="float: left;">交通費上限　店舗個別設定</div>
		<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" id="imgSubTravelCostClose" alt="閉じる" class="PopupCloser img_right img_button" />
		<div style="clear:both;"></div>
	</div>
	<%'ボタン%>
	<div id="config_travel_cost_divButtonBlock" style="width: 95%; margin-top:10px;">
		<img src="<% = G_CON_IMG_BTN_SUB_CLEAR %>" id="imgSubTravelCostClear" alt="クリア" class="img_right img_button" />
	</div>
	<div id="config_travel_cost_divMain">
		<table width="410px" class="tbl_radius tbl_shadow tbl_border" style="margin-top: 10px; margin-left:12px; margin-right: 20px;">

		<tr>
			<td width="80px" class="sub_cell_header cell_center" nowrap>店舗CD</td>
			<td width="250px" class="sub_cell_header cell_center" nowrap>店　舗　名</td>
			<td width="80px" class="sub_cell_header cell_center" nowrap>交通費(円)</td>
		</tr>
		</table>
		<div style="width: 462px; height:300px; overflow-x:hidden; overlow-y:auto; padding:0px; margin-left:12px; text-align:left;">
			<table width="410px" class="tbl_radius tbl_shadow tbl_border">

			<%	For xIdx = 0 To apTravelCostTenpoCnt - 1 %>
			<tr>
				<td width="80px" class="sub_cell_field cell_right" nowrap>
					<% = apTravelCostTenpoTbl(0, xIdx) %>
				</td>
				<td width="250px" class="sub_cell_field" nowrap>
					<% = apTravelCostTenpoTbl(1, xIdx) %>
				</td>
				<td width="80px" class="sub_cell_field" nowrap>
					<input type="text" id="txtTravelCost_<% = xIdx %>" name="txtTravelCost_<% = xIdx %>" class="txtNum8 txt_100per txtTravelCost"
					 value="<% = cfZeroToNull(apTravelCostTenpoTbl(2, xIdx)) %>" maxlength="8" />
					<input type="hidden" id="hidTravelCostTenpoCd_<% = xIdx %>" value="<% = apTravelCostTenpoTbl(0, xIdx) %>" />
				</td>
			</tr>
			<%	Next %>
			</table>
		</div>
		<%'ボタン%>
		<div id="config_travel_cost_divButtonBlock2" style="width: 95%; margin-top:10px;">
			<img src="<% = G_CON_IMG_BTN_SUB_SAVE %>" id="imgSubTravelCostSave" alt="保存" class="img_right img_button" />
		</div>
	</div>
	<% '待ち画像 %>
	<%	Call csCommonAjaxWaitHtml() %>
</form>
