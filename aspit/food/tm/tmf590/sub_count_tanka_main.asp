<!-- sub_count_tanka_main -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<%
'************************************************************************
'*	ファイル名		: sub_count_tanka_main.asp
'*	版数			: 001
'*	機能概要		: カウント単価設定画面表示
'*	備考			:
'*	更新履歴		: 2011/04/28 Rev 11.4.28  版数を001とする by 吉村
'*	　　　　		: 2011/09/02 Rev 11.9.2   勤怠応援先人件費対応 by 橋本
'*	　　　　　　	: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
Dim xIdx
%>
<script type="text/javascript" language="JavaScript">
<!--
// 店舗CD
var xTenpoCd = <% = apCountTanka_TenpoCd %>;

/**
 *機能概要：コマンドボタン定義
 */
$(function() {
	// 閉じる押下時処理
	$("#imgSubCountTankaClose").click(function(){
		cfClosePopup();
	});
	
	// 保存ボタン押下時処理
	$("#imgSubCountTankaSave").click(function(){
		asjSaveSubCountTanka();
	});
})

/**
 *機能概要：入力チェック後、保存処理画面呼び出し
 */
function asjSaveSubCountTanka() {
var xIdx;
var xObj;
var xCountTanka = new Array(3);
var xCountKbn = new Array(3);
	for (xIdx = 1; xIdx <= 3; xIdx++) {
		// 整数6ケタチェック
		xObj = document.getElementById("txtCountTanka" + xIdx);
		if (!csFuncIsNumeric2(xObj, 6, 0)) {
			return false;
		}
		// マイナスチェック
		if (xObj.value < 0) {
			alert("正しい数値を入力してください");
			xObj.focus();
			return false;
		}
		xCountTanka[xIdx - 1] = xObj.value;
		xCountKbn[xIdx - 1] = $("input[name=rdoCountKbn" + xIdx + "]:checked").val();
	}
	
	// Wait画像表示
	$("#Ajax_divWait").show();
	// 明細クリア
	$("#config_count_tanka_divMain").html("");
	var xDataMap = {
	        TenpoCd : xTenpoCd
          , CountTanka1 : xCountTanka[0]
          , CountTanka2 : xCountTanka[1]
          , CountTanka3 : xCountTanka[2]
          , CountKbn1 : xCountKbn[0]
          , CountKbn2 : xCountKbn[1]
		  , CountKbn3 : xCountKbn[2]
  }
	csAspitLoad({
	    selector   : "#config_count_tanka_divMain"
        ,name       : "asjSaveSubCountTanka"
        ,url        : "../tmf590/sub_count_tanka_save.asp"
        ,data       : xDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
	    }
        ,error      : function(responseText, textStatus, jqXHR) { // Ajaxエラー時処理
            // 通信失敗
            alert(MSG_ERR010);
        }
        ,complete   : function(responseText, textStatus, jqXHR) { // 共通後処理
            // Wait画像非表示
            $("#Ajax_divWait").hide();
        }
    });

}

//-->
</script>
<form name="frmConfigCountTanka">
	<div id="config_count_tanka_div_title" class="common_search_div_title">
		<div class="common_search_divArrow" style="float: left;">&gt;&gt;</div>
		<div style="float: left;">カウント単価設定</div>
		<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" id="imgSubCountTankaClose" alt="閉じる" class="PopupCloser img_right img_button" />
		<div style="clear:both;"></div>
	</div>
	<table width="350px" class="common_search_tbl_margin">
	<tr>
		<td>
			<table width="178px" class="tbl_radius tbl_shadow tbl_border">
			<tr>
				<td id="config_count_tanka_title" class="sub_cell_header cell_center"><% = apCountTanka_Name %></td>
			</tr>
			</table>
		</td>
	</tr>
	</table>
	<div style="clear:both;"></div>
	<div id="config_count_tanka_divMain">
		<table width="350px" align="center" class="tbl_radius tbl_shadow tbl_border common_search_tbl_margin">

		<tr>
			<td width="110px" class="sub_cell_header cell_center" nowrap>名称</td>
			<td width="80px" class="sub_cell_header cell_center" nowrap>単価</td>
			<td width="160px" class="sub_cell_header cell_center" nowrap>計上区分</td>
		</tr>
		<%	For xIdx = 1 To 3 %>
		<tr>
			<td class="sub_cell_field" nowrap>
				<% = apCountTanka_CountNm(xIdx-1) %>
			</td>
			<td class="sub_cell_field" nowrap>
				<input type="text" id="txtCountTanka<% = xIdx %>" name="txtCountTanka<% = xIdx %>" class="txtNum6 txt_100per"
				 value="<% = cfZeroToNull(apCountTanka_CountTanka(xIdx-1)) %>" maxlength="6" />
			</td>
			<td class="sub_cell_field" nowrap>
				<input type="radio" name="rdoCountKbn<% = xIdx %>" id="rdoCountKbn<% = xIdx %>_0"
				 value="0" <% = cfCompareToChecked(apCountTanka_CountKbn(xIdx-1), 0) %>>
				<label for="rdoCountKbn<% = xIdx %>_0">支払（＋）</label>
				<input type="radio" name="rdoCountKbn<% = xIdx %>" id="rdoCountKbn<% = xIdx %>_1"
				 value="1" <% = cfCompareToChecked(apCountTanka_CountKbn(xIdx-1), 1) %>>
				<label for="rdoCountKbn<% = xIdx %>_1">徴収（－）</label>
			</td>
		</tr>
		<%	Next %>
		</table>
		<%'ボタン%>
		<div id="config_count_tanka_divButtonBlock" style="width: 95%; margin-top:10px;">
			<img src="<% = G_CON_IMG_BTN_SUB_SAVE %>" id="imgSubCountTankaSave" alt="保存" class="img_right img_button" />
		</div>
	</div>
	<% '待ち画像 %>
	<%	Call csCommonAjaxWaitHtml() %>
</form>
