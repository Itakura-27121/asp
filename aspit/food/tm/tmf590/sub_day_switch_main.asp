<!-- sub_day_switch_main -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<%
'************************************************************************
'*	ファイル名		: sub_day_switch_main.asp
'*	版数			: 001
'*	機能概要		: 日付切替区分説明画面表示
'*	備考			:
'*	更新履歴		: 2014/04/24 Rev 14.4.24  版数を001とする by 樋野
'*	　　　　　　	: Rev 15.8.10  部署管理単位項目と時間表示方法項目の追加 by 力久
'*	　　　　　　	: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
Dim xIdx
%>
<script type="text/javascript" language="JavaScript">
<!--

/**
 *機能概要：コマンドボタン定義
 */
$(function() {
	// 閉じる押下時処理
	$("#imgSubDaySwitchClose").click(function(){
		cfClosePopup();
	});	
})

/**
 *機能概要：非同期通信終了時処理(loadのコールバック)
 *
 * @param text 応答テキスト
 * @param status 結果ステータス
 */
function asjDaySwitch_CallBack(text, status) {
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
<form name="frmDaySwitch">
	<div id="config_day_switch_div_title" class="common_search_div_title " style="width:400px;height:300px;">
     	<div id="config_travel_cost_div_title" class="common_search_div_title">
    		<div class="common_search_divArrow" style="float: left;">&gt;&gt;</div>
    		<div style="float: left;">日付切替時刻</div>
    		<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" id="imgSubDaySwitchClose" alt="閉じる" class="PopupCloser img_right img_button" />
    		<div style="clear:both;"></div>
    	</div>
    	
    	<table class="common_search_tbl_margin">
    	<tr><td>
	    <div id="config_day_switch_divMain">
	    	<table class="tbl_radius tbl_shadow tbl_border" WIDTH="450px" ALIGN="left" BORDER="1" CELLSPACING="1" >
	    	    <tr>
	         		<td  class="sub_cell_header cell_left" width="450px">
	    	    	    <span class="white_font">日付切替時刻を「00:00」とする場合</span>
	    		    </td>
                </tr>
	    	    <tr>
	          		<td align="left" class="sub_cell_field cell_left" width="450px">
		        	    日付切替時刻が「00:00」の場合は、日付切替時刻の詳細は加味されません
			        </td>
                </tr>      
		        <tr>
	    	    	<td  class="sub_cell_header cell_left" width="450px">
		    	        <span class="white_font">日付切替時刻を「00:00」以外とする場合</span>
			        </td>
                </tr>    
		        <tr>
	         		<td align="left" class="sub_cell_field cell_left" width="450px">
	         		<br/>
		         	    例）日付切替時刻 07:00 本日 2014/04/07とします<br>
		    	        1)日付切替時刻までを前日として扱う場合<br>
		    	          &nbsp;07:00まで  2014/04/06扱い<br>
		    	          &nbsp;07:00以降  2014/04/07扱い<br>
		    	        2)日付切替時刻までを当日として扱う場合<br>
		    	          &nbsp;07:00まで  2014/04/07扱い<br>
		    	          &nbsp;07:00以降  2014/04/08扱い<br><br>
			        </td>
                </tr>                                
		    </table>
	    </div>
	    </td></tr>
	    </table>
    </div>	   
</form>
