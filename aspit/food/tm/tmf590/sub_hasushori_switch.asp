<%@ Language=VBScript %>
<% Option Explicit %>
<!-- sub_hasushori_switch -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include_core.asp"-->
<%
'************************************************************************
'*	ファイル名		: sub_hasushori_switch.asp
'*	版数			: 001
'*	機能概要		: 端数処理画面処理
'*	備考			:
'*	更新履歴		: Rev 14.7.15  勤怠データ（時間）の端数処理機能追加 by 安田
'*	　　　　　　	: Rev 15.8.10  部署管理単位項目と時間表示方法項目の追加 by 力久
'************************************************************************
    
	'メイン処理
	Call asMain

Sub asMain()
'************************************************************************
'*	関数名			: Sub asMain 
'*	版数			: 001
'*	機能概要		: メイン処理
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev 14.7.15  勤怠データ（時間）の端数処理機能追加 by 安田
'************************************************************************

	'Javascript読み込み
	Call asCreateJavascriptHtml_Hasushori
	
	'レイヤー画面表示処理
	Call asCreateHtml_Hasushori

End Sub

Sub asCreateJavascriptHtml_Hasushori()
'************************************************************************
'*	関数名			: Sub asCreateJavascriptHtml_Hasushori 
'*	版数			: 001
'*	機能概要		: Javascript読み込み
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev 14.7.15  勤怠データ（時間）の端数処理機能追加 by 安田
'************************************************************************
	%>
	<script type="text/javascript" language="JavaScript">
	<!--

	/**
	 *機能概要：コマンドボタン定義
	 */
	$(function() {
		// 閉じる押下時処理
		$("#imgSubHasuShoriClose").click(function(){
			cfClosePopup();
		});	
	})
	//-->
	</script>
<%
End Sub

Sub asCreateHtml_Hasushori()
'************************************************************************
'*	関数名			: Sub asCreateHtml_Hasushori 
'*	版数			: 001
'*	機能概要		: レイヤー画面表示
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev 14.7.15  勤怠データ（時間）の端数処理機能追加 by 安田
'*	　　　　　　	: Rev 15.8.10  部署管理単位項目と時間表示方法項目の追加 by 力久
'************************************************************************
%>
	<form name="frmHasuShori">
		<div id="config_hasushori_div_title" class="common_search_div_title ">
	     	<div id="config_travel_cost_div_title" class="common_search_div_title">
	    		<div class="common_search_divArrow" style="float: left;">&gt;&gt;</div>
	    		<div style="float: left;">端数処理</div>
	    		<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" id="imgSubHasuShoriClose" alt="閉じる" class="PopupCloser img_right img_button" />
	    		<div style="clear:both;"></div>
	    	</div>
	    	
	    	<table class="common_search_tbl_margin">
	    	<tr><td>
		    <div id="config_hasushori_switch_divMain">
		    <table class="tbl_radius tbl_shadow tbl_border" WIDTH="450px" ALIGN="left" BORDER="1" CELLSPACING="1" >
	    	    <tr>
	         		<td  class="sub_cell_header cell_left">
	    	    	    <span class="white_font">端数処理について</span>
	    		    </td>
                </tr>
                <tr>
                    <td align="left" class="sub_cell_field cell_left"  style="height:160px;">
	                	<table>
				    	<tr><td colspan="2">勤怠入力、応援入力、タイムレコーダーにて出勤時刻、退勤時刻が</td></tr>
						<tr><td colspan="2">それぞれの設定時間により端数処理されます。</td></tr>
						<tr><td colspan="2">
							<table>
							  <tr><td rowspan="4" style="vertical-align:top;">例)</td>
							      <td rowspan="2" style="vertical-align:top;">・</td>
							      <td>端数処理設定(出勤時間)を『10分』とする場合</td></tr>
							  <tr><td>出勤打刻が09:58→10:00にまるめられる</td></tr>
							      <td rowspan="2" style="vertical-align:top;">・</td>
							      <td>端数処理設定(退勤時間)を『15分』とする場合</td>
							  </tr>
							  <tr><td>退勤打刻が09:10→09:00にまるめられる</td></tr>
							</table>
							<br></td></tr>
						<tr><td rowspan="2" style="vertical-align:top;">※</td>
						    <td>タイムレコーダーでの打刻の場合、入店打刻は「出勤時間」の設定で</td>
			    		<tr><td>退店打刻は「退勤時間」の設定で端数処理されます。</td></tr>
						</table>
					</td>
				</tr>
			</table>
		    </div>
		    </td></tr>
		    </table>
	    
	    
	    </div>	   
	</form>
<%
End Sub
%>
