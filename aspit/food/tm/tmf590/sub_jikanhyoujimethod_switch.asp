
<%@ Language=VBScript %>
<% Option Explicit %>
<!-- sub_jikanhyoujimethod_switch -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include_core.asp"-->
<%
'************************************************************************
'*	ファイル名		: sub_jikanhyoujimethod_switch.asp.asp
'*	版数			: 001
'*	機能概要		: 端数処理画面処理
'*	備考			:
'*	更新履歴		: Rev 15.8.10  部署管理単位項目と時間表示方法項目の追加 by 力久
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
'*	更新履歴		: Rev 15.8.10  部署管理単位項目と時間表示方法項目の追加 by 力久
'************************************************************************

	'Javascript読み込み
	Call asCreateJavascriptHtml_JikanHyoujiMethod
	
	'レイヤー画面表示処理
	Call asCreateHtml_JikanHyoujiMethod

End Sub

Sub asCreateJavascriptHtml_JikanHyoujiMethod()
'************************************************************************
'*	関数名			: Sub asCreateJavascriptHtml_JikanHyoujiMethod 
'*	版数			: 001
'*	機能概要		: Javascript読み込み
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev 15.8.10  部署管理単位項目と時間表示方法項目の追加 by 力久
'************************************************************************
	%>
	<script type="text/javascript" language="JavaScript">
	<!--

    /**
	 *機能概要：コマンドボタン定義
	 */
    $(function () {
        // 閉じる押下時処理
        $("#imgSubJikanHyoujiMethodClose").click(function () {
            cfClosePopup();
        });
    })
    //-->
	</script>
<%
End Sub

Sub asCreateHtml_JikanHyoujiMethod()
'************************************************************************
'*	関数名			: Sub asCreateHtml_JikanHyoujiMethod 
'*	版数			: 001
'*	機能概要		: レイヤー画面表示
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev 15.8.10  部署管理単位項目と時間表示方法項目の追加 by 力久
'************************************************************************
%>
	<form name="frmJikanHyoujiMethod">
		<div id="config_jikanhyoujimethod_div_title" class="common_search_div_title ">
	     	<div id="config_travel_cost_div_title" class="common_search_div_title">
	    		<div class="common_search_divArrow" style="float: left;">&gt;&gt;</div>
	    		<div style="float: left;">時間表示方法</div>
	    		<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" id="imgSubJikanHyoujiMethodClose" alt="閉じる" class="PopupCloser img_right img_button" />
	    		<div style="clear:both;"></div>
	    	</div>
	    	
	    	<table class="common_search_tbl_margin">
	    	<tr><td>
		    <div id="config_jikanhyoujimethod_switch_divMain">
		    <table class="tbl_radius tbl_shadow tbl_border" WIDTH="450px" ALIGN="left" BORDER="1" CELLSPACING="1" >
	    	    <tr>
	         		<td  class="sub_cell_header cell_left">
	    	    	    <span class="white_font">時間表示方法について</span>
	    		    </td>
                </tr>
                <tr>
                    <td align="left" class="sub_cell_field cell_left"  style="height:120px;">
	                	<table>
				    	<tr><td colspan="2">労働時間などの時間表示方法を選択します。</td></tr>
						<tr><td colspan="2">　</td></tr>
						<tr><td colspan="2">
							<table>
							      <td rowspan="2" style="vertical-align:top;">・</td>
							      <td>「１０進法」の場合</td></tr>
							  <tr><td>7時間15分は "7.25"、　10時間30分は "10.5" と表示します。</td></tr>
							      <td rowspan="2" style="vertical-align:top;">・</td>
							      <td>「６０進法」の場合</td>
							  </tr>
							  <tr><td>7時間15分は "7:15"、　10時間30分は "10:30" と表示します。</td></tr>
							</table>
							</td></tr>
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
