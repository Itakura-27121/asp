<%@ Language=VBScript %>
<% Option Explicit %>
<!-- sub_kairitime_layer -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include_core.asp"-->
<%
'************************************************************************
'*	ファイル名		: sub_kairitime_layer.asp
'*	版数			: 001
'*	機能概要		: 乖離時間説明画面処理
'*	備考			:
'*	更新履歴		: Rev 14.7.24  勤怠シフト改善１次対応 by 安田
'*	        		: Rev 14.11.17  INCLUDE見直し by 安田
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
'*	更新履歴		: Rev 14.7.24  勤怠シフト改善１次対応 by 安田
'************************************************************************

	'Javascript読み込み
	Call asCreateJavascriptHtml_KairiTime
	
	'レイヤー画面表示処理
	Call asCreateHtml_KairiTime

End Sub

Sub asCreateJavascriptHtml_KairiTime()
'************************************************************************
'*	関数名			: Sub asCreateJavascriptHtml_KairiTime 
'*	版数			: 001
'*	機能概要		: Javascript読み込み
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev 14.7.24  勤怠シフト改善１次対応 by 安田
'************************************************************************
	%>
	<script type="text/javascript" language="JavaScript">
	<!--

	/**
	 *機能概要：コマンドボタン定義
	 */
	$(function() {
		// 閉じる押下時処理
		$("#imgSubKairiTimeClose").click(function(){
			cfClosePopup();
		});	
	})
	//-->
	</script>
<%
End Sub

Sub asCreateHtml_KairiTime()
'************************************************************************
'*	関数名			: Sub asCreateHtml_KairiTime 
'*	版数			: 001
'*	機能概要		: レイヤー画面表示
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev 14.7.24  勤怠シフト改善１次対応 by 安田
'************************************************************************
%>
	<form name="frmKairiTime">
		<div id="config_KairiTime_div_title" class="common_search_div_title ">
	     	<div id="config_travel_cost_div_title" class="common_search_div_title">
	    		<div class="common_search_divArrow" style="float: left;">&gt;&gt;</div>
	    		<div style="float: left;">乖離時間</div>
	    		<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" id="imgSubKairiTimeClose" alt="閉じる" class="PopupCloser img_right img_button" />
	    		<div style="clear:both;"></div>
	    	</div>
	    	<table class="common_search_tbl_margin" width="380px" height="70px">
	    	<tr><td class="sub_cell_field cell_center">
		    	<table>
		    	<tr><td>
			 	実働時間-シフト時間の値を表示（０の場合は空白表示）
			 	</td></tr>
				<tr><td>
				※当日で実績がない（退勤時間がない）、未来日は空白表示
				</td></tr>
				<tr><td>
				　（当日、未来日については日付切替時刻を考慮）
			    </td></tr>
			    </table>
			</td></tr>
			</table>
	    </div>	   
	</form>
<%
End Sub
%>
