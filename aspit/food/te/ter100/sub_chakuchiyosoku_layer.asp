<%@ Language=VBScript %>
<% Option Explicit %>
<!-- sub_chakuchiyosoku_layer -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include_core.asp"-->
<%
'************************************************************************
'*	ファイル名		: sub_chakuchiyosoku_layer.asp
'*	版数			: 001
'*	機能概要		: 着地予測説明処理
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
	Call asCreateJavascriptHtml_ChakuchiYosoku
	
	'レイヤー画面表示処理
	Call asCreateHtml_ChakuchiYosoku

End Sub

Sub asCreateJavascriptHtml_ChakuchiYosoku()
'************************************************************************
'*	関数名			: Sub asCreateJavascriptHtml_ChakuchiYosoku 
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
		$("#imgSubChakuchiYosokuClose").click(function(){
			cfClosePopup();
		});	
	})
	//-->
	</script>
<%
End Sub

Sub asCreateHtml_ChakuchiYosoku()
'************************************************************************
'*	関数名			: Sub asCreateHtml_ChakuchiYosoku 
'*	版数			: 001
'*	機能概要		: レイヤー画面表示
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev 14.7.24  勤怠シフト改善１次対応 by 安田
'************************************************************************
%>
	<form name="frmChakuchiYosoku">
		<div id="config_ChakuchiYosoku_div_title" class="common_search_div_title ">
	     	<div id="config_travel_cost_div_title" class="common_search_div_title">
	    		<div class="common_search_divArrow" style="float: left;">&gt;&gt;</div>
	    		<div style="float: left;">着地予測時間</div>
	    		<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" id="imgSubChakuchiYosokuClose" alt="閉じる" class="PopupCloser img_right img_button" />
	    		<div style="clear:both;"></div>
	    	</div>
	    	
	    	<table class="common_search_tbl_margin" width="460px" height="160px">
	    	<tr><td class="sub_cell_field cell_center">
		    	<table>
		    	<tr><td>
				表示対象データの開始日から終了日までの累計労働時間（予測）を表示し、
				</td></tr>
				<tr><td>
				計として着地予測時間を表示
				</td></tr>
				<tr><td>
					<table>
						<tr><td rowspan="4"  style="vertical-align:top;">※</td>
							<td>過去日の累計時間</td>
							<td>：</td>
							<td>実働時間の累計時間</td></tr>
						<tr><td rowspan="2"  style="vertical-align:top;">当日の累計時間</td>
							<td rowspan="2"  style="vertical-align:top;">：</td>
							<td>実働時間データがあれば実働時間の累計時間</td></tr>
						<tr><td>実働時間データがなければシフト時間の累計時間</td></tr>
						<tr><td>未来日の累計時間</td>
						 	<td>：</td>
						 	<td>シフト時間の累計時間</td></tr>
					<table>
				</td></tr>
				<tr><td>
					（過去日、当日、未来日については日付切替時刻を考慮)
			    </td></tr>
			    </table>
		    </td></tr>
		    </table> 
	    </div>	   
	</form>
<%
End Sub
%>
