<%@ Language=VBScript %>
<% Option Explicit %>
<!-- sub_kensyu_kanryo_syori_naiyou.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include_core.asp"-->
<%
'************************************************************************
'*	ファイル名		: sub_kensyu_kanryo_syori_naiyou.asp
'*	版数			: 001
'*	機能概要		: 人件費累計開始日 説明レイヤー
'*	備考			:
'*	更新履歴		: Rev. 14.10.17 新規作成 by 藤本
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
'*	更新履歴		: Rev. 14.10.17 新規作成 by 藤本
'************************************************************************

	'Javascript読み込み
	Call asCreateJavascriptHtml_KensyuKanryo
	
	'レイヤー画面表示処理
	Call asCreateHtml_JinkenhiRuikei

End Sub

Sub asCreateJavascriptHtml_KensyuKanryo()
'************************************************************************
'*	関数名			: Sub asCreateJavascriptHtml_KensyuKanryo 
'*	版数			: 001
'*	機能概要		: Javascript読み込み
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev. 14.10.17 新規作成 by 藤本
'************************************************************************
	%>
	<script type="text/javascript" language="JavaScript">
	<!--

	/**
	 *機能概要：コマンドボタン定義
	 */
	$(function() {
		// 閉じる押下時処理
		$("#imgSubKensyuKanryoClose").click(function(){
			cfClosePopup();
		});	
	})
	//-->
	</script>
<%
End Sub

Sub asCreateHtml_JinkenhiRuikei()
'************************************************************************
'*	関数名			: Sub asCreateHtml_JinkenhiRuikei  
'*	版数			: 001
'*	機能概要		: レイヤー画面表示
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev. 14.10.17 新規作成 by 藤本
'*	　　　　　　	: Rev 15.8.10  部署管理単位項目と時間表示方法項目の追加 by 力久
'************************************************************************
%>
	<form name="frmKensyuKanryo">
		<div id="config_KensyuKanryo_div_title" class="common_search_div_title ">
	     	<div id="config_travel_cost_div_title" class="common_search_div_title">
	    		<div class="common_search_divArrow" style="float: left;">&gt;&gt;</div>
	    		<div style="float: left;">人件費累計開始日</div>
	    		<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" id="imgSubKensyuKanryoClose" alt="閉じる" class="PopupCloser img_right img_button" />
	    		<div style="clear:both;"></div>
	    	</div>
	    	
	    	<table class="common_search_tbl_margin">
	    	<tr><td>
		    <div id="config_KensyuKanryo_switch_divMain">
		    <table class="tbl_radius tbl_shadow tbl_border" WIDTH="400px" ALIGN="left" BORDER="1" CELLSPACING="1" >
	    	    <tr>
	         		<td  class="sub_cell_header cell_left">
	    	    	    <span class="white_font">人件費累計開始日について</span>
	    		    </td>
                </tr>
                <tr>
                    <td align="left" class="sub_cell_field cell_left"  style="height:100px;">
	                	<table>
				    	<tr><td colspan="2">年間の人件費集計の開始日を入力します</td></tr>
						<tr><td colspan="2">　</td></tr>
						<tr><td colspan="2">(例)</td></tr>
						<tr><td colspan="2">月末締めの翌月払いの場合１月～１２月の収入は</td></tr>
						<tr><td colspan="2">１２月～１１月勤務の分となるため開始日は</td></tr>
						<tr><td colspan="2">１２月度を設定する</td></tr>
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
