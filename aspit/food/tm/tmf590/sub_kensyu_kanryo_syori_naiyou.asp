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
'*	機能概要		: 研修完了時処理内容
'*	備考			:
'*	更新履歴		: Rev 14.8.27  研修情報項目の追加 by 藤本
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
'*	更新履歴		: Rev 14.8.27  研修情報項目の追加 by 藤本
'************************************************************************

	'Javascript読み込み
	Call asCreateJavascriptHtml_KensyuKanryo
	
	'レイヤー画面表示処理
	Call asCreateHtml_KensyuKanryo

End Sub

Sub asCreateJavascriptHtml_KensyuKanryo()
'************************************************************************
'*	関数名			: Sub asCreateJavascriptHtml_KensyuKanryo 
'*	版数			: 001
'*	機能概要		: Javascript読み込み
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev 14.8.27  研修情報項目の追加 by 藤本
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

Sub asCreateHtml_KensyuKanryo()
'************************************************************************
'*	関数名			: Sub asCreateHtml_KensyuKanryo  
'*	版数			: 001
'*	機能概要		: レイヤー画面表示
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev 14.8.27  研修情報項目の追加 by 藤本
'*	　　　　　　	: Rev 15.8.10  部署管理単位項目と時間表示方法項目の追加 by 力久
'************************************************************************
%>
	<form name="frmKensyuKanryo">
		<div id="config_KensyuKanryo_div_title" class="common_search_div_title ">
	     	<div id="config_travel_cost_div_title" class="common_search_div_title">
	    		<div class="common_search_divArrow" style="float: left;">&gt;&gt;</div>
	    		<div style="float: left;">研修完了時処理内容</div>
	    		<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" id="imgSubKensyuKanryoClose" alt="閉じる" class="PopupCloser img_right img_button" />
	    		<div style="clear:both;"></div>
	    	</div>
	    	
	    	<table class="common_search_tbl_margin">
	    	<tr><td>
		    <div id="config_KensyuKanryo_switch_divMain">
		    <table class="tbl_radius tbl_shadow tbl_border" WIDTH="450px" ALIGN="left" BORDER="1" CELLSPACING="1" >
	    	    <tr>
	         		<td  class="sub_cell_header cell_left">
	    	    	    <span class="white_font">研修完了時処理内容について</span>
	    		    </td>
                </tr>
                <tr>
                    <td align="left" class="sub_cell_field cell_left"  style="height:140px;">
	                	<table>
				    	<tr><td colspan="2">研修者一覧で研修完了時に行う処理内容を選択します</td></tr>
						<tr><td colspan="2">◆研修完了のみ</td></tr>
						<tr><td colspan="2">　研修者区分、研修完了日の設定のみ行います</td></tr>
						<tr><td colspan="2">◆研修完了および人件費再計算</td></tr>
						<tr><td colspan="2">　研修者区分、研修完了日、新単価開始日の設定を行い、人件費再計算処理まで行います</td></tr>
						<tr><td colspan="2">※月給者の場合は、研修者区分、研修完了日の設定のみ行います</td></tr>
						<tr><td colspan="2">　人件費再計算処理は行われません</td></tr>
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
