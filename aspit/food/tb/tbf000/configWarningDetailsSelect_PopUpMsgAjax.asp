<%@ Language=VBScript %>
<% Option Explicit %>
<!-- configWarningDetailsSelect_PopUpMsgAjax.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include_core.asp"-->
<%
'************************************************************************
'*	ファイル名		: configWarningDetailsSelect_PopUpMsgAjax.asp
'*	版数			: 001
'*	機能概要		: 警告詳細パターン選択 説明文表示レイヤー
'*	備考			:
'*	更新履歴		: Rev. 14.10.27 新規作成 by 藤本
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
'*	更新履歴		: Rev. 14.10.27 新規作成 by 藤本
'************************************************************************

	'Javascript読み込み
	Call asCreateJavascriptHtml
	
	'レイヤー画面表示処理
	Call asCreateHtml_PopUpMsg

End Sub

Sub asCreateJavascriptHtml()
'************************************************************************
'*	関数名			: Sub asCreateJavascriptHtml
'*	版数			: 001
'*	機能概要		: Javascript読み込み
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev. 14.10.27 新規作成 by 藤本
'************************************************************************
	%>
	<script type="text/javascript" language="JavaScript">
	<!--

	/**
	 *機能概要：コマンドボタン定義
	 */
	$(function() {
		// 閉じる押下時処理
		$("#imgSubPatternSelectSetumeiClose").click(function(){
			cfClosePopup();
		});	
	})
	//-->
	</script>
<%
End Sub

Sub asCreateHtml_PopUpMsg()
'************************************************************************
'*	関数名			: Sub asCreateHtml_PopUpMsg  
'*	版数			: 001
'*	機能概要		: レイヤー画面表示
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev. 14.10.27 新規作成 by 藤本
'************************************************************************
%>
	<form name="frmPopUp_PatternSelectSetumei">
		<div class="common_search_div_title ">
	     	<div class="common_search_div_title">
	    		<div class="common_search_divArrow" style="float: left;">&gt;&gt;</div>
	    		<div style="float: left;">警告詳細パターン選択</div>
	    		<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" id="imgSubPatternSelectSetumeiClose" alt="閉じる" class="PopupCloser img_right img_button" />
	    		<div style="clear:both;"></div>
	    	</div>
	    	
	    	<table class="common_search_tbl_margin">
	    	<tr><td>
		    <div>
		    <table class="tbl_radius tbl_shadow tbl_border" WIDTH="400px" ALIGN="left" BORDER="1" CELLSPACING="1" >
	    	    <tr>
	         		<td  class="sub_cell_header cell_left">
	    	    	    <span color="white">警告詳細パターン選択について</span>
	    		    </td>
                </tr>
                <tr>
                    <td align="left" class="sub_cell_field cell_left"  style="height:160px;">
	                	<table>
				    	<tr><td colspan="2">警告詳細パターンを指定します。</td></tr>
						<tr><td colspan="2">&nbsp;</td></tr>
						<tr><td colspan="2">警告詳細設定にて登録したパターンが表示されます。</td></tr>
						<tr><td colspan="2">&nbsp;</td></tr>
						<tr><td colspan="2">FC店舗では、</td></tr>
						<tr><td colspan="2">FCジー企業にて管理対象店舗の設定をこの基本マスタに準拠する</td></tr>
						<tr><td colspan="2">が設定されている場合、リンクが表示されます。</td></tr>
						<tr><td colspan="2">リンククリックにて詳細内容を確認することができます。</td></tr>
						<tr><td colspan="2">設定情報がない場合は、空表示されます。</td></tr>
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
