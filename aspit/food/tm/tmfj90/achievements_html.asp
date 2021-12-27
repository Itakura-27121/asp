<!-- achievements_html.asp -->
<%
Response.Charset = "Shift_JIS"



Sub asCreateHtml_Achievements()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Achievements()
'*  機能概要    : 実績グループ表示設定画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'*              : Rev 21.12.24 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'************************************************************************
    Dim xIdx
%>

<%
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
<form id="frmAchievements" name="frmAchievements">
<div id="divAchievements" class="divAchievementsFrame" style="height:auto; width:650px">

    <%'セッションチェック用hidden項目%>
    <%Call csSessionCheck_hiddenHtml()%>
    <%'共通セレクトボックス・レイヤー用hidden項目 %>
    <input type="hidden" id="idSelect_Common_Mode"              value="<% cwStr(apintFcMode) %>" />
    <input type="hidden" id="idSelect_Common_LogonKigyoCd"      value="<% cwStr(aplngLogonKigyoCd) %>" />
    <input type="hidden" id="idSelect_Common_LogonUserId"       value="<% cwStr(apstrLogonUserId) %>" />
    <input type="hidden" id="idSelect_Common_TenpoKubun"        value="<% cwStr(apintTenpoKbn) %>" />
    <input type="hidden" id="idSelect_Common_KitenDay"          value="<% cwStr(apstrKitenDay) %>" />
    <input type="hidden" id="idSelect_Common_FormId"            aspitignore="true" value="frmAchievements" />
    <input type="hidden" id="idSelect_Common_Func_AjaxWaitShow" aspitignore="true" value="afAjaxWaitShow" />
    <input type="hidden" id="idSelect_Common_Func_AjaxWaitHide" aspitignore="true" value="afAjaxWaitHide" />
    <input type="hidden" id="idSelect_Common_Func_EscapeSJIS"   aspitignore="true" value="afAjaxSearch_EscapeSJIS" />

</div>


<%
'--------------------------------------------------
' メッセージ表示部
'--------------------------------------------------
Call asCreateHtml_Common_Message
%>


<%
'--------------------------------------------------
' 明細表示部
'--------------------------------------------------
%>
<div id="divAchievementsMeisai" style="height:auto;">
</div>

<% '【POPUP】端数処理説明 %>
<div id="divConfigDisplayOutlineArea" class="PopupWrapper divConfigDisplayOutlineArea">
	<form name="frmOutline" >
		<div id="config_outline_div_title" class="common_search_div_title " style="margin-bottom:10px;min-width:665px;">
	     	<div id="config_travel_cost_div_title" class="common_search_div_title" style="width:665px;">
	    		<div class="common_search_divArrow" style="float: left;">&gt;&gt;</div>
	    		<div style="float: left;"><label id='lblTitle'></label></div>
	    		<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" id="imgSubOutlineClose" alt="閉じる" class="PopupCloser img_right img_button" />
	    		<div style="clear:both;"></div>
	    	</div>
	    	
	    	<table class="common_search_tbl_margin">
	    	<tr><td>
		    <div id="config_outline_switch_divMain">
		    <table class="tbl_radius tbl_shadow tbl_border" WIDTH="665px" ALIGN="left" BORDER="1" CELLSPACING="1" >
	    	    <tr>
	         		<td  class="sub_cell_header cell_left">
	    	    	    <div style="color:white"><label id='lblOutlineTitle'></label>について</div>
	    		    </td>
                </tr>
                <tr>
                    <td class="sub_cell_field cell_left" style="height:160px;vertical-align:top;">
                        <div id='divOutlineContents' style="margin-top:10px;margin-left:5px;"></div>
					</td>
				</tr>
			</table>
		    </div>
		    </td></tr>
		    </table>
	    
	    
	    </div>	   
	</form>
</div>
    <input type="hidden" id="hidChangedYet" value="0" />
    <input type="hidden" id="hidPortalYesNo" value="0" />
</form>

<%
'--------------------------------------------------
' 共通部品用レイヤ
'--------------------------------------------------


End Sub

%>

