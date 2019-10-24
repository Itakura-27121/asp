<!-- meisai_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.25 新規作成 by 藤本
'*  　　　　    : Rev 15.8.19 No15-035 店舗ごとに部署作成・時間表記対応 by 力久
'************************************************************************
	Dim xIdx
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
<form id="frmKensaku" name="frmKensaku">
<div id="divKensaku" class="divKensakuFrame" style="height:auto; width:450px">
	<table width="100%" class="tbl_radius tbl_shadow tbl_border">
	<!-- 店舗名 -->
	<%'本部ログイン時のみ表示 %>
	<% If apstrComType = CON_HONBU Then %>
	<tr>
		<td width="100px" class="cell_header_search TenpoSearchAreaOpener" nowrap >
			店舗名
			<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
			<input type="hidden" class="Id_SelectBox" value="idTenpoSelector"  />
			<input type="hidden" class="LayerTop" value="" />
			<input type="hidden" class="LayerLeft" value="350" />
		</td>
		<td class="cell_field" style="padding: 3px;">
			<select id="idTenpoSelector" name="selTenpo" class="sel_100per" size="5" multiple>
			</select>
			<input type="hidden" id="idTenpoSelector_InitValue"     value="<% = 0 %>" aspitignore="true">
			<input type="hidden" id="idTenpoSelector_FlagNoSelect"  value="1" aspitignore="true">
			<input type="hidden" id="idTenpoSelector_ValueType"     value="<% = G_CON_TENPO_SELECT_VALUE_TYPE_INDEX %>" aspitignore="true">
		</td>
	</tr>

	<% End If %>
	<!-- 部署名 -->
	<tr  rowspan="2">
		<td width="100px" class="cell_header">
            <div class="BushoNarrowArea" id="idBushoNarrowArea" style="width:30px;">
                <img src="<%= G_CON_IMG_BTN_NARROW%>" id="imgNarrow"　width="30px" height="20px" style="display: none;">
                <img src="<%= G_CON_IMG_BTN_ALL_DISP%>" id="imgAllDisp"　width="30px" height="20px" style="display: none;">
            </div>
            <span nowrap>部署名</span>
		</td>
		<td class="cell_field">
			<select id="idBushoSelector" name="selBusyo" class="sel_100per" multiple size="5"></select>
			<%'部署セレクト用hidden項目 %>
			<input type="hidden" aspitignore="true" id="idSelect_Busho_InitValue"                value="<%= apstrBusho %>">
			<input type="hidden" aspitignore="true" id="idSelect_Busho_FlagNoSelect"             value="1">
   			<input type="hidden" aspitignore="true" id="idBushoSelector_ValueType"               value="<% = G_CON_BUSHO_SELECT_VALUE_TYPE_CODE %>">
            <input type="hidden" aspitignore="true" id="idBushoSelector_IdBushoNarrowArea"         value="idBushoNarrowArea">
			<input type="hidden" aspitignore="true" id="idBushoSelector_ImgNarrow"                 value="imgNarrow">
			<input type="hidden" aspitignore="true" id="idBushoSelector_ImgAllDisp"                value="imgAllDisp">
 			<input type="hidden" aspitignore="true" id="idBushoSelector_OnlyKigyoBusho"            value="<% = apblnOnlyKigyoBusho %>">
			<input type="hidden" aspitignore="true" id="idBushoSelector_FlagManageBusho"/>
            <input type="hidden" aspitignore="true" id="idBushoSelector_ShiborikomiKbn">
            <% If apblnOnlyKigyoBusho Then %>
            <input type="hidden" aspitignore="true" id="idBushoSelector_IdTenpoSelect"           value="">
            <% Else %>
            <input type="hidden" aspitignore="true" id="idBushoSelector_IdTenpoSelect"           value="idTenpoSelector">
            <% End If %>

		</td>
	</tr>
	</table>
	
	<%'セッションチェック用hidden項目%>
	<%Call csSessionCheck_hiddenHtml()%>
	<%'共通セレクトボックス・レイヤー用hidden項目 %>
	<input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= apintFcMode %>" />
	<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= aplngLogonKigyoCd %>" />
	<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= apstrLogonUserId %>" />
	<input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="<%= apintTenpoKbn %>" />
	<input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%= apstrKitenDay %>" />
	<input type="hidden" aspitignore="true" id="idSelect_Common_FormId"            value="frmKensaku" />
	<input type="hidden" aspitignore="true" id="idSelect_Common_Func_AjaxWaitShow" value="afAjaxWaitShow" />
	<input type="hidden" aspitignore="true" id="idSelect_Common_Func_AjaxWaitHide" value="afAjaxWaitHide" />
	<input type="hidden" aspitignore="true" id="idSelect_Common_Func_EscapeSJIS"   value="afAjaxSearch_EscapeSJIS" />
</div>
</form>



<%
'--------------------------------------------------
' メッセージ表示部
'--------------------------------------------------
Call asCreateHtml_Common_Message
%>

<%
'--------------------------------------------------
' 帳票出力用
'--------------------------------------------------
%>
<div id="divReport" class="nodisp">
</div>


<%
'--------------------------------------------------
' 明細表示部
'--------------------------------------------------
%>
<div id="divMeisai" style="height:auto;">
</div>


<%
'--------------------------------------------------
' レイヤー
'--------------------------------------------------
'店舗検索レイヤー用
Call csCreateTenpoSearchLayerHtml_Param(False)
%>

<%
End Sub
%>
