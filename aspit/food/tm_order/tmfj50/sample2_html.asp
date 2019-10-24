<!-- sample2_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Sample_2()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Sample_2()
'*  機能概要    : 共通部品使用サンプル画面2のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'************************************************************************
	Dim xIdx
%>

<%
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
【prototype】▼情報表示部DIV▼<br>
<div id="divInfo" style="height:auto; width:730px; padding:10px;">
	<table>
	<colgroup>
		<col width="100px" />
		<col width="130px" />
		<col width="130px" />
		<col width="100px" />
	</colgroup>
	<tr>
		<td>利用者区分</td>
		<td>
			<% = afGetComTypeConstName() %>
		</td>
		<td>ログオン仕入先CD</td>
		<td>
			<% = aplngLogonShiiresakiCd %>
		</td>
	</tr>
	<tr>
		<td>ログオンユーザ</td>
		<td>
			<% = apstrLogonUserId %>
		</td>
		<td>ログオン営業所CD</td>
		<td>
			<% = apintLogonEigyoshoCd %>
		</td>
	</tr>
	</table>
</div>
<%
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
【prototype】▼検索条件入力部DIV▼<br>
<div id="divKensaku" class="divKensakuFrame" style="height:auto; width:800px">
	<table width="100%" class="tbl_radius tbl_shadow tbl_border">
	<colgroup>
		<col width="140px">
		<col width="*">
	</colgroup>
	<tr>
		<td class="cell_header_search KigyoSearchAreaOpener_Shiiresaki">
			企業
			<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
			<input type="hidden" class="Id_SelectBox" value="idKigyoSelector" />
			<input type="hidden" class="LayerTop" value="" />
			<input type="hidden" class="LayerLeft" value="" />
		</td>
		<td class="cell_field" style="padding: 3px;">
			<select id="idKigyoSelector" name="selKigyo" class="sel_100per" size="5" multiple>
			</select>
			<input type="hidden" id="idKigyoSelector_InitValue"    value="<% = 0 %>">
			<input type="hidden" id="idKigyoSelector_FlagNoSelect" value="1">
		</td>
	</tr>
	<tr>
		<td class="cell_header">
			仕入先配送パターン
			<span class="forLinkText" title="(multi企業連動)">※</span>
		</td>
		<td class="cell_field" style="padding: 3px;">
			<select id="idShiiresakiHaisouPatternSelector" name="selShiiresakiHaisouPattern" class="sel_100per" size="5" multiple>
			</select>
			<input type="hidden" id="idShiiresakiHaisouPatternSelector_InitValue"        value="<% = -999 %>">
			<input type="hidden" id="idShiiresakiHaisouPatternSelector_FlagNoSelect"     value="2">
			<input type="hidden" id="idShiiresakiHaisouPatternSelector_ValueType"        value="<% = G_CON_S_SHIIRESAKI_HAISOU_PATTERN_SELECT_VALUE_TYPE_KIGYO_HAISOU_PATTERN %>">
			<input type="hidden" id="idShiiresakiHaisouPatternSelector_IdKigyoSelect"    value="idKigyoSelector">
			<input type="hidden" id="idShiiresakiHaisouPatternSelector_CouplingType"     value="<% = G_CON_COUPLING_TYPE_ONE_VALUE_FILTER %>">
			<input type="hidden" id="idShiiresakiHaisouPatternSelector_SpecialValueType" value="<% = G_CON_SPECIAL_VALUE_TYPE_999NOSELECT %>">
			<input type="hidden" id="idShiiresakiHaisouPatternSelector_ReferHacchuControl" value="1">
		</td>
	</tr>
	</table>
	
	<%'共通セレクトボックス・レイヤー用hidden項目 %>
	<input type="hidden" id="idSelect_Common_MstReferType"			name="Common_MstReferType"				value="<%= apintMstReferType %>">
	<input type="hidden" id="idSelect_Common_FlagMaintenanceOnly"	name="Common_FlagMaintenanceOnly"		value="<%= cfIIf(apblnFlagMaintenanceOnly, 1, 0) %>">
	<input type="hidden" id="idSelect_Common_LogonShiiresakiCd"		name="Select_Common_LogonShiiresakiCd"	value="<%= aplngLogonShiiresakiCd %>">
	<input type="hidden" id="idSelect_Common_LogonEigyoshoCd"		name="Select_Common_LogonEigyoshoCd"	value="<%= apintLogonEigyoshoCd %>">
	<input type="hidden" id="idSelect_Common_TenpoKubun"			name="Select_Common_TenpoKubun"			value="<%= apintTenpoKbn %>">
	<input type="hidden" id="idSelect_Common_KitenDay"				name="Select_Common_KitenDay"			value="<%= apstrKitenDay %>">
	<input type="hidden" id="idSelect_Common_FormId"			value="divKensaku" />
	<input type="hidden" id="idSelect_Common_Func_AjaxWaitShow"	value="afAjaxWaitShow" />
	<input type="hidden" id="idSelect_Common_Func_AjaxWaitHide"	value="afAjaxWaitHide" />
	<input type="hidden" id="idSelect_Common_Func_EscapeSJIS"	value="afAjaxSearch_EscapeSJIS" />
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
【prototype】▼明細表示部DIV▼<br>
<div id="divMeisai" style="height:auto;">
</div>


<%
'--------------------------------------------------
' レイヤー
'--------------------------------------------------
%>
<div id="idMeisaiTestLayer" class="PopupWrapper" style="width: 900px;">
	<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" title="閉じる" class="img_button img_right PopupCloser">
	<div class="divTitleBox1">
		<div class="divTitleBox2">
			<div class="divTitleBox3">明細テストレイヤー</div>
		</div>
	</div>
	<div id="idMeisaiTestLayerMeisai" style="margin-top: 10px;">
	</div>
</div>
<%
'企業検索レイヤー用
Call csCreateKigyoSearchLayerHtml_Shiiresaki(False)
%>

<%
End Sub
%>
