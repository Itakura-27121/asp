<!-- kokubu_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Kokubu()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Kokubu()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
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
<div id="divInfo" style="height:auto; width:930px; padding:10px;">
	<table>
	<colgroup>
		<col width="90px" />
		<col width="120px" />
		<col width="120px" />
		<col width="100px" />
		<col width="120px" />
		<col width="80px" />
		<col width="90px" />
		<col width="120px" />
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
		<td>ログオン営業所CD</td>
		<td>
			<% = apintLogonEigyoshoCd %>
		</td>
		<td>ログオンユーザ</td>
		<td>
			<% = apstrLogonUserId %>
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
<form id="frmKensaku" name="frmKensaku">
<div id="divKensaku" class="divKensakuFrame" style="height:auto; width:800px">
	<table width="100%" class="tbl_radius tbl_shadow tbl_border">
	<colgroup>
		<col width="140px">
		<col width="*">
	</colgroup>
	<tr>
		<td class="cell_header">
			業者大分類
			<span class="forLinkText" title="(連動なし)">※</span>
		</td>
		<td class="cell_field" style="padding: 3px;">
			<select id="intGyoshaDaiBunrui" class="sel_100per">
			</select>
			<input type="hidden" aspitignore="true" id="intGyoshaDaiBunrui_InitValue"     value="<% = apintGyoshaDaiBunrui %>">
		</td>
	</tr>
	<tr>
		<td class="cell_header">
			業者中分類
			<span class="forLinkText" title="(大分類連動)">※</span>
		</td>
		<td class="cell_field" style="padding: 3px;">
			<select id="intGyoshaChuBunrui" class="sel_100per">
			</select>
			<input type="hidden" aspitignore="true" id="intGyoshaChuBunrui_InitValue"     value="<% = apintGyoshaChuBunrui %>">
			<input type="hidden" aspitignore="true" id="intGyoshaChuBunrui_IdDaiBunrui"   value="intGyoshaDaiBunrui">
		</td>
	</tr>
	<tr>
		<td class="cell_header">
			業者小分類
			<span class="forLinkText" title="(中分類連動)">※</span>
		</td>
		<td class="cell_field" style="padding: 3px;">
			<select id="intGyoshaShoBunrui" name="selGyoshaShoBunrui" class="sel_100per">
			</select>
			<input type="hidden" aspitignore="true" id="intGyoshaShoBunrui_InitValue"     value="<% = apintGyoshaShoBunrui %>">
			<input type="hidden" aspitignore="true" id="intGyoshaShoBunrui_IdDaiBunrui"   value="intGyoshaDaiBunrui">
			<input type="hidden" aspitignore="true" id="intGyoshaShoBunrui_IdChuBunrui"   value="intGyoshaChuBunrui">
		</td>
	</tr>
	<tr>
		<td class="cell_header_search HacchuMotoShiiresakiSearchAreaOpener_TN">
			<span class="LayerTitle">発注元仕入先</span>
			<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
			<input type="hidden" class="Id_SelectBox" value="lngHacchuMotoShiiresaki" />
			<input type="hidden" class="LayerTop" value="" />
			<input type="hidden" class="LayerLeft" value="" />
			<span class="forLinkText" title="(連動なし)">※</span>
		</td>
		<td class="cell_field" style="padding: 3px;">
			<table width="100%">
			<tr>
				<td width="125px">
					<input type="text" id="lngHacchuMotoShiiresaki_Text" maxlength="20" class="txtAlphabet" style="width: 120px;" />
				</td>
				<td>
					<select id="lngHacchuMotoShiiresaki" style="display:inline;width:100%">
					</select>
					<input type="hidden" aspitignore="true" id="lngHacchuMotoShiiresaki_InitValue"    value="<% = aplngHacchuMotoShiiresaki %>">
					<input type="hidden" aspitignore="true" id="lngHacchuMotoShiiresaki_FlagNoMiddle" value="<% = 1 %>">
				</td>
			</tr>
			</table>
		</td>
	</tr>
	<tr>
		<td class="cell_header">
			発注元仕入先営業所
			<span class="forLinkText" title="(発注元仕入先連動)">※</span>
		</td>
		<td class="cell_field" style="padding: 3px;">
			<select id="intHacchuMotoShiiresakiEigyosho" style="display:inline;width:100%">
			</select>
			<input type="hidden" aspitignore="true" id="intHacchuMotoShiiresakiEigyosho_InitValue"    value="<% = apintHacchuMotoShiiresakiEigyosho %>">
			<input type="hidden" aspitignore="true" id="intHacchuMotoShiiresakiEigyosho_IdShiiresaki" value="lngHacchuMotoShiiresaki">
		</td>
	</tr>
	<tr>
		<td class="cell_header_search ShiiresakiHacchuKigyoSearchAreaOpener_TN">
			<span class="LayerTitle">納品先企業</span>
			<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
			<input type="hidden" class="Id_SelectBox" value="lngShiiresakiHacchuKigyo" />
			<input type="hidden" class="LayerTop" value="" />
			<input type="hidden" class="LayerLeft" value="" />
			<span class="forLinkText" title="(発注元仕入先連動)">※</span>
		</td>
		<td class="cell_field" style="padding: 3px;">
			<table width="100%">
			<tr>
				<td width="125px">
					<input type="text" id="lngShiiresakiHacchuKigyo_Text" maxlength="20" class="txtAlphabet" style="width: 120px;" />
				</td>
				<td>
					<select id="lngShiiresakiHacchuKigyo" style="display:inline;width:100%">
					</select>
					<input type="hidden" aspitignore="true" id="lngShiiresakiHacchuKigyo_InitValue"       value="<% = aplngShiiresakiHacchuKigyo %>">
					<input type="hidden" aspitignore="true" id="lngShiiresakiHacchuKigyo_RequireEigyosho" value="0">
					<input type="hidden" aspitignore="true" id="lngShiiresakiHacchuKigyo_IdShiiresaki"    value="lngHacchuMotoShiiresaki">
				</td>
			</tr>
			</table>
		</td>
	</tr>
	<tr>
		<td class="cell_header_search ShiiresakiHacchuTenpoSearchAreaOpener_TN">
			<span class="LayerTitle">納品先店舗</span>
			<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
			<input type="hidden" class="Id_SelectBox" value="lngShiiresakiHacchuTenpo" />
			<input type="hidden" class="LayerTop" value="" />
			<input type="hidden" class="LayerLeft" value="" />
			<span class="forLinkText" title="(納品先企業連動)">※</span>
		</td>
		<td class="cell_field" style="padding: 3px;">
			<table width="100%">
			<tr>
				<td width="125px">
					<input type="text" id="lngShiiresakiHacchuTenpo_Text" maxlength="20" class="txtAlphabet" style="width: 120px;" />
				</td>
				<td>
					<select id="lngShiiresakiHacchuTenpo" style="display:inline;width:100%">
					</select>
					<input type="hidden" aspitignore="true" id="lngShiiresakiHacchuTenpo_InitValue"       value="<% = aplngShiiresakiHacchuTenpo %>">
					<input type="hidden" aspitignore="true" id="lngShiiresakiHacchuTenpo_RequireEigyosho" value="0">
					<input type="hidden" aspitignore="true" id="lngShiiresakiHacchuTenpo_IdShiiresaki"    value="lngHacchuMotoShiiresaki">
					<input type="hidden" aspitignore="true" id="lngShiiresakiHacchuTenpo_IdKigyoSelect"   value="lngShiiresakiHacchuKigyo">
				</td>
			</tr>
			</table>
		</td>
	</tr>
	<tr>
		<td class="cell_header_search HacchuSakiShiiresakiSearchAreaOpener_TN">
			<span class="LayerTitle">発注先仕入先</span>
			<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
			<input type="hidden" class="Id_TextField" value="strHacchuSakiShiiresakiText" />
			<input type="hidden" class="LayerTop" value="" />
			<input type="hidden" class="LayerLeft" value="" />
			<span class="forLinkText" title="(連動なし)">※</span>
		</td>
		<td class="cell_field" style="padding: 3px;">
			<table width="100%">
			<tr>
				<td width="125px">
					<input type="text" id="strHacchuSakiShiiresakiText" maxlength="20" class="txtAlphabet" style="width: 120px;"
					 value="<% = apstrHacchuSakiShiiresakiText %>" />
					<input type="hidden" aspitignore="true" id="strHacchuSakiShiiresakiText_IdLabel"   value="strHacchuSakiShiiresakiText_Label">
					<input type="hidden" aspitignore="true" id="strHacchuSakiShiiresakiText_IdSelect"  value="lngHacchuSakiShiiresaki">
					<input type="hidden" aspitignore="true" id="strHacchuSakiShiiresakiText_InitValue" value="<% = aplngHacchuSakiShiiresaki %>">
				</td>
				<td>
					<span id="strHacchuSakiShiiresakiText_Label"></span>
					<select id="lngHacchuSakiShiiresaki" style="display:none;width:100%">
					</select>
				</td>
			</tr>
			</table>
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
	<input type="hidden" aspitignore="true" id="idSelect_Common_FormId"            value="frmKensaku" />
	<input type="hidden" aspitignore="true" id="idSelect_Common_Func_AjaxWaitShow"	value="afAjaxWaitShow" />
	<input type="hidden" aspitignore="true" id="idSelect_Common_Func_AjaxWaitHide"	value="afAjaxWaitHide" />
	<input type="hidden" aspitignore="true" id="idSelect_Common_Func_EscapeSJIS"	value="afAjaxSearch_EscapeSJIS" />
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
'発注元仕入先検索レイヤー用
Call csCreateHacchuMotoShiiresakiSearchLayerHtml_TN(False)
'仕入先発注企業検索レイヤー用
Call csCreateShiiresakiHacchuKigyoSearchLayerHtml_TN(False)
'仕入先発注店舗検索レイヤー用
Call csCreateShiiresakiHacchuTenpoSearchLayerHtml_TN(False)
'発注先仕入先検索レイヤー用
Call csCreateHacchuSakiShiiresakiSearchLayerHtml_TN(False)
%>

<%
End Sub
%>
