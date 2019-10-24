<!-- meisai_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.3.10 新規作成 by tamura
'************************************************************************
	Dim xIdx
%>
<%
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
<form id="frmKensaku" name="frmKensaku">
<div id="divKensaku" class="divKensakuFrame" style="height:auto; width:830px">
	<table width="100%" class="tbl_radius tbl_shadow tbl_border">
	<colgroup>
		<col width="120px">
		<col width="*">
	</colgroup>
	<tr>
		<td class="cell_header cell_center" colspan="2">
			納品先選択
		</td>
	</tr>
	<tr>
		<td width="120px" class="cell_header_search ShiiresakiHacchuKigyoSearchAreaOpener_TN">
			<span class="LayerTitle">企業</span>
			<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
			<input type="hidden" class="Id_SelectBox" value="idShiiresakiHacchuKigyoSelector" />
			<input type="hidden" class="LayerTop" value="" />
			<input type="hidden" class="LayerLeft" value="" />
		</td>
		<td width="*" class="cell_field" style="padding: 3px;">
			<table width="100%">
			<tr>
				<td width="160px">
					<input type="text" id="idShiiresakiHacchuKigyoSelector_Text" maxlength="20" class="txtAlphabet" style="width:158px" />
				</td>
				<td>
					<select id="idShiiresakiHacchuKigyoSelector" style="display:inline;width:100%;">
					</select>
					<input type="hidden" id="idShiiresakiHacchuKigyoSelector_InitValue"       value="0">
					<input type="hidden" id="idShiiresakiHacchuKigyoSelector_FlagNoSelect"    value="1">
					<input type="hidden" id="idShiiresakiHacchuKigyoSelector_RequireEigyosho" value="1">
					<div id="idChangeKigyoJSON" class="nodisp"></div>
				</td>
			</tr>
			</table>
		</td>
	</tr>
	<tr>
		<td width="120px" class="cell_header_search ShiiresakiHacchuTenpoSearchAreaOpener_TN">
			<span class="LayerTitle">店舗</span>
			<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
			<input type="hidden" class="Id_SelectBox" value="idShiiresakiHacchuTenpoSelector" />
			<input type="hidden" class="LayerTop" value="" />
			<input type="hidden" class="LayerLeft" value="" />
		</td>
		<td width="*" class="cell_field" style="padding: 3px;">
			<table width="100%">
			<tr>
				<td width="160px">
					<input type="text" id="idShiiresakiHacchuTenpoSelector_Text" maxlength="20" class="txtAlphabet" style="width:158px" />
				</td>
				<td width="*">
					<select id="idShiiresakiHacchuTenpoSelector" name="selShiiresakiHacchuTenpo" style="display:inline;width:100%">
					</select>
					<input type="hidden" id="idShiiresakiHacchuTenpoSelector_InitValue"       value="<% = 0 %>">
					<input type="hidden" id="idShiiresakiHacchuTenpoSelector_RequireEigyosho" value="1">
					<input type="hidden" id="idShiiresakiHacchuTenpoSelector_IdKigyoSelect"   value="idShiiresakiHacchuKigyoSelector">
					<div id="divNakaChyoaiSettei" style="display:none;"></div>
				</td>
			</tr>
			</table>
		</td>
	</tr>
	</table>
<!--
	<table><tr><td>&nbsp;</td></tr></table>
	<table width="100%" class="tbl_radius tbl_shadow tbl_border">
	<colgroup>
		<col width="120px">
		<col width="*">
	</colgroup>
	<tr>
		<td class="cell_header cell_center" colspan="2">
			発注元選択
		</td>
	</tr>
	<tr>
        <td class="cell_header">
            発注元区分
        </td>
        <td class="cell_field">
            <span style="vertical-align: top;">
            <input type="radio" value="0" name="rdoHachuMotoKbn" id="rdoHachuMotoKbn_0" checked>
            <label for="rdoHachuMotoKbn_0">納品先と同じ</label>
            <input type="radio" value="1" name="rdoHachuMotoKbn" id="rdoHachuMotoKbn_1">
            <label for="rdoHachuMotoKbn_1">納品先と異なる</label>
            </span>
        </td>
	</tr>
	<tr>
		<td class="cell_header_search HacchuMotoShiiresakiSearchAreaOpener_TN" id="tdHacchuMotoShiiresakiSearchArea">
			<span class="LayerTitle">中帳合</span>
			<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
			<input type="hidden" class="Id_SelectBox" value="idHacchuMotoShiiresakiSelector" />
			<input type="hidden" class="LayerTop" value="" />
			<input type="hidden" class="LayerLeft" value="" />
		</td>
		<td class="cell_field" style="padding: 3px;">
			<table width="100%">
			<tr>
				<td width="160px">
					<input type="text" id="idHacchuMotoShiiresakiSelector_Text" maxlength="20" class="txtAlphabet txt_100per" disabled/>
				</td>
				<td>
					<select id="idHacchuMotoShiiresakiSelector" name="selHacchuMotoShiiresaki" style="display:inline;width:100%" disabled>
					</select>
					<input type="hidden" id="idHacchuMotoShiiresakiSelector_InitValue"    value="<% = 0 %>">
					<input type="hidden" id="idHacchuMotoShiiresakiSelector_FlagNoMiddle" value="<% = 0 %>">
				</td>
			</tr>
			</table>
		</td>
	</tr>
	</table>
-->
	<table><tr><td>&nbsp;</td></tr></table>
	<table width="100%" class="tbl_radius tbl_shadow tbl_border">
	<colgroup>
		<col width="120px">
		<col width="255px">
		<col width="120px">
		<col width="*">
	</colgroup>
	<tr>
        <td class="cell_header cell_center" colspan="4">
        	発注先仕入先検索条件
        </td>
	</tr>
	<tr>
        <td class="cell_header">
            仕入先コード
        </td>
        <td class="cell_field" colspan="3">
            <span style="width:150px;">
	            <textarea name="txtShiiresakiCode" id="txtShiiresakiCode" rows="5" style="display:none;width:140px; ime-mode:disabled;"></textarea>
	            <input type="text" name="txtShiiresakiCode_From" id="txtShiiresakiCode_From" value="" maxlength="20" class="txtNum20" style="width:160px; ime-mode:disabled;">
            </span>
            <span style="vertical-align: top;">
	            &nbsp;～&nbsp;
	            <input type="text" name="txtShiiresakiCode_To" id="txtShiiresakiCode_To" value="" maxlength="20" class="txtNum20" style="width:160px; ime-mode:disabled;">
            </span>
            <input type="hidden" id="hidShiiresakiCodeMulti" name="hidShiiresakiCodeMulti" value="" >
            <%If cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_SMARTPHONE Then%>
                <br />
            <%End If%>
            <span style="vertical-align: top;">
            <input type="radio" value="0" name="rdoShiiresaki" id="rdoShiiresaki_0" checked>
            <label for="rdoShiiresaki_0">値指定</label>
            <input type="radio" value="1" name="rdoShiiresaki" id="rdoShiiresaki_1">
            <label for="rdoShiiresaki_1">複数指定</label>
            <input type="radio" value="2" name="rdoShiiresaki" id="rdoShiiresaki_2">
            <label for="rdoShiiresaki_2">前方一致</label>			
            <input type="radio" value="3" name="rdoShiiresaki" id="rdoShiiresaki_3">
            <label for="rdoShiiresaki_3">範囲指定</label>
            </span>
        </td>
	</tr>
	<tr>
        <td class="cell_header">
            仕入先名
        </td>
        <td class="cell_field" colspan="3">
			＊<input type="text" name="txtShiiresakiMeisho" id="idShiiresakiMeisho" maxlength="50" style="width:360;" value=""/>＊
        </td>
	</tr>
	<tr>
        <td class="cell_header">
            発注先営業所選択
        </td>
        <td class="cell_field">
            <span style="vertical-align: top;">
            <input type="radio" value="0" name="rdoHachusakiEigyosyoSentakuKbn" id="rdoHachusakiEigyosyoSentakuKbn_0" checked>
            <label for="rdoHachusakiEigyosyoSentakuKbn_0">全て</label>
            <input type="radio" value="1" name="rdoHachusakiEigyosyoSentakuKbn" id="rdoHachusakiEigyosyoSentakuKbn_1">
            <label for="rdoHachusakiEigyosyoSentakuKbn_1">選択有り</label>
            <input type="radio" value="2" name="rdoHachusakiEigyosyoSentakuKbn" id="rdoHachusakiEigyosyoSentakuKbn_2">
            <label for="rdoHachusakiEigyosyoSentakuKbn_2">選択無し</label>			
            </span>
        </td>
        <td class="cell_header">
            表示件数
        </td>
        <td class="cell_field">
            <select id="selMeisai_MaxCount" class="selNum3">
	        <% For xIdx = 0 To UBound(aparrMaxCount) %>
		        <option value="<% = aparrMaxCount(xIdx) %>" <% = cfCompareToSelected(cfRequestToCInt("selMeisai_MaxCount",P_CON_MAX_COUNT_DEFAULT), aparrMaxCount(xIdx)) %>><% = aparrMaxCount(xIdx) %></option>
	        <% Next %>
	        </select>&nbsp;&nbsp;件
        </td>
	</tr>
	</table>
	<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" name="imgReset" class="img_button img_right" style="margin-top: 10px;"
	 alt="入力リセット" />
	
	<%'共通セレクトボックス・レイヤー用hidden項目 %>
	<input type="hidden" id="idSelect_Common_MstReferType"		name="Common_MstReferType"				value="<%= apintMstReferType %>">
	<input type="hidden" id="idSelect_Common_LogonShiiresakiCd"	name="Select_Common_LogonShiiresakiCd"	value="<%= aplngLogonShiiresakiCd %>">
	<input type="hidden" id="idSelect_Common_LogonEigyoshoCd"	name="Select_Common_LogonEigyoshoCd"	value="<%= apintLogonEigyoshoCd %>">
	<input type="hidden" id="idSelect_Common_TenpoKubun"		name="Select_Common_TenpoKubun"			value="<%= apintTenpoKbn %>">
	<input type="hidden" id="idSelect_Common_KitenDay"			name="Select_Common_KitenDay"			value="<%= apstrKitenDay %>">
	<input type="hidden" id="idSelect_Common_FormId"			value="" />
	<input type="hidden" id="idSelect_Common_Func_AjaxWaitShow"	value="afAjaxWaitShow" />
	<input type="hidden" id="idSelect_Common_Func_AjaxWaitHide"	value="afAjaxWaitHide" />
	<input type="hidden" id="idSelect_Common_Func_EscapeSJIS"	value="afAjaxSearch_EscapeSJIS" />
	<input type="hidden" id="hidstrSyokiWkCreateDateTime"		value="<%=cfSetDatetime()%>" />
	<input type="hidden" id="hidMeisaiChangeFlag"				value="0" />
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
' レイヤー
'--------------------------------------------------

'発注元仕入先検索レイヤー用
Call csCreateHacchuMotoShiiresakiSearchLayerHtml_TN(False)
'仕入先発注企業検索レイヤー用
Call csCreateShiiresakiHacchuKigyoSearchLayerHtml_TN(False)
'仕入先発注店舗検索レイヤー用
Call csCreateShiiresakiHacchuTenpoSearchLayerHtml_TN(False)
%>

<%
'--------------------------------------------------
' 明細表示部
'--------------------------------------------------
%>
<div id="divMeisai" style="height:auto;">
</div>

<%
End Sub
%>
