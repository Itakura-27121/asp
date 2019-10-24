<!-- sample_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Sample()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Sample()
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
<form id="frmKensaku" name="frmKensaku">
<div id="divKensaku" class="divKensakuFrame" style="height:auto; width:800px">
	<table width="100%" class="tbl_radius tbl_shadow tbl_border">
	<colgroup>
		<col width="140px">
		<col width="240px">
		<col width="120px">
		<col width="*">
	</colgroup>
	<tr>
		<td class="cell_header_search EigyoshoSearchAreaOpener_Shiiresaki">
			営業所
			<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
			<input type="hidden" class="Id_SelectBox" value="idEigyoshoSelector" />
			<input type="hidden" class="LayerTop" value="" />
			<input type="hidden" class="LayerLeft" value="" />
		</td>
		<td class="cell_field" style="padding: 3px;" colspan="3">
			<select id="idEigyoshoSelector" name="selEigyosho" class="sel_100per">
			</select>
			<input type="hidden" id="idEigyoshoSelector_InitValue"    value="<% = 0 %>">
			<input type="hidden" id="idEigyoshoSelector_FlagNoSelect" value="1">
			<input type="hidden" id="idEigyoshoSelector_ValueType"     value="<% = G_CON_S_GYOTAI_SELECT_VALUE_TYPE_KIGYO_GYOTAI %>">
			<input type="hidden" id="idEigyoshoSelector_NoSelectLabelType" value="<% = G_CON_NOSELECT_LABEL_TYPE_ALL_EIGYOSHO %>">
		</td>
	</tr>
	<tr>
		<td class="cell_header_search KigyoSearchAreaOpener_Shiiresaki">
			企業
			<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
			<input type="hidden" class="Id_SelectBox" value="idKigyoSelector" />
			<input type="hidden" class="LayerTop" value="" />
			<input type="hidden" class="LayerLeft" value="" />
		</td>
		<td class="cell_field" style="padding: 3px;" colspan="3">
			<select id="idKigyoSelector" name="selKigyo" class="sel_100per">
			</select>
			<input type="hidden" id="idKigyoSelector_InitValue"    value="<% = 0 %>">
			<input type="hidden" id="idKigyoSelector_FlagNoSelect" value="1">
			<input type="hidden" id="idKigyoSelector_NoSelectLabelType" value="<% = G_CON_NOSELECT_LABEL_TYPE_ALL_KIGYO %>">
		</td>
	</tr>
	<tr>
		<td class="cell_header">
			業態
			<span class="forLinkText" title="(企業連動)">※</span>
		</td>
		<td class="cell_field" style="padding: 3px;">
			<select id="idGyotaiSelector" name="selGyotai" class="sel_100per">
			</select>
			<input type="hidden" id="idGyotaiSelector_InitValue"     value="<% = 0 %>">
			<input type="hidden" id="idGyotaiSelector_FlagNoSelect"  value="1">
			<input type="hidden" id="idGyotaiSelector_ValueType"     value="<% = G_CON_S_GYOTAI_SELECT_VALUE_TYPE_KIGYO_GYOTAI %>">
			<input type="hidden" id="idGyotaiSelector_IdKigyoSelect" value="idKigyoSelector">
		</td>
		<td class="cell_header_search TenpoSearchAreaOpener_Shiiresaki" nowrap>
			店舗
			<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
			<input type="hidden" class="Id_SelectBox" value="idTenpoSelector" />
			<input type="hidden" class="LayerTop" value="" />
			<input type="hidden" class="LayerLeft" value="350" />
			<span class="forLinkText" title="(企業連動)">※</span>
		</td>
		<td class="cell_field" style="padding: 3px;">
			<select id="idTenpoSelector" name="selTenpo" class="sel_100per">
			</select>
			<input type="hidden" id="idTenpoSelector_InitValue"     value="<% = 0 %>">
			<input type="hidden" id="idTenpoSelector_FlagNoSelect"  value="1">
			<input type="hidden" id="idTenpoSelector_ValueType"     value="<% = G_CON_S_TENPO_SELECT_VALUE_TYPE_KIGYO_TENPO %>">
			<input type="hidden" id="idTenpoSelector_IdKigyoSelect" value="idKigyoSelector">
		</td>
	</tr>
	<tr>
		<td class="cell_header">
			部門
			<span class="forLinkText" title="(企業・店舗連動＆データ無し時未設定)">※</span>
		</td>
		<td class="cell_field" style="padding: 3px;">
			<select id="idBumonSelector" name="selBumon" class="sel_100per">
			</select>
			<input type="hidden" id="idBumonSelector_InitValue"     value="<% = 0 %>">
			<input type="hidden" id="idBumonSelector_FlagNoSelect"  value="1">
			<input type="hidden" id="idBumonSelector_NoDataToNoConfig" value="1">
			<input type="hidden" id="idBumonSelector_ValueType"     value="<% = G_CON_S_BUMON_SELECT_VALUE_TYPE_CODE %>">
			<input type="hidden" id="idBumonSelector_IdKigyoSelect" value="idKigyoSelector">
			<input type="hidden" id="idBumonSelector_IdTenpoSelect" value="idTenpoSelector">
		</td>
	</tr>
	<tr>
		<td class="cell_header">
			仕入先配送パターン
			<span class="forLinkText" title="(企業連動)">※</span>
		</td>
		<td class="cell_field" style="padding: 3px;" colspan="3">
			<select id="idShiiresakiHaisouPatternSelector" name="selShiiresakiHaisouPattern" class="sel_100per">
			</select>
			<input type="hidden" id="idShiiresakiHaisouPatternSelector_InitValue"     value="<% = 0 %>">
			<input type="hidden" id="idShiiresakiHaisouPatternSelector_FlagNoSelect"  value="1">
			<input type="hidden" id="idShiiresakiHaisouPatternSelector_ValueType"     value="<% = G_CON_S_SHIIRESAKI_HAISOU_PATTERN_SELECT_VALUE_TYPE_KIGYO_HAISOU_PATTERN %>">
			<input type="hidden" id="idShiiresakiHaisouPatternSelector_IdKigyoSelect" value="idKigyoSelector">
		</td>
	</tr>
	<tr>
		<td class="cell_header">
			発注分類(業態)
			<span class="forLinkText" title="(企業・業態連動)">※</span>
		</td>
		<td class="cell_field" style="padding: 3px;">
			<select id="idHacchuBunruiSelector_Gyotai" name="selHacchuBunrui" class="sel_100per">
			</select>
			<input type="hidden" id="idHacchuBunruiSelector_Gyotai_InitValue"    value="<% = 0 %>">
			<input type="hidden" id="idHacchuBunruiSelector_Gyotai_FlagNoSelect" value="1">
			<input type="hidden" id="idHacchuBunruiSelector_Gyotai_ValueType"    value="<% = G_CON_S_HACCHU_BUNRUI_GYOTAI_SELECT_VALUE_TYPE_CODE %>">
			<input type="hidden" id="idHacchuBunruiSelector_Gyotai_IdKigyoSelect" value="idKigyoSelector">
			<input type="hidden" id="idHacchuBunruiSelector_Gyotai_IdGyotaiSelect" value="idGyotaiSelector">
		</td>
		<td class="cell_header">
			発注分類(店舗)
			<span class="forLinkText" title="(企業・店舗連動)">※</span>
		</td>
		<td class="cell_field" style="padding: 3px;">
			<select id="idHacchuBunruiSelector_Tenpo" name="selHacchuBunrui" class="sel_100per">
			</select>
			<input type="hidden" id="idHacchuBunruiSelector_Tenpo_InitValue"    value="<% = 0 %>">
			<input type="hidden" id="idHacchuBunruiSelector_Tenpo_FlagNoSelect" value="1">
			<input type="hidden" id="idHacchuBunruiSelector_Tenpo_ValueType"    value="<% = G_CON_S_HACCHU_BUNRUI_TENPO_SELECT_VALUE_TYPE_CODE %>">
			<input type="hidden" id="idHacchuBunruiSelector_Tenpo_IdKigyoSelect" value="idKigyoSelector">
			<input type="hidden" id="idHacchuBunruiSelector_Tenpo_IdTenpoSelect" value="idTenpoSelector">
		</td>
	</tr>
	<tr>
		<td class="cell_header">
			食材大分類
			<span class="forLinkText" title="(連動無し)">※</span>
		</td>
		<td class="cell_field" style="padding: 3px;">
			<select id="idDaiBunruiSelector" name="selDaiBunrui" class="sel_100per" size="5" multiple>
			</select>
			<input type="hidden" id="idDaiBunruiSelector_InitValue"    value="<% = 0 %>">
			<input type="hidden" id="idDaiBunruiSelector_FlagNoSelect" value="1">
			<input type="hidden" id="idDaiBunruiSelector_ValueType"    value="<% = G_CON_S_SHOKUZAI_DAI_BUNRUI_SELECT_VALUE_TYPE_KIGYO_DAI_BUNRUI %>">
		</td>
		<td class="cell_header">
			食材中分類
			<span class="forLinkText" title="(連動無し)">※</span>
		</td>
		<td class="cell_field" style="padding: 3px;">
			<select id="idChuBunruiSelector" name="selChuBunrui" class="sel_100per" size="5" multiple>
			</select>
			<input type="hidden" id="idChuBunruiSelector_InitValue"    value="<% = 0 %>">
			<input type="hidden" id="idChuBunruiSelector_FlagNoSelect" value="1">
			<input type="hidden" id="idChuBunruiSelector_ValueType"    value="<% = G_CON_S_SHOKUZAI_CHU_BUNRUI_SELECT_VALUE_TYPE_DAI_CHU_BUNRUI %>">
		</td>
	</tr>
	<tr>
		<td class="cell_header">
			食材大分類
			<span class="forLinkText" title="(企業連動)">※</span>
		</td>
		<td class="cell_field" style="padding: 3px;">
			<select id="idDaiBunruiSelectorSingle" name="selDaiBunruiSingle" class="sel_100per">
			</select>
			<input type="hidden" id="idDaiBunruiSelectorSingle_InitValue"     value="<% = 0 %>">
			<input type="hidden" id="idDaiBunruiSelectorSingle_FlagNoSelect"  value="2">
			<input type="hidden" id="idDaiBunruiSelectorSingle_ValueType"     value="<% = G_CON_S_SHOKUZAI_DAI_BUNRUI_SELECT_VALUE_TYPE_KIGYO_DAI_BUNRUI %>">
			<input type="hidden" id="idDaiBunruiSelectorSingle_IdKigyoSelect" value="idKigyoSelector">
		</td>
		<td class="cell_header">
			食材中分類
			<span class="forLinkText" title="(大分類連動)">※</span>
		</td>
		<td class="cell_field" style="padding: 3px;">
			<select id="idChuBunruiSelectorSingle" name="selChuBunrui" class="sel_100per">
			</select>
			<input type="hidden" id="idChuBunruiSelectorSingle_InitValue"     value="<% = 0 %>">
			<input type="hidden" id="idChuBunruiSelectorSingle_FlagNoSelect"  value="2">
			<input type="hidden" id="idChuBunruiSelectorSingle_ValueType"     value="<% = G_CON_S_SHOKUZAI_CHU_BUNRUI_SELECT_VALUE_TYPE_DAI_CHU_BUNRUI %>">
			<input type="hidden" id="idChuBunruiSelectorSingle_IdKigyoSelect" value="idKigyoSelector">
			<input type="hidden" id="idChuBunruiSelectorSingle_IdDaiBunrui"   value="idDaiBunruiSelectorSingle">
		</td>
	</tr>
	<tr>
		<td class="cell_header">
			科目
			<span class="forLinkText" title="(企業連動)">※</span>
		</td>
		<td class="cell_field" style="padding: 3px;" colspan="3">
			<select id="idKamokuSelector" name="selKamoku" class="sel_100per" size="3" multiple>
			</select>
			<input type="hidden" id="idKamokuSelector_InitValue"         value="<% = 0 %>">
			<input type="hidden" id="idKamokuSelector_FlagNoSelect"      value="2">
			<input type="hidden" id="idKamokuSelector_NoSelectLabelType" value="<% = G_CON_NOSELECT_LABEL_TYPE_SHITEINASHI %>">
			<input type="hidden" id="idKamokuSelector_ValueType"         value="<% = G_CON_S_KAMOKU_SELECT_VALUE_TYPE_KIGYO_KAMOKU %>">
			<input type="hidden" id="idKamokuSelector_SummaryKubun"      value="<% = G_CON_S_KAMOKU_SELECT_SUMMARY_KUBUN_ALL %>">
			<input type="hidden" id="idKamokuSelector_CostKubun"         value="<% = G_CON_S_KAMOKU_SELECT_COST_KUBUN_SHIIRE %>,<% = G_CON_S_KAMOKU_SELECT_COST_KUBUN_KEIHI %>">
			<input type="hidden" id="idKamokuSelector_DisplayGyomuKubun" value="<% = G_CON_S_KAMOKU_SELECT_DISPLAY_GYOMU_KUBUN_ALL_GYOMU %>,<% = G_CON_S_KAMOKU_SELECT_DISPLAY_GYOMU_KUBUN_HACCHU_SHIIRE_ZAIKO %>">
			<input type="hidden" id="idKamokuSelector_IdKigyoSelect"     value="idKigyoSelector">
		</td>
	</tr>
	</table>
	<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" name="imgReset" class="img_button img_right" style="margin-top: 10px;"
	 alt="入力リセット" title="入力リセット" />
	
	<%'共通セレクトボックス・レイヤー用hidden項目 %>
	<input type="hidden" id="idSelect_Common_MstReferType"			name="Common_MstReferType"				value="<%= apintMstReferType %>">
	<input type="hidden" id="idSelect_Common_FlagMaintenanceOnly"	name="Common_FlagMaintenanceOnly"		value="<%= cfIIf(apblnFlagMaintenanceOnly, 1, 0) %>">
	<input type="hidden" id="idSelect_Common_LogonShiiresakiCd"		name="Select_Common_LogonShiiresakiCd"	value="<%= aplngLogonShiiresakiCd %>">
	<input type="hidden" id="idSelect_Common_LogonEigyoshoCd"		name="Select_Common_LogonEigyoshoCd"	value="<%= apintLogonEigyoshoCd %>">
	<input type="hidden" id="idSelect_Common_TenpoKubun"			name="Select_Common_TenpoKubun"			value="<%= apintTenpoKbn %>">
	<input type="hidden" id="idSelect_Common_KitenDay"				name="Select_Common_KitenDay"			value="<%= apstrKitenDay %>">
	<input type="hidden" id="idSelect_Common_FormId"			value="frmKensaku" />
	<input type="hidden" id="idSelect_Common_Func_AjaxWaitShow"	value="afAjaxWaitShow" />
	<input type="hidden" id="idSelect_Common_Func_AjaxWaitHide"	value="afAjaxWaitHide" />
	<input type="hidden" id="idSelect_Common_Func_EscapeSJIS"	value="afAjaxSearch_EscapeSJIS" />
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
'営業所検索レイヤー用
Call csCreateEigyoshoSearchLayerHtml_Shiiresaki(False)
'企業検索レイヤー用
Call csCreateKigyoSearchLayerHtml_Shiiresaki(False)
'店舗検索レイヤー用
Call csCreateTenpoSearchLayerHtml_Shiiresaki(False)
%>

<%
End Sub
%>
