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
【tmf880】▼情報表示部DIV▼<br>
<div id="divInfo" style="height:auto; width:600px; padding:10px;">
	<table>
	<colgroup>
		<col width="90px" />
		<col width="120px" />
		<col width="100px" />
		<col width="200px" />
	</colgroup>
	<tr>
		<td>利用者区分</td>
		<td>
			<% = afGetComTypeConstName() %>
		</td>
		<td>ログオン企業CD</td>
		<td>
			<% = aplngLogonKigyoCd %>
		</td>
	</tr>
	<tr>
		<td>FC区分</td>
		<td>
			<% = afGetFcModeName() %>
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
【tmf880】▼検索条件入力部DIV▼<br>
<div id="divKensaku" class="divKensakuFrame" style="height:auto; width:800px">
	<table width="100%" class="tbl_radius tbl_shadow tbl_border">
	<colgroup>
		<col width="120px">
		<col width="240px">
		<col width="120px">
		<col width="*">
	</colgroup>
	<tr>
		<td class="common_search_cell_header">
			企業
		</td>
		<td class="cell_field" style="padding: 3px;" colspan="3">
			<% If apintFcMode = G_CON_FC_MODE_SEE Or apintFcMode = G_CON_FC_MODE_SER Then %>
			<select id="idKigyoSelector" name="selKigyo" class="sel_100per">
			</select>
			<input type="hidden" id="idKigyoSelector_InitValue"    value="<% = 0 %>">
			<input type="hidden" id="idKigyoSelector_FlagNoSelect" value="1">
			<% Else %>
			通常、FCジー・FCザー以外は企業セレクトを使用しない
			<% End If %>
		</td>
	</tr>
	<% If apintFcMode = G_CON_FC_MODE_NORMAL Then %>
	<tr>
		<td class="cell_header_search ShiiresakiSearchAreaOpener">
			仕入先(全)
			<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
			<input type="hidden" class="Id_SelectBox" value="idShiiresakiAllSelector" />
			<input type="hidden" class="LayerTop"  value="" />
			<input type="hidden" class="LayerLeft" value="350" />
			<span class="forLinkText" title="(ログイン企業の全仕入先)">※</span>
		</td>
		<td class="cell_field" style="padding: 3px;" colspan="3">
			<select id="idShiiresakiAllSelector" name="selShiiresaki" class="sel_100per">
			</select>
			<input type="hidden" id="idShiiresakiAllSelector_InitValue"     value="<% = 0 %>">
			<input type="hidden" id="idShiiresakiAllSelector_FlagNoSelect"  value="1">
			<input type="hidden" id="idShiiresakiAllSelector_ValueType"     value="<% = G_CON_SHIIRESAKI_SELECT_VALUE_TYPE_CODE %>">
			<input type="hidden" id="idShiiresakiAllSelector_FlagRefineOnlyKigyo" value="1">
		</td>
	</tr>
	<% End If %>
	<% If apintFcMode <> G_CON_FC_MODE_NORMAL Or apstrComType <> CON_TENPO Then %>
	<tr>
		<td class="common_search_cell_header">
			地区
			<span class="forLinkText" title="(企業連動)">※</span>
		</td>
		<td class="cell_field" style="padding: 3px;">
			<select id="idChikuSelector" name="selGyotai" class="sel_100per">
			</select>
			<input type="hidden" id="idChikuSelector_InitValue"     value="<% = 0 %>">
			<input type="hidden" id="idChikuSelector_FlagNoSelect"  value="1">
			<input type="hidden" id="idChikuSelector_ValueType"     value="<% = G_CON_CHIKU_SELECT_VALUE_TYPE_KIGYO_CHIKU %>">
			<input type="hidden" id="idChikuSelector_IdKigyoSelect" value="idKigyoSelector">
		</td>
		<td class="common_search_cell_header">
			業態
			<span class="forLinkText" title="(企業連動)">※</span>
		</td>
		<td class="cell_field" style="padding: 3px;">
			<select id="idGyotaiSelector" name="selGyotai" class="sel_100per">
			</select>
			<input type="hidden" id="idGyotaiSelector_InitValue"     value="<% = 0 %>">
			<input type="hidden" id="idGyotaiSelector_FlagNoSelect"  value="1">
			<input type="hidden" id="idGyotaiSelector_ValueType"     value="<% = G_CON_GYOTAI_SELECT_VALUE_TYPE_KIGYO_GYOTAI %>">
			<input type="hidden" id="idGyotaiSelector_IdKigyoSelect" value="idKigyoSelector">
		</td>
	</tr>
	<tr>
		<td class="cell_header_search TenpoSearchAreaOpener" nowrap>
			店舗
			<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
			<input type="hidden" class="Id_SelectBox" value="idTenpoSelector" />
			<input type="hidden" class="LayerTop" value="" />
			<input type="hidden" class="LayerLeft" value="350" />
			<span class="forLinkText" title="(企業連動)">※</span>
		</td>
		<td class="cell_field" style="padding: 3px;" colspan="3">
			<select id="idTenpoSelector" name="selTenpo" class="sel_100per">
			</select>
			<input type="hidden" id="idTenpoSelector_InitValue"     value="<% = 0 %>">
			<input type="hidden" id="idTenpoSelector_FlagNoSelect"  value="1">
			<input type="hidden" id="idTenpoSelector_ValueType"     value="<% = G_CON_TENPO_SELECT_VALUE_TYPE_INDEX %>">
			<input type="hidden" id="idTenpoSelector_IdKigyoSelect" value="idKigyoSelector">
		</td>
	</tr>
	<% Else %>
	<tr>
		<td class="cell_header_search">
			店舗
		</td>
		<td class="cell_field" style="padding: 3px;" colspan="3">
			通常、店舗ログイン時は店舗セレクトおよび、地区セレクト・業態セレクトを使用しない
		</td>
	</tr>
	<% End If %>
	<tr>
		<td class="common_search_cell_header">
			部門
			<span class="forLinkText" title="(企業・店舗連動＆データ無し時未設定)">※</span>
		</td>
		<td class="cell_field" style="padding: 3px;" colspan="3">
			<select id="idBumonSelector" name="selBumon" class="sel_100per">
			</select>
			<input type="hidden" id="idBumonSelector_InitValue"     value="<% = 0 %>">
			<input type="hidden" id="idBumonSelector_FlagNoSelect"  value="0">
			<input type="hidden" id="idBumonSelector_NoDataToNoConfig" value="1">
			<input type="hidden" id="idBumonSelector_ValueType"     value="<% = G_CON_BUMON_SELECT_VALUE_TYPE_CODE %>">
			<input type="hidden" id="idBumonSelector_IdKigyoSelect" value="idKigyoSelector">
			<input type="hidden" id="idBumonSelector_IdTenpoSelect" value="idTenpoSelector">
		</td>
	</tr>
	<tr>
		<td class="cell_header_search TenpoSearchAreaOpener" nowrap>
			配送店舗
			<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
			<input type="hidden" class="Id_SelectBox" value="idHaisouSelector" />
			<input type="hidden" class="LayerTop" value="" />
			<input type="hidden" class="LayerLeft" value="350" />
			<span class="forLinkText" title="(企業連動)">※</span>
		</td>
		<td class="cell_field" style="padding: 3px;">
			<select id="idHaisouSelector" name="selTenpo" class="sel_100per" size="3" multiple>
			</select>
			<input type="hidden" id="idHaisouSelector_InitValue"     value="<% = 0 %>">
			<input type="hidden" id="idHaisouSelector_FlagNoSelect"  value="1">
			<input type="hidden" id="idHaisouSelector_ValueType"     value="<% = G_CON_TENPO_SELECT_VALUE_TYPE_INDEX %>">
			<input type="hidden" id="idHaisouSelector_IdKigyoSelect" value="idKigyoSelector">
			<input type="hidden" id="idHaisouSelector_ThisTenpoKubun" value="<% = G_CON_TENPO_KBN_HAISOU %>">
		</td>
		<td class="common_search_cell_header">
			発注分類
			<span class="forLinkText" title="(店舗分+業態分で店舗連動)">※</span>
		</td>
		<td class="cell_field" style="padding: 3px;">
			<select id="idHacchuBunruiSelector" name="selTenpo" class="sel_100per" size="3" multiple>
			</select>
			<input type="hidden" id="idHacchuBunruiSelector_InitValue"     value="<% = 0 %>">
			<input type="hidden" id="idHacchuBunruiSelector_FlagNoSelect"  value="1">
			<input type="hidden" id="idHacchuBunruiSelector_ValueType"     value="<% = G_CON_HACCHU_BUNRUI_TENPO_SELECT_VALUE_TYPE_GYOTAI_TENPO_CODE %>">
			<input type="hidden" id="idHacchuBunruiSelector_IdKigyoSelect" value="idKigyoSelector">
			<input type="hidden" id="idHacchuBunruiSelector_IdTenpoSelect" value="idTenpoSelector">
		</td>
	</tr>
	<tr>
		<td class="common_search_cell_header">
			メニューグループ
			<span class="forLinkText" title="(企業・店舗・部門連動)">※</span>
		</td>
		<td class="cell_field" style="padding: 3px;">
			<select id="idMenuGroupSelector" name="selMenuGroup" class="sel_100per" size="3" multiple>
			</select>
			<input type="hidden" id="idMenuGroupSelector_InitValue"    value="<% = 0 %>">
			<input type="hidden" id="idMenuGroupSelector_FlagNoSelect" value="1">
			<input type="hidden" id="idMenuGroupSelector_ValueType"    value="<% = G_CON_MENU_GROUP_SELECT_VALUE_TYPE_CODE_UNION_TEXT %>">
			<input type="hidden" id="idMenuGroupSelector_IdKigyoSelect" value="idKigyoSelector">
			<input type="hidden" id="idMenuGroupSelector_IdTenpoSelect" value="idTenpoSelector">
			<input type="hidden" id="idMenuGroupSelector_IdBumonSelect" value="idBumonSelector">
		</td>
		<td class="common_search_cell_header">
			メニュー部門
			<span class="forLinkText" title="(企業・店舗・部門連動)">※</span>
		</td>
		<td class="cell_field" style="padding: 3px;">
			<select id="idMenuBumonSelector" name="selMenuBumon" class="sel_100per" size="3" multiple>
			</select>
			<input type="hidden" id="idMenuBumonSelector_InitValue"        value="<% = 0 %>">
			<input type="hidden" id="idMenuBumonSelector_FlagNoSelect"     value="1">
			<input type="hidden" id="idMenuBumonSelector_ValueType"        value="<% = G_CON_MENU_BUMON_SELECT_VALUE_TYPE_CODE_UNION_TEXT %>">
			<input type="hidden" id="idMenuBumonSelector_GyotaiTenpoKubun" value="<% = G_CON_MENU_BUMON_SELECT_GYOTAI_TENPO_KUBUN_GYOTAI %>">
			<input type="hidden" id="idMenuBumonSelector_IdKigyoSelect" value="idKigyoSelector">
			<input type="hidden" id="idMenuBumonSelector_IdTenpoSelect" value="idTenpoSelector">
			<input type="hidden" id="idMenuBumonSelector_IdBumonSelect" value="idBumonSelector">
		</td>
	</tr>
	<tr>
		<td class="common_search_cell_header">
			メニュー分類１
			<span class="forLinkText" title="(連動無し)">※</span>
		</td>
		<td class="cell_field" style="padding: 3px;">
			<select id="idMenuBunrui1Selector" name="selMenuBunrui1" class="sel_100per" size="3" multiple>
			</select>
			<input type="hidden" id="idMenuBunrui1Selector_InitValue"    value="<% = 0 %>">
			<input type="hidden" id="idMenuBunrui1Selector_FlagNoSelect" value="1">
			<input type="hidden" id="idMenuBunrui1Selector_ValueType"    value="<% = G_CON_MENU_BUNRUI_SELECT_VALUE_TYPE_CODE %>">
		</td>
		<td class="common_search_cell_header">
			メニュー分類２
			<span class="forLinkText" title="(連動無し)">※</span>
		</td>
		<td class="cell_field" style="padding: 3px;">
			<select id="idMenuBunrui2Selector" name="selMenuBunrui2" class="sel_100per" size="3" multiple>
			</select>
			<input type="hidden" id="idMenuBunrui2Selector_InitValue"    value="<% = 0 %>">
			<input type="hidden" id="idMenuBunrui2Selector_FlagNoSelect" value="1">
			<input type="hidden" id="idMenuBunrui2Selector_ValueType"    value="<% = G_CON_MENU_BUNRUI_SELECT_VALUE_TYPE_CODE %>">
		</td>
	</tr>
	<tr>
		<td class="common_search_cell_header">
			部門
			<span class="forLinkText" title="(企業・店舗連動)">※</span>
		</td>
		<td class="cell_field" style="padding: 3px;">
			<select id="idBumonMultiSelector" name="selBumon" class="sel_100per" size="3" multiple>
			</select>
			<input type="hidden" id="idBumonMultiSelector_InitValue"     value="<% = 0 %>">
			<input type="hidden" id="idBumonMultiSelector_FlagNoSelect"  value="1">
			<input type="hidden" id="idBumonMultiSelector_ValueType"     value="<% = G_CON_BUMON_SELECT_VALUE_TYPE_CODE %>">
			<input type="hidden" id="idBumonMultiSelector_IdKigyoSelect" value="idKigyoSelector">
			<input type="hidden" id="idBumonMultiSelector_IdTenpoSelect" value="idTenpoSelector">
		</td>
		<td class="cell_header_search ShiiresakiSearchAreaOpener">
			仕入先
			<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
			<input type="hidden" class="Id_SelectBox" value="idShiiresakiSelector" />
			<input type="hidden" class="LayerTop"  value="" />
			<input type="hidden" class="LayerLeft" value="350" />
			<span class="forLinkText" title="(企業・店舗連動)">※</span>
		</td>
		<td class="cell_field" style="padding: 3px;">
			<select id="idShiiresakiSelector" name="selShiiresaki" class="sel_100per" size="3" multiple>
			</select>
			<input type="hidden" id="idShiiresakiSelector_InitValue"     value="<% = 0 %>">
			<input type="hidden" id="idShiiresakiSelector_FlagNoSelect"  value="1">
			<input type="hidden" id="idShiiresakiSelector_ValueType"     value="<% = G_CON_SHIIRESAKI_SELECT_VALUE_TYPE_CODE %>">
			<input type="hidden" id="idShiiresakiSelector_IdKigyoSelect" value="idKigyoSelector">
			<input type="hidden" id="idShiiresakiSelector_IdTenpoSelect" value="idTenpoSelector">
		</td>
	</tr>
	<tr>
		<td class="common_search_cell_header">
			食材大分類
			<span class="forLinkText" title="(連動無し)">※</span>
		</td>
		<td class="cell_field" style="padding: 3px;">
			<select id="idDaiBunruiSelector" name="selDaiBunrui" class="sel_100per" size="3" multiple>
			</select>
			<input type="hidden" id="idDaiBunruiSelector_InitValue"    value="<% = 0 %>">
			<input type="hidden" id="idDaiBunruiSelector_FlagNoSelect" value="1">
			<input type="hidden" id="idDaiBunruiSelector_ValueType"    value="<% = G_CON_SHOKUZAI_DAI_BUNRUI_SELECT_VALUE_TYPE_CODE %>">
		</td>
		<td class="common_search_cell_header">
			食材中分類
			<span class="forLinkText" title="(連動無し)">※</span>
		</td>
		<td class="cell_field" style="padding: 3px;">
			<select id="idChuBunruiSelector" name="selChuBunrui" class="sel_100per" size="3" multiple>
			</select>
			<input type="hidden" id="idChuBunruiSelector_InitValue"    value="<% = 0 %>">
			<input type="hidden" id="idChuBunruiSelector_FlagNoSelect" value="1">
			<input type="hidden" id="idChuBunruiSelector_ValueType"    value="<% = G_CON_SHOKUZAI_CHU_BUNRUI_SELECT_VALUE_TYPE_DAI_CHU_BUNRUI %>">
		</td>
	</tr>
	<tr>
		<td class="common_search_cell_header">
			科目
			<span class="forLinkText" title="(企業連動)">※</span>
		</td>
		<td class="cell_field" style="padding: 3px;" colspan="3">
			<select id="idKamokuSelector" name="selKamoku" class="sel_100per" size="3" multiple>
			</select>
			<input type="hidden" id="idKamokuSelector_InitValue"         value="<% = 0 %>">
			<input type="hidden" id="idKamokuSelector_FlagNoSelect"      value="1">
			<input type="hidden" id="idKamokuSelector_ValueType"         value="<% = G_CON_KAMOKU_SELECT_VALUE_TYPE_KIGYO_KAMOKU %>">
			<input type="hidden" id="idKamokuSelector_SummaryKubun"      value="<% = G_CON_KAMOKU_SELECT_SUMMARY_KUBUN_ALL %>">
			<input type="hidden" id="idKamokuSelector_CostKubun"         value="<% = G_CON_KAMOKU_SELECT_COST_KUBUN_ALL %>">
			<input type="hidden" id="idKamokuSelector_DisplayGyomuKubun" value="<% = G_CON_KAMOKU_SELECT_DISPLAY_GYOMU_KUBUN_ALL %>">
			<input type="hidden" id="idKamokuSelector_IdKigyoSelect"     value="idKigyoSelector">
		</td>
	</tr>
	</table>
	
	<%'共通セレクトボックス・レイヤー用hidden項目 %>
	<input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= apintFcMode %>">
	<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= aplngLogonKigyoCd %>">
	<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= apstrLogonUserId %>">
	<input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="<%= apintTenpoKbn %>">
	<input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%= apstrKitenDay %>">
	<input type="hidden" id="idSelect_Common_FormId"            value="divKensaku" />
	<input type="hidden" id="idSelect_Common_Func_AjaxWaitShow" value="afAjaxWaitShow" />
	<input type="hidden" id="idSelect_Common_Func_AjaxWaitHide" value="afAjaxWaitHide" />
	<input type="hidden" id="idSelect_Common_Func_EscapeSJIS"   value="afAjaxSearch_EscapeSJIS" />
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
【tmf880】▼明細表示部DIV▼<br>
<div id="divMeisai" style="height:auto;">
</div>


<%
'--------------------------------------------------
' レイヤー
'--------------------------------------------------
%>
<div id="idMeisaiTestLayer" class="PopupWrapper" style="width: 900px;">
	<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" class="img_button img_right PopupCloser">
	<div class="divTitleBox1">
		<div class="divTitleBox2">
			<div class="divTitleBox3">明細テストレイヤー</div>
		</div>
	</div>
	<div id="idMeisaiTestLayerMeisai" style="margin-top: 10px;">
	</div>
</div>
<%
'店舗検索レイヤー用
Call csCreateTenpoSearchLayerHtml_Param(False)
'仕入先検索レイヤー用
Call csCreateShiiresakiSearchLayerHtml_Param(False)
%>

<%
End Sub

Function afGetComTypeConstName()
'************************************************************************
'*  関数名      : Function afGetComTypeConstName()
'*  機能概要    : 利用者区分の定数名を返却する
'*  引数        : 無し
'*  戻り値      : 利用者区分の定数名
'*  備考        : 
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'************************************************************************
	Select Case apstrComType
	Case CON_ASPIT
		afGetComTypeConstName = "CON_ASPIT"
	Case CON_SIIRE
		afGetComTypeConstName = "CON_SIIRE"
	Case CON_HONBU
		afGetComTypeConstName = "CON_HONBU"
	Case CON_TENPO
		afGetComTypeConstName = "CON_TENPO"
	Case CON_SV
		afGetComTypeConstName = "CON_SV"
	Case CON_MAKERKBN
		afGetComTypeConstName = "CON_MAKERKBN"
	End Select
End Function

Function afGetFcModeName()
'************************************************************************
'*  関数名      : Function afGetFcModeName()
'*  機能概要    : FC区分の名称を返却する
'*  引数        : 無し
'*  戻り値      : FC区分の名称
'*  備考        : 
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'************************************************************************
	Select Case apintFcMode
	Case G_CON_FC_MODE_NORMAL
		afGetFcModeName = "通常ログイン"
	Case G_CON_FC_MODE_SEE
		afGetFcModeName = "ＦＣジー"
	Case G_CON_FC_MODE_SER
		afGetFcModeName = "ＦＣザー"
	Case G_CON_FC_MODE_SVR
		afGetFcModeName = "ＳＶＲ"
	End Select
End Function
%>
