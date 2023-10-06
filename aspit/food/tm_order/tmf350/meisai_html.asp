<!-- meisai_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.9.26 新規作成 by 安田
'*              : Rev 23.10.3 V2A9-509 未取引企業名の非表示対応について(s-1222)  by 鷺山
'************************************************************************
	Dim xIdx
	Dim xMaxCount			'データ表示件数
	xMaxCount = apintMaxCount
%>

<%
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
<div id="divKensaku" class="divKensakuFrame" style="height:auto; width:800px">
<form name="frmKensaku" id="idFrmKensaku">
<table width="100%">
<tr><td>
	<table width="100%" class="tbl_radius tbl_shadow tbl_border">
	<colgroup>
		<col width="150px">
		<col width="*">
	</colgroup>
	<tr>
		<td class="common_search_cell_header">
			表示件数
		</td>
		<td class="cell_left cell_field">
			<select id="sel_MaxCount" name="sel_MaxCount" class="selNum4">
			<% For xIdx = 0 To UBound(aparrMaxCount) %>
				<option value="<% = aparrMaxCount(xIdx) %>" <% = cfCompareToSelected(xMaxCount, aparrMaxCount(xIdx)) %>><% = aparrMaxCount(xIdx) %></option>
			<% Next %>
			</select>
			件
		</td>
	</tr>
	<tr>
		<td class="common_search_cell_header">
			設定基準
		</td>
		<td class="cell_field">
			<input type="radio" value="0" name="rdoSetteiKijun" id="rdoSetteiKijun_0" checked>
			<label for="rdoSetteiKijun_0">店舗を選択し、紐付ける仕入先を選択</label>
			<input type="radio" value="1" name="rdoSetteiKijun" id="rdoSetteiKijun_1">
			<label for="rdoSetteiKijun_1">仕入先を選択し、紐付ける店舗を選択</label>
		</td>
	</tr>
	<tr id="areaTenpo">
		<td class="cell_header_search TenpoSearchAreaOpener" nowrap>
			店舗名
			<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
			<input type="hidden" class="Id_SelectBox" value="idTenpoSelector" />
			<input type="hidden" class="LayerTop" value="" />
			<input type="hidden" class="LayerLeft" value="350" />
		</td>
		<td class="cell_field" style="padding: 3px;">
			<select id="idTenpoSelector" name="selTenpo" style="width:250px">
			</select>
			<input type="hidden" id="idTenpoSelector_InitValue"     value="<% = 0 %>">
			<input type="hidden" id="idTenpoSelector_FlagNoSelect"  value="0">
			<input type="hidden" id="idTenpoSelector_ValueType"     value="<% = G_CON_TENPO_SELECT_VALUE_TYPE_INDEX %>">
		</td>
	</tr>
	<tr id="areaShiiresaki" style="display:none;">
		<td class="cell_header_search ShiiresakiSearchAreaOpener">
			仕入先名
			<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
			<input type="hidden" class="Id_SelectBox" value="idShiiresakiSelector" />
			<input type="hidden" class="LayerTop"  value="" />
			<input type="hidden" class="LayerLeft" value="350" />
		</td>
		<td class="cell_field" style="padding: 3px;">
			<select id="idShiiresakiSelector" name="selShiiresaki" style="width:250px">
			</select>
			<input type="hidden" id="idShiiresakiSelector_InitValue"     value="<% = 0 %>">
			<input type="hidden" id="idShiiresakiSelector_FlagNoSelect"  value="0">
			<input type="hidden" id="idShiiresakiSelector_ValueType"     value="<% = G_CON_SHIIRESAKI_SELECT_VALUE_TYPE_CODE %>">
			<input type="hidden" id="idShiiresakiSelector_FlagRefineOnlyKigyo" value="1">
			<input type="hidden" id="idShiiresakiSelector_ShowNotTraded" value="1">
		</td>
	</tr>
	<tr>
		<td class="common_search_cell_header">
			営業所表示設定
		</td>
		<td class="cell_field">
			<input type="radio" value="0" name="rdoEigyousyo" id="rdoEigyousyo_0" checked>
			<label for="rdoEigyousyo_0">全て</label>
			<input type="radio" value="1" name="rdoEigyousyo" id="rdoEigyousyo_1">
			<label for="rdoEigyousyo_1">営業所設定のあるもののみ表示する</label>
		</td>
	</tr>
	</table>
</td>
</tr>
<tr>
<td>
	<table align="right">
		<tr>
			<td>		
			<!-- ﾘｾｯﾄﾎﾞﾀﾝ -->
			<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" id="imgSubClear" alt="入力リセット" class="img_right img_button"
			     onclick="asjClearSubWin();" />
			</td>
		</tr>
	</table>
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
	
</form>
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
<div id="divMeisai" style="height:auto;">
</div>

<%
'--------------------------------------------------
' レイヤー
'--------------------------------------------------

'店舗検索レイヤー用
Call csCreateTenpoSearchLayerHtml_Param(False)
'仕入先検索レイヤー用
Call csCreateShiiresakiSearchLayerHtml_Param(False)
%>

<%
End Sub
%>
