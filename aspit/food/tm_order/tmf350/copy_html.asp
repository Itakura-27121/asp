<!-- copy_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Copy()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Copy()
'*  機能概要    : パターン設定画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.9.26 新規作成 by 安田
'************************************************************************
%>

<div id="divKensaku" class="divKensakuFrame" style="height:auto; width:800px">
<form name="frmKensaku" id="idFrmKensaku">
<table width="100%">
<tr><td>
</tr></td>
<tr><td>
	<table width="100%" class="tbl_radius tbl_shadow tbl_border">
		<colgroup>
			<col width="150px">
			<col width="*">
		</colgroup>
		<tr>
			<td class="cell_header cell_center"  colspan="2">
				複写元
			</td>
		</tr>
		<tr>
			<td class="cell_header_search TenpoSearchAreaOpener" nowrap>
				複写元店舗名
				<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
				<input type="hidden" class="Id_SelectBox" value="idHukusyaMotoTenpoSelector" />
				<input type="hidden" class="LayerTop" value="" />
				<input type="hidden" class="LayerLeft" value="350" />
			</td>
			<td class="cell_field" style="padding: 3px;">
				<select id="idHukusyaMotoTenpoSelector" name="selTenpo" style="width:215px">
				</select>
				<input type="hidden" id="idHukusyaMotoTenpoSelector_InitValue"     value="<% = 0 %>">
				<input type="hidden" id="idHukusyaMotoTenpoSelector_FlagNoSelect"  value="0">
				<input type="hidden" id="idHukusyaMotoTenpoSelector_ValueType"     value="<% = G_CON_TENPO_SELECT_VALUE_TYPE_INDEX %>">
			</td>
		</tr>
	</table>
</td></tr>
<td height="30px"><tr>
</td></tr>
	<table width="100%" class="tbl_radius tbl_shadow tbl_border">
		<colgroup>
			<col width="150px">
			<col width="*">
		</colgroup>
		<tr>
			<td class="cell_header cell_center"  colspan="4">
				複写先
			</td>
		</tr>
		<tr>
			<td class="common_search_cell_header">
				複写先絞込み条件
			</td>
			<td class="cell_field"  colspan="3">
				<input type="radio" value="0" name="rdoShiborikomi" id="rdoShiborikomi_0" checked>
				<label for="rdoShiborikomi_0">店舗</label>
				<input type="radio" value="1" name="rdoShiborikomi" id="rdoShiborikomi_1">
				<label for="rdoShiborikomi_1">地区/業態</label>
				</td>
		</tr>
		<tr id="areaTenpo">
			<td class="cell_header_search TenpoSearchAreaOpener" nowrap>
				複写先店舗名
				<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
				<input type="hidden" class="Id_SelectBox" value="idHukusyaSakiTenpoSelector" />
				<input type="hidden" class="LayerTop" value="" />
				<input type="hidden" class="LayerLeft" value="350" />
			</td>
			<td class="cell_field" style="padding: 3px;" colspan="3">
				<select id="idHukusyaSakiTenpoSelector" name="selTenpo" style="width:215px"  size="5" multiple>
				</select>
				<input type="hidden" id="idHukusyaSakiTenpoSelector_InitValue"     value="<% = 0 %>">
				<input type="hidden" id="idHukusyaSakiTenpoSelector_FlagNoSelect"  value="1">
				<input type="hidden" id="idHukusyaSakiTenpoSelector_ValueType"     value="<% = G_CON_TENPO_SELECT_VALUE_TYPE_INDEX %>">
			</td>
		</tr>
		<tr  class = "areaTiku_Gyotai" style="display:none;">
			<td class="common_search_cell_header areaTiku_Gyotai">
				複写先地区名
			</td>
			<td class="cell_field areaTiku_Gyotai" style="padding: 3px;">
				<select id="idChikuSelector" name="selGyotai" style="width:215px"   size="5" multiple>
				</select>
				<input type="hidden" id="idChikuSelector_InitValue"     value="<% = 0 %>">
				<input type="hidden" id="idChikuSelector_FlagNoSelect"  value="1">
				<input type="hidden" id="idChikuSelector_ValueType"     value="<% = G_CON_CHIKU_SELECT_VALUE_TYPE_CODE %>">
			</td>
			<td class="common_search_cell_header areaTiku_Gyotai" width="150px">
				複写先業態名
			</td>
				<td class="cell_field areaTiku_Gyotai" style="padding: 3px;" width="220px">
				<select id="idGyotaiSelector" name="selGyotai" style="width:215px"   size="5" multiple>
				</select>
				<input type="hidden" id="idGyotaiSelector_InitValue"     value="<% = 0 %>">
				<input type="hidden" id="idGyotaiSelector_FlagNoSelect"  value="1">
				<input type="hidden" id="idGyotaiSelector_ValueType"     value="<% = G_CON_GYOTAI_SELECT_VALUE_TYPE_CODE %>">
			</td>
		</tr>
		<tr>
			<td class="common_search_cell_header">
				表示条件
			</td>
			<td class="cell_field"  colspan="3">
				<input type="radio" value="0" name="rdoHyojiJoken" id="rdoHyojiJoken_0" checked>
				<label for="rdoHyojiJoken_0">未設定</label>
				<input type="radio" value="1" name="rdoHyojiJoken" id="rdoHyojiJoken_1">
				<label for="rdoHyojiJoken_1">全て</label>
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
</table>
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
%>

<%
'店舗検索レイヤー用
Call csCreateTenpoSearchLayerHtml_Param(False)
'仕入先検索レイヤー用
Call csCreateShiiresakiSearchLayerHtml_Param(False)
%>

<%
End Sub
%>
