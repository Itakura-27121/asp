<!-- meisai_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.3.13 新規作成 by 原田
'************************************************************************
	Dim xIdx
%>

<%
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
<form id="frmKensaku" name="frmKensaku">
<div id="divKensaku" class="divKensakuFrame" style="height:auto; width:600px">
	<table width="100%" class="tbl_radius tbl_shadow tbl_border">
	<colgroup>
		<col width="20%">
		<col width="*">
	</colgroup>
	<tr>
	    <td class="cell_header2">
			表示件数
		</td>
		<td class="cell_field">
			<select id="selDisplayCount" class="selNum3">
			<% For xIdx = 0 To UBound(aparrMaxCount) %>
				<option value="<% = aparrMaxCount(xIdx) %>" <% = cfCompareToSelected(apintC_MaxCount, aparrMaxCount(xIdx)) %>><% = aparrMaxCount(xIdx) %></option>
			<% Next %>
			</select>
			件
		</td>
	</tr>
	<tr>
		<td class="cell_header_search EigyoshoSearchAreaOpener_Shiiresaki">
			設定営業所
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
			<input type="hidden" id="idEigyoshoSelector_NoSelectLabelType" value="<% = G_CON_NOSELECT_LABEL_TYPE_DEFAULT %>">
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
			<input type="hidden" id="idKigyoSelector_FlagNoSelect" value="0">
			<input type="hidden" id="idKigyoSelector_NoSelectLabelType" value="<% = G_CON_NOSELECT_LABEL_TYPE_ALL_KIGYO %>">
		</td>
	</tr>
	<tr>
	    <td class="cell_header_search TenpoSearchAreaOpener_Shiiresaki" nowrap>
			店舗
			<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
			<input type="hidden" class="Id_SelectBox" value="idTenpoSelector" />
			<input type="hidden" class="LayerTop" value="" />
			<input type="hidden" class="LayerLeft" value="350" />
		</td>
		<td class="cell_field" style="padding: 3px;">
			<select id="idTenpoSelector" name="selTenpo" class="sel_100per" size="5" multiple>
			</select>
			<input type="hidden" id="idTenpoSelector_InitValue"     value="<% = 0 %>">
			<input type="hidden" id="idTenpoSelector_FlagNoSelect"  value="1">
			<input type="hidden" id="idTenpoSelector_ValueType"     value="<% = G_CON_S_TENPO_SELECT_VALUE_TYPE_CODE %>">
			<input type="hidden" id="idTenpoSelector_IdKigyoSelect" value="idKigyoSelector">
		</td>
	</tr>
	<tr>
	    <td class="cell_header2">
	        設定状況
	    </td>
		<td class="cell_field">			
			<input type="checkbox" name="chkSettei_<%=P_CON_SETTEI_NASI %>"    id="chkSettei_<%=P_CON_SETTEI_NASI %>" <%=apstrC_None%>>
			<label for="chkSettei_<%=P_CON_SETTEI_NASI %>" id="labSettei_<%=P_CON_SETTEI_NASI %>">未設定</label>
	        
	        <% If apintLogonEigyoshoCd <> 0 Then %>
	        <input type="checkbox" name="chkSettei_<%=P_CON_SETTEI_ZUMI %>"    id="chkSettei_<%=P_CON_SETTEI_ZUMI %>" <%=apstrC_ZiEigyo%>>
	        <label for="chkSettei_<%=P_CON_SETTEI_ZUMI %>" id="labSettei_<%=P_CON_SETTEI_ZUMI %>">設定済（自営業所）</label>
	        
	        <input type="checkbox" name="chkSettei_<%=P_CON_SETTEI_EIGYOU %>"  id="chkSettei_<%=P_CON_SETTEI_EIGYOU %>" <%=apstrC_TaEigyo%>>
	        <label for="chkSettei_<%=P_CON_SETTEI_EIGYOU %>" id="labSettei_<%=P_CON_SETTEI_EIGYOU %>">設定済（他営業所）</label>
	        <% Else %>
	        <input type="checkbox" name="chkSettei_<%=P_CON_SETTEI_EIGYOU %>"  id="chkSettei_<%=P_CON_SETTEI_EIGYOU %>" <%=apstrC_TaEigyo%>>
	        <label for="chkSettei_<%=P_CON_SETTEI_EIGYOU %>" id="labSettei_<%=P_CON_SETTEI_EIGYOU %>">設定済</label>
	        <% End If %>
		</td>
	</tr>
	<tr>
	    <td class="cell_header2">
	        表示単位
	    </td>
	    <td class="cell_field">
	        <input type="checkbox" name="chkHyozi"  id="chkHyozi" <%=apstrC_Tanni%>>
	        <label for="chkHyozi" id="labHyozi">企業側で取引設定が完了している店舗のみ表示</label>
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
	<input type="hidden" id="idSelect_Common_FormId"			value="frmKensaku" />
	<input type="hidden" id="idSelect_Common_Func_AjaxWaitShow"	value="afAjaxWaitShow" />
	<input type="hidden" id="idSelect_Common_Func_AjaxWaitHide"	value="afAjaxWaitHide" />
	<input type="hidden" id="idSelect_Common_Func_EscapeSJIS"	value="afAjaxSearch_EscapeSJIS" />		
</div>
</form>

<div>
    <%'hidden項目 %>
	<input type="hidden" id="hidMaxCount"       name="hidMaxCount">     <!--表示件数-->
	<input type="hidden" id="hidPageHoukou"     name="hidPageHoukou">   <!--ページ方向-->
	<input type="hidden" id="hidSelectTenpo"    name="hidSelectTenpo">  <!--選択店舗CD-->
	<input type="hidden" id="hidSelectGyou"     name="hidSelectGyou">   <!--選択行番号-->
	<input type="hidden" id="hidTenpoNm"        name="hidTenpoNm">      <!--店舗名称（検索条件表示用)-->
	<input type="hidden" id="hidSelectAll"      name="hidSelectAll">    <!--全てフラグ-->
	<input type="hidden" id="hidChangeFlg"      name="hidChangeFlg" value="false">  <!--コード変更フラグ-->	
	
	<%'検索条件の値 %>
	<input type="hidden" id="hidEigyo_J">       <!--設定営業所-->
	<input type="hidden" id="hidEigyoNm_J">     <!--設定営業所名-->
	<input type="hidden" id="hidKigyo_J">       <!--企業-->
	<input type="hidden" id="hidKigyoNm_J">     <!--企業名-->
	<input type="hidden" id="hidTenpo_J">       <!--店舗-->
	<input type="hidden" id="hidTenpoNm_J">     <!--店舗名-->
	<input type="hidden" id="hidSettei_None_J"> <!--設定状況-未設定-->
	<input type="hidden" id="hidSettei_Zumi_J"> <!--設定状況-設定済み-->
	<input type="hidden" id="hidSettei_Eigyo_J"><!--設定状況-他営業所-->
	<input type="hidden" id="hidTanni_J">       <!--表示単位-->		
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
