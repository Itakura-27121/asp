<!-- h_meisai_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Meisai_H()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai_H()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.3.13 新規作成 by 原田
'*              : Rev 14.12.17 仕入先セレクトのM_取引設定絞り込み条件を「0:絞り込み無し」に変更 by 福岡
'*              : Rev 17.8.17  仕入先セレクトのM_取引設定絞り込み条件を「1:絞り込み有り」に変更(取引設定マスタでメンテ可となったため） by 土井
'************************************************************************
	Dim xIdx
%>

<%
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
<form id="frmKensaku" name="frmKensaku">
<div id="divKensaku" class="divKensakuFrame" style="height:auto; width:700px">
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
			<% 
			For xIdx = 0 To UBound(aparrMaxCount) %>
				<option value="<% = aparrMaxCount(xIdx) %>" <% = cfCompareToSelected(apintC_MaxCount, aparrMaxCount(xIdx)) %>><% = aparrMaxCount(xIdx) %></option>
			<% Next %>
			</select>
			件
		</td>		
	</tr>	
	<tr>
		<td class="cell_header_search ShiiresakiSearchAreaOpener">
			仕入先名
			<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
			<input type="hidden" class="Id_SelectBox" value="idShiiresakiSelector" />
			<input type="hidden" class="LayerTop"  value="" />
			<input type="hidden" class="LayerLeft" value="350" />
		</td>
		<td class="cell_field" style="padding: 3px;">
			<select id="idShiiresakiSelector" name="selShiiresaki" class="sel_100per">
			</select>
			<input type="hidden" id="idShiiresakiSelector_InitValue"     value="<%= 0 %>">
			<input type="hidden" id="idShiiresakiSelector_FlagNoSelect"  value="0">
			<input type="hidden" id="idShiiresakiSelector_ValueType"     value="<% = G_CON_SHIIRESAKI_SELECT_VALUE_TYPE_CODE %>">
			<input type="hidden" id="idShiiresakiSelector_ReferTorihikiSetting"  value="1"> <!--0:絞り込み無し　1:M_取引設定の企業営業所設定区分=1で絞り込み-->
		</td>
	</tr>
	<tr>
		<td class="cell_header2">
			地区名
		</td>
		<td class="cell_field" style="padding: 3px;">
			<select id="idChikuSelector" name="selGyotai" class="sel_100per">
			</select>
			<input type="hidden" id="idChikuSelector_InitValue"     value="<% = 0 %>">
			<input type="hidden" id="idChikuSelector_FlagNoSelect"  value="1">
			<input type="hidden" id="idChikuSelector_ValueType"     value="<% = G_CON_CHIKU_SELECT_VALUE_TYPE_CODE %>">
		</td>
	</tr>
	</tr>
	    <td class="cell_header2">
			店舗コード
		</td>
		<td class="cell_field" nowrap>
		    <div class="left">
	            <textarea name="TenpoCode" id="idTenpoCode_Multi" rows="3" style="text-align:right; width:60px; display:none; ime-mode:disabled;"></textarea>
	            <input type="text" id="idTenpoCode_From" name="TenpoCode_From" class="txtNum8" style="ime-mode:disabled;"  maxlength="4">
	        </div>
	        <div class="left">
	            <label>&nbsp～&nbsp</label>
	            <input type="text" id="idTenpoCode_To" name="TenpoCode_To" class="txtNum8" style="ime-mode:disabled;" maxlength="4">
		        <input type="radio" name="rdoTenpoRange" id="rdoTenpoRange_<%=P_CON_TENPORANGE_VALUE %>" value="<%=P_CON_TENPORANGE_VALUE %>"
		        <%= cfCompareToChecked(apintC_Range, P_CON_TENPORANGE_VALUE) %>>
			        <label for="rdoTenpoRange_<%=P_CON_TENPORANGE_VALUE %>">値指定</label>
			    <input type="radio" name="rdoTenpoRange" id="rdoTenpoRange_<%=P_CON_TENPORANGE_MULTI %>" value="<%=P_CON_TENPORANGE_MULTI %>"
			    <%= cfCompareToChecked(apintC_Range, P_CON_TENPORANGE_MULTI) %>>
			        <label for="rdoTenpoRange_<%=P_CON_TENPORANGE_MULTI %>">複数指定</label>
			    <input type="radio" name="rdoTenpoRange" id="rdoTenpoRange_<%=P_CON_TENPORANGE_FRONTMATCH %>" value="<%=P_CON_TENPORANGE_FRONTMATCH %>"
			    <%= cfCompareToChecked(apintC_Range, P_CON_TENPORANGE_FRONTMATCH) %>>
			        <label for="rdoTenpoRange_<%=P_CON_TENPORANGE_FRONTMATCH %>">前方一致</label>
			    <input type="radio" name="rdoTenpoRange" id="rdoTenpoRange_<%=P_CON_TENPORANGE_FANGE %>" value="<%=P_CON_TENPORANGE_FANGE %>"
			    <%= cfCompareToChecked(apintC_Range, P_CON_TENPORANGE_FANGE) %>>
			        <label for="rdoTenpoRange_<%=P_CON_TENPORANGE_FANGE %>">範囲指定</label>
			 </div> 
		</td>
	</tr>
	<tr>
	    <td class="cell_header2">
			店舗名称
		</td>
		<td class="cell_field">
		    <label>＊</label>
		    <input type="text" id="idTenpoName" name="TenpoName" style="width:210px" maxlength="30">
		    <label>＊</label>
		</td>
	</tr>
	<tr>
		<td class="cell_header_search TenpoSearchAreaOpener" nowrap>
			店舗名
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
			<input type="hidden" id="idTenpoSelector_ValueType"     value="<% = G_CON_TENPO_SELECT_VALUE_TYPE_INDEX %>">			
		</td>
	</tr>
	<tr>
	    <td class="cell_header2">
	        設定状況
	    </td>
		<td class="cell_field">
	        <input type="radio" name="rdoSettei" id="rdoSettei_<%=P_CON_SETTEI_ALL %>" value="<%=P_CON_SETTEI_ALL %>" checked="checked"/>
		    <label for="rdoSettei_<%=P_CON_SETTEI_ALL %>">全て</label>
		    
	        <input type="radio" name="rdoSettei" id="rdoSettei_<%=P_CON_SETTEI_NASI %>" value="<%=P_CON_SETTEI_NASI %>" />
		    <label for="rdoSettei_<%=P_CON_SETTEI_NASI %>">未設定</label>
		    
		    <input type="radio" name="rdoSettei" id="rdoSettei_<%=P_CON_SETTEI_ZUMI %>" value="<%=P_CON_SETTEI_ZUMI %>" />
		    <label for="rdoSettei_<%=P_CON_SETTEI_ZUMI %>">設定済</label>
		</td>
	</tr>
	</table>
	<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" name="imgReset" class="img_button img_right" style="margin-top: 10px;"
	 alt="入力リセット" />
	
	<%'共通セレクトボックス・レイヤー用hidden項目 %>
	<input type="hidden" id="idSelect_Common_MstReferType"		name="Common_MstReferType"				value="<%= apintMstReferType %>">
	<input type="hidden" id="idSelect_Common_LogonKigyoCd"	    name="Select_Common_LogonKigyoCd"	    value="<%= aplngLogonKigyoCd %>">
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
	<input type="hidden" id="hidTenpoCodeTmp"   name="hidTenpoCodeTmp"> <!--店舗コード検証用-->	
	
	<%'検索条件の値 %>
	<input type="hidden" id="hidChiku_J">       <!--地区CD-->
	<input type="hidden" id="hidChikuNm_J">     <!--地区名-->
	<input type="hidden" id="hidShiire_J">      <!--仕入先CD-->
	<input type="hidden" id="hidShiireNm_J">    <!--仕入先名-->
	<input type="hidden" id="hidTenpoFrom_J">   <!--店舗CD（From）-->
	<input type="hidden" id="hidTenpoTo_J">     <!--店舗CD（To）-->
	<input type="hidden" id="hidTenpoRange_J">  <!--店舗CD（検索方法）-->
	<input type="hidden" id="hidTenpoMeisyo_J"> <!--店舗名称-->
	<input type="hidden" id="hidTenpoCd_J">     <!--店舗CD-->
	<input type="hidden" id="hidTenpoNm_J">     <!--店舗名-->
	<input type="hidden" id="hidSettei_J">      <!--設定状況-->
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
'仕入先検索レイヤー用
Call csCreateShiiresakiSearchLayerHtml_Param(False)
'店舗検索レイヤー用
Call csCreateTenpoSearchLayerHtml_Param(False)
%>
<%
End Sub
%>
