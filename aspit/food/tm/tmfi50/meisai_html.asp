<!-- meisai_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.7.22 新規作成  by 佐藤
'************************************************************************
	Dim xIdx
%>

<%
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
<%
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
<br>
<form id="frmKensaku" name="frmKensaku">
<div id="divKensaku" class="divKensakuFrame" style="height:auto; width:650px">
	<table width="100%" class="tbl_radius tbl_shadow tbl_border">
	<colgroup>
		<col width="120px">
			<col width="*">
	</colgroup>
	<tr>
		<td class="cell_header">
			表示件数
		</td>
		<td class="cell_field">
			<select id="intDisplayCount" class="selNum3">
			<% For xIdx = 0 To UBound(aparrMaxCount) %>
				<option value="<% = aparrMaxCount(xIdx) %>" <% = cfCompareToSelected(apintDisplayCount, aparrMaxCount(xIdx)) %>><% = aparrMaxCount(xIdx) %></option>
			<% Next %>
			</select>
			件
		</td>
	</tr>
    <%If Cstr(Session("Wk_ComType")) = CON_HONBU Then%>
	    <tr>
		    <td class="cell_header_search TenpoSearchAreaOpener" nowrap>
			    店舗名
			    <img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
			    <input type="hidden" class="Id_SelectBox" value="idTenpoSelector" />
			    <input type="hidden" class="LayerTop" value="" />
			    <input type="hidden" class="LayerLeft" value="" />
		    </td>
		    <td class="cell_field" style="padding: 3px;">
			    <select id="idTenpoSelector" name="selTenpo" class="sel_MeisaiTenpo">
			    </select>
			    <input type="hidden" id="idTenpoSelector_InitValue"     value="<% = 0 %>">
			    <input type="hidden" id="idTenpoSelector_FlagNoSelect"  value="0">
			    <input type="hidden" id="idTenpoSelector_ValueType"     value="<% = G_CON_TENPO_SELECT_VALUE_TYPE_INDEX %>">
		    </td>
	    </tr>	
	<%End If%>
	<tr>
		<td class="common_search_cell_header cell_center" colspan="2">食材絞込み</td>
	</tr>

	<tr>
		<td class="cell_header_search ShiiresakiSearchAreaOpener" nowrap>
		    仕入先名
	  		<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
			<input type="hidden" class="Id_SelectBox" value="idShiiresakiSelector" />
			<input type="hidden" class="LayerTop"  value="" />
			<input type="hidden" class="LayerLeft" value="" />
        </td>
        <td class="cell_field" style="padding: 3px;">
			<select id="idShiiresakiSelector" class="sel_100per">
			</select>
		    <input type="hidden" id="idShiiresakiSelector_InitValue"	        value="0">
			<input type="hidden" id="idShiiresakiSelector_ValueType"	        value="0">
			<input type="hidden" id="idShiiresakiSelector_ExcludeAutoKenpinKubun" 	value="1">
        </td>	
	</tr>
	<tr>
		<td class="common_search_cell_header">
		    発注分類
		</td>
		<td class="cell_field">
		    <input type="hidden" id="idHacchuBunruiSelector_InitValue"     value="<% = apstrSelHacchuBunrui%>">
		    <input type="hidden" id="idHacchuBunruiSelector_FlagNoSelect"  value="1">
		    <input type="hidden" id="idHacchuBunruiSelector_ValueType"     value="<% = G_CON_HACCHU_BUNRUI_TENPO_SELECT_VALUE_TYPE_GYOTAI_TENPO_CODE %>">
            <%If Cstr(Session("Wk_ComType")) = CON_HONBU Then%>
		        <input type="hidden" id="idHacchuBunruiSelector_IdTenpoSelect" value="idTenpoSelector">
            <%End If%>
			<select id="idHacchuBunruiSelector" name="selHacchuBunruiList" class="sel_100per"></select>			
		
		
		</td>
	</tr>		
	<tr>
		<td class="common_search_cell_header">
			大分類
		</td>
		<td class="cell_field" style="padding: 3px;">
			<select id="idDaiBunruiSelector" name="selDaiBunrui" class="sel_100per">
			</select>
			<input type="hidden" id="idDaiBunruiSelector_InitValue"    value="<% = 0 %>">
			<input type="hidden" id="idDaiBunruiSelector_FlagNoSelect" value="1">
			<input type="hidden" id="idDaiBunruiSelector_ValueType"    value="<% = G_CON_SHOKUZAI_DAI_BUNRUI_SELECT_VALUE_TYPE_CODE %>">
		</td>
	</tr>	
	<tr>
		<td class="common_search_cell_header">食材CD</td>
		<td class="cell_field">
			<input type="text" id="strCodeFrom" class="txtAlphabet" style="width:120px;" maxlength="13"
			 value="<% = apstrCodeFrom %>" />
			　～　
			<input type="text" id="strCodeTo" class="txtAlphabet" style="width:120px;" maxlength="13"
			 value="<% = apstrCodeTo %>" disabled />
			 
				<label for="intShiteiMethod_<%=G_CON_SHITEI_METHOD_VALUE%>">
				    <input type="radio" name="intShiteiMethod"
				     id="intShiteiMethod_<%=G_CON_SHITEI_METHOD_VALUE%>"
				     value="<%=G_CON_SHITEI_METHOD_VALUE%>"
				     <% = cfCompareToChecked(apintCodeMethod, G_CON_SHITEI_METHOD_VALUE) %>
				 />値指定
			    </label>			
			    <label for="intShiteiMethod_<%=G_CON_SHITEI_METHOD_RANGE%>">
				    <input type="radio" name="intShiteiMethod"
				     id="intShiteiMethod_<%=G_CON_SHITEI_METHOD_RANGE%>"
				     value="<%=G_CON_SHITEI_METHOD_RANGE%>"
				     <% = cfCompareToChecked(apintCodeMethod, G_CON_SHITEI_METHOD_RANGE) %>
				     />範囲指定
			    </label>			
		</td>
	</tr>

	
	<tr>
		<td class="common_search_cell_header">食材名称</td>
		<td class="cell_field">
			＊			<input type="text" id="strShokuzaiMeisho" class="txtName" maxlength="50"
			 value="<% = apstrName %>" />＊
		</td>
	</tr>	
	<tr>
		<td class="common_search_cell_header">設定</td>
		<td class="cell_field">
			<input type="radio" value="1" name="rdoSettei" id="rdoSettei_1" <% If apintSettei = 1 Then %> checked <% End If %>><label for="rdoSettei_1">設定済</label>
			<input type="radio" value="2" name="rdoSettei" id="rdoSettei_2" <% If apintSettei = 2 Then %> checked <% End If %>><label for="rdoSettei_2">未設定</label>
			<input type="radio" value="3" name="rdoSettei" id="rdoSettei_3" <% If apintSettei = 3 Then %> checked <% End If %>><label for="rdoSettei_3">全件</label>
		</td>
	</tr>	

	</table>
	<div style="width: 100%">
		<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" name="imgReset" class="img_button right" style="margin-top: 10px;"
		 alt="入力リセット" title="入力リセット" />
	</div>

    <%'検索条件表示用%>
    <input type="hidden" id="idTenpoMeisho" value="" />
    <input type="hidden" id="idShiiresakiMeisho" value="" />
    <input type="hidden" id="idHattyuBunruiMeisho" value="" />
    <input type="hidden" id="idDaiBunruiMeisho" value="" />
	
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
