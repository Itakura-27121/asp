<!-- meisai_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 
'*  備考        : 
'*  更新履歴    : Rev 13.11.27 新規作成 by 安田
'************************************************************************
	Dim xIdx
	Dim xMaxCount			'データ表示件数
		xMaxCount = apintMaxCount

'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
<div id="divKensaku" class="divKensakuFrame" style="height:auto; width:950px">
<form name="frmKensaku" id="idFrmKensaku">
<table width="100%">
	<tr><td>
		<table width="100%" class="tbl_radius tbl_shadow tbl_border">
			<colgroup>
				<col width="150px">
				<col width="*">
			</colgroup>
			<tr>
				<td class="common_search_cell_header cell_center"  colspan="2">
					設定先表示条件
				</td>
			</tr>
			<tr>
				<td class="common_search_cell_header" nowrap>
					表示件数
				</td>
				<td class="cell_field" style="padding: 3px;">
					<select id="sel_MaxCount" name="sel_MaxCount" class="selNum4">
					<% For xIdx = 0 To UBound(aparrMaxCount) %>
						<option value="<% = aparrMaxCount(xIdx) %>" <% = cfCompareToSelected(xMaxCount, aparrMaxCount(xIdx)) %>><% = aparrMaxCount(xIdx) %></option>
					<% Next %>
					</select>
				件
				</td>
			</tr>
			<tr>
				<td class="common_search_cell_header" nowrap>
					表示項目
				</td>
				<td class="cell_field" style="padding: 3px;">
					<input type="checkbox" id="chkGyousyaName" name="chkGyousyaName" value="1" <%=cfCompareToChecked(apintDefaultGyousyaName,1)%>/>
					<label for="chkGyousyaName">業者名</label>&emsp; 
					<input type="checkbox" id="chkGyousyaSyokuzaiCd" name="chkGyousyaSyokuzaiCd" value="1" <%=cfCompareToChecked(apintDefaultGyousyaSyokuzaiCd,1)%>/>
					<label for="chkGyousyaSyokuzaiCd">業者食材コード</label>&emsp; 
					<input type="checkbox" id="chkGyousyaSyokuzaiName" name="chkGyousyaSyokuzaiName" value="1" <%=cfCompareToChecked(apintDefaultGyousyaSyokuzaiName,1)%>/>
					<label for="chkGyousyaSyokuzaiName">業者食材名</label>&emsp; 
					<input type="checkbox" id="chkHacchuTanka" name="chkHacchuTanka" value="1" <%=cfCompareToChecked(apintDefaultHacchuTanka,1)%>/>
					<label for="chkHacchuTanka">発注単価</label>&emsp; 
					<input type="checkbox" id="chkHacchuTani" name="chkHacchuTani" value="1" <%=cfCompareToChecked(apintDefaultHacchuTani,1)%>/>
					<label for="chkHacchuTani">発注単位</label>
				</td>
			</tr>
			<tr>
				<td class="common_search_cell_header" nowrap>
					表示単位
				</td>
				<td class="cell_field" style="padding: 3px;">
					<input type="radio" value="0" name="rdoDispTani" id="rdoDispTani_0">
					<label for="rdoDispTani_0">地区</label>&emsp; 
					<input type="radio" value="1" name="rdoDispTani" id="rdoDispTani_1" checked>
					<label for="rdoDispTani_1">地区・店舗</label>
				</td>
			</tr>
		</table>
	</td></tr>
	<tr><td height="30px">
	</td></tr>
	<tr><td>
		<table width="100%" class="tbl_radius tbl_shadow tbl_border">
			<colgroup>
				<col width="150px">
				<col width="*">
			</colgroup>
			<tr>
				<td class="common_search_cell_header cell_center"  colspan="4">
					設定先検索条件
				</td>
			</tr>
			<tr>
				<td class="common_search_cell_header">
					地区名
				</td>
				<td class="cell_field" style="padding: 3px;">
					<select id="idChikuSelector" name="selGyotai" style="width:215px"   size="5" multiple>
					</select>
					<input type="hidden" id="idChikuSelector_InitValue"     value="<% = 0 %>">
					<input type="hidden" id="idChikuSelector_FlagNoSelect"  value="1">
					<input type="hidden" id="idChikuSelector_ValueType"     value="<% = G_CON_CHIKU_SELECT_VALUE_TYPE_CODE %>">
				</td>
				<td class="cell_header_search TenpoSearchAreaOpener" style="width:150px" nowrap>
					店舗名
					<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
					<input type="hidden" class="Id_SelectBox" value="idTenpoSelector" />
					<input type="hidden" class="LayerTop" value="" />
					<input type="hidden" class="LayerLeft" value="350" />
				</td>
				<td class="cell_field" style="padding: 3px;width:280px">
					<select id="idTenpoSelector" name="selTenpo" style="width:215px"  size="5" multiple>
					</select>
					<input type="hidden" id="idTenpoSelector_InitValue"     value="<% = 0 %>">
					<input type="hidden" id="idTenpoSelector_FlagNoSelect"  value="1">
					<input type="hidden" id="idTenpoSelector_ValueType"     value="<% = G_CON_TENPO_SELECT_VALUE_TYPE_INDEX %>">
				</td>
			</tr>
		</table>
	</td></tr>
	<tr><td>
		<table align="right">
			<tr>
				<td>		
				<!-- ﾘｾｯﾄﾎﾞﾀﾝ -->
				<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" id="imgSubClear" alt="入力リセット" class="img_right img_button"
			     onclick="asjClearSubWin();" />
				</td>
			</tr>
		</table>
	</td></tr>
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
	
	<input type="hidden" id="idKigyoSyokuzaiCd" value="<%=apKigyoSyokuzaiCd%>" />	<!--企業食材CD-->
	<input type="hidden" id="idSyokuzaiId"   value="<%=apSyokuzaiId%>" />			<!--食材ID-->
	<input type="hidden" id="hidHaneiKaijoFlag"       			value="1" />		<!--反映・解除押下有無-->
</table>
</form>
</div>

<br>

<table width="950px">
	<colgroup>
		<col width="20px">
		<col width="100px">
		<col width="150px">
		<col width="150px">
		<col width="*">
	</colgroup>
	<tr>
		<td>&nbsp;</td>
		<td class="sub_cell_header cell_center"  colspan="4">
			企業食材情報
		</td>
	</tr>
	<tr>
		<td>&nbsp;</td>
		<td class="sub_cell_header" nowrap>
			企業食材コード
		</td>
		<td class="cell_field">
			<%=apKigyoSyokuzaiList(0,0)%>
		</td>
		<td class="sub_cell_header" nowrap>
			企業食材名【規格】
		</td>
		<td class="cell_field">
			<%=apKigyoSyokuzaiList(1,0)%>
		</td>
	</tr>
</table>
	
<br>

<table width="950px">
	<colgroup>
		<col width="20px">
		<col width="30px">
		<col width="190px">
		<col width="230px">
		<col width="80px">
		<col width="80px">
		<col width="60px">
		<col width="60px">
		<col width="80px">
	</colgroup>
	<tr>
		<td>&nbsp;</td>
		<td class="sub_cell_header cell_center"  colspan="8">
			設定業者食材情報
		</td>
	</tr>
	<tr>
		<td>&nbsp;</td>
		<td class="sub_cell_header cell_center" nowrap>
			No.
		</td>
		<td class="sub_cell_header cell_center" nowrap>
			業者名
		</td>
		<td class="sub_cell_header cell_center" nowrap>
			業者食材【規格】
		</td>
		<td class="sub_cell_header cell_center" nowrap>
			発注入数
		</td>
		<td class="sub_cell_header cell_center" nowrap>
			発注単価
		</td>
		<td class="sub_cell_header cell_center" nowrap>
			発注単位
		</td>
		<td class="sub_cell_header cell_center" nowrap>
			単価単位
		</td>
		<td class="sub_cell_header cell_center" nowrap>
			単価
		</td>
	</tr>
	<%for xIdx = 0 to Ubound(apGyousyaSyokuzaiList,2)%>
		<tr>
			<td><%if Ubound(apGyousyaSyokuzaiList,2) = 0 then%>&nbsp;
					<input type="hidden" name="hidNumber" value="<%=xIdx%>" />
					<input type="hidden" id="hidGyousyaSyokuzai_<%=xIdx%>" value="<%=Clng(apGyousyaSyokuzaiList(P_CON_SET_SYOKUZAI_ID,xIdx))%>" /><!--業者食材-->
				<%Else%><input type="radio" value="<%=xIdx%>" name="hidNumber"
					<%If Clng(apGyousyaSyokuzaiList(P_CON_SET_SYOKUZAI_ID,xIdx)) = Clng(apSyokuzaiId) and Clng(apGyousyaSyokuzaiList(P_CON_SET_SYOKUZAI_ID_EDA,xIdx)) = Clng(apSyokuzaiIdEda) then%>checked<%End If%>>
					<input type="hidden" id="rdoGyousyaSyokuzai_<%=xIdx%>"  value="<%=Clng(apGyousyaSyokuzaiList(P_CON_SET_SYOKUZAI_ID,xIdx))%>" />
				<%End If%>
				
				<input type="hidden" id="hidGyousyaSyokuzaiEda_<%=xIdx%>" value="<%=Clng(apGyousyaSyokuzaiList(P_CON_SET_SYOKUZAI_ID_EDA,xIdx))%>" /><!--業者食材枝番-->
				<input type="hidden" id="hidNo_<%=xIdx%>" value="<%=Clng(apGyousyaSyokuzaiList(P_CON_SET_NO,xIdx))%>" /><!--No-->
			</td>
			<td class="cell_field cell_center">
				<%=apGyousyaSyokuzaiList(P_CON_SET_NO,xIdx)%>		
			</td>
			<td class="cell_field cell_left">
				<%=apGyousyaSyokuzaiList(P_CON_SET_GYOUSYA_NAME,xIdx)%>
			</td>
			<td class="cell_field cell_left">
				<%=apGyousyaSyokuzaiList(P_CON_SET_SYOKUZAI_NAME,xIdx)%>
			</td>
			<td class="cell_field cell_right">
				<%=FormatNumber(apGyousyaSyokuzaiList(P_CON_SET_HACCHU_NYUUSUU,xIdx),3,-1,0,-1)%>
			</td>
			<td class="cell_field cell_right">
				<%=FormatNumber(apGyousyaSyokuzaiList(P_CON_SET_HACCHU_TANKA,xIdx),2,-1,0,-1)%>
			</td>
			<td class="cell_field cell_center">
				<%=apGyousyaSyokuzaiList(P_CON_SET_HACCHU_TANI,xIdx)%>
			</td>
			<td class="cell_field cell_center">
				<%=apGyousyaSyokuzaiList(P_CON_SET_TANKA_TANI,xIdx)%>
			</td>
			<td class="cell_field cell_right">
				<%=FormatNumber(apGyousyaSyokuzaiList(P_CON_SET_HACCHU_NYUUSUU,xIdx) * apGyousyaSyokuzaiList(P_CON_SET_HACCHU_TANKA,xIdx),2,-1,0,-1)%>
			</td>
		</tr>
	<%Next%>
</table>
<input type="hidden" id="hidRadioButtonHyouji" value="<% =Ubound(apGyousyaSyokuzaiList,2) %>" /><!--ラジオボタン表示有無-->

<input type="hidden" id="hidintGyousyaName"       	value="0" />	<!--業者名チェックボックス-->
<input type="hidden" id="hidintGyousyaSyokuzaiCd"   value="0" />	<!--業者食材コードチェックボックス-->
<input type="hidden" id="hidintGyousyaSyokuzaiName" value="0" />	<!--業者食材名チェックボックス-->
<input type="hidden" id="hidintHacchuTanka"       	value="0" />	<!--発注単価チェックボックス-->
<input type="hidden" id="hidintHacchuTani"       	value="0" />	<!--発注単位チェックボックス-->
<input type="hidden" id="hidSelHyoujiKensu"       	value="0" />	<!--表示件数-->
<input type="hidden" id="hidChikuSelect"       		value="" />		<!--選択地区セレクトボックス-->
<input type="hidden" id="hidTenpoSelect"       		value="" />		<!--選択店舗セレクトボックス-->
<input type="hidden" id="hidintDispTani"       		value="1" />	<!--表示単位ラジオボタン-->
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
%>

<%
End Sub
%>
