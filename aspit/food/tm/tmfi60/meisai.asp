<!-- meisai.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE
'************************************************************************
%>
<%
'************************************************************************
'*	ファイル名		: meisai.asp
'*	機能概要		: 納品先マスタ画面表示
'*	備考			:
'*	更新履歴		: Rev 13.1.29 新規作成 by 福岡
'*	　　　　		: Rev 13.6.22 ｾﾝﾀｰﾌｨｰ対応 by 酒匂
'************************************************************************
Dim xDisabled	'検索後の納品先非活性制御(disabled or "")

	If apstrSearchResult = "1" Then
		xDisabled = "disabled"
	Else
		xDisabled = ""
	End If
%>
<form action="default.asp" method="post" name="frmMain" id="frmMain" onsubmit="return false">
<%	If Request("hidMasterCdFirst") = "" Then	%>
    <div id="divButtonBlock" style="width: 850px; margin-bottom:7px;">
		<span style="color: red; font-weight: bold; float: left;"><div id ="idMessage"><% = apstrMessage %></div></span>
		<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" id="imgReset" alt="入力リセット" class="img_right img_button" />
	</div>
<%	End If	%>
	<table id="tblMain" width="850px" class="tbl_radius tbl_shadow tbl_border tbl_Tab">
	<colgroup>
		<col width="10%" />
		<col />
	</colgroup>
<%
	If apstrSearchDispType = P_CON_DISP_T_BUMON Or apstrSearchDispType = P_CON_DISP_T_NOHIN Then
%>
	<tr>
		<td class="cell_header cell_center" nowrap>店舗名</td>
		<td class="cell_field clearfix" nowrap>
			<label name="lblTenpoNm" id="lblTenpoNm"><% = apDataTbl(P_CON_COL_TENPONM, 0) %></label>
			<input type="hidden" id="hidTenpoCd" name="hidTenpoCd" value="<% = apDataTbl(P_CON_COL_TENPOCD, 0) %>">
			<input type="hidden" id="hidTenpoNm" name="hidTenpoNm" value="<% = apDataTbl(P_CON_COL_TENPONM, 0) %>">
		</td>
	</tr>
	<tr>
		<td class="cell_header cell_center" nowrap>部門名</td>
		<td class="cell_field clearfix" nowrap>
			<label name="lblBumonNm" id="lblBumonNm"><% = apDataTbl(P_CON_COL_BUMONNM, 0) %></label>
			<input type="hidden" id="hidBumonCd" name="hidBumonCd" value="<% = apDataTbl(P_CON_COL_BUMONCD, 0) %>">
			<input type="hidden" id="hidBumonNm" name="hidBumonNm" value="<% = apDataTbl(P_CON_COL_BUMONNM, 0) %>">
		</td>
	</tr>
<%
	End If
%>
	<tr>
		<td class="cell_header cell_center" nowrap>納品先CD</td>
		<td class="cell_field clearfix" nowrap>
		<%	If Request("hidMasterCdFirst") <> "" Or apstrSearchDispType = P_CON_DISP_M_NOHIN Then	%>
				<label name="lblMasterCd" id="lblMasterCd"><% = apDataTbl(P_CON_COL_MASTERCD, 0) %></label></td>
		<%	Else %>
				<input type="text" id="selMasterCd" name="selMasterCd" class="txtAlphabet left" style="width:15%" maxlength="10" value="<% = apDataTbl(P_CON_COL_MASTERCD, 0) %>"
				 onblur="frmMain.hidMasterCd.value = this.value;$('#lblMasterCd').html(this.value);" <%=xDisabled%> />
				<img src="<% = G_CON_IMG_BTN_SUB_SEARCH %>" id="imgSearch" alt="検索" class="img_left img_button" />
				<img src="<% = G_CON_IMG_ICON_REQUIRED %>" class="img_button right" />
				<input type="hidden" id="hidSearchResult" name="hidSearchResult" value="<% = apstrSearchResult %>">
		<%	End If %>
			<input type="hidden" id="hidMasterCd" name="hidMasterCd" value="<% = apDataTbl(P_CON_COL_MASTERCD, 0) %>">
		</td>
	</tr>
	<tr>
		<td class="cell_header cell_center" nowrap>納品先名称</td>
		<td class="cell_field clearfix" nowrap>
		<%	If Request("hidMasterCdFirst") <> "" And apstrSearchDispType <> P_CON_DISP_M_NOHIN Then	%>
				<label name="lblMasterNm" id="lblMasterNm"><% = apDataTbl(P_CON_COL_MASTERNAME, 0) %></label></td>
		<%	Else %>
				<input type="text" id="selMasterNm" name="selMasterNm" class="left" style="width:48%" maxlength="50"
				 value="<% = apDataTbl(P_CON_COL_MASTERNAME, 0) %>" <%=xDisabled%>>
				<img src="<% = G_CON_IMG_ICON_REQUIRED %>" class="img_button right" />
		<%	End If %>
		</td>
	</tr>
	<tr>
		<td class="cell_header cell_center" nowrap>納品先住所</td>
		<td class="cell_field clearfix" nowrap>
		<%	If Request("hidMasterCdFirst") <> "" And apstrSearchDispType <> P_CON_DISP_M_NOHIN Then	%>
				<label name="lblAddressNm" id="lblAddressNm"><% = apDataTbl(P_CON_COL_ADDRESS, 0) %></label></td>
		<%	Else %>
				<input type="text" id="selAddressNm" name="selAddressNm" class="left" style="width:95%" maxlength="100"
				 value="<% = apDataTbl(P_CON_COL_ADDRESS, 0) %>" <%=xDisabled%>>
				<img src="<% = G_CON_IMG_ICON_REQUIRED %>" class="img_button right" />
		<%	End If %>
		</td>
	</tr>
	<tr>
		<td class="cell_header cell_center" nowrap>ｾﾝﾀｰﾌｨｰ</td>
		<td class="cell_field clearfix" nowrap>
		<%	If Request("hidMasterCdFirst") <> "" And apstrSearchDispType <> P_CON_DISP_M_NOHIN Then	%>
				<% If apDataTbl(P_CON_COL_CENTERFEE, 0) = "1" Then %> 
				<label name="lblCenterFee" id="lblCenterFee">対象</label>
				<% Else %>
				<label name="lblCenterFee" id="lblCenterFee">対象外</label>
				<% End If %>
		</td>
		<%	Else %>
				<input type="radio" name="rdoCenterFee" id="rdoCenterFee_1" value="1" <%=xDisabled%>
					<% If apDataTbl(P_CON_COL_CENTERFEE, 0) = "1" Then %> checked <% End If %> OnClick="hidCenterFee.value=this.value;">
				<label for="rdoCenterFee_1">対象</label>
				<input type="radio" name="rdoCenterFee" id="rdoCenterFee_0" value="0" <%=xDisabled%> 
					<% If apDataTbl(P_CON_COL_CENTERFEE, 0) <>"1" Then %> checked <% End If %> OnClick="hidCenterFee.value=this.value;">
				<label for="rdoCenterFee_0">対象外</label>				
				<input type="hidden" name="hidCenterFee" value="<% If apDataTbl(P_CON_COL_CENTERFEE, 0) = "1" Then %>1<% Else%>0<% End If %>">
		<%	End If %>
		</td>
	</tr>
	</table>
	
	<input type="hidden" id="hidStartMode" name="hidStartMode" value="<% = Request("hidStartMode") %>" />
	<input type="hidden" id="hidPhase" name="hidPhase" />
	<input type="hidden" id="hidMasterCdFirst" name="hidMasterCdFirst" value="<% = Request("hidMasterCdFirst") %>" />
	
<%  '検索条件保持用hidden %>
	<input type="hidden" name="hidSearchDispMaxCnt"		value="<%=apstrSearchDispMaxCnt%>" />
	<input type="hidden" name="hidSearchDispType"		value="<%=apstrSearchDispType%>" />
	<input type="hidden" name="hidSearchSelKigyoCd"		value="<%=apstrSearchSelKigyoCd%>" />
	<input type="hidden" name="hidSearchMasterCd"		value="<% = Request("lblMasterCd") %>" />
	<input type="hidden" name="hidSearchMasterCdFrom"	value="<%=apstrSearchMasterCdFrom%>" />
	<input type="hidden" name="hidSearchMasterCdTo"		value="<%=apstrSearchMasterCdTo%>" />
	<input type="hidden" name="hidSearchCdType"			value="<%=apstrSearchCdType%>" />
	<input type="hidden" name="hidSearchMasterNm"		value="<%=apstrSearchMasterNm%>" />
	<input type="hidden" name="hidSearchNmType"			value="<%=apstrSearchNmType%>" />
	<input type="hidden" name="hidSearchCenterFee"		value="<%=apstrSearchCenterFee%>" />
	<input type="hidden" name="hidSearchHoukou"   id="hidSearchHoukou"	 value="<%=apstrSearchHoukou%>" />
	<input type="hidden" name="hidSearchRecNo"    id="hidSearchRecNo"	 value="<%=apstrSearchRecNo%>" />
	<input type="hidden" name="hidSearchExecFlg"  id="hidSearchExecFlg"  value="<%=apstrSearchExecFlg%>" />
	<input type="hidden" name="hidSearchClickFlg" id="hidSearchClickFlg" value="<%=Request("hidSearchClickFlg")%>" />

	<%  '店舗・部門用hidden %>
	<input type="hidden" name="hidSearchTenpoCd" value="<%=apstrSearchTenpoCd%>" />
	<input type="hidden" name="hidSearchBumonCd" value="<%=apstrSearchBumonCd%>" />
</form>
