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
'*	機能概要		: 管理区分マスタ画面表示
'*	備考			:
'*	更新履歴		: Rev 12.6.4  新規作成 by 高木
'************************************************************************
%>

<form action="default.asp" method="post" name="frmMain" id="frmMain" onsubmit="return false">
    <div id="divButtonBlock" style="width: 500px; margin-bottom:7px;">
		<span style="color: red; font-weight: bold; float: left;"><% = apstrMessage %></span>
		<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" id="imgReset" alt="入力リセット" class="img_right img_button" />
	</div>
	<table id="tblMain" width="500px" class="tbl_radius tbl_shadow tbl_border tbl_Tab">
	<colgroup>
		<col width="25%" />
		<col />
	</colgroup>
	<tr>
		<td class="cell_header cell_center" nowrap>管理区分CD</td>
		<td class="cell_field clearfix" nowrap>
		<%	If apstrPhase = P_CON_PHASE_SELECT Then	%>
				<label name="lblMasterCd" id="lblMasterCd"><% = apDataTbl(P_CON_COL_MASTERCD, 0) %></label></td>
		<%	Else %>
				<input type="text" id="selMasterCd" name="selMasterCd" class="txtNum6 left" maxlength="2" value="<% = apDataTbl(P_CON_COL_MASTERCD, 0) %>"
				 onblur="frmMain.hidMasterCd.value = this.value;$('#lblMasterCd').html(this.value);" /><!--$('#lblBusyoCd_Ouen').html(this.value);" /-->
				<img src="<% = G_CON_IMG_ICON_REQUIRED %>" class="img_button right" />
		<%	End If %>
			<input type="hidden" id="hidMasterCd" name="hidMasterCd" value="<% = apDataTbl(P_CON_COL_MASTERCD, 0) %>">
		</td>
	</tr>
	<tr>
		<td class="cell_header cell_center" nowrap>管理区分名称</td>
		<td class="cell_field clearfix" nowrap>
			<input type="text" id="selMasterNm" name="selMasterNm" class="left" style="width:90%" maxlength="50"
			 value="<% = apDataTbl(P_CON_COL_MASTERNAME, 0) %>">
			<img src="<% = G_CON_IMG_ICON_REQUIRED %>" class="img_button right" />
		</td>
	</tr>
	</table>
	
	<input type="hidden" id="hidStartMode" name="hidStartMode" value="<% = Request("hidStartMode") %>" />
	<input type="hidden" id="hidPhase" name="hidPhase" />
	
<%  '検索条件保持用hidden %>
	<input type="hidden" name="hidSearchDispMaxCnt"		value="<%=apstrSearchDispMaxCnt%>" />
	<input type="hidden" name="hidSearchSelKigyoCd"		value="<%=apstrSearchSelKigyoCd%>" />
	<input type="hidden" name="hidSearchMasterCd"		value="<% = Request("lblMasterCd") %>" />
	<input type="hidden" name="hidSearchMasterCdFrom"	value="<%=apstrSearchMasterCdFrom%>" />
	<input type="hidden" name="hidSearchMasterCdTo"		value="<%=apstrSearchMasterCdTo%>" />
	<input type="hidden" name="hidSearchCdType"			value="<%=apstrSearchCdType%>" />
	<input type="hidden" name="hidSearchMasterNm"		value="<%=apstrSearchMasterNm%>" />
	<input type="hidden" name="hidSearchNmType"			value="<%=apstrSearchNmType%>" />
	<input type="hidden" name="hidSearchHoukou"   id="hidSearchHoukou"	 value="<%=apstrSearchHoukou%>" />
	<input type="hidden" name="hidSearchRecNo"    id="hidSearchRecNo"	 value="<%=apstrSearchRecNo%>" />
	<input type="hidden" name="hidSearchExecFlg"  id="hidSearchExecFlg"  value="<%=apstrSearchExecFlg%>" />
	<input type="hidden" name="hidSearchClickFlg" id="hidSearchClickFlg" value="<%=Request("hidSearchClickFlg")%>" />
</form>
