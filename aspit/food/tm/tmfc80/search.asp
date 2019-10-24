<!-- search.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="common_js.asp"-->
<%
'************************************************************************
'*	ファイル名		: search.asp
'*	機能概要		: 管理区分検索画面の作成
'*	備考			:
'*	更新履歴		: Rev 12.6.4  新規作成 by 高木
'************************************************************************
%>
<form name="frmSearchMaster">
	<div class="common_search_div_title">
		<div class="common_search_divArrow" style="float: left;">&gt;&gt;</div>
		<div style="float: left;">管理区分検索</div>
		<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" id="imgSubClose" alt="閉じる" class="PopupCloser img_right img_button" />
		<div style="clear:both;"></div>
	</div>
	<table width="580px" class="tbl_radius tbl_shadow tbl_border common_search_tbl_margin">
	<tr>
		<td class="sub_cell_header" valign="middle">
			<table width="100%" style="color: white; text-align: center;">
			<tr>
				<td width="20px" class="common_search_cell_title">
					&nbsp;
				</td>
				<td width="97px" class="common_search_cell_title">
					&nbsp;
				</td>
				<td class="common_search_cell_title">
					検　索　条　件
				</td>
				<td width="97px" class="common_search_cell_title">
					<img src="<% = G_CON_IMG_BTN_SUB_RETURN %>" id="imgSearchMasterSearchAgain" alt="戻る" class="img_nodisp img_button"
					 onclick="asjSearchMaster_ShowCondition();" />
				</td>
				<td width="20px" class="common_search_cell_title">
					&nbsp;
				</td>
			</tr>
			</table>
		</td>
	</tr>
	</table>
	<div id="search_Master_div_search_condition_tbl">
	<table width="500px" class="tbl_radius tbl_shadow tbl_border common_search_tbl_margin">
	<colgroup>
		<col width="90px" />
		<col width="490px" />
	</colgroup>
	<tr>
		<td class="sub_cell_header" nowrap>表示件数</td>
		<td class="sub_cell_field" nowrap>
			<select id="selSearchMaster_DispMaxCnt" name="selSearchMaster_DispMaxCnt" style="width:20%;">
			    <option value="5"  <% If apstrSearchDispMaxCnt = "5" Then %> selected  <% End If %>>5</option>
			    <option value="10" <% If apstrSearchDispMaxCnt = "10" Then %> selected <% End If %>>10</option>
			    <option value="15" <% If apstrSearchDispMaxCnt = "15" Then %> selected <% End If %>>15</option>
			    <option value="20" <% If apstrSearchDispMaxCnt = "20" Then %> selected <% End If %>>20</option>
			    <option value="25" <% If apstrSearchDispMaxCnt = "25" Then %> selected <% End If %>>25</option>
			</select>
		</td>
	</tr>
	<input  type="hidden" id="idKigyoSelector" name="idKigyoSelector" value="<%=apstrKigyoCd%>">
	<tr>
		<td class="sub_cell_header" nowrap>管理区分CD</td>
		<td class="sub_cell_field" colspan="3" nowrap>
			<input type="text" id="txtSearchMaster_CodeFrom" name="txtSearchMaster_CodeFrom" class="txtNum4 left" maxlength="2"
				   value="<%=apstrSearchMasterCdFrom%>" />
			～
			<input type="text" id="txtSearchMaster_CodeTo" name="txtSearchMaster_CodeTo" class="txtNum4 txtDisabled" maxlength="2" 
			       value="<%=apstrSearchMasterCdTo%>" disabled />
			
			<input type="radio" name="rdoSearchMaster_CodeType" id="rdoSearchMaster_CodeType_0" value="0" onclick="asjOnChangeCodeType(0)" 
				   <% If apstrSearchCdType = "0" Then %> checked <% End If %>>
			<label for="rdoSearchMaster_CodeType_0">値指定</label>
			<input type="radio" name="rdoSearchMaster_CodeType" id="rdoSearchMaster_CodeType_1" value="1" onclick="asjOnChangeCodeType(1)"
				   <% If apstrSearchCdType = "1" Then %> checked <% End If %>>
			<label for="rdoSearchMaster_CodeType_1">範囲指定</label>
		</td>
	</tr>
	<tr>
		<td class="sub_cell_header" nowrap>管理区分名称</td>
		<td class="sub_cell_field" colspan="3" nowrap>
			<input type="text" id="txtSearchMaster_Name" name="txtSearchMaster_Name" value="<%=apstrSearchMasterNm%>"
			style="width:180px;" maxlength="50" />
			<input type="radio" name="rdoSearchMaster_NameType" id="rdoSearchMaster_NameType_0" value="0"
				   <% If apstrSearchNmType = "0" Then %> checked <% End If %>>
			<label for="rdoSearchMaster_NameType_0">曖昧</label>
			<input type="radio" name="rdoSearchMaster_NameType" id="rdoSearchMaster_NameType_1" value="1"
				   <% If apstrSearchNmType = "1" Then %> checked <% End If %>>
			<label for="rdoSearchMaster_NameType_1">完全一致</label>
			<input type="radio" name="rdoSearchMaster_NameType" id="rdoSearchMaster_NameType_2" value="2"
				   <% If apstrSearchNmType = "2" Then %> checked <% End If %>>
			<label for="rdoSearchMaster_NameType_2">前方一致</label>
			<input type="radio" name="rdoSearchMaster_NameType" id="rdoSearchMaster_NameType_3" value="3"
				   <% If apstrSearchNmType = "3" Then %> checked <% End If %>>
			<label for="rdoSearchMaster_NameType_3">後方一致</label>
		</td>
	</tr>
	</table>
	<%'ボタン%>
	<div id="search_Master_divButtonBlock" style="width: 95%; margin-top:10px;">
	    <img src="<% = G_CON_IMG_BTN_SUB_SEARCH %>" id="imgSubSearch" alt="検索" class="img_right img_button"
		 onclick="asjSearchMaster_Begin(0, 0);" />
	    <img src="<% = G_CON_IMG_BTN_SUB_CLEAR %>" id="imgSubClear" alt="クリア" class="img_right img_button"
		 onclick="asjSearchMaster_Clear();" />
	</div>
	</div>
	<%'明細部%>
	<div id="search_Master_divMeisaiBlock" style="margin-top:10px;">
	</div>
	<div id="search_Master_divWait" style="position:absolute; top: 250px; left: 300px; display:none;">
		<table>
		<tr>
			<td>
				<table class="tbl_radius tbl_border" align="center">
				<tr>
					<td style="padding:10px; background: white;">
						<img src="<%= G_CON_IMG_ICON_AJAX_WAIT%>" style="width:30px;height:30px;" WIDTH="32" HEIGHT="32">
					</td>
				</tr>
				</table>
			</td>
		</tr>
		</table>
	</div>
</form>