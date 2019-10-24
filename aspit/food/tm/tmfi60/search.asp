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
'*	機能概要		: 納品先検索画面の作成
'*	備考			:
'*	更新履歴		: Rev 13.1.29 新規作成 by 福岡
'************************************************************************

	'* 店舗選択Include *
	Call csIncludeTenpoSelectHeader()
	'* 部門選択Include *
	Call csIncludeBumonSelectHeader()
%>
<form name="frmSearchMaster">
	<div class="common_search_div_title">
		<div class="common_search_divArrow" style="float: left;">&gt;&gt;</div>
		<div style="float: left;">納品先検索</div>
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
			<select id="selSearchMaster_DispMaxCnt" name="selSearchMaster_DispMaxCnt" style="width:10%;">
			    <option value="5"  <% If apstrSearchDispMaxCnt = "5" Then %> selected  <% End If %>>5</option>
			    <option value="10" <% If apstrSearchDispMaxCnt = "10" Then %> selected <% End If %>>10</option>
			    <option value="15" <% If apstrSearchDispMaxCnt = "15" Then %> selected <% End If %>>15</option>
			    <option value="20" <% If apstrSearchDispMaxCnt = "20" Then %> selected <% End If %>>20</option>
			    <option value="25" <% If apstrSearchDispMaxCnt = "25" Then %> selected <% End If %>>25</option>
			</select>
			<input type="radio" name="rdoSearchMaster_DispType" id="rdoSearchMaster_DispType_0" value="0"
				   <% If apstrSearchDispType = "0" Then %> checked <% End If %>>
			<label for="rdoSearchMaster_DispType_0">店舗＋部門順</label>
			<input type="radio" name="rdoSearchMaster_DispType" id="rdoSearchMaster_DispType_1" value="1"
				   <% If apstrSearchDispType = "1" Then %> checked <% End If %>>
			<label for="rdoSearchMaster_DispType_1">店舗＋納品先順</label>
			<input type="radio" name="rdoSearchMaster_DispType" id="rdoSearchMaster_DispType_2" value="2"
				   <% If apstrSearchDispType = "2" Then %> checked <% End If %>>
			<label for="rdoSearchMaster_DispType_2">納品先マスタ</label>
		</td>
	</tr>
	<input  type="hidden" id="idKigyoSelector" name="idKigyoSelector" value="<%=apstrKigyoCd%>">
	<tr>
		<td class="sub_cell_header" nowrap>納品先CD</td>
		<td class="sub_cell_field" colspan="3" nowrap>
			<input type="text" id="txtSearchMaster_CodeFrom" name="txtSearchMaster_CodeFrom" class="txtAlphabet left" maxlength="10"
				   value="<%=apstrSearchMasterCdFrom%>" style="width:100px;" />
			～
			<input type="text" id="txtSearchMaster_CodeTo" name="txtSearchMaster_CodeTo" class="txtAlphabet txtDisabled" maxlength="10" 
			       value="<%=apstrSearchMasterCdTo%>" style="width:100px;" disabled />
			
			<input type="radio" name="rdoSearchMaster_CodeType" id="rdoSearchMaster_CodeType_0" value="0" onclick="asjOnChangeCodeType(0)" 
				   <% If apstrSearchCdType = "0" Then %> checked <% End If %>>
			<label for="rdoSearchMaster_CodeType_0">値指定</label>
			<input type="radio" name="rdoSearchMaster_CodeType" id="rdoSearchMaster_CodeType_1" value="1" onclick="asjOnChangeCodeType(1)"
				   <% If apstrSearchCdType = "1" Then %> checked <% End If %>>
			<label for="rdoSearchMaster_CodeType_1">範囲指定</label>
		</td>
	</tr>
	<tr>
		<td class="sub_cell_header" nowrap>納品先名称</td>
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
	<tr>
		<td class="sub_cell_header" nowrap>ｾﾝﾀｰﾌｨｰ</td>
		<td class="sub_cell_field" colspan="3" nowrap>
			<input type="radio" name="rdoSearchMaster_CenterFee" id="rdoSearchMaster_CenterFee_9" value="9"
				   <% If apstrSearchCenterFee = "9" Then %> checked <% End If %>>
			<label for="rdoSearchMaster_CenterFee_9">全て</label>
			<input type="radio" name="rdoSearchMaster_CenterFee" id="rdoSearchMaster_CenterFee_1" value="1"
				   <% If apstrSearchCenterFee = "1" Then %> checked <% End If %>>
			<label for="rdoSearchMaster_CenterFee_1">対象</label>
			<input type="radio" name="rdoSearchMaster_CenterFee" id="rdoSearchMaster_CenterFee_0" value="0"
				   <% If apstrSearchCenterFee = "0" Then %> checked <% End If %>>
			<label for="rdoSearchMaster_CenterFee_0">対象外</label>
		</td>
	</tr>	
	<tr>
		<td class="cell_header" id ="idSelTenpoHeader" nowrap>店舗名</td>
		<td class="cell_field cell_select_field" id ="idSelTenpoField" nowrap>
			<select id="idTenpoSelector" name="selTenpo" class="left" style="width:100%" size="5"></select>
		</td>
	</tr>
	<tr>
		<td class="cell_header" id ="idSelBumonHeader" nowrap>部門名</td>
		<td class="cell_field cell_select_field" id ="idSelBumonField" nowrap>
			<select id="idBumonSelector" name="selBumon" class="left" style="width:100%" size="5"></select>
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
<%'ｾﾚｸﾄﾎﾞｯｸｽ用hidden項目 %>
	<input type="hidden" id="idSelect_Tenpo_InitValue"    name="Select_Tenpo_InitValue"    value="<%=apstrSearchTenpoCd%>">
	<input type="hidden" id="idSelect_Tenpo_FlagNoSelect" name="Select_Tenpo_FlagNoSelect" value="1">
	<input type="hidden" id="idSelect_Bumon_InitValue"    name="Select_Bumon_InitValue"    value="<%=apstrSearchBumonCd%>">
	<input type="hidden" id="idSelect_Bumon_FlagNoSelect" name="Select_Bumon_FlagNoSelect" value="1">

	<input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="0">
	<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= apstrKigyoCd%>">
	<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= apstrUserId%>">
	<input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="9">
	<input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%= apstrKitenbi%>">
	<input type="hidden" id="idSelect_Common_FormId"       name="Select_Common_FormId"       value="frmSearchMaster">	
</form>