<!-- search.asp -->
<%
'************************************************************************
'*	ファイル名　: search.asp
'*  機能概要　　: シフトパターン検索画面
'*  備考　　　　:
'*  更新履歴　　: Rev 12.7.12 新規作成 by 神田
'************************************************************************
%>
<form name="frmSearch">
	<div class="common_search_div_title">
		<div class="common_search_divArrow" style="float: left;">&gt;&gt;</div>
		<div style="float: left;">パターン検索</div>
		<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" id="imgSubClose" alt="閉じる" class="PopupCloser img_right img_button" />
		<div style="clear:both;"></div>
	</div>
	<table width="580px" class="tbl_radius tbl_shadow tbl_border common_search_tbl_margin">
	<tr>
		<td class="sub_cell_header" valign="middle">
			<table width="100%" style="color: white; text-align: center;">
			<tr>
				<td width="20px" class="common_search_cell_title">&nbsp;</td>
				<td width="97px" class="common_search_cell_title">&nbsp;</td>
				<td class="common_search_cell_title">検　索　条　件</td>
				<td width="97px" class="common_search_cell_title">
					<img src="<% = G_CON_IMG_BTN_SUB_RETURN %>" id="imgSubSearchBack" alt="戻る" class="img_nodisp img_button" />
				</td>
				<td width="20px" class="common_search_cell_title">&nbsp;</td>
			</tr>
			</table>
		</td>
	</tr>
	</table>
	<div id="divSearchJouken">
	<table width="500px" class="tbl_radius tbl_shadow tbl_border common_search_tbl_margin">
	<colgroup>
		<col width="90px" />
		<col width="490px" />
	</colgroup>
	<tr>
		<td class="sub_cell_header" nowrap>表示件数</td>
		<td class="sub_cell_field" nowrap>
			<select id="idSearch_DispMaxCnt" name="selSearch_DispMaxCnt" class="selNum4">
			    <option value="5"  <% If apstrSearchDispMaxCnt = "5" Then %> selected  <% End If %>>5</option>
			    <option value="10" <% If apstrSearchDispMaxCnt = "10" Then %> selected <% End If %>>10</option>
			    <option value="15" <% If apstrSearchDispMaxCnt = "15" Then %> selected <% End If %>>15</option>
			    <option value="20" <% If apstrSearchDispMaxCnt = "20" Then %> selected <% End If %>>20</option>
			    <option value="25" <% If apstrSearchDispMaxCnt = "25" Then %> selected <% End If %>>25</option>
			</select>
		</td>
	</tr>
	<tr>
		<td class="sub_cell_header" nowrap>パターンCD</td>
		<td class="sub_cell_field" colspan="3" nowrap>
			<input type="text" id="idSearch_CodeFrom" name="txtSearch_CodeFrom" class="txtNum6 left" maxlength="2"
				   value="<%=apstrSearchCdFrom%>" />
			～
			<input type="text" id="idSearch_CodeTo" name="txtSearch_CodeTo" class="txtNum6 txtDisabled" maxlength="2" 
			       value="<%=apstrSearchCdTo%>" disabled />
			
			<input type="radio" id="idSearch_CodeType_0" name="rdoSearch_CodeType" value="0" onclick="asOnChangeCodeType()" 
				   <% If apstrSearchCdType = "0" Then %> checked <% End If %>>
				<label for="idSearch_CodeType_0">値指定</label>
			<input type="radio" id="idSearch_CodeType_1" name="rdoSearch_CodeType" value="1" onclick="asOnChangeCodeType()"
				   <% If apstrSearchCdType = "1" Then %> checked <% End If %>>
				<label for="idSearch_CodeType_1">範囲指定</label>
		</td>
	</tr>
	<tr>
		<td class="sub_cell_header" nowrap>パターン名称</td>
		<td class="sub_cell_field" colspan="3" nowrap>
			<input type="text" id="idSearch_Name" name="txtSearch_Name" value="<%=apstrSearchPatternNm%>"
			style="width:180px;" maxlength="30" />
			<input type="radio" id="rdoSearch_NameType_0" name="rdoSearch_NameType" value="0"
				   <% If apstrSearchNmType = "0" Then %> checked <% End If %>>
				<label for="rdoSearch_NameType_0">曖昧</label>
			<input type="radio" id="rdoSearch_NameType_1" name="rdoSearch_NameType" value="1"
				   <% If apstrSearchNmType = "1" Then %> checked <% End If %>>
				<label for="rdoSearch_NameType_1">完全一致</label>
			<input type="radio" id="rdoSearch_NameType_2" name="rdoSearch_NameType" value="2"
				   <% If apstrSearchNmType = "2" Then %> checked <% End If %>>
				<label for="rdoSearch_NameType_2">前方一致</label>
			<input type="radio" id="rdoSearch_NameType_3" name="rdoSearch_NameType" value="3"
				   <% If apstrSearchNmType = "3" Then %> checked <% End If %>>
				<label for="rdoSearch_NameType_3">後方一致</label>
		</td>
	</tr>
	<tr>
		<td class="sub_cell_header" nowrap>パターン時刻</td>
		<td class="sub_cell_field" colspan="3" nowrap>
			<select id="idSearch_Hour" name="selSearch_Hour" class="selNum4">
			<%Call asMakeDropBox_Time(0,apstrSearchTime,True)%>
			</select>&nbsp;：
			<select id="idSearch_Min" name="selSearch_Min" class="selNum4">
			<%Call asMakeDropBox_Time(1,apstrSearchTime,True)%>
			</select>
		</td>
	</tr>
	</table>
	<%'ボタン%>
	<div style="width: 95%; margin-top:10px;">
	    <img src="<% = G_CON_IMG_BTN_SUB_SEARCH %>" id="imgSubSearch" alt="検索" class="img_right img_button" />
	    <img src="<% = G_CON_IMG_BTN_SUB_CLEAR %>" id="imgSubClear" alt="クリア" class="img_right img_button" />
	</div>
	</div>
	<%'明細部%>
	<div id="divSearchMeisai" style="margin-top:10px;">
	</div>
	<%'Wait画像%>
	<div id="search_divWait" style="position:absolute; top: 250px; left: 300px; display:none;">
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