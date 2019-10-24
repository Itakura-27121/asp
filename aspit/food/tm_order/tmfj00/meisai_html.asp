<!-- meisai_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.8.29 新規作成 by安田
'************************************************************************
	Dim xIdx
	Dim xMaxCount			'データ表示件数
	
	Dim apintYear
	Dim apintMonth
	Dim apintDate
	
	Dim aplngIdx
	
	apintYear = cint(left(apstrEndDay,4))
	apintMonth = cint(mid(apstrEndDay,6,2))
	apintDate = cint(right(apstrEndDay,2))	
		
	xMaxCount = apintPattern_MaxCount
%>

<%
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
<div id="divKensaku" class="divKensakuFrame" style="height:auto; width:800px">
<form name="frmKensaku" id="idFrmKensaku">
<table width="100%">
<tr><td>
	<table width="100%"  class="tbl_radius tbl_shadow tbl_border">
	<colgroup>
		<col width="150px">
		<col width="250px">
		<col width="150px">
		<col width="250px">
	</colgroup>
	<tr>
		<td class="common_search_cell_header">
			表示件数
		</td>
		<td class="cell_left cell_field"  colspan="3">
			<select id="sel_MaxCount" name="sel_MaxCount" class="selNum3">
			<% For xIdx = 0 To UBound(aparrMaxCount) %>
				<option value="<% = aparrMaxCount(xIdx) %>" <% = cfCompareToSelected(xMaxCount, aparrMaxCount(xIdx)) %>><% = aparrMaxCount(xIdx) %></option>
			<% Next %>
			</select>
			件
		</td>
	</tr>
	<tr>
		<td class="common_search_cell_header">
			科目
		</td>
		<td class="cell_field" style="padding: 3px;"  colspan="3">
			<select id="idKamokuSelector" name="selKamoku" style="width:250px;">
			</select>
			<input type="hidden" id="idKamokuSelector_InitValue"     value="<% = 0 %>">
			<input type="hidden" id="idKamokuSelector_FlagNoSelect"  value="1">
			<input type="hidden" id="idKamokuSelector_SummaryKubun"  value="<% = G_CON_KAMOKU_SELECT_SUMMARY_KUBUN_NOT_SUM %>">
			<input type="hidden" id="idKamokuSelector_CostKubun"  value="<% = G_CON_KAMOKU_SELECT_COST_KUBUN_ALL %>">
			<input type="hidden" id="idKamokuSelector_DisplayGyomuKubun"  value="<% = G_CON_KAMOKU_SELECT_DISPLAY_GYOMU_KUBUN_ALL_GYOMU %>">
		</td>
	</tr>
	<tr>
		<td class="common_search_cell_header">
			大分類
		</td>
		<td class="cell_field" style="padding: 3px;">
			<select id="idDaiBunruiSelector" name="selDaiBunruiList" class="sel_100per" size="5" multiple>
			</select>

		</td>			
		<td class="common_search_cell_header">
			中分類
		</td>
		<td class="cell_field" style="padding: 3px;">
			<select id="idChuBunruiSelector" name="idChuBunruiList" class="sel_100per" size="5" multiple>
			</select>
		</td>
	</tr>
	<tr>
		<td class="common_search_cell_header">
			更新日
		</td>
		<td class="cell_field" colspan="3">
			<!-- 年 -->
			<% '管理者の場合はテキストボックス%>
			<% if Trim(CStr(Session("ComType"))) = 1 then %>
				<input type="text" id="idFromYear" name="selFromYear" class="txtNum4" value="" maxlength="4" onchange="afGetYoubi();" style="vertical-align: middle;">
			<%else%>
				<select size="1" id="idFromYear" name="selFromYear" class="selNum5" onchange="afGetYoubi();">
				<option value="" selected></option>
				<%
				for aplngIdx = apintYear - 2 to  apintYear%>
						<option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
				next%>
				</select>
			<%end if%>	年
				
			<!--月-->
			<select size="1" id="idFromMonth" name="selFromMonth" class="selNum3" onchange="afGetYoubi();">
				<option value="0" selected></option>
				<%
				for aplngIdx = 1 to 12%>
					<option value="<%=right("00" & aplngIdx,2)%>"><%=aplngIdx%></option><%
				next 				
				%>
			</select>	月
				
			<!--日-->
			<select size="1" id="idFromDay" name="selFromDay" class="selNum3" onchange="afGetYoubi();">
				<option value="0" selected></option>
				<%
				for aplngIdx = 1 to 31%>
					<option value="<%=right("00" & aplngIdx,2)%>"><%=aplngIdx%></option><%
				next 
			%>
			</select>	日
			
			<!--曜日-->
			<font id="idFromYoubi"></font>&nbsp;
			
			<!-- カレンダー -->
			<% 
			if Trim(CStr(Session("ComType"))) = 1 then %>
				<img id="idCalenderFrom1" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します" 
				onclick="csSetCalender('idFromYear', 'idFromMonth', 'idFromDay', '更新日', '', afGetYoubi, '1900', '2999', 200, 100);">
			<%else%>	
				<img id="idCalenderFrom1" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します" 
				onclick="csSetCalender('idFromYear', 'idFromMonth', 'idFromDay', '更新日', '', afGetYoubi, '<%= apintYear - 2%>', '<%= apintYear%>', 200, 100);">
			<%end if%>	
			<img id="idCalenderFrom2" src="<%=G_CON_IMG_CALENDER_DIS%>" class="imgCalender" style="display:none">

				以降に変更があった食材を検索
				
				<INPUT type="button" value="指定なし" name=btnSearchblank style="HEIGHT: 22px; WIDTH: 90px"  style="vertical-align: middle;"
				onclick="document.frmKensaku.selFromYear.value='';
						 document.frmKensaku.selFromMonth.value='0';
						 document.frmKensaku.selFromDay.value='0';
						 afGetYoubi();">																
		</td>
	</tr>
	<tr>
		<td class="common_search_cell_header">
			企業食材コード
		</td>
		<td class="cell_field" colspan="3">
			<span style="width:150px;">
				<textarea name="txtSyokuzaiCode" id="txtSyokuzaiCode" rows="3" style="display:none;width:140px; ime-mode:disabled;"></textarea>
				<input type="text" name="txtSyokuzaiCode_From" id="txtSyokuzaiCode_From" value="" maxlength="13" style="width:140px; ime-mode:disabled;">
			</span>
			<span style="vertical-align: top;">
				&nbsp;～&nbsp;
				<input type="text" name="txtSyokuzaiCode_To" id="txtSyokuzaiCode_To" value="" maxlength="13" style="width:140px; ime-mode:disabled;">
			</span>
			<input type="radio" value="0" name="rdoShokuzai" id="rdoShokuzai_0" checked>
			<label for="rdoShokuzai_0">値指定</label>
			<input type="radio" value="1" name="rdoShokuzai" id="rdoShokuzai_1">
			<label for="rdoShokuzai_1">複数指定</label>
			<input type="radio" value="2" name="rdoShokuzai" id="rdoShokuzai_2">
			<label for="rdoShokuzai_2">前方一致</label>			
			<input type="radio" value="3" name="rdoShokuzai" id="rdoShokuzai_3">
			<label for="rdoShokuzai_3">範囲指定</label>			
		</td>
	</tr>
	<tr>
		<td class="common_search_cell_header">
			企業食材名称
		</td>
		<td class="cell_field" colspan="3">
			＊&nbsp;<input type="text" id="txtSyokuzaiNm" name="txtSyokuzaiNm" value="" maxlength="50" style="width:450px;" />&nbsp;＊
		</td>
	</tr>
	<tr>
		<td class="common_search_cell_header">
			半製品区分
		</td>
		<td class="cell_field" colspan="3">
			<input type="radio" value="2" name="rdoHanseihin" id="rdoHanseihin_2" checked>
			<label for="rdoHanseihin_2">全て</label>
			<input type="radio" value="0" name="rdoHanseihin" id="rdoHanseihin_0">
			<label for="rdoHanseihin_0">食材</label>
			<input type="radio" value="1" name="rdoHanseihin" id="rdoHanseihin_1">
			<label for="rdoHanseihin_1">半製品</label>			
		</td>
	</tr>
	<tr>
		<td class="common_search_cell_header">
			ロス管理対象
		</td>
		<td class="cell_field" colspan="3">
			<input type="radio" value="3" name="rdoRosuKanri" id="rdoRosuKanri_3" checked>
			<label for="rdoRosuKanri_3">全て</label>
			<input type="radio" value="1" name="rdoRosuKanri" id="rdoRosuKanri_1">
			<label for="rdoRosuKanri_1">対象(棚ロス・廃棄ロス)</label>
			<input type="radio" value="2" name="rdoRosuKanri" id="rdoRosuKanri_2">
			<label for="rdoRosuKanri_2">対象(廃棄ロスのみ)</label>			
			<input type="radio" value="0" name="rdoRosuKanri" id="rdoRosuKanri_0">
			<label for="rdoRosuKanri_0">対象外</label>
		</td>
	</tr>
	<tr>
		<td class="cell_header_search ShiiresakiSearchAreaOpener" style="height:90px">
			仕入先
			<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
			<input type="hidden" class="Id_SelectBox" value="idShiiresakiSelector" />
			<input type="hidden" class="LayerTop"  value="" />
			<input type="hidden" class="LayerLeft" value="350" />
		</td>
		<td class="cell_field" style="padding: 3px;" colspan="3">
			<select id="idShiiresakiSelector" name="selShiiresaki" style="width:250px;height:95%" size="5" multiple>
			</select>
			<input type="hidden" id="idShiiresakiSelector_InitValue"     value="<% = 0 %>">
			<input type="hidden" id="idShiiresakiSelector_FlagNoSelect"  value="1">
		</td>
	</tr>
	</table>
</td>
</tr>
<tr>
<td>
<br />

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
	<input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%= xstrKitenDay %>">
	<input type="hidden" id="idSelect_Common_FormId"            value="divKensaku" />
	<input type="hidden" id="idSelect_Common_Func_AjaxWaitShow" value="afAjaxWaitShow" />
	<input type="hidden" id="idSelect_Common_Func_AjaxWaitHide" value="afAjaxWaitHide" />
	<input type="hidden" id="idSelect_Common_Func_EscapeSJIS"   value="afAjaxSearch_EscapeSJIS" />
	
	<!-- hidden -->
		<input type="hidden" name="hidSyokuzaiCodeTmp"  id="hidSyokuzaiCodeTmp">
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
<%'【tmfj00】▼明細表示部DIV▼<br>%>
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
%>

<%
End Sub
%>
