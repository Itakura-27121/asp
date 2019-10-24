<!-- meisai_html.asp -->
<%
Response.Charset = "Shift_JIS"

Sub asCreateHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 
'*  備考        : 
'*  更新履歴    : Rev 13.10.8 新規作成 by 安田
'*				: Rev 15.3.30 WTG_廃棄一覧_ﾒﾆｭｰﾘｽﾄのデータ作成(一覧⇒入力への遷移に使用するﾒﾆｭｰ内の食材CD）を追加 by 藤本
'************************************************************************

	Dim xMaxCount			'データ表示件数
	Dim apintYearF			'廃棄日From(年)
	Dim apintMonthF			'廃棄日From(月)
	Dim apintDateF			'廃棄日From(日)
	Dim apintYearT			'廃棄日To(年)
	Dim apintMonthT			'廃棄日To(月)
	Dim apintDateT			'廃棄日To(日)
	Dim apIdx
	Dim haikiday
	
	'廃棄日From
	apintYearF 	 = CLng(left(apstrKitenDay,4))
	apintMonthF  = CLng(mid(apstrKitenDay,6,2))
	apintDateF 	 = CLng(mid(apstrKitenDay,9,2))
	
	'廃棄日To
	apintYearT = CLng(left(cfSetDatetime,4))
	apintMonthT = CLng(mid(cfSetDatetime,6,2))
	apintDateT = CLng(mid(cfSetDatetime,9,2))
	
	xMaxCount = apintMaxCount

%>

<%
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
<div id="divKensaku" class="divKensakuFrame" style="height:auto; width:850px">
<form name="frmKensaku" id="idFrmKensaku">
<table width = "100%">
	<tr><td>
	<table width="100%" class="tbl_radius tbl_shadow tbl_border">
	<tr>
		<td class="cell_header" rowspan="3" width="120px">
			廃棄日
		</td>
		<td class="cell_field" colspan="3" width="720px">
			<input type="radio" value="0" name="rdoHaikibiShitei" id="rdoHaikibiShitei_0" >
			<label for="rdoHaikibiShitei_0">単日指定</label>
			<input type="radio" value="1" name="rdoHaikibiShitei" id="rdoHaikibiShitei_1">
			<label for="rdoHaikibiShitei_1">範囲指定</label>
		</td>
	</tr>
	<tr>
		<td class="cell_field" colspan="3" width="720px">
			<!-- 年 -->
			<% '管理者の場合はテキストボックス%>
			<% if Trim(CStr(Session("ComType"))) = 1 then %>
				<input type="text" id="idFromYear" name="selFromYear" class="txtNum4" value="<%=apintYearF%>" maxlength="4" onchange="afGetYoubi_F();" style="vertical-align: middle;">
			<%else%>
				<select size="1" id="idFromYear" name="selFromYear" class="selNum5" onchange="afGetYoubi_F();">
				<%
				for apIdx = apintYearF - 1 to  apintYearF
					if apIdx = apintYearF then%>
						<option value="<%= apIdx%>" selected><%=apIdx%></option>
					<%else%>
						<option value="<%=apIdx%>"><%=apIdx%></option><%
					end if
				next%>
				</select>
			<%end if%>	年
				
			<!--月-->
			<select size="1" id="idFromMonth" name="selFromMonth" class="selNum3" onchange="afGetYoubi_F();">
				<%
				for apIdx = 1 to 12
					if apIdx = apintMonthF then%>
						<option value="<%= right("00" & apIdx,2)%>" selected><%=apIdx%></option>
					<%else%>
						<option value="<%=right("00" & apIdx,2)%>"><%=apIdx%></option>
					<%end if
				next%>
			</select>	月
				
			<!--日-->
			<select size="1" id="idFromDay" name="selFromDay" class="selNum3" onchange="afGetYoubi_F();">
				<%
				for apIdx = 1 to 31
					if apIdx = apintDateF then%>
						<option value="<%= right("00" & apIdx,2)%>" selected><%=apIdx%></option>
					<%else%>
						<option value="<%=right("00" & apIdx,2)%>"><%=apIdx%></option>
					<%end if
				next%>
			</select>	日
			
			<!--曜日-->
			<span id="idFromYoubi"></span>&nbsp;
			
			<!-- カレンダー -->
			<% 
			if Trim(CStr(Session("ComType"))) = 1 then %>
				<img id="idCalenderFrom" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します" 
				onclick="csSetCalender('idFromYear', 'idFromMonth', 'idFromDay', '廃棄日From', '', afGetYoubi_F, '1900', '2999', 200, 100);">
			<%else%>	
				<img id="idCalenderFrom" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します" 
				onclick="csSetCalender('idFromYear', 'idFromMonth', 'idFromDay', '廃棄日From', '', afGetYoubi_F, '<%= apintYearF - 1%>', '<%= apintYearF%>', 200, 100);">
			<%end if%>	
			<img id="idCalenderFrom_F" src="<%=G_CON_IMG_CALENDER_DIS%>" class="imgCalender" style="display:none">
			<span id = "idHaikibi_From"> ～ </sapn>
		</td>
	</tr>
	<tr>
		<td class="cell_field" colspan="3" width="720px">
		<span id = "idHaikibi_To">
			<!-- 年 -->
			<% '管理者の場合はテキストボックス%>
			<% if Trim(CStr(Session("ComType"))) = 1 then %>
				<input type="text" id="idToYear" name="selToYear" class="txtNum4" value="<%=apintYearT%>" maxlength="4" onchange="afGetYoubi_T();" style="vertical-align: middle;">
			<%else%>
				<select size="1" id="idToYear" name="selToYear" class="selNum5" onchange="afGetYoubi_T();">
				<%for apIdx = apintYearT - 1 to  apintYearT
					if apIdx = apintYearT then%>
						<option value="<%= apIdx%>" selected><%=apIdx%></option>
					<%else%>
						<option value="<%=apIdx%>"><%=apIdx%></option><%
					end if
				next%>
				</select>
			<%end if%>	年
				
			<!--月-->
			<select size="1" id="idToMonth" name="selToMonth" class="selNum3" onchange="afGetYoubi_T();">
				<%
				for apIdx = 1 to 12
					if apIdx = apintMonthT then%>
						<option value="<%= right("00" & apIdx,2)%>" selected><%=apIdx%></option>
					<%else%>
						<option value="<%=right("00" & apIdx,2)%>"><%=apIdx%></option><%
					end if
				next 				
				%>
			</select>	月
				
			<!--日-->
			<select size="1" id="idToDay" name="selToDay" class="selNum3" onchange="afGetYoubi_T();">
				<%
				for apIdx = 1 to 31
					if apIdx = apintDateT then%>
						<option value="<%= right("00" & apIdx,2)%>" selected><%=apIdx%></option>
					<%else%>
						<option value="<%=right("00" & apIdx,2)%>"><%=apIdx%></option><%
					end if
				next 
				%>
			</select>	日
			
			<!--曜日-->
			<span id="idToYoubi"></span>&nbsp;
			
			<!-- カレンダー -->
			<% 
			if Trim(CStr(Session("ComType"))) = 1 then %>
				<img id="idCalenderTo" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します" 
				onclick="csSetCalender('idToYear', 'idToMonth', 'idToDay', '廃棄日To', '', afGetYoubi_T, '1900', '2999', 200, 100);">
			<%else%>	
				<img id="idCalenderTo" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します" 
				onclick="csSetCalender('idToYear', 'idToMonth', 'idToDay', '廃棄日To', '', afGetYoubi_T, '<%= apintYearT - 1%>', '<%= apintYearT%>', 200, 100);">
			<%end if%>	
				<img id="idCalenderTo_T" src="<%=G_CON_IMG_CALENDER_DIS%>" class="imgCalender" style="display:none">
			</span>
		</td>
		
	</tr>
	<tr>
		<% '店舗ログインの場合はラベル%>
		<% If apstrwkComType = 4 Then%>
			<td class="cell_header" width="120px">
				店舗
			</td>
			<td class="cell_field" width="300px">
				<label id = "idTenpoSelector"><%=Trim(Session("wk_BrcName"))%></label>
			</td>
		<%Else%>
			<td class="cell_header_search TenpoSearchAreaOpener" width="120px" nowrap>
				店舗
				<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
				<input type="hidden" class="Id_SelectBox" value="idTenpoSelector" />
				<input type="hidden" class="LayerTop" value="" />
				<input type="hidden" class="LayerLeft" value="350" />
			</td>
			<td class="cell_field" style="padding: 3px;" width="300px">
				<select id="idTenpoSelector" name="selTenpo" class="sel_100per">
				</select>
				<input type="hidden" id="idTenpoSelector_InitValue"     value="<%=apintDefaultTenpo%>">
				<input type="hidden" id="idTenpoSelector_FlagNoSelect"  value="1">
				<input type="hidden" id="idTenpoSelector_ValueType"     value="<% = G_CON_TENPO_SELECT_VALUE_TYPE_INDEX %>">
			</td>
		<%End If%>
		<td class="cell_header" width="120px">
			部門
		</td>
		<td class="cell_field" style="padding: 3px;" width="300px">
			<select id="idBumonSelector" name="selBumon" class="sel_100per">
			</select>
			<input type="hidden" id="idBumonSelector_InitValue"     value="<%=apintDefaultBumon%>">
			<input type="hidden" id="idBumonSelector_FlagNoSelect"		value="1">
			<input type="hidden" id="idBumonSelector_EnableNoConfig"	value="<% = cfIIf(apintTanaoroshiJisshiKbn = "1", 0, 1) %>">	
			<input type="hidden" id="idBumonSelector_ValueType"     value="<% = G_CON_BUMON_SELECT_VALUE_TYPE_CODE %>">
			<input type="hidden" id="idBumonSelector_IdTenpoSelect" value="idTenpoSelector">
            <input type="hidden" id="idBumonSelector_BumonKitenDate" value="<% = apstrZaikoShimeNextYMD %>" >
		</td>
	</tr>
    <tr>
	    <td class="cell_header">
		    食材コード
	    </td>
	    <td class="cell_field" colspan="3">
		   <div style="width:150px;" class="left">
				<textarea name="txtShokuzaiCode" id="txtShokuzaiCode" rows="3" style="display:none;width:160px; ime-mode:disabled;"></textarea>
				<input type="text" name="txtShokuzaiCode_From" id="txtShokuzaiCode_From" value="" maxlength="13" style="width:160px; ime-mode:disabled;">
			</div>
			<div style="vertical-align: top;" class="left">
				&nbsp;&nbsp;&nbsp;&nbsp;<span>～</span>&nbsp;&nbsp;&nbsp;
				<input type="text" name="txtShokuzaiCode_To" id="txtShokuzaiCode_To" value="" maxlength="13" style="width:160px; ime-mode:disabled;">
			</div>
			
			<input type="radio" value="<%= P_CON_MEISAI_SYOKUZAI_VALUE %>" 		name="rdoShokuzai" id="rdoShokuzai_<%= P_CON_MEISAI_SYOKUZAI_VALUE %>" checked	><label for="rdoShokuzai_<%= P_CON_MEISAI_SYOKUZAI_VALUE %>"		>値指定</label>
			<input type="radio" value="<%= P_CON_MEISAI_SYOKUZAI_VALUES %>" 	name="rdoShokuzai" id="rdoShokuzai_<%= P_CON_MEISAI_SYOKUZAI_VALUES %>" 		><label for="rdoShokuzai_<%= P_CON_MEISAI_SYOKUZAI_VALUES %>" 		>複数指定</label>
			<input type="radio" value="<%= P_CON_MEISAI_SYOKUZAI_FRONTMATCH %>" name="rdoShokuzai" id="rdoShokuzai_<%= P_CON_MEISAI_SYOKUZAI_FRONTMATCH %>" 	><label for="rdoShokuzai_<%= P_CON_MEISAI_SYOKUZAI_FRONTMATCH %>"	>前方一致</label>
			<input type="radio" value="<%= P_CON_MEISAI_SYOKUZAI_FANGE %>" 		name="rdoShokuzai" id="rdoShokuzai_<%= P_CON_MEISAI_SYOKUZAI_FANGE %>" 			><label for="rdoShokuzai_<%= P_CON_MEISAI_SYOKUZAI_FANGE %>" 		>範囲指定</label>
	    </td>
	</tr>
	<tr>
	    <td class="cell_header">
		    食材名称
	    </td>
	    <td class="cell_field" colspan="3">
		    ＊&nbsp;<input type="text" id="txtShokuzaiNm" name="txtShokuzaiNm" value="" maxlength="50" style="width:300px;" />&nbsp;＊
	    </td>
	</tr>
	<tr>
	    <td class="cell_header">
		    メニューコード
	    </td>
	    <td class="cell_field" colspan="3">
		   <div style="width:150px;" class="left">
				<textarea name="txtMenuCode" id="txtMenuCode" rows="3" style="display:none; width:160px; ime-mode:disabled;" ></textarea>
				<input type="text" name="txtMenuCode_From" id="txtMenuCode_From" value="" maxlength="14" style="width:160px; ime-mode:disabled;">
			</div>
			<div style="vertical-align: top;" class="left">
				&nbsp;&nbsp;&nbsp;&nbsp;<span>～</span>&nbsp;&nbsp;&nbsp;
				<input type="text" name="txtMenuCode_To" id="txtMenuCode_To" value="" maxlength="14" style="width:160px; ime-mode:disabled;" >
			</div>
			
			<input type="radio" value="<%= P_CON_MEISAI_SYOKUZAI_VALUE %>" 		name="rdoMenu" id="rdoMenu_<%= P_CON_MEISAI_SYOKUZAI_VALUE %>" checked	><label for="rdoMenu_<%= P_CON_MEISAI_SYOKUZAI_VALUE %>"		>値指定</label>
			<input type="radio" value="<%= P_CON_MEISAI_SYOKUZAI_VALUES %>" 	name="rdoMenu" id="rdoMenu_<%= P_CON_MEISAI_SYOKUZAI_VALUES %>" 		><label for="rdoMenu_<%= P_CON_MEISAI_SYOKUZAI_VALUES %>" 		>複数指定</label>
			<input type="radio" value="<%= P_CON_MEISAI_SYOKUZAI_FRONTMATCH %>" name="rdoMenu" id="rdoMenu_<%= P_CON_MEISAI_SYOKUZAI_FRONTMATCH %>" 	><label for="rdoMenu_<%= P_CON_MEISAI_SYOKUZAI_FRONTMATCH %>"	>前方一致</label>
			<input type="radio" value="<%= P_CON_MEISAI_SYOKUZAI_FANGE %>" 		name="rdoMenu" id="rdoMenu_<%= P_CON_MEISAI_SYOKUZAI_FANGE %>" 			><label for="rdoMenu_<%= P_CON_MEISAI_SYOKUZAI_FANGE %>" 		>範囲指定</label>
	    </td>
	</tr>
	<tr>
	    <td class="cell_header">
		    メニュー名称
	    </td>
	    <td class="cell_field" colspan="3">
		    ＊&nbsp;<input type="text" id="txtMenuNm" name="txtMenuNm" value="" maxlength="50" style="width:300px;" />&nbsp;＊
	    </td>
	</tr>
	<tr>
		<td class="cell_header">
			表示件数
		</td>
		<td class="cell_field" style="padding: 3px;" colspan="3">
			<select id="sel_MaxCount" name="sel_MaxCount" class="selNum3">
			<% For apIdx = 0 To UBound(aparrMaxCount) %>
				<option value="<% = aparrMaxCount(apIdx) %>" <% = cfCompareToSelected(xMaxCount, aparrMaxCount(apIdx)) %>><% = aparrMaxCount(apIdx) %></option>
			<% Next %>
			</select>	件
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
	</tr><td>
</table>
</form>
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
	
	<input type="hidden" id="idHaikibi_Selector"   value="<%=apintDefaultHaikiDay%>" />		<!--廃棄日-->
	<input type="hidden" id="idSelect_Bumon_Name"   value="" />								<!--部門名-->
	<input type="hidden" id="hidShokuzaiCodeMulti" />
	<input type="hidden" id="hidMenuCodeMulti" />
</div>
<br>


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
