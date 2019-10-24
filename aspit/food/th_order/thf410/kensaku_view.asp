<!-- kensaku_view.asp -->
<%
Response.Charset = "Shift_JIS"

Sub asCreateKensakuHtml()
'************************************************************************
'*  関数名		: Sub asCreateKensakuHtml() 
'*  機能概要	: HTML文作成
'*  引数		: 無し
'*  戻り値		: 無し
'*  備考		:
'*  更新履歴　　: Rev 12.10.22  新規作成 by tamura
'*	           	: Rev 14.2.14   棚卸未実施、未検品/使用数ﾏｲﾅｽチェック機能追加 by tamura
'*              : Rev 15.1.5   No.14_040 新受発注対応 by 安田
'************************************************************************
%>

<div id="divKensaku" class="divKensakuFrame divKensaku" style="width:72.5%;">
	<form name="frmSearch" id="idfrmJyoken" action="meisai_ctrl.asp" target="_self" method="post" onsubmit="return false">
	
		<table class="tbl_radius tbl_border" style="width:100%">
			<colgroup>
				<col width="17%">
				<col width="83%">
			</colgroup>
            <tr>
				<td class="cell_header">表示件数</td>
				<td class="cell_field">
				    <select id="selKensu" name="selKensu" class="selNum3">
				        <option value="5">5</option>
						<option value="10" selected>10</option>
						<option value="15">15</option>
						<option value="20">20</option>
						<option value="25">25</option>
						<option value="42">42</option>
						<option value="50">50</option>
						<option value="100">100</option>
				    </select>件<br>
				</td>
            </tr>
			<%
			If CStr(Session("wk_ComType")) <> CON_TENPO Then
			%>
				<tr id="areaTenpo">
					<td class="cell_header_search TenpoSearchAreaOpener">店舗名
						<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" id="imgTenpoSearch" class="img_button" width="20px" height="20px">
						<input type="hidden" class="Id_SelectBox" value="idTenpoSelector" />
						<input type="hidden" class="LayerTop"  value="100" />
						<input type="hidden" class="LayerLeft" value="100" />
					</td>
					<td class="cell_field">
					    <select id="idTenpoSelector" name="selTenpo" style="width:50%;"></select>
						<input type="hidden" id="idTenpoSelector_InitValue"     value="<%= aplngTenpoCd %>">
						<input type="hidden" id="idTenpoSelector_FlagNoSelect" value="0">
					</td>
				</tr>
			<%
			else
			%>
				<input type="hidden" id="idTenpoSelector" name="selTenpo" value="<%= aplngTenpoCd %>">
			<%
			End If
			%>
			
			<tr <%if apintBumonExistsFlag = 0 then%>style="display:none;"<%end if%>>
				<td class="cell_header">部門名
				</td>
				<td class="cell_field">
				    <select id="idBumonSelector" name="selBumon" style="width:50%;"></select>
					<input type="hidden"  aspitignore="true" id="idBumonSelector_InitValue"     value="0">
					<input type="hidden"  aspitignore="true" id="idBumonSelector_FlagNoSelect"  value="1">
					<input type="hidden"  aspitignore="true" id="idBumonSelector_IdTenpoSelect" value="idTenpoSelector">
				</td>
			</tr>
			<tr>
				<td class="cell_header_search" onclick="afCalSel(0,0,1);">実績参照期間<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" class="img_button" width="20px" height="20px"></td>
				<td class="cell_field">
					<% Call asSetDateReferenceFeild %>
				</td>
			</tr>
			
			<tr>
				<td class="cell_header_search" onclick="afCalSel(1,0,1);">発注量計算期間<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" class="img_button" width="20px" height="20px"></td>
				<td class="cell_field">
					<% Call asSetDateCalculationFeild %>
				</td>
			</tr>
			<tr>
				<td class="cell_header">発注分類
				</td>
				<td class="cell_field">
					<select id="idHacchuBunruiSelector" name="selBunrui" style="width:50%;">
					</select>
            		<input type="hidden" aspitignore="true" id="idHacchuBunruiSelector_InitValue"               value="0">
            		<%If Trim(Session("wk_ComType")) = CON_TENPO Then %>
		                <input type="hidden" aspitignore="true" id="idHacchuBunruiSelector_TenpoCD"             value="<%= cfTryCInt(Trim(Session("wk_BrcCd")), 0) %>">
		            <%Else%>
		                <input type="hidden" aspitignore="true" id="idHacchuBunruiSelector_IdTenpoSelect"       value="idTenpoSelector">
		            <%End If%>
		            <input type="hidden" aspitignore="true" id="idHacchuBunruiSelector_IdBumonSelect"           value="idBumonSelector">
		            <input type="hidden" aspitignore="true" id="idHacchuBunruiSelector_IdShiiresakiSelect"      value="idShiiresakiSelector">
		            <input type="hidden" aspitignore="true" id="idHacchuBunruiSelector_BumonCD"                 value="">
		            <input type="hidden" aspitignore="true" id="idHacchuBunruiSelector_ShiiresakiCD"            value="0">
		            <input type="hidden" aspitignore="true" id="idHacchuBunruiSelector_KiteiYusenFlag"          value="1">
					<input type="hidden" aspitignore="true" id="idHacchuBunruiSelector_FlagKeepSelected"        value="1">
					<input type="hidden" aspitignore="true" id="idHacchuBunruiSelector_OutputType"              value="2">
					<input type="hidden" aspitignore="true" id="idHacchuBunruiSelector_IdShiiresakiSelectMode"  value="1">
				</td>
			</tr>
			<tr>
				<td class="cell_header_search ShiiresakiSearchAreaOpener">仕入先名
					<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" id="imgCK_ShiiresakiSearch" class="img_button" width="20px" height="20px">
					<input type="hidden" class="Id_SelectBox" value="idShiiresakiSelector" />
					<input type="hidden" class="LayerTop"  value="100" />
					<input type="hidden" class="LayerLeft" value="100" />
				</td>
				<td class="cell_field">
					<select id="idShiiresakiSelector" name="selShiire" style="width:50%;"></select>
					<input type="hidden" aspitignore="true" id="idShiiresakiSelector_InitValue"                   value="0">
					<input type="hidden" aspitignore="true" id="idShiiresakiSelector_FlagNoSelect"                value="1">
					<input type="hidden" aspitignore="true" id="idShiiresakiSelector_IdTenpoSelect"               value="idTenpoSelector">
	            
				</td>
			</tr>
			<%'現在不要とのこと もしかすると復活するかも%>
			<tr style="display:none;">
				<td class="cell_header">数量表示
				</td>
				<td class="cell_field">
					<input type="checkbox" id="idCheck_TankaTani"    name="Check_TankaTani" onclick="asCheckTankatani()">
					<label for="idCheck_TankaTani">単価単位数量を括弧付きで表示</label>
				</td>
			</tr>

		</table>
		<br>
		<%'リセットボタン%>
		<img src="<%= G_CON_IMG_BTN_SUB_RESET%>" alt="入力リセット" class="img_right img_button" onclick="afReset();">
	
		<%'--- hidden項目 %>
		<!-- 各種ｾﾚｸﾄﾎﾞｯｸｽ用hidden項目 -->
		<input type="hidden" id="idSelect_Common_KitenDay"		name="Select_Common_KitenDay"		value="<%= apstrKitenDay %>">
		<input type="hidden" id="idSelect_Common_Mode"			name="Select_Common_Mode"			value="<%= apintFcKbn %>">
		<input type="hidden" id="idSelect_Common_LogonKigyoCd"	name="Select_Common_LogonKigyoCd"	value="<%= aplngKigyoCd %>">
		<input type="hidden" id="idSelect_Common_LogonUserId"	name="Select_Common_LogonUserId"	value="<%= apstrUserId %>">
		<input type="hidden" id="idSelect_Common_TenpoKubun"	name="Select_Common_TenpoKubun"		value="<%= apintTenpoKbn %>">
		<input type="hidden" id="idSelect_Common_FormId"		name="Select_Common_FormId"			value="divKensaku">
		<input type="hidden" id="idSelect_Common_Func_AjaxWaitShow" aspitignore="true" value="afAjaxWaitShow" />
    	<input type="hidden" id="idSelect_Common_Func_AjaxWaitHide" aspitignore="true" value="afAjaxWaitHide" />
    	<input type="hidden" id="idSelect_Common_Func_EscapeSJIS"   aspitignore="true" value="afAjaxSearch_EscapeSJIS" />

		<input type="hidden" id="hidPhase"             name="hidPhase"             value="0">
		<input type="hidden" id="hidUpdateMsgFlg"      name="hidUpdateMsgFlg"      value="0">
		<input type="hidden" id="hidTanaoroshibiSetNG" name="hidTanaoroshibiSetNG" value="0">
		<input type="hidden" id="hidSelKensu"          name="hidSelKensu"          value="<%=request("hidSelKensu")%>">
		<input type="hidden" id="syokiSelBunrui"       name="syokiSelBunrui"       value="<%=request("syokiSelBunrui")%>">
		<input type="hidden" id="hidMeisaiSearchKbn"   name="hidMeisaiSearchKbn"   value="<%=P_CON_MEISAI_SEARCH_KBN_ALL%>">
		<input type="hidden" id="hidCheckTankaTani"    name="hidCheckTankaTani"    value="0">
		<input type="hidden" id="hidTanaoroshiCalenderKbn"    name="hidTanaoroshiCalenderKbn"    value="<%=apintTanaoroshiCalenderKbn%>">
		
		<%'--- セッションチェック用hidden項目
		Call csSessionCheck_hiddenHtml()
		%>
	</form>
</div>
<%'カレンダー表示%>
<div id="divCalenderSet" class="PopupWrapper"></div>
<br>
<%
End Sub
%>

<%
Sub asSetDateReferenceFeild()
'************************************************************************
'*  関数名		: Sub asSetDateReferenceFeild() 
'*  機能概要	: 実績参照期間のｾｯﾄ
'*  引数		: 無し
'*  戻り値		: 無し
'*  備考		:
'*  更新履歴　　: Rev 12.10.22  新規作成 by tamura
'*              : Rev 15.1.5    No.14_040 新受発注対応 by 安田
'************************************************************************
'--- 初期表示納品日
Dim xYear	'--- 年
Dim xMonth	'--- 月
Dim xDay	'--- 日


	xYear	= Year(now)
	xMonth	= Month(now)
    xDay	= Day(now)
%>	
	<span id="idReference_From" style>
		<% '--- 開始年 %>
		<select id="idSelYearReferenceFrom" name="selYearReferenceFrom" class="selNum4" onchange="afGetYoubiReferenceFrom()">
			<% Call csMakeNumberListStep(xYear - 1, xYear, 1, 4, cfZeroFmt(cstr(xYear),4), null, false) %>
		</select>
		年
		<% '--- 開始月 %>
		<select id="idSelMonthReferenceFrom" name="selMonthReferenceFrom" class="selNum2" onchange="afGetYoubiReferenceFrom()">
			<% Call csMakeNumberListStep(1, 12, 1, 2, cfZeroFmt(cstr(xMonth),2), null, false) %>
		</select>
		月
		<% '--- 開始日 %>
		<select id="idSelDayReferenceFrom" name="selDayReferenceFrom" class="selNum2" onchange="afGetYoubiReferenceFrom()">
			<% Call csMakeNumberListStep(1, 31, 1, 2, cfZeroFmt(cstr(xDay),2), null, false) %>
		</select>
		日
		<span id="idYobiReferenceFrom"></span>&nbsp;
		<img id="idCalender_Referencei_From" src="<%=G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します" onclick="afCalSel(0,0,0);">
		<img id="idCalender_Reference_From_Dis" src="<%=G_CON_IMG_CALENDER_DIS%>" class="imgCalender" style="display:none">
	</span>
	<span id="idReference_To" style>
		&nbsp;～&nbsp;
		<% '--- 終了年 %>
		<select id="idSelYearReferenceTo" name="selYearReferenceTo" class="selNum4" onchange="afGetYoubiReferenceTo()">
			<% Call csMakeNumberListStep(xYear - 1, xYear, 1, 4, cfZeroFmt(cstr(xYear),4), null, false) %>
		</select>
		年
		<% '--- 終了月 %>
		<select id="idSelMonthReferenceTo" name="selMonthReferenceTo" class="selNum2" onchange="afGetYoubiReferenceTo()">
			<% Call csMakeNumberListStep(1, 12, 1, 2, cfZeroFmt(cstr(xMonth),2), null, false) %>
		</select>
		月
		<% '--- 終了日 %>
		<select id="idSelDayReferenceTo" name="selDayReferenceTo" class="selNum2" onchange="afGetYoubiReferenceTo()">
			<% Call csMakeNumberListStep(1, 31, 1, 2, cfZeroFmt(cstr(xDay),2), null, false) %>
		</select>
		日
		<span id="idYobiReferenceTo"></span>&nbsp;
		<img id="idCalender_Reference_To" src="<%=G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します" onclick="afCalSel(0,1,0);">
		<img id="idCalender_Reference_To_Dis" src="<%=G_CON_IMG_CALENDER_DIS%>" class="imgCalender" style="display:none">
	</span>
<%
End Sub
%>
<%
Sub asSetDateCalculationFeild()
'************************************************************************
'*  関数名		: Sub asSetDateFeild() 
'*  機能概要	: 発注量計算期間のｾｯﾄ
'*  引数		: 無し
'*  戻り値		: 無し
'*  備考		:
'*  更新履歴　　: Rev 12.10.22  新規作成 by tamura
'*              : Rev 15.1.5    No.14_040 新受発注対応 by 安田
'************************************************************************
'--- 初期表示納品日
Dim xYearFrom	'--- 年
Dim xMonthFrom	'--- 月
Dim xDayFrom	'--- 日
Dim xYearTo	'--- 年
Dim xMonthTo	'--- 月
Dim xDayTo	'--- 日
Dim xDateFrom
Dim xDateTo

	xDateFrom = DateAdd("d", apintSyokiHyojiYosokuNissu, now)

	xYearFrom	= Year(xDateFrom)
	xMonthFrom	= Month(xDateFrom)
    xDayFrom	= Day(xDateFrom)

	xDateTo = DateAdd("d", 6 + cint(apintSyokiHyojiYosokuNissu), now)
	
	xYearTo	= Year(xDateTo)
	xMonthTo	= Month(xDateTo)
    xDayTo	= Day(xDateTo)
%>	
	<span id="idCalculation_From" style>
		<% '--- 開始年 %>
		<select id="idSelYearCalculationFrom" name="selYearCalculationFrom" class="selNum4" onchange="afGetYoubiCalculationFrom()">
			<% Call csMakeNumberListStep(xYearFrom, xYearFrom + 1, 1, 4, cfZeroFmt(cstr(xYearFrom),4), null, false) %>
		</select>
		年
		<% '--- 開始月 %>
		<select id="idSelMonthCalculationFrom" name="selMonthCalculationFrom" class="selNum2" onchange="afGetYoubiCalculationFrom()">
			<% Call csMakeNumberListStep(1, 12, 1, 2, cfZeroFmt(cstr(xMonthFrom),2), null, false) %>
		</select>
		月
		<% '--- 開始日 %>
		<select id="idSelDayCalculationFrom" name="selDayCalculationFrom" class="selNum2" onchange="afGetYoubiCalculationFrom()">
			<% Call csMakeNumberListStep(1, 31, 1, 2, cfZeroFmt(cstr(xDayFrom),2), null, false) %>
		</select>
		日
		<span id="idYobiCalculationFrom"></span>&nbsp;
		<img id="idCalender_Calculation_From" src="<%=G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します" onclick="afCalSel(1,0,0);">
		<img id="idCalender_Calculation_From_Dis" src="<%=G_CON_IMG_CALENDER_DIS%>" class="imgCalender" style="display:none">
	</span>
	<span id="idCalculation_To" style>
		&nbsp;～&nbsp;
		<% '--- 終了年 %>
		<select id="idSelYearCalculationTo" name="selYearCalculationTo" class="selNum4" onchange="afGetYoubiCalculationTo()">
			<% Call csMakeNumberListStep(xYearTo, xYearTo + 1, 1, 4, cfZeroFmt(cstr(xYearTo),4), null, false) %>
		</select>
		年
		<% '--- 終了月 %>
		<select id="idSelMonthCalculationTo" name="selMonthCalculationTo" class="selNum2" onchange="afGetYoubiCalculationTo()">
			<% Call csMakeNumberListStep(1, 12, 1, 2, cfZeroFmt(cstr(xMonthTo),2), null, false) %>
		</select>
		月
		<% '--- 終了日 %>
		<select id="idSelDayCalculationTo" name="selDayCalculationTo" class="selNum2" onchange="afGetYoubiCalculationTo()">
			<% Call csMakeNumberListStep(1, 31, 1, 2, cfZeroFmt(cstr(xDayTo),2), null, false) %>
		</select>
		日
		<span id="idYobiCalculationTo"></span>&nbsp;
		<img id="idCalender_Calculation_To" src="<%=G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します" onclick="afCalSel(1,1,0);">
		<img id="idCalender_Calculation_To_Dis" src="<%=G_CON_IMG_CALENDER_DIS%>" class="imgCalender" style="display:none">
	</span>
<%
End Sub
%>