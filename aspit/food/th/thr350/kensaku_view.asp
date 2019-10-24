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
'*  更新履歴	: Rev 12.2.2 新規作成 by 高木
'************************************************************************
%>

<div id="divKensaku" class="divKensakuFrame divKensaku" style="width:65%;">
	<form name="frmKensaku" id="idfrmJyoken" target="_self" method="post" onsubmit="return false">
	
		<table class="tbl_radius tbl_border" style="width:100%">
			<colgroup>
				<col width="15%">
				<col width="85%">
			</colgroup>
			
			<tr>
				<td class="cell_header" nowrap>表示件数</td>
				<td class="cell_field" nowrap>
					<select name="selKensu" id="selKensu" size="1" class="selNum3">
						<% Call csMakeNumberListStep(5, 25, 5, 2, cfZeroFmt(apintSelKensu,2), null, false) %>
						<option value="50">50</option>
						<option value="100">100</option>
					</select>　件
				</td>
			</tr>
			
			<tr>
				<td class="cell_header">タイトル</td>
				<td class="cell_field">
					<input type="radio" name="rdoTitle" id="rdoTitle_1" value="1" checked><label for="rdoTitle_1">発注書</label>
					<input type="radio" name="rdoTitle" id="rdoTitle_2" value="2"><label for="rdoTitle_2">仕掛書</label>
				</td>
			</tr>
			<%
			If CStr(Session("wk_ComType")) <> CON_TENPO Then
			%>
				<tr id="areaTenpo" style>
					<td class="cell_header_search TenpoSearchAreaOpener">店舗名
						<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" id="imgTenpoSearch" class="img_button" width="20px" height="20px">
					</td>
					<td class="cell_field">
						<input type="hidden" id="idSelect_Tenpo_InitValue" name="Select_Tenpo_InitValue" value="<%= apstrTenpoCd %>">
						<input type="hidden" id="idSelect_Tenpo_FlagNoSelect" name="Select_Tenpo_FlagNoSelect" value="1">
						<select id="idTenpoSelector" name="selTenpoList" style="width:50%;"></select>
					</td>
				</tr>
			<%
			else
			%>
				<input type="hidden" id="idTenpoSelector" name="idTenpoSelector" value="<%= apstrTenpoCd %>">
			<%
			End If
			%>
			
			<tr>
				<td class="cell_header_search ShiiresakiSearchAreaOpener">仕入先
					<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" id="imgCK_ShiiresakiSearch" class="img_button" width="20px" height="20px">
				</td>
				<td class="cell_field">
					<input type="hidden" id="idSelect_Shiiresaki_InitValue" name="Select_Shiiresaki_InitValue" value="<%= apstrShiiresakiCd %>">
					<input type="hidden" id="idSelect_Shiiresaki_FlagNoSelect" name="Select_Shiiresaki_FlagNoSelect" value="1">
					<select id="idShiiresakiSelector" name="sel_ShiireList" style="width:50%;"></select>
				</td>
			</tr>
			
			<tr>
				<td class="cell_header">配送パターン</td>
				<td class="cell_field">
					<input type="hidden" id="idSelect_HaisoPtn_InitValue" name="Select_HaisoPtn_InitValue" value="<%= apstrHaisoPtnCd %>">
					<input type="hidden" id="idSelect_HaisoPtn_FlagNoSelect" name="Select_HaisoPtn_FlagNoSelect" value="1">
					<select id="idHaisoPtnSelector" name="selHaisoPtnList" style="width:50%;"></select>
				</td>
			</tr>
			
			<tr>
				<td class="cell_header" rowspan="2">納品日</td>
				<td class="cell_field">
					<input type="radio" name="rdoNouhinbi" id="rdoNouhinbi_1" value="1" checked><label for="rdoNouhinbi_1">単日指定</label>
					<input type="radio" name="rdoNouhinbi" id="rdoNouhinbi_2" value="2"><label for="rdoNouhinbi_2">範囲指定</label>
				</td>
			</tr>
			
			<tr>
				<td class="cell_field">
					<% Call asSetDateFeild %>
				</td>
			</tr>		

		</table>
		<br>
		<%'リセットボタン%>
		<img name="imgReset" src="<%= G_CON_IMG_BTN_SUB_RESET%>" alt="入力リセット" class="img_right img_button" >
	
		<%'--- hidden項目 %>
		<!-- 各種ｾﾚｸﾄﾎﾞｯｸｽ用hidden項目 -->
		<input type="hidden" id="idSelect_Common_KitenDay"		name="Select_Common_KitenDay"		value="<%= apstrKitenDay %>">
		<input type="hidden" id="idSelect_Common_Mode"			name="Select_Common_Mode"			value="<%= apintFcKbn %>">
		<input type="hidden" id="idSelect_Common_LogonKigyoCd"	name="Select_Common_LogonKigyoCd"	value="<%= apstrKigyoCd %>">
		<input type="hidden" id="idSelect_Common_LogonUserId"	name="Select_Common_LogonUserId"	value="<%= apstrUserId %>">
		<input type="hidden" id="idSelect_Common_TenpoKubun"	name="Select_Common_TenpoKubun"		value="<%= apintTenpoKbn %>">
		<input type="hidden" id="idSelect_Common_FormId"		name="Select_Common_FormId"			value="divKensaku">

		<input type="hidden" name="hidCreateDate"	 id="hidCreateDate"		value="">	
		<input type="hidden" name="hidKensakuHoukou" id="hidKensakuHoukou"	value="0">	<!--検索方向-->
		<input type="hidden" name="hidRcdNumber"	 id="hidRcdNumber"		value="0">	<!--開始ﾚｺｰﾄﾞ位置-->
		<input type="hidden" name="hidAllItems"		 id="hidAllItems"		value="">	
		<input type="hidden" name="hidItems"		 id="hidItems"			value="">	

		<%'--- セッションチェック用hidden項目
		Call csSessionCheck_hiddenHtml()
		%>
	</form>
</div>
<%
End Sub
%>

<%
Sub asSetDateFeild()
'************************************************************************
'*  関数名		: Sub asSetDateFeild() 
'*  機能概要	: 納品日のｾｯﾄ
'*  引数		: 無し
'*  戻り値		: 無し
'*  備考		:
'*	更新履歴	: Rev 12.2.2 新規作成 by 高木
'************************************************************************
'--- 初期表示納品日
Dim xYear	'--- 年
Dim xMonth	'--- 月
Dim xDay	'--- 日

Dim xDate
	
	xDate	= Dateadd("d", 1, left(apstrCreateDate,10))
	xYear	= Year(xDate)
	xMonth	= Month(xDate)
    xDay	= Day(xDate)
%>	
	<span id="idNouhinbi_From" style>
		<% '--- 開始年 %>
		<select id="selYear_From" name="selYear_From" class="selNum4" onchange="afSetWeekDay(0)">
			<% Call csMakeNumberListStep(xYear - 1, xYear + 1, 1, 4, cfZeroFmt(cstr(xYear),4), null, false) %>
		</select>
		年
		<% '--- 開始月 %>
		<select id="selMonth_From" name="selMonth_From" class="selNum2" onchange="afSetWeekDay(0)">
			<% Call csMakeNumberListStep(1, 12, 1, 2, cfZeroFmt(cstr(xMonth),2), null, false) %>
		</select>
		月
		<% '--- 開始日 %>
		<select id="selDay_From" name="selDay_From" class="selNum2" onchange="afSetWeekDay(0)">
			<% Call csMakeNumberListStep(1, 31, 1, 2, cfZeroFmt(cstr(xDay),2), null, false) %>
		</select>
		日
		<font id="idWeekDay_From"></font>&nbsp;
		<img id="idCalender_Nouhinbi_From" src="<%=G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します" onclick="csSetCalender('selYear_From', 'selMonth_From', 'selDay_From', '納品日From', null, null, '<%= xYear - 1 %>', '<%= xYear + 1 %>', 100, 180);">
		<img id="idCalender_Nouhinbi_From_Dis" src="<%=G_CON_IMG_CALENDER_DIS%>" class="imgCalender" style="display:none">
	</span>
	<span id="idNouhinbi_To" style>
		&nbsp;～&nbsp;
		<% '--- 終了年 %>
		<select id="selYear_To" name="selYear_To" class="selNum4" onchange="afSetWeekDay(1)">
			<% Call csMakeNumberListStep(xYear - 1, xYear + 1, 1, 4, cfZeroFmt(cstr(xYear),4), null, false) %>
		</select>
		年
		<% '--- 終了月 %>
		<select id="selMonth_To" name="selMonth_To" class="selNum2" onchange="afSetWeekDay(1)">
			<% Call csMakeNumberListStep(1, 12, 1, 2, cfZeroFmt(cstr(xMonth),2), null, false) %>
		</select>
		月
		<% '--- 終了日 %>
		<select id="selDay_To" name="selDay_To" class="selNum2" onchange="afSetWeekDay(1)">
			<% Call csMakeNumberListStep(1, 31, 1, 2, cfZeroFmt(cstr(xDay),2), null, false) %>
		</select>
		日
		<font id="idWeekDay_To"></font>&nbsp;
		<img id="idCalender_Nouhinbi_To" src="<%=G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します" onclick="csSetCalender('selYear_To', 'selMonth_To', 'selDay_To', '納品日To', null, null, '<%= xYear - 1 %>', '<%= xYear + 1 %>', 100, 180);">
		<img id="idCalender_Nouhinbi_To_Dis" src="<%=G_CON_IMG_CALENDER_DIS%>" class="imgCalender" style="display:none">
	</span>
<%
End Sub
%>