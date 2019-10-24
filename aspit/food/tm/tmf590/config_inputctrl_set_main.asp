<!-- config_inputctrl_set_main.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<% 
Response.Buffer = TRUE
Response.Charset = "Shift_JIS"

'************************************************************************
'*  ファイル名		: config_inputctrl_set_main.asp
'*	機能概要		: 勤怠入力制御設定画面表示
'*	備考			: 
'*	更新履歴		: Rev 11.12.14 新規作成 by 高木
'*	　　　　　　	: Rev 15.8.10  部署管理単位項目と時間表示方法項目の追加 by 力久
'************************************************************************

Dim xTargetNm	'--- 名称
Dim xShime		'--- 締日
Dim xShime_PA	'--- 締日(PA)
Dim xCtrlKbn	'--- 制御方法
Dim xCtrlKbn_PA	'--- 制御方法(PA)
Dim xNissu		'--- 詳細設定：日数
Dim xNissu_PA	'--- 詳細設定(PA)：日数
Dim xDate		'--- 詳細設定：日付
Dim xDate_PA	'--- 詳細設定(PA)：日付

Dim xWidth
	

	xWidth = "600px"
	
	'--- 名称（企業/店舗）
	xTargetNm	= apstrMstData(CON_NAME,0)
	'--- 締日
	if agstrTenpoCd <> 0 then
		'--- 締日が月末ならば
		if apstrMstData(CON_SHIME,0)="99" then
			xShime = "月末"
		else
			xShime = apstrMstData(CON_SHIME,0)
		end if
		' PA締日が月末ならば
		If apstrMstData(CON_SHIME_PA, 0) = "99" Then
			xShime_PA = "月末"
		Else
			xShime_PA = apstrMstData(CON_SHIME_PA, 0)
		End If
	end if
	'--- 社員
	select case apstrMstData(CON_KBN,0)
	case "1"
		xCtrlKbn	= 1
		xNissu		= apstrMstData(CON_DAY,0)
		xDate		= dateadd("d",-1,cfSetDatetime())
	case "2"
		xCtrlKbn	= 2
		xNissu		= 1
		xDate		= apstrMstData(CON_DATE,0)
	case else
		xCtrlKbn	= 0
		xNissu		= 1
		xDate		= dateadd("d",-1,cfSetDatetime())
	end select
	'--- PA
	select case apstrMstData(CON_KBN_PA,0)
	case "1"
		xCtrlKbn_PA	= 1
		xNissu_PA	= apstrMstData(CON_DAY_PA,0)
		xDate_PA	= dateadd("d",-1,cfSetDatetime())
	case "2"
		xCtrlKbn_PA	= 2
		xNissu_PA	= 1
		xDate_PA	= apstrMstData(CON_DATE_PA,0)
	case else
		xCtrlKbn_PA	= 0
		xNissu_PA	= 1
		xDate_PA	= dateadd("d",-1,cfSetDatetime())
	end select
	
	'--- ﾃﾞｰﾀの有無
	if isnull(apstrMstData(CON_KBN,0)) and isnull(apstrMstData(CON_KBN_PA,0)) then
		apintDataFlg = 0
	else
		apintDataFlg = 1
	end if

%>
  <form name="frmSubWin">
  
    <div class="common_search_div_title">
    	<div class="common_search_divArrow" style="float:left;">&gt;&gt;</div>
    	<div style="float:left;"><%= P_CON_SUBTITLE%></div>
    	<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" id="imgSubClose" alt="閉じる" class="img_right img_button btnSubClose">
    </div>
    <br>
    <br>
    <div id="idInputCtrlSet">
    <table width="<%= xWidth %>">

        <tr>
        	<td width="280px" class="sub_cell_header cell_center"><%= xTargetNm %></td>
			<td>
				<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" id="imgSubClear" alt="入力リセット" class="img_right img_button">
			</td>
        </tr>
	</table>
	<br>
    <table class="tbl_radius tbl_shadow" width="<%= xWidth %>">

		<% if agstrTenpoCd <> 0 then %>
        <tr>
        	<td width="70px" class="sub_cell_header">締日</td>
        	<td width="265px" class="sub_cell_field cell_center"><%= xShime %></td>
        	<td width="265px" class="sub_cell_field cell_center"><%= xShime_PA %></td>
		</tr>
		<% end if %>
        <tr>
        	<td width="70px" class="sub_cell_header">区分</td>
        	<td width="265px" class="sub_cell_header cell_center" >社　　員</td>
        	<td width="265px" class="sub_cell_header cell_center" >Ｐ　　Ａ</td>
		</tr>
		<tr>
        	<td class="sub_cell_header">制御方法</td>
        	<td class="sub_cell_field">
				<input type="radio" name="rdoCtrlKbn" id="rdoCtrlKbn_0" value="0" <% = cfCompareToChecked(xCtrlKbn, 0) %>>
				<label for="rdoCtrlKbn_0">勤怠締日</label>
				<input type="radio" name="rdoCtrlKbn" id="rdoCtrlKbn_1" value="1" <% = cfCompareToChecked(xCtrlKbn, 1) %>>
				<label for="rdoCtrlKbn_1">日数指定</label>
				<input type="radio" name="rdoCtrlKbn" id="rdoCtrlKbn_2" value="2" <% = cfCompareToChecked(xCtrlKbn, 2) %>>
				<label for="rdoCtrlKbn_2">日付指定</label>
			</td>
        	<td class="sub_cell_field">
				<input type="radio" name="rdoCtrlKbn_PA" id="rdoCtrlKbn_PA_0" value="0" <% = cfCompareToChecked(xCtrlKbn_PA, 0) %>>
				<label for="rdoCtrlKbn_PA_0">勤怠締日</label>
				<input type="radio" name="rdoCtrlKbn_PA" id="rdoCtrlKbn_PA_1" value="1" <% = cfCompareToChecked(xCtrlKbn_PA, 1) %>>
				<label for="rdoCtrlKbn_PA_1">日数指定</label>
				<input type="radio" name="rdoCtrlKbn_PA" id="rdoCtrlKbn_PA_2" value="2" <% = cfCompareToChecked(xCtrlKbn_PA, 2) %>>
				<label for="rdoCtrlKbn_PA_2">日付指定</label>
			</td>
		</tr>
        <tr>
        	<td class="sub_cell_header">詳細設定</td>
        	<td id="idSetting_0" class="sub_cell_field" style="display:none;">勤怠締日以前は修正不可</td>
        	<td id="idSetting_1" class="sub_cell_field" style="display:none;"><% Call asMakehtml_NissuPtn(xNissu) %></td>
        	<td id="idSetting_2" class="sub_cell_field" style="display:none;height:45px;"><% Call asMakehtml_DatePtn(xDate) %></td>
        	<td id="idSettingPA_0" class="sub_cell_field" style="display:none;">勤怠締日以前は修正不可</td>
        	<td id="idSettingPA_1" class="sub_cell_field" style="display:none;"><% Call asMakehtml_NissuPtn_PA(xNissu_PA) %></td>
        	<td id="idSettingPA_2" class="sub_cell_field" style="display:none;height:45px;"><% Call asMakehtml_DatePtn_PA(xDate_PA) %></td>
		</tr>
    </table>
	<table width="<%= xWidth %>">
		<tr><td>
    		<img src="<% = G_CON_IMG_BTN_SUB_UPDATE %>" id="imgSubUpdate" alt="更新" class="img_right img_button">
    		<img src="<% = G_CON_IMG_BTN_SUB_DELETE %>" id="imgSubDelete" alt="削除" class="img_right img_button">
		</td></tr>
	</table>
	</div>
	<br>

	<%'Ajax待ち画像%>
	<div id="idAjaxWaitGif_inputCtrl_set" style="position:absolute; top:100px; left:300px; display:none;">
		<table class="tbl_radius tbl_border" align="center">
		<tr><td style="padding:10px; background: white;">
			<img src="<%=G_CON_IMG_ICON_AJAX_WAIT%>">
		</td></tr>
		</table>
	</div>	

<%	'■共通隠し項目作成
	Call asMakeCommonHidden_inputCtrl() 
%>	

</form>

<%
Sub asMakeCommonHidden_inputCtrl()
'************************************************************************
'*  関数名　　		: Sub asMakeCommonHidden_inputCtrl() 
'*  機能概要　		: HTML文作成(価格設定/端数設定 登録画面共通隠し項目)
'*  引数　　　		: 無し
'*  備考　　　		:
'*	更新履歴		: Rev 11.12.14 新規作成 by 高木
'************************************************************************
%>
	<input type="hidden" name="hidKitenbi" id="hidKitenbi"		value="<% = apstrKitenbi %>">

	<input type="hidden" name="hidDataFlg"	id="hidDataFlg"		value="<% = apintDataFlg %>">
	<input type="hidden" name="hidKigyoCd"	id="hidKigyoCd"		value="<% = agstrKigyoCd %>">
	<input type="hidden" name="hidTenpoCd"	id="hidTenpoCd"		value="<% = agstrTenpoCd %>">
	<input type="hidden" name="hidRowIndex" id="hidRowIndex"	value="<% = apintRowIndex %>">
	<input type="hidden" name="hidTargetNm" id="hidTargetNm"	value="<% = xTargetNm %>">

	<input type="hidden" name="hidCtrlKbn"		id="hidCtrlKbn"		value="<% = xCtrlKbn %>">
	<input type="hidden" name="hidCtrlKbn_PA"	id="hidCtrlKbn_PA"	value="<% = xCtrlKbn_PA %>">

	<input type="hidden" name="hidPage"				id="hidPage"			value="<% = apintPage %>">
	<input type="hidden" name="hidHyojiKensu"		id="hidHyojiKensu"		value="<% = apintHyojiKensu %>">

	<%
	'セッションチェック用hidden
    Call csSessionCheck_hiddenHtml()
    
End Sub
%>

<%
Sub asMakehtml_NissuPtn(rValue)
'************************************************************************
'*	関数名			: asMakehtml_NissuPtn 
'*	機能概要		: Html部品作成（詳細設定部：日数指定時）
'*	引数			: rValue　設定日数
'*	備考			:
'*	更新履歴		: Rev 11.12.14 新規作成 by 高木
'************************************************************************
%>
	<select name="selNissu" id="selNissu" size="1" class="selNum2" style="margin-right:2px">
		<%	Call csMakeNumberListStep(1, 31, 1, 2, cfZeroFmt(cstr(rValue),2), null, false) %>
		<option value= "62" <% If cstr(rValue) = "62" Then Response.Write("selected") End If%>>62</option>
	</select>日以前は修正不可
<%
end sub
%>

<%
Sub asMakehtml_NissuPtn_PA(rValue)
'************************************************************************
'*	関数名			: asMakehtml_NissuPtn 
'*	機能概要		: Html部品作成（詳細設定部：日数指定時）
'*	引数			: rValue　設定日数
'*	備考			:
'*	更新履歴		: Rev 11.12.14 新規作成 by 高木
'************************************************************************
%>
	<select name="selNissu_PA" id="selNissu_PA" size="1" class="selNum2" style="margin-right:2px">
		<%	Call csMakeNumberListStep(1, 31, 1, 2, cfZeroFmt(cstr(rValue),2), null, false) %>
		<option value= "62" <% If cstr(rValue) = "62" Then Response.Write("selected") End If%>>62</option>
	</select>日以前は修正不可
<%
end sub
%>

<%
Sub asMakehtml_DatePtn(rValue)
'************************************************************************
'*	関数名			: asMakehtml_DatePtn 
'*	機能概要		: Html部品作成（詳細設定社員部：日付指定時）
'*	引数			: rValue　設定日付
'*	備考			:
'*	更新履歴		: Rev 11.12.14 新規作成 by 高木
'************************************************************************

Dim xSysDate	'ｼｽﾃﾑ日付
Dim xYear		'年
Dim xMonth		'月
Dim xDay		'日
Dim xTitle		'ﾀｲﾄﾙ
	
	'年月日ｾｯﾄ
	xSysDate	= cfSetDatetime
	xYear		= Year(xSysDate)
	xMonth		= Month(xSysDate)
    xDay		= Day(xSysDate)
    
	xTitle = "詳細設定(社員)"
%>
		<select name="selYear" id="idYear" size="1" class="selNum4" style="margin-right:2px">
			<%	Call csMakeNumberListStep(xYear -1, xYear, 1, 4, cfZeroFmt(Year(rValue),4), null, false) %>
		</select>年
		<select name="selMonth" id="idMonth" size="1" class="selNum2" style="margin-right:2px">
			<%	Call csMakeNumberListStep(1, 12, 1, 2, cfZeroFmt(Month(rValue),2), null, false) %>
		</select>月
		<select name="selDay" id="idDay" size="1" class="selNum2" style="margin-right:2px">
			<%	Call csMakeNumberListStep(1, 31, 1, 2, cfZeroFmt(Day(rValue),2), null, false) %>
		</select>日
		<% '--- ｶﾚﾝﾀﾞｰ画像 %>
		<img id="idCalender1" src="<%=G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します" style="margin-left:2px"
		 onclick="csSetCalender('idYear', 'idMonth', 'idDay', '<%= xTitle %>', null, null, '<%= xYear - 1 %>', '<%= xYear%>', 100, 180);">
		<img id="idCalender2" src="<%=G_CON_IMG_CALENDER_DIS%>" class="imgCalender" style="display:none">
		<br>以前は修正不可

<%
end sub
%>

<%
Sub asMakehtml_DatePtn_PA(rValue)
'************************************************************************
'*	関数名			: asMakehtml_DatePtn_PA 
'*	機能概要		: Html部品作成（詳細設定PA部：日付指定時）
'*	引数			: rValue　設定日付
'*	備考			:
'*	更新履歴		: Rev 11.12.14 新規作成 by 高木
'************************************************************************

Dim xSysDate	'ｼｽﾃﾑ日付
Dim xYear		'年
Dim xMonth		'月
Dim xDay		'日
Dim xTitle		'ﾀｲﾄﾙ
	
	'年月日ｾｯﾄ
	xSysDate	= cfSetDatetime
	xYear		= Year(xSysDate)
	xMonth		= Month(xSysDate)
    xDay		= Day(xSysDate)
    
	xTitle = "詳細設定(PA)"

%>
		<select name="selYear_PA" id="idYear_PA" size="1" class="selNum4" style="margin-right:2px">
			<%	Call csMakeNumberListStep(xYear -1, xYear, 1, 4, cfZeroFmt(Year(rValue),4), null, false) %>
		</select>年
		<select name="selMonth_PA" id="idMonth_PA" size="1" class="selNum2" style="margin-right:2px">
			<%	Call csMakeNumberListStep(1, 12, 1, 2, cfZeroFmt(Month(rValue),2), null, false) %>
		</select>月
		<select name="selDay_PA" id="idDay_PA" size="1" class="selNum2" style="margin-right:2px">
			<%	Call csMakeNumberListStep(1, 31, 1, 2, cfZeroFmt(Day(rValue),2), null, false) %>
		</select>日
		<% '--- ｶﾚﾝﾀﾞｰ画像 %>
		<img id="idCalender1_PA" src="<%=G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します" style="margin-left:2px"
		 onclick="csSetCalender('idYear_PA', 'idMonth_PA', 'idDay_PA', '<%= xTitle %>', null, null, '<%= xYear - 1 %>', '<%= xYear%>', 100, 180);">
		<img id="idCalender2_PA" src="<%=G_CON_IMG_CALENDER_DIS%>" class="imgCalender" style="display:none">
		<br>以前は修正不可

<%
end sub
%>
