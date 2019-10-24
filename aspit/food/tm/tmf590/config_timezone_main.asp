<!-- config_timezone_main -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE
'************************************************************************
%>
<%
'************************************************************************
'*	ファイル名		: config_timezone_main.asp
'*	版数			: 001
'*	機能概要		: 単価時間帯設定画面表示
'*	備考			:
'*	更新履歴		: 2011/04/28 Rev 11.4.28  版数を001とする by 吉村
'*	　　　　		: Rev 11.12.14 新勤怠管理対応（初期設定～クリア 追加） by 高木
'*	　　　　　　	: Rev 15.8.10  部署管理単位項目と時間表示方法項目の追加 by 力久
'*	　　　　　　	: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
Dim xBegin			'単価時間適用日付
Dim xBegin_Year		'単価時間適用日付(年)
Dim xBegin_Month	'単価時間適用日付(月)
Dim xBegin_Day		'単価時間適用日付(日)
Dim xLimitYearF		'カレンダーの年FROM
Dim xLimitYearT		'カレンダーの年TO

Dim xTekiyoKbnHeader	'適用区分ごとのヘッダ
Dim xTanka_OverUpNum	'残業UP設定
Dim xTanka_OverUpKbn	'残業UP設定区分
Dim xTanka_BaseUpNum	'基本単価UP設定
Dim xTanka_BaseUpKbn	'基本単価UP設定区分
Dim xSpecialUpKbn		'特定単価UP区分
Dim xDateFrom			'特殊日付FROM
Dim xDateTo				'特殊日付TO
Dim xDateFrom_Month		'特殊日付FROM(月)
Dim xDateFrom_Day		'特殊日付FROM(日)
Dim xDateTo_Month		'特殊日付TO(月)
Dim xDateTo_Day			'特殊日付TO(日)

Dim xTanka_Time			'単価1～4開始時間
Dim xTanka_UpNum		'単価1～4UP設定
Dim xTanka_UpKbn		'単価1～4UP設定区分
Dim xTanka_Night		'深夜区分1～4
Dim xTanka_Hour			'単価1～4開始時間(時)
Dim xTanka_Minute		'単価1～4開始時間(分)

Dim xTekiyoKbn
Dim xDummyYear
Dim xRow
Dim xNoSelect

	If CLng(apTankaTimeTekiyoFlg) = 1 Then
		xBegin = cfNullToDefault(apTankaTimeTekiyoDate, "/NOSELECT/NOSELECT")
		Call csConvertDateToYMD(xBegin, xBegin_Year, xBegin_Month, xBegin_Day)
		xLimitYearF = cfNullToDefault(xBegin_Year, "null")
		xLimitYearT = Left(cfSetDatetime(), 4)
	End If

%>
<form action="config_timezone.asp" method="post" name="frmMain" id="frmMain" onsubmit="return false">
	<table width="680px" cellpadding="0" cellspacing="0">
	<tr>
		<td>
			<table id="tblChoice" width="300px" class="tbl_radius tbl_shadow tbl_border">
			<tr>
				<td class="cell_header cell_center" nowrap><% = apstrName %></td>
			</tr>
			</table>
		</td>
		<td>
			<%	If CLng(apTankaTimeTekiyoFlg) = 1 Then %>
			<input type="text" id="txtBegin_Year" name="txtBegin_Year" class="txtNum4"
			 value="<% = xBegin_Year %>" maxlength="4" />年
			<select id="selBegin_Month" name="selBegin_Month" size="1" class="selNum2">
				<%	Call csMakeNumberList(1, 12, 2, xBegin_Month, "NOSELECT") %>
			</select>月
			<select id="selBegin_Day" name="selBegin_Day" size="1" class="selNum2">
				<%	Call csMakeNumberList(1, 31, 2, xBegin_Day, "NOSELECT") %>
			</select>日
			<img src="<% = G_CON_IMG_CALENDER %>" id="imgCalender" alt="単価時間適用日付" class="img_button"
			 onclick="csSetCalender('txtBegin_Year', 'selBegin_Month', 'selBegin_Day', '単価時間適用日付', '<% = apTankaTimeTekiyoDate %>', null, <% = xLimitYearF %>, <% = xLimitYearT %>, 180, 340)" />　より適用
			<%	Else %>
			<input type="hidden" id="txtBegin_Year" name="txtBegin_Year" value="" />
			<input type="hidden" id="selBegin_Month" name="selBegin_Month" value="NOSELECT" />
			<input type="hidden" id="selBegin_Day" name="selBegin_Day" value="NOSELECT" />
			<%	End If %>
		</td>
		<td class="cell_right">
			<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" id="imgReset" alt="入力リセット" class="img_right img_button" />
		</td>
	</tr>
	</table>
	<div style="height: 5px;"></div>
	<%'メインテーブル%>
	<table id="tblMain" width="680px" class="tbl_radius tbl_shadow tbl_border">

<%
	For Each xTekiyoKbn in apTekiyoKbnList
		'適用区分ごとのヘッダ
		Select Case xTekiyoKbn
		Case P_CON_TEKIYO_KBN_BASE
			xTekiyoKbnHeader = "◆基本設定"
		Case P_CON_TEKIYO_KBN_SAT
			xTekiyoKbnHeader = "◆土曜日"
		Case P_CON_TEKIYO_KBN_SUN
			xTekiyoKbnHeader = "◆日・祝日"
		Case P_CON_TEKIYO_KBN_SP1
			xTekiyoKbnHeader = "◆ＳＰ１"
		Case P_CON_TEKIYO_KBN_SP2
			xTekiyoKbnHeader = "◆ＳＰ２"
		Case P_CON_TEKIYO_KBN_SP3
			xTekiyoKbnHeader = "◆ＳＰ３"
		End Select
		'残業設定
		xTanka_OverUpNum = cfZeroToNull(afGetOverUpNum(xTekiyoKbn))
		xTanka_OverUpKbn = afGetOverUpKbn(xTekiyoKbn)
		
		'基本単価UP設定 (基本設定以外)
		xTanka_BaseUpNum = cfZeroToNull(afGetBaseUpNum(xTekiyoKbn))
		xTanka_BaseUpKbn = afGetBaseUpKbn(xTekiyoKbn)
		xSpecialUpKbn = afGetSpecialUpKbn(xTekiyoKbn)
		
		'期間 (ＳＰ１～ＳＰ３のみ)
		xDummyYear = "2000"
		xDateFrom = afGetDateFrom(xTekiyoKbn)
		xDateTo = afGetDateTo(xTekiyoKbn)
		Call csConvertDateToYMD(xDummyYear & "/" & xDateFrom, xDummyYear, xDateFrom_Month, xDateFrom_Day)
		Call csConvertDateToYMD(xDummyYear & "/" & xDateTo, xDummyYear, xDateTo_Month, xDateTo_Day)
		xDateFrom_Month = cfNullToDefault(xDateFrom_Month, "NOSELECT")
		xDateFrom_Day = cfNullToDefault(xDateFrom_Day, "NOSELECT")
		xDateTo_Month = cfNullToDefault(xDateTo_Month, "NOSELECT")
		xDateTo_Day = cfNullToDefault(xDateTo_Day, "NOSELECT")
%>
	<tr><%'適用区分ごとのヘッダ%>
		<td class="cell_header" colspan="5" nowrap>
			<table width="100%">
			<tr>
				<td style="padding-left:300px;color:white;"><% = xTekiyoKbnHeader %></td>
				<td>
					<img src="<% = G_CON_IMG_BTN_INITIALSETTING %>" id="imgInitialSetting" onclick="afSinyaTime(<%= xTekiyoKbn %>);"
					 alt="初期設定" class="img_right img_button" />
				</td>
				<% If xTekiyoKbn <> P_CON_TEKIYO_KBN_BASE Then 
				'基本設定以外の区分に「複写、ｸﾘｱ」ﾎﾞﾀﾝを表示 %>
				<td>
					<img src="<% = G_CON_IMG_BTN_COPY_SHORT %>" id="imgCopy" onclick="afCpyTime(<%= xTekiyoKbn %>);"
					 alt="複写" class="img_right img_button" />
				</td>
				<td>
					<img src="<% = G_CON_IMG_BTN_CLEAR_SHORT %>" id="imgClear_<% = xTekiyoKbn %>" onclick="afClear(<%= xTekiyoKbn %>);"
					 alt="クリア" class="img_right img_button" />
				</td>
				<% End If %>
			</tr>
			</table>
		</td>
	</tr>

	<%	If xTekiyoKbn = P_CON_TEKIYO_KBN_SP1 Or xTekiyoKbn = P_CON_TEKIYO_KBN_SP2 Or xTekiyoKbn = P_CON_TEKIYO_KBN_SP3 Then %>
	<tr><%'期間 (ＳＰ１～ＳＰ３のみ) %>
		<td class="cell_header cell_center" nowrap>期間</td>
		<td class="cell_field" colspan="4" nowrap>
			<select id="selDateFrom_Month_<% = xTekiyoKbn %>" name="selDateFrom_Month_<% = xTekiyoKbn %>" size="1" class="selNum2">
				<%	Call csMakeNumberList(1, 12, 2, xDateFrom_Month, "NOSELECT") %>
			</select> 月
			<select id="selDateFrom_Day_<% = xTekiyoKbn %>" name="selDateFrom_Day_<% = xTekiyoKbn %>" size="1" class="selNum2">
				<%	Call csMakeNumberList(1, 31, 2, xDateFrom_Day, "NOSELECT") %>
			</select> 日
			～
			<select id="selDateTo_Month_<% = xTekiyoKbn %>" name="selDateTo_Month_<% = xTekiyoKbn %>" size="1" class="selNum2">
				<%	Call csMakeNumberList(1, 12, 2, xDateTo_Month, "NOSELECT") %>
			</select> 月
			<select id="selDateTo_Day_<% = xTekiyoKbn %>" name="selDateTo_Day_<% = xTekiyoKbn %>" size="1" class="selNum2">
				<%	Call csMakeNumberList(1, 31, 2, xDateTo_Day, "NOSELECT") %>
			</select> 日
		</td>
	</tr>
	<%	End If %>
	<%	If xTekiyoKbn <> P_CON_TEKIYO_KBN_BASE Then %>
	<tr><%'基本単価UP設定 (基本設定以外) %>
		<td class="cell_header cell_center" nowrap>基本単価UP設定</td>
		<td class="cell_field" colspan="4" nowrap>
			<input type="text" id="txtTankaBaseUpNum_<% = xTekiyoKbn %>" name="txtTankaBaseUpNum_<% = xTekiyoKbn %>"
			 value="<% = xTanka_BaseUpNum %>" maxlength="6" class="txtNum6" />
			<select id="selTankaBaseUpKbn_<% = xTekiyoKbn %>" name="selTankaBaseUpKbn_<% = xTekiyoKbn %>" size="1">
				<option value="0" <% = cfCompareToSelected(xTanka_BaseUpKbn, 0) %>>金額</option>
				<option value="1" <% = cfCompareToSelected(xTanka_BaseUpKbn, 1) %>>UP率</option>
			</select>
			<span style="width:50px"></span>
			<input type="checkbox" id="chkTankaSpecialUpKbn_<% = xTekiyoKbn %>" name="chkTankaSpecialUpKbn_<% = xTekiyoKbn %>"
			 value="1" <% = cfCompareToChecked(xSpecialUpKbn, 1) %>>
			<label for="chkTankaSpecialUpKbn_<% = xTekiyoKbn %>">従業員別特定単価(単価1～単価4)もUPを適用する</label>
		</td>
	</tr>
	<%	End If %>
	<tr><%'単価1～単価4のヘッダ %>
		<td width="100px" class="cell_header" nowrap>　</td>
		<td width="250px" class="cell_header cell_center" nowrap>時間帯</td>
		<td width="90px" class="cell_header cell_center" nowrap>深夜設定</td>
		<td width="120px" class="cell_header cell_center" nowrap>UP設定</td>
		<td width="120px" class="cell_header cell_center" nowrap>残業設定</td>
	</tr>
<%
		'単価1～4
		For xRow = 1 To 4
			xTanka_Time = afGetTankaTime(xTekiyoKbn, xRow)
			xTanka_UpNum = cfZeroToNull(afGetTankaUpNum(xTekiyoKbn, xRow))
			xTanka_UpKbn = afGetTankaUpKbn(xTekiyoKbn, xRow)
			xTanka_Night = afGetTankaNight(xTekiyoKbn, xRow)
			Call csConvertTimeToHM(xTanka_Time, xTanka_Hour, xTanka_Minute)
			xTanka_Hour = cfNullToDefault(xTanka_Hour, "NOSELECT")
			xTanka_Minute = cfNullToDefault(xTanka_Minute, "NOSELECT")
			
			if xTekiyoKbn = P_CON_TEKIYO_KBN_BASE and xRow = 1 then
				xNoSelect = Null
			else
				xNoSelect = "NOSELECT"
			end if
%>
	<tr><%'単価1～単価4 %>
		<td class="cell_header cell_center" nowrap>単価時間帯<% = xRow %></td>
		<td class="cell_field" nowrap>
			<select id="selTankaTime_Hour_<% = xTekiyoKbn %>-<% = xRow %>" name="selTankaTime_Hour_<% = xTekiyoKbn %>-<% = xRow %>" size="1"
			 onchange="asjOnChangeTankaTimeZone(<% = xTekiyoKbn %>);" class="selNum2">
				<%	Call csMakeNumberList2(0, 23, 2, xTanka_Hour, xNoSelect) %>
			</select> ：
			<select id="selTankaTime_Minute_<% = xTekiyoKbn %>-<% = xRow %>" name="selTankaTime_Minute_<% = xTekiyoKbn %>-<% = xRow %>" size="1"
			 onchange="asjOnChangeTankaTimeZone(<% = xTekiyoKbn %>);" class="selNum2">
				<%	Call csMakeNumberListStep(0, 45, 15, 2, xTanka_Minute, xNoSelect, True) %>
			</select> 
			<input type="hidden" id="hidTankaTime_Time_<% = xTekiyoKbn %>-<% = xRow %>" name="hidTankaTime_Time_<% = xTekiyoKbn %>-<% = xRow %>"
			 value="<% = xTanka_Time %>" />
			<label id="lblTankaTime_To_<% = xTekiyoKbn %>-<% = xRow %>"></label>
		</td>
		<td class="cell_field" nowrap>
			<select id="selTankaNight_<% = xTekiyoKbn %>-<% = xRow %>" name="selTankaNight_<% = xTekiyoKbn %>-<% = xRow %>" size="1" class="sel_100per">
				<option value="0" <% = cfCompareToSelected(xTanka_Night, 0) %>>　</option>
				<option value="1" <% = cfCompareToSelected(xTanka_Night, 1) %>>深夜</option>
			</select>
		</td>
		<td class="cell_field" nowrap>
			<input type="text" id="txtTankaUpNum_<% = xTekiyoKbn %>-<% = xRow %>" name="txtTankaUpNum_<% = xTekiyoKbn %>-<% = xRow %>"
			 value="<% = xTanka_UpNum %>" maxlength="6" class="txtNum6" />
			<select id="selTankaUpKbn_<% = xTekiyoKbn %>-<% = xRow %>" name="selTankaUpKbn_<% = xTekiyoKbn %>-<% = xRow %>" size="1">
				<option value="0" <% = cfCompareToSelected(xTanka_UpKbn, 0) %>>金額</option>
				<option value="1" <% = cfCompareToSelected(xTanka_UpKbn, 1) %>>UP率</option>
			</select>
		</td>
		<%	If xRow = 1 Then %>
		<td class="cell_field" rowspan="4" style="vertical-align: top;" nowrap>
			<input type="text" id="txtTankaOverUpNum_<% = xTekiyoKbn %>" name="txtTankaOverUpNum_<% = xTekiyoKbn %>"
			 value="<% = xTanka_OverUpNum %>" maxlength="6" class="txtNum6" />
			<select id="selTankaOverUpKbn_<% = xTekiyoKbn %>" name="selTankaOverUpKbn_<% = xTekiyoKbn %>" size="1">
				<option value="0" <% = cfCompareToSelected(xTanka_OverUpKbn, 0) %>>金額</option>
				<option value="1" <% = cfCompareToSelected(xTanka_OverUpKbn, 1) %>>UP率</option>
			</select>
		</td>
		<%	End If %>
	</tr>
<%
		Next
	Next
%>
	</table>

	<input type="hidden" id="hidTenpoCd" name="hidTenpoCd" value="<% = apstrTenpoCd %>" />
	<input type="hidden" id="hidName" name="hidName" value="<% = apstrName %>" />
	<input type="hidden" id="hidKeyCd" name="hidKeyCd" value="<% = apstrKeyCd %>" />
	
	<input type="hidden" id="hidStartMode" name="hidStartMode" value="<% = Request("hidStartMode") %>" />
	<input type="hidden" id="hidUpdate" name="hidUpdate" value="false" />
	<input type="hidden" id="hidDelete" name="hidDelete" value="false" />
	<input type="hidden" id="hidDummy_Year" name="hidDummy_Year" value="2004" />
</form>
