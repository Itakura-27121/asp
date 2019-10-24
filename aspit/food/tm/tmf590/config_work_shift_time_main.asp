<!-- config_timezone_main -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE
'************************************************************************
%>
<%
'************************************************************************
'*	ファイル名		: config_work_shift_time_main.asp
'*	版数			: 001
'*	機能概要		: 勤怠シフト時間帯設定表示
'*	備考			:
'*	更新履歴		: Rev. 14.10.17 新規作成 by 藤本
'*	　　　　　　	: Rev 15.8.10  部署管理単位項目と時間表示方法項目の追加 by 力久
'*	　　　　　　	: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
Dim xRow

%>
<form action="config_work_shift_time.asp" method="post" name="frmMain" id="frmMain" onsubmit="return false">
	<table width="680px" cellpadding="0" cellspacing="0">
	<tr>
		<td colspan="2">
			<table id="tblChoice" width="300px" class="tbl_radius tbl_shadow tbl_border">
			<tr>
				<td class="cell_header cell_center" nowrap><% = apstrName %></td>
			</tr>
			</table>
		</td>
		<td class="cell_right">
			<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" id="imgReset" alt="入力リセット" class="img_right img_button" />
		</td>
	</tr>
	</table>
	<div style="height: 5px;"></div>
	<%'メインテーブル1 %>
	<table id="tblMain" width="680px" class="tbl_radius tbl_shadow tbl_border">

	<tr><%'ヘッダ %>
		<td width="100px" class="cell_header cell_center" nowrap>出力順</td>
		<td width="270px"class="cell_header cell_center" nowrap>時間帯名称</td>
		<td width="70px" class="cell_header cell_center" nowrap>時間帯略称</td>
		<td width="120px" class="cell_header cell_center" nowrap>開始時間</td>
		<td width="120px" class="cell_header cell_center" nowrap>終了時間</td>
	</tr>
	<% For xRow = 0 To 9 %>
	<tr>
		<td class="cell_header cell_center" nowrap><% = xRow+1 %></td>
		<td class="cell_field" nowrap>
			<input type="text" id="txtTimeZoneName_<% = xRow %>" name="txtTimeZoneName_<% = xRow %>"
			 value="<% = apWorkShiftTimeTbl(xRow*4+3,0) %>" maxlength="25" class="txt_100per" />
		</td>
		<td class="cell_field cell_center" nowrap>
			<input type="text" id="txtTimeZoneName_Ryaku_<% = xRow %>" name="txtTimeZoneName_Ryaku_<% = xRow %>"
			 value="<% = apWorkShiftTimeTbl(xRow*4+4,0) %>" maxlength="4" style="width: 40px;" />
		</td>
		<td class="cell_field" nowrap>
			<select id="selStartTime_Hour_<% = xRow %>" size="1" name="selStartTime_Hour_<% = xRow %>"
			 onchange="asjOnChangeWorkShiftTime();" class="selNum2">
			 	<% If( apWorkShiftTimeCnt > 0 )Then %>
					<%	Call csMakeNumberList2(0, 23, 2, Left(apWorkShiftTimeTbl(xRow*4+5,0),2) , "") %>
				<% Else %>
					<%	Call csMakeNumberList2(0, 23, 2, "" , "") %>
				<% End If %>
			</select> ：
			<select id="selStartTime_Minutes_<% = xRow %>" name="selStartTime_Minutes_<% = xRow %>" size="1"
			 onchange="asjOnChangeWorkShiftTime();" class="selNum2">
			 	<% If( apWorkShiftTimeCnt > 0 )Then %>
					<%	Call csMakeNumberListStep(0, 30, 30, 2, Right(apWorkShiftTimeTbl(xRow*4+5,0),2), "", True) %>
				<% Else %>
					<%	Call csMakeNumberListStep(0, 30, 30, 2,"", "", True) %>
				<% End If %>
			</select>
		</td>
		<td class="cell_field cell_center" nowrap>
		<span id="lblEndTime_Hour_Minutes_<% = xRow %>">
		</span>
		</td>
		<input type="hidden" id="hidStartTime_Hour_Minutes_<% = xRow %>" name="hidStartTime_Hour_Minutes_<% = xRow %>" value="<% = apWorkShiftTimeTbl(xRow*4+5,0) %>">
		<input type="hidden" id="hidEndTime_Hour_Minutes_<% = xRow %>" name="hidEndTime_Hour_Minutes_<% = xRow %>" value="<% = apWorkShiftTimeTbl(xRow*4+6,0) %>">
	</tr>
	<% Next %>
	</table>

	<div style="height: 30px;"></div>
	<%'メインテーブル2 %>
	<% If( apUriageTimeZoneCnt > 0 )Then %>
		<table id="tblMain" width="680px" class="tbl_radius tbl_shadow tbl_border">

		<tr><%'売上時間帯設定　（企業基本設定）ヘッダ %>
			<td class="cell_header cell_center" colspan="3" nowrap>売上時間帯設定　（<% = apUriageTimeZoneTbl(P_CON_URIAGE_TIME_TABLETITLE,0) %>）</td>
		</tr>
		<% For xRow = 0 To apUriageTimeZoneCnt - 1 %>
		<tr>
			<td width="100px" class="cell_header cell_center" nowrap><% = xRow+1 %></td>
			<td width="296px" class="cell_field cell_left" nowrap><% = apUriageTimeZoneTbl(P_CON_URIAGE_TIME_ZONENAME,xRow) %></td>
			<td width="284px"class="cell_field cell_center" nowrap>
			<% = RIGHT("0" & apUriageTimeZoneTbl(P_CON_URIAGE_TIME_START_HOUR,xRow),2) %>：<% = RIGHT("0" & apUriageTimeZoneTbl(P_CON_URIAGE_TIME_START_MINUTE,xRow),2) %>
			～<% = RIGHT("0" & apUriageTimeZoneTbl(P_CON_URIAGE_TIME_END_HOUR,xRow),2) %>：<% = RIGHT("0" & apUriageTimeZoneTbl(P_CON_URIAGE_TIME_END_MINUTE,xRow),2) %></td>
		</tr>
		<% Next %>
		</table>
	<% End If %>

	<input type="hidden" id="hidTenpoCd" name="hidTenpoCd" value="<% = apstrTenpoCd %>" />
	<input type="hidden" id="hidName" name="hidName" value="<% = apstrName %>" />
	<input type="hidden" id="hidKeyCd" name="hidKeyCd" value="<% = apstrKeyCd %>" />
	
	<input type="hidden" id="hidStartMode" name="hidStartMode" value="<% = Request("hidStartMode") %>" />
	<input type="hidden" id="hidUpdate" name="hidUpdate" value="false" />
	<input type="hidden" id="hidDelete" name="hidDelete" value="false" />
</form>
