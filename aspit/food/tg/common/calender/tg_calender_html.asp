<!-- tg_calender_html.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : tg_calender_html.asp
'*  機能概要    : カレンダーのHTML作成処理
'*  備考        : 
'*  更新履歴    : Rev 14.7.15   No.13_023 アメイズ発注支援再構築・対応 新規作成  by 吉村
'************************************************************************


Sub csCreateHtml_TgCalender(ByVal vstrNengetsu, ByVal vintMinYear, ByVal vintMaxYear, ByVal vintWeekNum, _
							ByVal varrDayList, ByVal varrDateTblAttr, ByVal varrValue1List, ByVal varrValue2List, ByVal varrClickableList, _
							ByVal vstrText1, ByVal vstrText2, ByVal vstrMessage, ByVal vstrSecond)
'************************************************************************
'*  関数名      : Sub csCreateHtml_TgCalender()
'*  機能概要    : カレンダーHTML作成
'*  引数        : ByVal vstrNengetsu      : 年月
'*              : ByVal vintMinYear       : 最小年
'*              : ByVal vintMaxYear       : 最大年
'*              : ByVal vintWeekNum       : 週数
'*              : ByVal varrDayList       : 日のリスト（年月の範囲外マスは空文字）
'*              : ByVal varrDateTblAttr   : <table>タグ用属性リスト
'*              : ByVal varrValue1List    : 値1リスト（上段に表示する値）
'*              : ByVal varrValue2List    : 値2リスト（下段に表示する値）
'*              : ByVal varrClickableList : 押下可否2リスト(True/False)
'*              : ByVal vstrText1         : 下部説明（値1）
'*              : ByVal vstrText2         : 下部説明（値2）
'*              : ByVal vstrMessage       : 下部メッセージ
'*              : ByVal vstrSecond        : レイヤ上レイヤの場合"Second"、通常は空文字
'*  備考        : 
'*  更新履歴    : Rev 14.7.15   No.13_023 アメイズ発注支援再構築・対応 新規作成  by 吉村
'************************************************************************
Dim xWeekClass(7)
Dim xWeekName(7)
Dim xWeekIdx
Dim xDayIdx
Dim xTmpDay
Dim xIdx
	xWeekClass(1) = "sunday"
	xWeekClass(7) = "saturday"
	For xIdx = 2 To 6
		xWeekClass(xIdx) = "weekday"
	Next
	xWeekName(1) = "日"
	xWeekName(2) = "月"
	xWeekName(3) = "火"
	xWeekName(4) = "水"
	xWeekName(5) = "木"
	xWeekName(6) = "金"
	xWeekName(7) = "土"
%>
<div class="clearfix">
	<table width="100%" style="height:30px;">
	<tr>
		<td style="vertical-align:bottom;">
			<span class="headMessage left"><span class="calName">日付</span>を選択してください。</span>
		</td>
		<td style="vertical-align:top;">
			<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" class="img_button img_right PopupCloser<% = vstrSecond %>"
			 onclick="cfClosePopup<% = vstrSecond %>()">
		</td>
	</tr>
</div>
<table>
<tr>
	<td width="100%" align="center">
		<table width="100%" class="tbl_radius tbl_shadow tbl_border">
		<tr class="TrBody">
			<td nowrap align="center" width="100%">
				<table width="100%" align="center">
				<tr>
					<% If CInt(cfYear(vstrNengetsu)) > vintMinYear Or CInt(cfMonth(vstrNengetsu)) > 1 Then %>
					<td class="cell_center cell_hand cell_PrevMonth" width="20%">
						<img src="../../common_t/images/calender/mark_dblback.gif" class="CalenderNext">
					</td>
					<% Else %>
					<td width="20%">&nbsp;</td>
					<% End If %>
					<td class="cell_center cell_title_month" nowrap>
						<% = cfYear(vstrNengetsu) %>年 <% = cfMonth(vstrNengetsu) %>月
					</td>
					<% If CInt(cfYear(vstrNengetsu)) < vintMaxYear Or CInt(cfMonth(vstrNengetsu)) < 12 Then %>
					<td class="cell_center cell_hand cell_NextMonth" width="20%">
						<img src="../../common_t/images/calender/mark_dblnext.gif" class="CalenderNext">
					</td>
					<% Else %>
					<td width="20%">&nbsp;</td>
					<% End If %>
				</tr>
				</table>
			</td>
		</tr>
		<tr>
			<td>
				<table width="100%" border="1" cellspacing="0" cellpadding="0">
				<tr>
					<% For xIdx = 1 To 7 %>
					<td class="cell_center <% = xWeekClass(xIdx) %>">
						<% = xWeekName(xIdx) %>
					</td>
					<% Next %>
				</tr>
				</table>
			</td>
		</tr>
		<tr>
			<td width="100%">
				<table width="100%" border="1" cellspacing="0" cellpadding="0">
				<% For xWeekIdx = 1 To vintWeekNum %>
				<tr>
					<%
					For xIdx = 1 To 7
						xDayIdx = (xWeekIdx * 7) + xIdx - 7
						xTmpDay = varrDayList(xDayIdx)
					%>
					<td class="<% = cfIIf(varrClickableList(xDayIdx), "cell_setDate cell_hand", "") %>" style="width:40px;">
						<input type="hidden" class="hidDay" value="<% = cfIIf(varrClickableList(xDayIdx), vstrNengetsu & "/" & Right("00" & xTmpDay, 2), "") %>">
						<table <% = varrDateTblAttr(xDayIdx) %>>
						<% If xTmpDay = "" Then %>
						<tr>
							<td style="height:100%">
								&nbsp;
							</td>
						</tr>
						<% Else %>
						<tr>
							<td class="cell_dayHead"><% = xTmpDay %></td>
						</tr>
						<tr>
							<td class="cell_dayField"><% = cfNullToDefault(varrValue1List(xDayIdx), "&nbsp;") %></td>
						</tr>
						<tr>
							<td class="cell_dayField"><% = cfNullToDefault(varrValue2List(xDayIdx), "&nbsp;") %></td>
						</tr>
						<% End If %>
						</table>
					</td>
					<%
					Next
					%>
				</tr>
				<% Next %>
				</table>
			</td>
		</tr>
		</table>
	</td>
</tr>
</table>
<div class="clearfix" style="margin-top: 10px;">
	<table class="tbl_radius tbl_shadow tbl_border left">
	<tr>
		<td>
			<table class="tbl_day" width="100%" style="height:40px">
			<tr>
				<td class="cell_dayHead">日</td>
			</tr>
			<tr>
				<td class="cell_dayField"><% = vstrText1 %></td>
			</tr>
			<tr>
				<td class="cell_dayField"><% = vstrText2 %></td>
			</tr>
			</table>
		</td>
	</tr>
	</table>
	<div class="left" style="margin: 20px;">
		<% = vstrMessage %>
	</div>
</div>
<%
End Sub
%>
