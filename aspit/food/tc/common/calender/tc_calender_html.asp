<!-- tc_calender_html.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : tc_calender_html.asp
'*  機能概要    : カレンダーのHTML作成処理
'*  備考        : 
'*  更新履歴    : Rev 16.1.5   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************


Sub csCreateHtml_TgCalender(ByVal vstrNengetsu, ByVal vintMinYear, ByVal vintMinMonth, ByVal vintMaxYear, ByVal vintMaxMonth, ByVal vintWeekNum, _
							ByVal varrDayList, ByVal varrDayClassList, ByVal varrDateTblAttr, ByVal varrValue1List, ByVal varrValue2List, _
							ByVal varrClickableList, ByVal varrClickable1List, ByVal varrClickable2List, _
							ByVal vstrText1, ByVal vstrText2, ByVal vstrMessage, ByVal vstrSecond)
'************************************************************************
'*  関数名      : Sub csCreateHtml_TgCalender()
'*  機能概要    : カレンダーHTML作成
'*  引数        : ByVal vstrNengetsu       : 年月
'*              : ByVal vintMinYear        : 最小年月(年)
'*              : ByVal vintMinMonth       : 最小年月(月)
'*              : ByVal vintMaxYear        : 最大年月(年)
'*              : ByVal vintMaxMonth       : 最大年月(月)
'*              : ByVal vintWeekNum        : 週数
'*              : ByVal varrDayList        : 日のリスト（年月の範囲外マスは空文字）
'*              : ByVal varrDayClassList   : 日のCSSクラスのリスト（年月の範囲外マスは空文字）
'*              : ByVal varrDateTblAttr    : <table>タグ用属性リスト
'*              : ByVal varrValue1List     : 値1リスト（上段に表示する値）
'*              : ByVal varrValue2List     : 値2リスト（下段に表示する値）
'*              : ByVal varrClickableList  : 押下可否リスト(True/False)
'*              : ByVal varrClickable1List : 押下可否1リスト(True/False)
'*              : ByVal varrClickable2List : 押下可否2リスト(True/False)
'*              : ByVal vstrText1          : 下部説明（値1）
'*              : ByVal vstrText2          : 下部説明（値2）
'*              : ByVal vstrMessage        : 下部メッセージ
'*              : ByVal vstrSecond         : レイヤ上レイヤの場合"Second"、通常は空文字
'*  備考        : 
'*  更新履歴    : Rev 16.1.5   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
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
			<img src="<% cwStr(G_CON_IMG_BTN_CLOSE_LAYER) %>" alt="閉じる" class="img_button img_right PopupCloser<% cwStr(vstrSecond) %>"
			 onclick="cfClosePopup<% cwStr(vstrSecond) %>()">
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
					<% If CLng(cfYear(vstrNengetsu)) > vintMinYear Or CLng(cfMonth(vstrNengetsu)) > vintMinMonth Then %>
					<td class="cell_center cell_hand cell_PrevMonth" width="20%">
						<img src="../../common_t/images/calender/mark_dblback.gif" class="CalenderNext">
					</td>
					<% Else %>
					<td width="20%">&nbsp;</td>
					<% End If %>
					<td class="cell_center cell_title_month" nowrap>
						<% cwStr(cfYear(vstrNengetsu)) %>年 <% cwStr(cfMonth(vstrNengetsu)) %>月
					</td>
					<% If CLng(cfYear(vstrNengetsu)) < vintMaxYear Or CLng(cfMonth(vstrNengetsu)) < vintMaxMonth Then %>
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
					<td class="cell_center <% cwStr(xWeekClass(xIdx)) %>">
						<% cwStr(xWeekName(xIdx)) %>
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
					<td class="<% cwStr(cfIIf(varrClickableList(xDayIdx), "cell_setDate cell_hand", "")) %>" style="width:40px;">
						<input type="hidden" class="hidDay" value="<% cwStr(cfIIf(varrClickableList(xDayIdx) Or varrClickable1List(xDayIdx) Or varrClickable2List(xDayIdx), vstrNengetsu & "/" & Right("00" & xTmpDay, 2), "")) %>">
						<table <% Response.Write (varrDateTblAttr(xDayIdx)) %>>
						<% If xTmpDay = "" Then %>
						<tr>
							<td style="height:100%">
								&nbsp;
							</td>
						</tr>
						<% Else %>
						<tr>
							<td class="cell_dayHead <% cwStr(varrDayClassList(xDayIdx)) %>"><% cwStr(xTmpDay) %></td>
						</tr>
						<tr>
							<td class="cell_dayField<% cwStr(cfIIf(varrClickable1List(xDayIdx), " cell_setDateValue1 cell_hand", "")) %>"><% Response.Write cfNullToDefault(varrValue1List(xDayIdx), "&nbsp;") %></td>
						</tr>
						<tr>
							<td class="cell_dayField<% cwStr(cfIIf(varrClickable2List(xDayIdx), " cell_setDateValue2 cell_hand", "")) %>"><% Response.Write cfNullToDefault(varrValue2List(xDayIdx), "&nbsp;") %></td>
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
				<td class="cell_dayField"><% cwStr(vstrText1) %></td>
			</tr>
			<tr>
				<td class="cell_dayField"><% cwStr(vstrText2) %></td>
			</tr>
			</table>
		</td>
	</tr>
	</table>
	<div class="left" style="margin: 20px;">
		<% Response.Write(vstrMessage) %>
	</div>
</div>
<%
End Sub
%>
