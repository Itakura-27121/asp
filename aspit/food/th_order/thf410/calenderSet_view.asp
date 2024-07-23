<!-- calenderSet_view.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: calenderSet_view.asp
'*	機能概要		: カレンダー設定画面のHTML
'*	備考			: 
'*	更新履歴		: Rev 12.10.22  新規作成 by tamura
'*	           		: Rev 14.2.14   文言修正(予測納品⇒発注量計算) by tamura
'*                  : Rev 15.1.5    No.14_040 新受発注対応 by 安田
'*                  : Rev 24.7.22  V2A9-856 iOS17・Android13対応（s-1248）by 高栁
'************************************************************************

Sub asMakeHtml_CalenderSet()
'************************************************************************
'*  関数名　　: Sub asMakeHtml_CalenderSet()
'*  機能概要　: カレンダー設定画面の表示
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴  : Rev 12.10.22 新規作成 by tamura
'*            : Rev 15.1.5   No.14_040 新受発注対応 by 安田
'*            : Rev 24.7.22  V2A9-856 iOS17・Android13対応（s-1248）by 高栁
'************************************************************************

Dim xLastMonth	'先月ボタン表示名
Dim xNextMonth	'来月ボタン表示名

Dim xIdx
Dim xFirstDate
Dim xFirstDayWeek	'選択月の1日の曜日(数値)
Dim xLastDate		'選択月の末日(date)
Dim xLastDay		'選択月の末日(day)

Dim xStrCal			'選択カレンダー選択文字列 参照or予測
Dim xStrFromTo		'開始or終了カレンダー選択フラグ 0:開始 1:終了
Dim xSelDate		'選択日
Dim xSelMonth		'選択月
Dim xSelYear		'選択年
Dim xEndFlg			'終了フラグ
Dim	xDateIdx		'日にちカウント
Dim xStrColUp		'先頭列の文字↑(棚卸実施 or 売上予算)
Dim xStrSuryoUp		'日にち部分↑の棚卸実施 or 売上予算
Dim xStrColLow		'先頭列の文字↓(売上実績 or "")
Dim xStrSuryoLow	'日にち部分↓の売上実績

Dim xIndex
Dim xTotyuTanaoroshiJissekiIndex
Dim xTotyuUriageJissekiIndex
Dim xTotyuUriageYosaniIndex
Dim xWeekClass
Dim xSelDateFlg		'選択可能日付 0:選択不可 1:選択可
Dim xClass

Dim apintBackMonthDisableFlg	'先月画像 0:表示 1:非表示
Dim apintNextMonthDisableFlg	'来月画像 0:表示 1:非表示
Dim xBackControlMonthDate
Dim xBackControlMonthYear
Dim xStrBackControlMonthYearMonth
Dim xNextControlMonthDate
Dim xNextControlMonthYear
Dim xStrNextControlMonthYearMonth

	if isDate(apintSelYear & "/" & apintSelMonth & "/" & apintSelDay)  then
		xSelDate = cDate(apintSelYear & "/" & apintSelMonth & "/" & apintSelDay) 
	end if
	xFirstDate = cDate(apintSelYear & "/" & apintSelMonth & "/01") 
	xFirstDayWeek = WeekDay(xFirstDate)
	
	xLastDate = DateSerial(Year(xFirstDate), Month(xFirstDate) + 1, 0)
	xLastDay = Day(xLastDate)
	
	xSelYear = Year(xFirstDate)
	xSelMonth = Month(xFirstDate)
	
	select case xSelMonth
		case 1:
			xLastMonth = 12
			xNextMonth = 2
		case 12:
			xLastMonth = 11
			xNextMonth = 1
		case else
			xLastMonth = xSelMonth -1
			xNextMonth = xSelMonth +1
	end select
	
	if apintSelCalender = 0 then
		xStrCal = "参照"
		xStrColUp = "棚卸実施"
		xStrColLow = "売上実績"
	else
		xStrCal = "計算"
		xStrColUp = "売上予算"
		xStrColLow = "&nbsp;"
	end if

	if apintSelFromTo = 0 then
		xStrFromTo = "開始"
	else
		xStrFromTo = "終了"
	end if

	if apintSelCalender = 0 then
	'参照期間
		'前月画像表示判断
		xBackControlMonthDate = dateadd("yyyy",-1,cfSetDatetime()) 
		xBackControlMonthYear = Year(xBackControlMonthDate)
		xStrBackControlMonthYearMonth = xBackControlMonthYear & "/01"
		if xStrBackControlMonthYearMonth >= right("0000" & apintSelYear,4) & "/" & right("00" & apintSelMonth,2) then
			apintBackMonthDisableFlg = 1
		else
			apintBackMonthDisableFlg = 0
		end if
		'来月画像表示判断
		xNextControlMonthDate = cfSetDatetime() 
		xNextControlMonthYear = Year(xNextControlMonthDate)
		xStrNextControlMonthYearMonth = right("0000" & xNextControlMonthYear,4) & "/" & right("00" & Year(xBackControlMonthDate),2)
		if xStrNextControlMonthYearMonth <= right("0000" & apintSelYear,4) & "/" & right("00" & apintSelMonth,2) then
			apintNextMonthDisableFlg = 1
		else
			apintNextMonthDisableFlg = 0
		end if
	else
	'予測期間
		'前月画像表示判断
		xBackControlMonthDate = cfSetDatetime() 
		xBackControlMonthYear = Year(xBackControlMonthDate)
		xStrBackControlMonthYearMonth = right("0000" & xBackControlMonthYear,4) & "/" & right("00" & Month(xBackControlMonthDate),2)
		if xStrBackControlMonthYearMonth >= right("0000" & apintSelYear,4) & "/" & right("00" & apintSelMonth,2) then
			apintBackMonthDisableFlg = 1
		else
			apintBackMonthDisableFlg = 0
		end if
		'来月画像表示判断
		xNextControlMonthDate = dateadd("yyyy",1,cfSetDatetime()) 
		xNextControlMonthYear = Year(xNextControlMonthDate)
		xStrNextControlMonthYearMonth = xNextControlMonthYear & "/12"
		if xStrNextControlMonthYearMonth <= right("0000" & apintSelYear,4) & "/" & right("00" & apintSelMonth,2) then
			apintNextMonthDisableFlg = 1
		else
			apintNextMonthDisableFlg = 0
		end if
	end if
%>
<style type="text/css" media="all">
.backGround {
	background-color:white;
}
.noneday {

}
.day {
	height:20px;
    text-align: center;
	background:linear-gradient(to bottom, floralwhite, antiquewhite);
	background: -webkit-gradient(linear, left top, left bottom, from(floralwhite), to(antiquewhite));
	background:-moz-linear-gradient(floralwhite, antiquewhite);
	//filter:progid:DXImageTransform.Microsoft.Gradient(Enabled=1,GradientType=0,StartColorStr=floralwhite,EndColorStr=antiquewhite);alpha(opacity=70);
	-ms-filter: "progid:DXImageTransform.Microsoft.gradient(Enabled=1,GradientType=0,StartColorStr=floralwhite, EndColorStr=antiquewhite);alpha(opacity=70)";
	opacity:0.7;
	color:black;
}
.day_select{
	cursor: pointer;
	border: 0px;
}
.day_field {
    height:24px;
	font-size:13px;
}
.dayHead {
	height:20px;
    color: white;
    vertical-align: middle;
	background:linear-gradient(to bottom, blue, darkblue);
	background: -webkit-gradient(linear, left top, left bottom, from(blue), to(darkblue));
	background:-moz-linear-gradient(blue, darkblue);
	//filter:progid:DXImageTransform.Microsoft.Gradient(Enabled=1,GradientType=0,StartColorStr=blue,EndColorStr=darkblue);alpha(opacity=70);
	-ms-filter: "progid:DXImageTransform.Microsoft.gradient(Enabled=1,GradientType=0,StartColorStr=blue, EndColorStr=darkblue);alpha(opacity=70)";
}
.daySample {
	height:20px;
    text-align: center;
	background:linear-gradient(to bottom, floralwhite, antiquewhite);
	background: -webkit-gradient(linear, left top, left bottom, from(floralwhite), to(antiquewhite));
	background:-moz-linear-gradient(floralwhite, antiquewhite);
	//filter:progid:DXImageTransform.Microsoft.Gradient(Enabled=1,GradientType=0,StartColorStr=floralwhite,EndColorStr=antiquewhite);alpha(opacity=70);
	-ms-filter: "progid:DXImageTransform.Microsoft.gradient(Enabled=1,GradientType=0,StartColorStr=floralwhite, EndColorStr=antiquewhite);alpha(opacity=70)";
	opacity:0.7;
	color:black;
}
.pointerCss{
	cursor: pointer;
}
</style>
<%call asJavaScript_calenderSet()%>
<form name="frmCalenderSet">
	
	<table border="0" align="center">
		<tr height="90%">
			<td class="backGround" width="90%">
				<table align="center" valign="middle">
					<tr>
						<td width="100%">
							<table width="100%">
								<tr valign="bottom">
									<td>
										<span style="color:red;"><span style="font-weight: bold"><%=xStrCal%>期間</span>の<span style="font-weight: bold"><%=xStrFromTo%>日</span>を選択してください。</span>
									</td>
									<td align="right">
										<img src="../../common_t/images/button/CloseLayer.gif" class="img_button PopupCloser" onclick="cfClosePopup();" WIDTH="87" HEIGHT="21">
									</td>
								</tr>
							</table>
						</td>
					</tr>
					<tr>
						<td width="100%" align="center">
							<table width="100%" class="tbl_radius tbl_shadow tbl_border">
								<tr class="TrBody">
									<td nowrap align="center" width="100%">
										<table width="100%" align="center">
											<tr>
											<%if apintBackMonthDisableFlg = 0 then%>
												<td align="center" class="pointerCss" width="20%" onclick="asMonthSet(<%=apintSelCalender%>,<%=apintSelFromTo%>,<%=apintSelYear%>,<%=apintSelMonth%>,<%=apintSelDay%>,0,<%=request("hidDoubleCalUpFlg")%>);">
													<img src="../../common_t/images/calender/mark_dblback.gif" class="CalenderNext" WIDTH="40" HEIGHT="40">
												</td>
											<%else%>
												<td align="center" width="20%">
													&nbsp;
												</td>
											<%end if%>
												<td align="center" style="font-weight:bold;font-size:20px;">
													<%=xSelYear%>年&nbsp;<%=xSelMonth%>月
												</td>
											<%if apintNextMonthDisableFlg = 0 then%>
												<td align="center" class="pointerCss" width="20%" onclick="asMonthSet(<%=apintSelCalender%>,<%=apintSelFromTo%>,<%=apintSelYear%>,<%=apintSelMonth%>,<%=apintSelDay%>,1,<%=request("hidDoubleCalUpFlg")%>);">
													<img src="../../common_t/images/calender/mark_dblnext.gif" class="CalenderNext" WIDTH="40" HEIGHT="40">
												</td>
											<%else%>
												<td align="center" width="20%">
													&nbsp;
												</td>
											<%end if%>
											</tr>
										</table>
									</td>
								</tr>
								<tr>
									<td>
										<table width="100%" border="1" cellspacing="0" cellpadding="0">
											<tr>
												<%for xIdx = 1 to 7%>
													<%select case xIdx
														case 1
															xWeekClass = "sunday"
														case 7
															xWeekClass = "saturday"
														case else
															xWeekClass = "weekday"
													end select%>
															
													<td align="center" class="<%=xWeekClass%>">
														<%=asGetWeekDay(xIdx)%>
													</td>
												<%next%>
											</tr>
										</table>
									</td>
								</tr>
								
								<tr>
									<td width="100%">
										<table width="100%" border="1" cellspacing="0" cellpadding="0">
											<tr>
										
								<%xDateIdx = 1
								xTotyuTanaoroshiJissekiIndex = 0
								xTotyuUriageJissekiIndex = 0
								xTotyuUriageYosaniIndex = 0
								%>
								<%'終了フラグ
									xEndFlg = 0%>
						<%'カレンダー日にち部分%>
								<%for xIdx = 1 to 42%>
									<%if xEndFlg = 0 then%>
	<%'売上・棚卸データ設定処理(始)==============================
	if apintSelCalender = 0 then
		'棚卸実施
		xStrSuryoUp = ""
		xSelDateFlg = 0
		xClass = ""
		if aplngTanaoroshiJissekiCnt > 0 then
			for xIndex = xTotyuTanaoroshiJissekiIndex to Ubound(apstrTanaoroshiJissekiData,2)
				if xDateIdx = cint(right(apstrTanaoroshiJissekiData(0,xIndex),2)) then
					if (xIdx < xFirstDayWeek) or (xDateIdx > xLastDay) then
					'日付空部分
						xStrSuryoUp = "&nbsp;"
					else
						xStrSuryoUp = "○"
						xSelDateFlg = 1
						xClass = "day_select"
					end if
					xTotyuTanaoroshiJissekiIndex = xIndex
					exit for
				else
					if xDateIdx < cint(right(apstrTanaoroshiJissekiData(0,xIndex),2)) then
						exit for
					end if
				end if
			next
		end if
										
		'売上実績
		xStrSuryoLow = ""
		if aplngUriageJissekiCnt > 0 then
			for xIndex = xTotyuUriageJissekiIndex to Ubound(apstrUriageJissekiData,2)
				if xDateIdx = cint(right(apstrUriageJissekiData(0,xIndex),2)) then
					if (xIdx < xFirstDayWeek) or (xDateIdx > xLastDay) then
					'日付空部分
						xStrSuryoLow = "&nbsp;"
					else
						'カンマ区切りにフォーマット (小数点はDBで四捨五入済)
						xStrSuryoLow = FormatNumber( apstrUriageJissekiData(1,xIndex), False, False, False, True )
					end if
					xTotyuUriageJissekiIndex = xIndex
					exit for
				else
					if xDateIdx < cint(right(apstrUriageJissekiData(0,xIndex),2)) then
						exit for
					end if
				end if
			next
		end if
	else
		'売上予測
		xStrSuryoUp = ""
		xSelDateFlg = 1
		xClass = "day_select"
		if aplngUriageYosanCnt > 0 then
			for xIndex = xTotyuUriageYosaniIndex to Ubound(apstrUriageYosanData,2)
				if xDateIdx = cint(right(apstrUriageYosanData(0,xIndex),2)) then
					if (xIdx < xFirstDayWeek) or (xDateIdx > xLastDay) then
					'日付空部分
						xStrSuryoUp = "&nbsp;"
					else
						'カンマ区切りにフォーマット (小数点はDBで四捨五入済)
						xStrSuryoUp = FormatNumber( apstrUriageYosanData(1,xIndex), False, False, False, True )
					end if
					xTotyuUriageYosaniIndex = xIndex
					exit for
				else
					if xDateIdx < cint(right(apstrUriageYosanData(0,xIndex),2)) then
						exit for
					end if
				end if
			next
		end if
	end if
	'売上・棚卸データ設定処理(終)==============================
									
										%>
										<td style="width:12%;">
											<%if (xIdx < xFirstDayWeek) or (xDateIdx > xLastDay) then%>
											<table class="noneday" width="100%">
													<tr>
														<td>
															&nbsp;
														</td>
													</tr>
													<tr>
														<td class=day_field
                                                            <%if apintSelCalender = 1 then%>
                                                            style="height:40px;"
															<%end if%>>
															&nbsp;
														</td>
													</tr>
													<%if apintSelCalender = 0 then%>
													<tr>
														<td>
															&nbsp;
														</td>
													</tr>
													<%end if%>
											</table>
											<%else%>
											<div <%if xSelDateFlg = 1 then%>onclick="asSetDateToDocument(<%=xDateIdx%>)" <%end if%>>
												<table class="day <%=xClass%>" width="100%">
													<tr>
														<td class="dayHead">
															<%=xDateIdx%>
														</td>
														<%'日にちカウントアップ%>
														<%xDateIdx = xDateIdx +1%>
													</tr>
													<tr>
														<td class="day_field" 
                                                            <%if apintSelCalender = 1 then%>
															style="height:40px;text-align:right;"
															<%end if%>>
															<%'実績or予算↑%>
															&nbsp;<%=xStrSuryoUp%>
														</td>
													</tr>
													<%if apintSelCalender = 0 then%>
													<tr>
														<td class="day_field" style="height:26px;">
															<%'実績or予算↓%>
															&nbsp;<%=xStrSuryoLow%>
														</td>								
													</tr>
													<%end if%>
												</table>
											</div>
											<%end if%>
										</td>
										
										<%'改行(終了)判断%>
										<%if xIdx mod 7 = 0 then%>
											<%if xDateIdx <= xLastDay then%>
												</tr><tr align="center">
											<%else%>
												</tr>
												<%'終了フラグセット%>
												<%xEndFlg=1%>
											<%end if%>
										<%end if%>
									<%end if%>
								<%next%>
								</table>
							</td>
						</tr>
					</table>
				</td>
			</tr>
			<tr>
				<td width="100%">
					<table width="100%">
						<tr valign="top">
							<td align="left">
								<table>
									<tr>
										<td>
												<table class="daySample" border="1" cellspacing="0" cellpadding="0">
													<tr>
														<td class="dayHead" align="center">
															日
														</td>
													</tr>
													<tr>
														<td <%if apintSelCalender = 1 then%>
																style="height:40px;"
															<%end if%> align="center">
															<%=xStrColUp%>
														</td>
													</tr>
													<%if apintSelCalender = 0 then%>
													<tr>
														<td align="center">
															<%=xStrColLow%>
														</td>						
													</tr>
													<%end if%>
												</table>
										</td>
										</tr>
									</table>
							</td>
							<td align="right">
								売上(千円)
							</td>
						</tr>
					</table>
				</td>
			</tr>
		</table>				
		</td>
		</tr>
	</table>
</form>

<%
End Sub
%>

<%
Sub asMake_MessageHtml_Height(ByVal vMessage, ByVal vHeight)
'************************************************************************
'*	関数名			: Sub asMake_MessageHtml
'*	機能概要		: メッセージ画面のHTML作成
'*	引数			: ByVal vMessage メッセージ
'*					: ByVal vHeight 高さ
'*	備考			:
'*  更新履歴        : Rev 12.10.22 新規作成 by tamura
'************************************************************************

%>
<div class="divMessageHtmlBlock">
	<table width="90%" height="<% = vHeight %>">
	<tr>
		<td width="90%" height="<% = vHeight %>" align="center" valign="middle">
			<span class="forMessage"><% = vMessage %></span>
		</td>
	</tr>
	</table>
</div>
<%
End Sub
%>