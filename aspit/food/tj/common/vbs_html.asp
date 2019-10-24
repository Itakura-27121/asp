<%
'************************************************************************
'*  モジュール名	: TJ共通HTML関数
'*  機能概要		: 
'*  備考			: 
'*  更新履歴		: Rev 11.11.18 新規作成 by 田坂
'************************************************************************
%>
<!-- Rev 11.11.18 vbs_html.asp -->
<%
'************************************************************************
'*  関数名		: Sub csDateKikanHtml()
'*  機能概要	: 日付の期間ラジオボタンのHTMLを生成
'*  引数		: xInitVal : 初期選択値
'*  備考		:
'*  更新履歴	: Rev 11.11.18 新規作成 by 田坂
'************************************************************************
Sub csDateKikanHtml(xInitVal)
%>
<span id="idDateKikanArea">
	<input type="radio" value="1" name="rdoDateKikan" id="rdoDateKikan_1" <%= cfCompareToChecked(xInitVal, "1")%>>
    <label id="lblDateKikan_1" for="rdoDateKikan_1">単日指定</label>
	<input type="radio" value="2" name="rdoDateKikan" id="rdoDateKikan_2" <%= cfCompareToChecked(xInitVal, "2")%>>
    <label id="lblDateKikan_2" for="rdoDateKikan_2">範囲指定</label>
</span>
<%
End Sub

'************************************************************************
'*  関数名		: csDateHtml_Default
'*  機能概要	: 日付選択(FromTo)のHTMLを生成
'*  引数		: 無し
'*  備考		: 初期表示：システム日付
'*      		: 年選択肢：システム年前後1年
'*      		: 表示位置：Top:0,Left:0
'*  更新履歴	: Rev 11.11.21 新規作成 by 田坂
'************************************************************************
Sub csDateHtml_Default()
    Dim xSystemYear
    Dim xSystemMonth
    Dim xSystemDay

    'システム年月日を取得
    Call asGetSystemDate(xSystemYear,xSystemMonth,xSystemDay)

    Call csDateFromHtml(xSystemYear, xSystemYear, xSystemMonth, xSystemYear, xSystemMonth, xSystemDay, xSystemYear+1, xSystemYear-1, "''", 0, "日付指定From")
    Call csDateToHtml(xSystemYear, xSystemYear, xSystemMonth, xSystemYear, xSystemMonth, xSystemDay, xSystemYear+1, xSystemYear-1, 0, 0, "日付指定To")
End Sub

'************************************************************************
'*  関数名		: csDateFromHtml_Positioning
'*  機能概要	: 日付選択(From)のHTMLを生成(位置指定)
'*  引数		: vTop
'*      		: vLeft
'*  備考		: 初期表示：システム日付
'*      		: 年選択肢：システム年前後1年
'*  更新履歴	: Rev 11.12.1 新規作成 by 田坂
'************************************************************************
Sub csDateFromHtml_Positioning(Byval vTop,Byval vLeft)
    Dim xSystemYear
    Dim xSystemMonth
    Dim xSystemDay

    'システム年月日を取得
    Call asGetSystemDate(xSystemYear,xSystemMonth,xSystemDay)

    Call csDateFromHtml(xSystemYear, xSystemYear, xSystemMonth, xSystemYear, xSystemMonth, xSystemDay, xSystemYear+1, xSystemYear-1, vTop, vLeft, "日付指定From")
End Sub

'************************************************************************
'*  関数名		: csDateToHtml_Positioning
'*  機能概要	: 日付選択(To)のHTMLを生成(位置指定)
'*  引数		: vTop
'*      		: vLeft
'*  備考		: 初期表示：システム日付
'*      		: 年選択肢：システム年前後1年
'*  更新履歴	: Rev 11.12.1 新規作成 by 田坂
'************************************************************************
Sub csDateToHtml_Positioning(Byval vTop,Byval vLeft)
    Dim xSystemYear
    Dim xSystemMonth
    Dim xSystemDay

    'システム年月日を取得
    Call asGetSystemDate(xSystemYear,xSystemMonth,xSystemDay)

    Call csDateToHtml(xSystemYear, xSystemYear, xSystemMonth, xSystemYear, xSystemMonth, xSystemDay, xSystemYear+1, xSystemYear-1, vTop, vLeft, "日付指定To")
End Sub

Sub csDateFromHtml(xInitNendoY, xInitGatsudoY, xInitGatsudoM, xInitDayY, xInitDayM, xInitDayD, xCalenderMaxY, xCalenderMinY, xCalenderTop, xCalenderLeft, xCalenderTitle)
'************************************************************************
'*  関数名		: Sub csDateJyokenHtml()
'*  機能概要	: 日付選択(From)のHTMLを生成
'*  引数		: xInitNendoY    : 初期選択年(年度)
'*				: xInitGatsudoY  : 初期選択年(月度)
'*				: xInitGatsudoM  : 初期選択月(月度)
'*				: xInitDayY      : 初期選択年(日)
'*				: xInitDayM      : 初期選択月(日)
'*				: xInitDayD      : 初期選択日(日)
'*				: xCalenderMaxY  : カレンダー選択可能最大年
'*				: xCalenderMinY  : カレンダー選択可能最小年
'*				: xCalenderTop   : カレンダーTOP位置
'*				: xCalenderLeft  : カレンダーLEFT位置
'*				: xCalenderTitle : カレンダータイトル
'*  備考		:
'*  更新履歴	: Rev 11.11.18 新規作成 by 田坂
'************************************************************************
	Dim xIdx
%>
<script type="text/javascript">
<!--
agintTaCommon_InitNendoY_From   = '<%= xInitNendoY%>';
agintTaCommon_InitGatsudoY_From = '<%= xInitGatsudoY%>';
agintTaCommon_InitGatsudoM_From = '<%= Right("0" & xInitGatsudoM, 2)%>';
agintTaCommon_InitDayY_From     = '<%= xInitDayY%>';
agintTaCommon_InitDayM_From     = '<%= Right("0" & xInitDayM, 2)%>';
agintTaCommon_InitDayD_From     = '<%= Right("0" & xInitDayD, 2)%>';
agintTaCommon_CalendarMaxY_From = <%= xCalenderMaxY%>;
agintTaCommon_CalendarMinY_From = <%= xCalenderMinY%>;
//-->
</script>
<span id="idTargetKikanArea_From">
	<%'▽▽▽ 年 ▽▽▽ ※管理者ログイン時はテキスト入力%>
	<span id="idTargetKikanArea_From_Year">
		<%If Trim(CStr(Session("ComType"))) = "1" Then%>
		<input type="text" id="idFromYear" name="selFromYear" class="txtNum4" maxlength="4" value="" onchange="cfGetYoubi_From();">
		<%Else%>
		<select id="idFromYear" name="selFromYear" onchange="cfGetYoubi_From();">
		</select>
		<%End If%>
		<label>年</label>
	</span>
	<%'▽▽▽ 月 ▽▽▽%>
	<span id="idTargetKikanArea_From_Month">
		<select id="idFromMonth" name="selFromMonth" onchange="cfGetYoubi_From();">
			<%For xIdx = 1 To 12%>
			<option value="<%=Right("0" & xIdx, 2)%>"><%=xIdx%></option>
			<%Next%>
		</select>
		<label>月</label>
	</span>
	<%'▽▽▽ 日 ▽▽▽%>
	<span id="idTargetKikanArea_From_Day">
		<select id="idFromDay" name="selFromDay" onchange="cfGetYoubi_From();">
			<%For xIdx = 1 To 31%>
			<option value="<%=Right("0" & xIdx, 2)%>"><%=xIdx%></option>
			<%Next%>
		</select>日
		<font id="idFromYoubi"></font>&nbsp;
		<%'カレンダー%>
		<img id="idCalenderFrom1" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します" onclick="csSetCalender('idFromYear', 'idFromMonth', 'idFromDay', '<%= xCalenderTitle%>', '', cfGetYoubi_From, '<%=xCalenderMinY%>', '<%=xCalenderMaxY%>', <%= xCalenderTop%>, <%= xCalenderLeft%>);">
	</span>
	～	
</span>
<%
End Sub

Sub csDateToHtml(xInitNendoY, xInitGatsudoY, xInitGatsudoM, xInitDayY, xInitDayM, xInitDayD, xCalenderMaxY, xCalenderMinY, xCalenderTop, xCalenderLeft, xCalenderTitle)
'************************************************************************
'*  関数名		: Sub csDateToHtml()
'*  機能概要	: 日付選択(To)のHTMLを生成
'*  引数		: xInitNendoY    : 初期選択年(年度)
'*				: xInitGatsudoY  : 初期選択年(月度)
'*				: xInitGatsudoM  : 初期選択月(月度)
'*				: xInitDayY      : 初期選択年(日)
'*				: xInitDayM      : 初期選択月(日)
'*				: xInitDayD      : 初期選択日(日)
'*				: xCalenderMaxY  : カレンダー選択可能最大年
'*				: xCalenderMinY  : カレンダー選択可能最小年
'*				: xCalenderTop   : カレンダーTOP位置
'*				: xCalenderLeft  : カレンダーLEFT位置
'*				: xCalenderTitle : カレンダータイトル
'*  備考		:
'*  更新履歴	: Rev 11.11.18 新規作成 by 田坂
'************************************************************************
	Dim xIdx
%>
<script type="text/javascript">
<!--
agintTaCommon_InitNendoY_To   = '<%= xInitNendoY%>';
agintTaCommon_InitGatsudoY_To = '<%= xInitGatsudoY%>';
agintTaCommon_InitGatsudoM_To = '<%= Right("0" & xInitGatsudoM, 2)%>';
agintTaCommon_InitDayY_To     = '<%= xInitDayY%>';
agintTaCommon_InitDayM_To     = '<%= Right("0" & xInitDayM, 2)%>';
agintTaCommon_InitDayD_To     = '<%= Right("0" & xInitDayD, 2)%>';
agintTaCommon_CalendarMaxY_To = <%= xCalenderMaxY%>;
agintTaCommon_CalendarMinY_To = <%= xCalenderMinY%>;
//-->
</script>
<span id="idTargetKikanArea_To">
	<%'▽▽▽ 年 ▽▽▽ ※管理者ログイン時はテキスト入力%>
	<span id="idTargetKikanArea_To_Year">
		<%If Trim(CStr(Session("ComType"))) = "1" Then%>
		<input type="text" id="idToYear" name="selToYear" class="txtNum4" maxlength="4" value="" onchange="cfGetYoubi_To();">
		<%Else%>
		<select id="idToYear" name="selToYear" onchange="cfGetYoubi_To();">
		</select>
		<%End If%>
		<label>年</label>
	</span>
	<%'▽▽▽ 月 ▽▽▽%>
	<span id="idTargetKikanArea_To_Month">
		<select id="idToMonth" name="selToMonth" onchange="cfGetYoubi_To();">
			<%For xIdx = 1 To 12%>
			<option value="<%=Right("0" & xIdx, 2)%>"><%=xIdx%></option>
			<%Next%>
		</select>
		<label>月</label>
	</span>
	<%'▽▽▽ 日 ▽▽▽%>
	<span id="idTargetKikanArea_To_Day">
		<select id="idToDay" name="selToDay" onchange="cfGetYoubi_To();">
			<%For xIdx = 1 To 31%>
			<option value="<%=Right("0" & xIdx, 2)%>"><%=xIdx%></option>
			<%Next%>
		</select>日
		<font id="idToYoubi"></font>&nbsp;
		<%'カレンダー%>
		<img id="idCalenderTo1" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します" onclick="csSetCalender('idToYear', 'idToMonth', 'idToDay', '<%= xCalenderTitle%>', '', cfGetYoubi_To, '<%=xCalenderMinY%>', '<%=xCalenderMaxY%>', <%= xCalenderTop%>, <%= xCalenderLeft%>);">
		<img id="idCalenderTo2" src="<%=G_CON_IMG_CALENDER_DIS%>" class="imgCalender img_nodisp">
	</span>
</span>
<%
End Sub

'************************************************************************
'*  関数名		: asGetSystemDate
'*  機能概要	: システム年月日を取得
'*  引数		: rYear
'*  引数		: rMonth
'*  引数		: rDay
'*  備考		: 
'*  更新履歴	: Rev 11.12.1 新規作成 by 田坂
'************************************************************************
Sub asGetSystemDate(ByRef rYear,ByRef rMonth,ByRef rDay)
    Dim xNow

    xNow = now

    'システム年
    rYear = DatePart("yyyy",xNow)

    'システム月
	rMonth = DatePart("m",xNow)
	rMonth = "0" & rMonth
	rMonth = right(rMonth,2)

    'システム日
	rDay = DatePart("d",xNow)
	rDay = "0" & rDay
	rDay = right(rDay,2)

End Sub
%>
