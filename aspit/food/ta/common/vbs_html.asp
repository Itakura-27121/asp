<!-- Rev 23.4.27 vbs_html.asp -->
<%
'************************************************************************
'*  モジュール名	: TA共通HTML関数
'*  機能概要		: 
'*  備考			: 
'*  更新履歴		: Rev 11.6.22 新規作成 by 鈴木
'*                  : Rev 23.4.20  V2A9-498 「予算実績（店舗別）」の保持期間の延長対応（s-1228） by 吉田
'************************************************************************
%>

<%
Sub csDateKikanHtml(xInitVal)
'************************************************************************
'*  関数名		: Sub csDateKikanHtml()
'*  機能概要	: 日付の期間ラジオボタンのHTMLを生成
'*  引数		: xInitVal : 初期選択値
'*  備考		:
'*  更新履歴	: Rev 11.6.22 新規作成 by 鈴木
'************************************************************************
%>
<span id="idDateKikanArea">
	<input type="radio" value="1" name="rdoDateKikan" id="rdoDateKikan_1" <%= cfCompareToChecked(xInitVal, "1")%>><label id="lblDateKikan_1" for="rdoDateKikan_1">単日指定</label>
	<input type="radio" value="2" name="rdoDateKikan" id="rdoDateKikan_2" <%= cfCompareToChecked(xInitVal, "2")%>><label id="lblDateKikan_2" for="rdoDateKikan_2">範囲指定</label>
</span>
<%
End Sub
%>

<%
Sub csDateJyokenHtml(xInitVal)
'************************************************************************
'*  関数名		: Sub csDateJyokenHtml()
'*  機能概要	: 日付の検索条件ラジオボタンのHTMLを生成
'*  引数		: xInitVal : 初期選択値
'*  備考		:
'*  更新履歴	: Rev 11.6.22 新規作成 by 鈴木
'************************************************************************
%>
<span id="idDateJyokenArea">
	<input type="radio" value="1" name="rdoDateJyoken" id="rdoDateJyoken_1" <%= cfCompareToChecked(xInitVal, "1")%>><label for="rdoDateJyoken_1">年度</label>
	<input type="radio" value="2" name="rdoDateJyoken" id="rdoDateJyoken_2" <%= cfCompareToChecked(xInitVal, "2")%>><label for="rdoDateJyoken_2">月度</label>
	<input type="radio" value="3" name="rdoDateJyoken" id="rdoDateJyoken_3" <%= cfCompareToChecked(xInitVal, "3")%>><label for="rdoDateJyoken_3">日</label>
</span>
<%
End Sub
%>

<%
Sub csWeekDayJyokenHtml(xInitVal)
'************************************************************************
'*  関数名		: Sub csWeekDayJyokenHtml()
'*  機能概要	: 同日、同曜日の検索条件ラジオボタンのHTMLを生成
'*  引数		: xInitVal : 初期選択値
'*  備考		: 
'*  更新履歴	: Rev 11.6.22 新規作成 by 鈴木
'************************************************************************
%>
<span id="idWeekDayJyokenArea">
	<input type="radio" value="1" name="rdoWeekDayJyoken" id="rdoWeekDayJyoken_1" <%= cfCompareToChecked(xInitVal, "1")%>><label for="rdoWeekDayJyoken_1">同日</label>
	<input type="radio" value="2" name="rdoWeekDayJyoken" id="rdoWeekDayJyoken_2" <%= cfCompareToChecked(xInitVal, "2")%>><label for="rdoWeekDayJyoken_2">同曜日</label>
	&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;※前年実績
</span>
<%
End Sub
%>

<%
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
'*  更新履歴	: Rev 11.6.22 新規作成 by 鈴木
'*              : Rev 23.4.20  V2A9-498 「予算実績（店舗別）」の保持期間の延長対応（s-1228） by 吉田
'************************************************************************
	Dim xIdx
%>
<script Language="JavaScript">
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
		<img id="idCalenderFrom1" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します" onclick="csSetCalender('idFromYear', 'idFromMonth', 'idFromDay', '<%= xCalenderTitle%>', '', cfGetYoubi_From, agintTaCommon_CalendarMinY_From, agintTaCommon_CalendarMaxY_From, <%= xCalenderTop%>, <%= xCalenderLeft%>);">
		<img id="idCalenderFrom2" src="<%=G_CON_IMG_CALENDER_DIS%>" class="imgCalender" style="display:none">
	</span>
	～	
</span>
<%
End Sub
%>

<%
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
'*  更新履歴	: Rev 11.6.22 新規作成 by 鈴木
'*              : Rev 23.4.20  V2A9-498 「予算実績（店舗別）」の保持期間の延長対応（s-1228） by 吉田
'************************************************************************
	Dim xIdx
%>
<script Language="JavaScript">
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
		<img id="idCalenderTo1" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します" onclick="csSetCalender('idToYear', 'idToMonth', 'idToDay', '<%= xCalenderTitle%>', '', cfGetYoubi_To, agintTaCommon_CalendarMinY_To, agintTaCommon_CalendarMaxY_To, <%= xCalenderTop%>, <%= xCalenderLeft%>);">
		<img id="idCalenderTo2" src="<%=G_CON_IMG_CALENDER_DIS%>" class="imgCalender" style="display:none">
	</span>
</span>
<%
End Sub
%>
