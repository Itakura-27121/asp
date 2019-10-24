<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="tg_calender_html.asp"-->
<%
Response.Charset = "Shift_JIS"
Response.Clear()
'************************************************************************
'*  ƒtƒ@ƒCƒ‹–¼  : tg_calender_tanaoroshiCount_ajax.asp
'*  ‹@”\ŠT—v    : ’I‰µŒ”ƒJƒŒƒ“ƒ_[‚Ìajaxˆ—
'*  ”õl        : 
'*  XV—š—ğ    : Rev 14.7.15   No.13_023 ƒAƒƒCƒY”­’x‰‡Ä\’zE‘Î‰ V‹Kì¬  by ‹g‘º
'*              : Rev 14.8.28   No.13_023 ƒAƒƒCƒY”­’x‰‡Ä\’zE‘Î‰ FCƒƒOƒCƒ“ƒGƒ‰[‚Ö‚Ì‘Î‰  by Xì
'************************************************************************
Dim apblnConst_DebugMode
apblnConst_DebugMode = False
'apblnConst_DebugMode = True
Dim apstrSecond
Dim apintFcMode
Dim apintTenpoKbn
Dim apstrKitenDay
Dim apstrKigyo
Dim apstrTenpo
Dim apstrNengetsu
Dim apintMinYear
Dim apintMaxYear
Dim apstrDateStart
Dim apstrDateEnd
Dim apintWeekNum
Dim apstrText1
Dim apstrText2
Dim apstrMessage
Dim aparrZaikoMTbl()
Dim aparrDayList()
Dim aparrDateTblAttribute()
Dim aparrValue1List()
Dim aparrValue2List()
Dim aparrClickableList()
Dim apblnIsError
	
	'--------------------------------------------------------
	' ƒZƒbƒVƒ‡ƒ“ƒ`ƒFƒbƒN
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End()
	End If
	
	'--------------------------------------------------------
	' ƒpƒ‰ƒ[ƒ^“Ç‚Æ•Ï”‰Šú‰»
	'--------------------------------------------------------
	Call asInitParameter()
	
	'--------------------------------------------------
	' DBÚ‘±
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Call csOutputLogTxt(err.number, "(tg_calender_tanaoroshiCount_ajax.asp):DBÚ‘±ƒGƒ‰[", "Error", SESSION("PROCID"))
		Response.End
	End If
	
	'--------------------------------------------------
	' ƒƒCƒ“ˆ—
	'--------------------------------------------------
	If Not afMain() Then
		Call cfCloseDatabase()
		Response.Clear()
		Response.ContentType = "text/html"
		Response.Charset = "Shift_JIS"
%>
<div style="width:760px; margin-top:20px; margin-bottom:20px;">
	<div class="forMessage" style="text-align:center;"><%= MSG_ERR001 %></div>
</div>
<%
		Response.End
	End If
	
	'DBÚ‘±‰ğœ
	Call cfCloseDatabase()
	
	
	'--------------------------------------------------------
	' ƒJƒŒƒ“ƒ_[HTMLì¬
	'--------------------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
	Call csCreateHtml_TgCalender(apstrNengetsu, _
								 apintMinYear, _
								 apintMaxYear, _
								 apintWeekNum, _
								 aparrDayList, _
								 aparrDateTblAttribute, _
								 aparrValue1List, _
								 aparrValue2List, _
								 aparrClickableList, _
								 apstrText1, _
								 apstrText2, _
								 apstrMessage, _
								 apstrSecond)


Sub asInitParameter()
'************************************************************************
'*  ŠÖ”–¼      : Sub asInitParameter()
'*  ‹@”\ŠT—v    : ƒpƒ‰ƒ[ƒ^“Ç‚Æ•Ï”‰Šú‰»
'*  ˆø”        : –³‚µ
'*  ”õl        : 
'*  XV—š—ğ    : Rev 14.7.15   No.13_023 ƒAƒƒCƒY”­’x‰‡Ä\’zE‘Î‰ V‹Kì¬  by ‹g‘º
'************************************************************************
Dim xEndDay
Dim xDayOffset
Dim xTmpDay
Dim xIdx
	apstrSecond		 = cfRequestToCStr("strSecond")
	apintFcMode		 = cfRequestToCInt("intFcMode", 0)
	apintTenpoKbn	 = cfRequestToCInt("intTenpoKubun", 9)
	apstrKitenDay	 = cfRequestToCStr("strKitenDay")
	apstrKigyo		 = cfRequestToCStr("strKigyo")
	apstrTenpo		 = cfRequestToCStr("strTenpo")
	apstrNengetsu	 = cfRequestToCStr("strNengetsu")
	apintMinYear	 = cfRequestToCInt("intMinYear", 1900)
	apintMaxYear	 = cfRequestToCInt("intMaxYear", 2999)
	apstrDateStart	 = apstrNengetsu & "/01"
	apstrDateEnd	 = cfFormatDateYMD(DateAdd("d", -1, DateAdd("m", 1, apstrDateStart)))
	xEndDay			 = CInt(cfDay(apstrDateEnd))
	apintWeekNum	 = cfRoundNumberFormat(0, CCur(xEndDay + Weekday(apstrDateStart) - 1) / 7)
	xDayOffset		 = 1 - Weekday(apstrDateStart)
	ReDim aparrDayList(7 * apintWeekNum)
	ReDim aparrDateTblAttribute(7 * apintWeekNum)
	ReDim aparrValue1List(7 * apintWeekNum)
	ReDim aparrValue2List(7 * apintWeekNum)
	ReDim aparrClickableList(7 * apintWeekNum)
	For xIdx = 1 To (7 * apintWeekNum)
		xTmpDay = (xIdx + xDayOffset)
		If xTmpDay >= 1 And xTmpDay <= xEndDay Then
			aparrDayList(xIdx) = CStr(xTmpDay)
			aparrDateTblAttribute(xIdx) = " class=""tbl_day"" style=""height:40px"" width=""100%"""
		Else
			aparrDayList(xIdx) = ""
			aparrDateTblAttribute(xIdx) = " class=""noneday"" style=""height:40px"" width=""100%"""
		End If
		aparrValue1List(xIdx) = ""
		aparrValue2List(xIdx) = ""
		aparrClickableList(xIdx) = False
	Next
	
End Sub

Function afMain()
'************************************************************************
'*  ŠÖ”–¼      : Function afMain()
'*  ‹@”\ŠT—v    : ƒƒCƒ“ˆ—
'*  ˆø”        : –³‚µ
'*  –ß‚è’l      : True:¬Œ÷ False:¸”s
'*  ”õl        : 
'*  XV—š—ğ    : Rev 14.7.15   No.13_023 ƒAƒƒCƒY”­’x‰‡Ä\’zE‘Î‰ V‹Kì¬  by ‹g‘º
'*              : Rev 14.8.28   No.13_023 ƒAƒƒCƒY”­’x‰‡Ä\’zE‘Î‰ FCƒƒOƒCƒ“ƒGƒ‰[‚Ö‚Ì‘Î‰  by Xì
'************************************************************************
Dim xSql
Dim xParameterList
Dim xListCnt
Dim xListTbl()
	
	afMain = False
	
	Set xParameterList = New ParameterList
	'SQL•¶
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " [’I‰µ¶ÚİÀŞ°g—p‹æ•ª]"
	xSql = xSql & ",[—j“ú’I‰µ‹æ•ª1]"
	xSql = xSql & ",[—j“ú’I‰µ‹æ•ª2]"
	xSql = xSql & ",[—j“ú’I‰µ‹æ•ª3]"
	xSql = xSql & ",[—j“ú’I‰µ‹æ•ª4]"
	xSql = xSql & ",[—j“ú’I‰µ‹æ•ª5]"
	xSql = xSql & ",[—j“ú’I‰µ‹æ•ª6]"
	xSql = xSql & ",[—j“ú’I‰µ‹æ•ª7]"
	xSql = xSql & ",[Œ––’I‰µ‹æ•ª]"
	xSql = xSql & " FROM [M_İŒÉºİÄÛ°Ù] WITH(NOLOCK)"
	xSql = xSql & " WHERE [Šé‹ÆCD] = ?"
	If apstrKigyo = "0" Then
	    Call xParameterList.AddNumeric(Trim(Session("wk_ComCd")), 8, 0)	'Šé‹ÆCDcNumeric(8, 0)
	Else
	    Call xParameterList.AddNumeric(apstrKigyo, 8, 0)	'Šé‹ÆCDcNumeric(8, 0)
	End If
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xListCnt, aparrZaikoMTbl, "asMain(tg_calender_tanaoroshiCount_ajax.asp)", SESSION("PROCID"), apblnConst_DebugMode)
	Case SQL_NG
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
		Set xParameterList = Nothing
		Exit Function
	Case Else
		'SQL_SUCCESS
	End Select
	Set xParameterList = Nothing
	
	If (Trim(Session("wk_ComType")) = CON_TENPO) Or InStr("," & apstrTenpo & ",", ",0,") = 0 Then
		apstrText1 = "’I‰µ—\’è"
		apstrText2 = "’I‰µŒ”"
		apstrMessage = "›F’I‰µ—\’è“ú"
		If Not afMain_Tenpo() Then
			Exit Function
		End If
	Else
		'"‘I‘ğ–³‚µ"‚ ‚è
		apstrText1 = "’I‰µ—\’è“X•Ü”"
		apstrText2 = "’I‰µÀ{“X•Ü”"
		apstrMessage = ""
		If Not afMain_NoSelect() Then
			Exit Function
		End If
	End If
	
	afMain = True
	
End Function

Function afMain_Tenpo()
'************************************************************************
'*  ŠÖ”–¼      : Function afMain_Tenpo()
'*  ‹@”\ŠT—v    : ƒƒCƒ“ˆ—(“X•Üw’è)
'*  ˆø”        : –³‚µ
'*  –ß‚è’l      : True:¬Œ÷ False:¸”s
'*  ”õl        : 
'*  XV—š—ğ    : Rev 14.7.15   No.13_023 ƒAƒƒCƒY”­’x‰‡Ä\’zE‘Î‰ V‹Kì¬  by ‹g‘º
'************************************************************************
Dim xSql
Dim xParameterList
Dim xListCnt
Dim xListTbl()
Dim xListIdx
Dim xTmpDay
Dim xDate
Dim xIdx
	
	afMain_Tenpo = False
	
	Set xParameterList = New ParameterList
	If CInt(aparrZaikoMTbl(0, 0)) > 0 Then
		'’I‰µƒJƒŒƒ“ƒ_[‚ğg—p‚·‚é
		'SQL•¶
		xSql = ""
		xSql = xSql & "SELECT"
		xSql = xSql & " [’I‰µ“ú]"
		xSql = xSql & " FROM [M_’I‰µ¶ÚİÀŞ°] WITH(NOLOCK)"
		xSql = xSql & " WHERE EXISTS "
		xSql = xSql & "(SELECT * FROM ("
		xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode, Session("wk_ComCd"), Session("LogonId"), apintTenpoKbn, apstrKitenDay, apstrKigyo, apstrTenpo, xParameterList)
		xSql = xSql & ") AS WK_“X•Ü"
		xSql = xSql & " WHERE WK_“X•Ü.Šé‹ÆCD = [M_’I‰µ¶ÚİÀŞ°].[Šé‹ÆCD]"
		If CInt(aparrZaikoMTbl(0, 0)) = 2 Then
			xSql = xSql & " AND WK_“X•Ü.“X•ÜCD = [M_’I‰µ¶ÚİÀŞ°].[“X•ÜCD]"
		End If
		xSql = xSql & ")"
		xSql = xSql & " AND [’I‰µ“ú] BETWEEN ? AND ?"
		Call xParameterList.AddVarchar(apstrDateStart, 10)
		Call xParameterList.AddVarchar(apstrDateEnd, 10)
		
		Select Case cfMkArraySearchData_Param(xSql, xParameterList, xListCnt, xListTbl, "asMain_Tenpo(tg_calender_tanaoroshiCount_ajax.asp)", SESSION("PROCID"), apblnConst_DebugMode)
		Case SQL_NG
			Set xParameterList = Nothing
			Exit Function
		Case SQL_DATA_NONE
		Case Else
			'SQL_SUCCESS
			For xListIdx = 0 To UBound(xListTbl, 2)
				xTmpDay = CStr(CInt(cfDay(xListTbl(0, xListIdx))))
				For xIdx = 1 To (7 * apintWeekNum)
					If aparrDayList(xIdx) = xTmpDay Then
						aparrValue1List(xIdx) = "›"
						aparrClickableList(xIdx) = True
					End If
				Next
			Next
		End Select
		xParameterList.Clear()
	Else
		'’I‰µƒJƒŒƒ“ƒ_[‚ğg—p‚µ‚È‚¢
		For xIdx = 1 To (7 * apintWeekNum)
			If aparrDayList(xIdx) <> "" Then
				xDate = apstrNengetsu & "/" & Right("0" & aparrDayList(xIdx), 2)
				If CInt(aparrZaikoMTbl(8, 0)) = 1 Then
					'Œ––’I‰µ
					If xDate = apstrDateEnd Then
						aparrValue1List(xIdx) = "›"
						aparrClickableList(xIdx) = True
					End If
				Else
					'—j“ú’I‰µ‹æ•ª
					If CInt(aparrZaikoMTbl(Weekday(xDate), 0)) = 1 Then
						aparrValue1List(xIdx) = "›"
						aparrClickableList(xIdx) = True
					End If
				End If
			End If
		Next
	End If
	
	'SQL•¶
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " [”NŒ“ú]"
	xSql = xSql & ",COUNT(*) AS ƒŒƒR[ƒh”"
	xSql = xSql & " FROM [G_’I‰µF] WITH(NOLOCK)"
	If (Trim(Session("wk_ComType")) = CON_TENPO) Then
		xSql = xSql & " WHERE [Šé‹ÆCD] = ?"
		xSql = xSql & " AND [“X•ÜCD] = ?"
		Call xParameterList.AddNumeric(Trim(Session("wk_ComCd")), 8, 0)	'Šé‹ÆCDcNumeric(8, 0)
		Call xParameterList.AddNumeric(Trim(Session("wk_BrcCd")), 4, 0)	'“X•ÜCDcNumeric(4, 0)
	Else
		xSql = xSql & " WHERE EXISTS "
		xSql = xSql & "(SELECT * FROM ("
		xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode, Session("wk_ComCd"), Session("LogonId"), apintTenpoKbn, apstrKitenDay, apstrKigyo, apstrTenpo, xParameterList)
		xSql = xSql & ") AS WK_“X•Ü"
		xSql = xSql & " WHERE WK_“X•Ü.Šé‹ÆCD = [G_’I‰µF].[Šé‹ÆCD]"
		xSql = xSql & " AND WK_“X•Ü.“X•ÜCD = [G_’I‰µF].[“X•ÜCD]"
		xSql = xSql & ")"
	End If
	xSql = xSql & " AND [”NŒ“ú] BETWEEN ? AND ?"
	Call xParameterList.AddVarchar(apstrDateStart, 10)
	Call xParameterList.AddVarchar(apstrDateEnd, 10)
	xSql = xSql & " GROUP BY"
	xSql = xSql & " [”NŒ“ú]"
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xListCnt, xListTbl, "asMain_Tenpo(tg_calender_tanaoroshiCount_ajax.asp)", SESSION("PROCID"), apblnConst_DebugMode)
	Case SQL_NG
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
	Case Else
		'SQL_SUCCESS
		For xListIdx = 0 To UBound(xListTbl, 2)
			xTmpDay = CStr(CInt(cfDay(xListTbl(0, xListIdx))))
			For xIdx = 1 To (7 * apintWeekNum)
				If aparrDayList(xIdx) = xTmpDay Then
					aparrValue2List(xIdx) = xListTbl(1, xListIdx)
					aparrClickableList(xIdx) = True
				End If
			Next
		Next
	End Select
	Set xParameterList = Nothing
	
	afMain_Tenpo = True
	
End Function


Function afMain_NoSelect()
'************************************************************************
'*  ŠÖ”–¼      : Function afMain_NoSelect()
'*  ‹@”\ŠT—v    : ƒƒCƒ“ˆ—(“X•Ü‘I‘ğ–³‚µ)
'*  ˆø”        : –³‚µ
'*  –ß‚è’l      : True:¬Œ÷ False:¸”s
'*  ”õl        : 
'*  XV—š—ğ    : Rev 14.7.15   No.13_023 ƒAƒƒCƒY”­’x‰‡Ä\’zE‘Î‰ V‹Kì¬  by ‹g‘º
'************************************************************************
Dim xSql
Dim xParameterList
Dim xListCnt
Dim xListTbl()
Dim xListIdx
Dim xTmpDay
Dim xDate
Dim xIdx
	
	afMain_NoSelect = False
	
	Set xParameterList = New ParameterList
	If CInt(aparrZaikoMTbl(0, 0)) > 0 Then
		'’I‰µƒJƒŒƒ“ƒ_[‚ğg—p‚·‚é
		'SQL•¶
		xSql = ""
		xSql = xSql & "SELECT"
		xSql = xSql & " [’I‰µ“ú]"
		xSql = xSql & ",COUNT(WK_“X•Ü.“X•ÜCD) AS “X•Ü”"
		xSql = xSql & " FROM [M_’I‰µ¶ÚİÀŞ°] WITH(NOLOCK)"
		xSql = xSql & " INNER JOIN "
		xSql = xSql & "("
		xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode, Session("wk_ComCd"), Session("LogonId"), apintTenpoKbn, apstrKitenDay, apstrKigyo, apstrTenpo, xParameterList)
		xSql = xSql & ") AS WK_“X•Ü"
		xSql = xSql & " ON WK_“X•Ü.Šé‹ÆCD = [M_’I‰µ¶ÚİÀŞ°].[Šé‹ÆCD]"
		If CInt(aparrZaikoMTbl(0, 0)) = 2 Then
			xSql = xSql & " AND WK_“X•Ü.“X•ÜCD = [M_’I‰µ¶ÚİÀŞ°].[“X•ÜCD]"
		End If
		xSql = xSql & " WHERE [’I‰µ“ú] BETWEEN ? AND ?"
		xSql = xSql & " GROUP BY"
		xSql = xSql & " [’I‰µ“ú]"
		Call xParameterList.AddVarchar(apstrDateStart, 10)
		Call xParameterList.AddVarchar(apstrDateEnd, 10)
		
		Select Case cfMkArraySearchData_Param(xSql, xParameterList, xListCnt, xListTbl, "asMain_Tenpo(tg_calender_tanaoroshiCount_ajax.asp)", SESSION("PROCID"), apblnConst_DebugMode)
		Case SQL_NG
			Set xParameterList = Nothing
			Exit Function
		Case SQL_DATA_NONE
		Case Else
			'SQL_SUCCESS
			For xListIdx = 0 To UBound(xListTbl, 2)
				xTmpDay = CStr(CInt(cfDay(xListTbl(0, xListIdx))))
				For xIdx = 1 To (7 * apintWeekNum)
					If aparrDayList(xIdx) = xTmpDay Then
						aparrValue1List(xIdx) = xListTbl(1, xListIdx)
						aparrClickableList(xIdx) = True
					End If
				Next
			Next
		End Select
		xParameterList.Clear()
	Else
		'’I‰µƒJƒŒƒ“ƒ_[‚ğg—p‚µ‚È‚¢
		'SQL•¶
		xSql = ""
		xSql = xSql & "SELECT"
		xSql = xSql & " COUNT(*) AS “X•Ü”"
		xSql = xSql & " FROM "
		xSql = xSql & "("
		xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode, Session("wk_ComCd"), Session("LogonId"), apintTenpoKbn, apstrKitenDay, apstrKigyo, apstrTenpo, xParameterList)
		xSql = xSql & ") AS WK_“X•Ü"
		Select Case cfGetSearchData_Param(xSql, xParameterList, xListCnt, "asMain_NoSelect(tg_calender_tanaoroshiCount_ajax.asp)", SESSION("PROCID"), apblnConst_DebugMode)
		Case SQL_NG, SQL_DATA_NONE
			Set xParameterList = Nothing
			Exit Function
		Case Else
			'SQL_SUCCESS
		End Select
		xParameterList.Clear()
		For xIdx = 1 To (7 * apintWeekNum)
			If aparrDayList(xIdx) <> "" Then
				xDate = apstrNengetsu & "/" & Right("0" & aparrDayList(xIdx), 2)
				If CInt(aparrZaikoMTbl(8, 0)) = 1 Then
					'Œ––’I‰µ
					If xDate = apstrDateEnd Then
						aparrValue1List(xIdx) = xListCnt
						aparrClickableList(xIdx) = True
					End If
				Else
					'—j“ú’I‰µ‹æ•ª
					If CInt(aparrZaikoMTbl(Weekday(xDate), 0)) = 1 Then
						aparrValue1List(xIdx) = xListCnt
						aparrClickableList(xIdx) = True
					End If
				End If
			End If
		Next
	End If
	
	'SQL•¶
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " [”NŒ“ú]"
	xSql = xSql & ",COUNT(WK_“X•Ü.“X•ÜCD) AS “X•Ü”"
	xSql = xSql & " FROM "
	xSql = xSql & "(SELECT DISTINCT"
	xSql = xSql & " [Šé‹ÆCD]"
	xSql = xSql & ",[“X•ÜCD]"
	xSql = xSql & ",[”NŒ“ú]"
	xSql = xSql & " FROM [G_’I‰µF] WITH(NOLOCK)"
	xSql = xSql & " WHERE [”NŒ“ú] BETWEEN ? AND ?"
	Call xParameterList.AddVarchar(apstrDateStart, 10)
	Call xParameterList.AddVarchar(apstrDateEnd, 10)
	xSql = xSql & ") AS ’I‰µ"
	xSql = xSql & " INNER JOIN "
	xSql = xSql & "("
	xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode, Session("wk_ComCd"), Session("LogonId"), apintTenpoKbn, apstrKitenDay, apstrKigyo, apstrTenpo, xParameterList)
	xSql = xSql & ") AS WK_“X•Ü"
	xSql = xSql & " ON WK_“X•Ü.Šé‹ÆCD = ’I‰µ.[Šé‹ÆCD]"
	xSql = xSql & " AND WK_“X•Ü.“X•ÜCD = ’I‰µ.[“X•ÜCD]"
	xSql = xSql & " GROUP BY"
	xSql = xSql & " [”NŒ“ú]"
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xListCnt, xListTbl, "asMain_NoSelect(tg_calender_tanaoroshiCount_ajax.asp)", SESSION("PROCID"), apblnConst_DebugMode)
	Case SQL_NG
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
	Case Else
		'SQL_SUCCESS
		For xListIdx = 0 To UBound(xListTbl, 2)
			xTmpDay = CStr(CInt(cfDay(xListTbl(0, xListIdx))))
			For xIdx = 1 To (7 * apintWeekNum)
				If aparrDayList(xIdx) = xTmpDay Then
					aparrValue2List(xIdx) = xListTbl(1, xListIdx)
					aparrClickableList(xIdx) = True
				End If
			Next
		Next
	End Select
	Set xParameterList = Nothing
	
	afMain_NoSelect = True
	
End Function
%>
