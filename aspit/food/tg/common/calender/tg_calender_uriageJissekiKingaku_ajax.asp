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
'*  ƒtƒ@ƒCƒ‹–¼  : tg_calender_uriageJissekiKingaku_ajax.asp
'*  ‹@”\ŠT—v    : ”„ãŽÀÑƒJƒŒƒ“ƒ_[‚Ìajaxˆ—
'*  ”õl        : 
'*  XV—š—ð    : Rev 14.7.20   No.13_023 ƒAƒƒCƒY”­’Žx‰‡Ä\’zE‘Î‰ž V‹Kì¬  by ²“¡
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
	' ƒpƒ‰ƒ[ƒ^“Çž‚Æ•Ï”‰Šú‰»
	'--------------------------------------------------------
	Call asInitParameter()
	
	'--------------------------------------------------
	' DBÚ‘±
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Call csOutputLogTxt(err.number, "(tg_calender_uriageJissekiKingaku_ajax.asp):DBÚ‘±ƒGƒ‰[", "Error", SESSION("PROCID"))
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
	
	'DBÚ‘±‰ðœ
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
'*  ‹@”\ŠT—v    : ƒpƒ‰ƒ[ƒ^“Çž‚Æ•Ï”‰Šú‰»
'*  ˆø”        : –³‚µ
'*  ”õl        : 
'*  XV—š—ð    : Rev 14.7.20   No.13_023 ƒAƒƒCƒY”­’Žx‰‡Ä\’zE‘Î‰ž V‹Kì¬  by ²“¡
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
'*  –ß‚è’l      : True:¬Œ÷Žž False:Ž¸”sŽž
'*  ”õl        : 
'*  XV—š—ð    : Rev 14.7.20   No.13_023 ƒAƒƒCƒY”­’Žx‰‡Ä\’zE‘Î‰ž V‹Kì¬  by ²“¡
'************************************************************************
Dim xSql
Dim xParameterList
Dim xListCnt
Dim xListTbl()
Dim xListIdx
Dim xTmpDay
Dim xIdx
	
	afMain = False
	
	
	apstrText1 = "’I‰µŽÀŽ{"
	apstrText2 = "”„ãŽÀÑ(ç‰~)"
	apstrMessage = "›F’I‰µ“ú"

	'aparrValue1List‚ÆaparrValue2List‚Ì’†g‚ðì¬
		
	Set xParameterList = New ParameterList
    
    xSql = ""	
	
    'Ÿ’I‰µ“ú‚ðŽæ“¾(aparrValue1List)
    xSql = xSql & "SELECT "
    xSql = xSql & "    ”NŒŽ“ú "
    xSql = xSql & "FROM "
    xSql = xSql & "    G_’I‰µF "
	xSql = xSql & " WHERE EXISTS "
	xSql = xSql & "(SELECT * FROM ( "
	xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode, Session("wk_ComCd"), Session("LogonId"), apintTenpoKbn, apstrKitenDay, apstrKigyo, apstrTenpo, xParameterList)
	xSql = xSql & ") AS WK_“X•Ü "
	xSql = xSql & " WHERE WK_“X•Ü.Šé‹ÆCD = [G_’I‰µF].[Šé‹ÆCD] "
	xSql = xSql & " AND WK_“X•Ü.“X•ÜCD = [G_’I‰µF].[“X•ÜCD]) "
    xSql = xSql & "AND ”NŒŽ“ú BETWEEN ? AND ? "
    xSql = xSql & "GROUP BY "
    xSql = xSql & "    ”NŒŽ“ú "
    xSql = xSql & "ORDER BY "
    xSql = xSql & "    ”NŒŽ“ú"

	Call xParameterList.AddVarchar(apstrDateStart, 10)
	Call xParameterList.AddVarchar(apstrDateEnd, 10)
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xListCnt, xListTbl, "asMain_Tenpo(tg_calender_uriageJissekiKingaku_ajax.asp)", SESSION("PROCID"), apblnConst_DebugMode)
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
 
    
    'Ÿ”„ãŽÀÑ‚ðŽæ“¾(aparrValue2List)
     xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "    ”„ã.”„ã“ú, "
    xSql = xSql & "    CASE "
    xSql = xSql & "        WHEN •ªÍ‹àŠz = 0 THEN ISNULL(”„ã.‘”„ã, 0) + ISNULL(”„ã.Á”ïÅ, 0) + ISNULL(”„ã.’lŠ„ˆøÅ, 0) "
    xSql = xSql & "        WHEN •ªÍ‹àŠz = 1 THEN ISNULL(”„ã.‘”„ã, 0) "
    xSql = xSql & "        WHEN •ªÍ‹àŠz = 2 THEN ISNULL(”„ã.ƒ”„ã, 0) + ISNULL(”„ã.Á”ïÅ, 0) "
    xSql = xSql & "        WHEN •ªÍ‹àŠz = 3 THEN ISNULL(”„ã.ƒ”„ã, 0) "
    xSql = xSql & "        ELSE ISNULL(”„ã.‘”„ã, 0) "
    xSql = xSql & "    END AS ”„ã‹àŠz "
    xSql = xSql & "FROM "
    xSql = xSql & "    A_“ú•Ê”„ãF ”„ã "
    xSql = xSql & "    LEFT JOIN "
    xSql = xSql & "        M_”„ãŠî–{ "
    xSql = xSql & "    ON  ”„ã.Šé‹ÆCD = M_”„ãŠî–{.Šé‹ÆCD "
	xSql = xSql & " WHERE EXISTS "
	xSql = xSql & "(SELECT * FROM ( "
	xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode, Session("wk_ComCd"), Session("LogonId"), apintTenpoKbn, apstrKitenDay, apstrKigyo, apstrTenpo, xParameterList)
	xSql = xSql & ") AS WK_“X•Ü"
	xSql = xSql & " WHERE WK_“X•Ü.Šé‹ÆCD = [”„ã].[Šé‹ÆCD] "
	xSql = xSql & " AND WK_“X•Ü.“X•ÜCD = [”„ã].[“X•ÜCD]) "
    
    xSql = xSql & "AND ”„ã.”„ã“ú BETWEEN ? AND ? "	
    xSql = xSql & "ORDER BY "
    xSql = xSql & "    ”„ã.”„ã“ú"
	Call xParameterList.AddVarchar(apstrDateStart, 10)  'ŠJŽn“ú
	Call xParameterList.AddVarchar(apstrDateEnd, 10)    'I—¹“ú
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xListCnt, xListTbl, "asMain_Tenpo(tg_calender_uriageJissekiKingaku_ajax.asp)", SESSION("PROCID"), apblnConst_DebugMode)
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
					aparrValue2List(xIdx) = cfRoundNumberFormat(2,CCur(xListTbl(1, xListIdx)) / 1000)
				End If
			Next
		Next
	End Select
    
    Set xParameterList = Nothing
	
	afMain = True
	
End Function

%>
