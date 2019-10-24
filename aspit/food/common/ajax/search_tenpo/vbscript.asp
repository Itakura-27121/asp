<%
'************************************************************************
'*  ƒ‚ƒWƒ…[ƒ‹–¼	: vbscript.asp
'*  ”Å”			: 001
'*  ‹@”\ŠT—v		: ŒŸõˆ—
'*  ”õl			:
'*  XV—š—ğ		: 2011/03/17 Ver 001 V‹Kì¬ by —é–Ø
'*					: 2011/04/09 Rev 11.4.9 GSF050‘Î‰ by ‹g‘º
'************************************************************************
	Dim apSearchTenpo_KigyoCode
	Dim apSearchTenpo_CodeFrom
	Dim apSearchTenpo_CodeTo
	Dim apSearchTenpo_Name
	Dim apSearchTenpo_DispMaxCnt
	Dim apSearchTenpo_KensakuHoukou
	Dim apSearchTenpo_StartNum
	Dim apSearchTenpo_TenpoTbl()
	Dim apSearchTenpo_TenpoCnt
%>	

<%
Function afSearchTenpo_GetTenpoList()
'************************************************************************
'*  ŠÖ”–¼		: Function afSearchTenpo_GetTenpoList()
'*  ”Å”		: 001
'*  ‹@”\ŠT—v	: “X•Ü‚ÌƒŠƒXƒg‚ğæ“¾
'*  ˆø”		: 
'*  –ß‚è’l		: SQL_DATA_NONE : ŒŸõŒ‹‰Ê‚È‚µ
'*				: SQL_DATA_DEL  : ‘¼ƒ†[ƒU‚É‚æ‚éíœ
'*				: SQL_NG        : SQLƒGƒ‰[
'*				: ‚»‚Ì‘¼        : æ“¾¬Œ÷
'*  ”õl		:
'*  XV—š—ğ	: 2011/03/17 Ver 001 V‹Kì¬ by —é–Ø
'*				: 2011/04/09 Rev 11.4.9 GSF050‘Î‰ by ‹g‘º
'************************************************************************
	Dim xSql
	Dim objBASP
	Dim xResult
	
	Set objBASP = Server.CreateObject("BASP21")
	
	'POST‚³‚ê‚½’l‚ğæ“¾
	apSearchTenpo_KigyoCode     = CLng(Trim(CStr(Request("KigyoCode"))))
	apSearchTenpo_CodeFrom      = Trim(CStr(Request("CodeFrom")))
	If apSearchTenpo_CodeFrom = "" Then
		apSearchTenpo_CodeFrom = "0"
	End If
	apSearchTenpo_CodeTo = Trim(CStr(Request("CodeTo")))
	If apSearchTenpo_CodeTo = "" Then
		apSearchTenpo_CodeTo = "9999"
	End If
	apSearchTenpo_Name          = objBASP.Base64(Trim(CStr(Request("Name"))), 5)
	apSearchTenpo_DispMaxCnt    = CInt(Trim(CStr(Request("DispMaxCnt"))))
	apSearchTenpo_KensakuHoukou = CInt(Trim(CStr(Request("KensakuHoukou"))))
	apSearchTenpo_StartNum      = CInt(Trim(CStr(Request("StartNum"))))
	
	Set objBASP = Nothing
	
	'’ŠoSQLì¬
	xSql = ""
	Select Case Session("PROCID")
		Case "GSF050"
			'selectbox value‚Ì’l‚ª"STR(M_“X•Ü.FC‹æ•ª,1)+STR(M_“X•Ü.“X•Ü‹æ•ª,1)+REPLACE(STR(M_“X•Ü.‹Æ‘ÔCD,4),' ',0)+REPLACE(STR(M_“X•Ü.“X•ÜCD,4),' ',0)"
			xSql = xSql & "SELECT M_“X•Ü.“X•ÜCD"
			xSql = xSql & "     , M_“X•Ü.“X•Ü–¼Ì"
			xSql = xSql & "     , STR(M_“X•Ü.FC‹æ•ª,1)+STR(M_“X•Ü.“X•Ü‹æ•ª,1)+REPLACE(STR(M_“X•Ü.‹Æ‘ÔCD,4),' ',0)+REPLACE(STR(M_“X•Ü.“X•ÜCD,4),' ',0) AS ƒR[ƒh"
			xSql = xSql & "  FROM M_“X•Ü"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       M_“X•ÜÚ×"
			xSql = xSql & "    ON M_“X•Ü.Šé‹ÆCD = M_“X•ÜÚ×.Šé‹ÆCD"
			xSql = xSql & "   AND M_“X•Ü.“X•ÜCD = M_“X•ÜÚ×.“X•ÜCD"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       M_Šé‹ÆC³"
			xSql = xSql & "    ON M_“X•Ü.Šé‹ÆCD = M_Šé‹ÆC³.Šé‹ÆCD"
			xSql = xSql & " WHERE M_“X•Ü.Šé‹ÆCD = " & apSearchTenpo_KigyoCode
			xSql = xSql & "   AND M_“X•Ü.“X•ÜCD >= " & apSearchTenpo_CodeFrom
			xSql = xSql & "   AND M_“X•Ü.“X•ÜCD <= " & apSearchTenpo_CodeTo
			If apSearchTenpo_Name <> "" Then
				xSql = xSql & "   AND M_“X•Ü.“X•Ü–¼Ì LIKE '%" & apSearchTenpo_Name & "%'"
			End If
			xSql = xSql & "   AND (CASE WHEN M_“X•ÜÚ×.aspitƒf[ƒ^I—¹“ú•t<>'9999/99/99' "
			xSql = xSql & "             THEN CONVERT(VARCHAR, DATEADD(MONTH, M_Šé‹ÆC³.I—¹“X•Ü•\¦ŠúŠÔ, M_“X•ÜÚ×.aspitƒf[ƒ^I—¹“ú•t),111) "
			xSql = xSql & "             ELSE '9999/99/99'"
			xSql = xSql & "         END ) >= '" & Format(now, "yyyy/mm/dd") & "'"
			xSql = xSql & "  ORDER BY"
			xSql = xSql & "        M_“X•Ü.“X•ÜCD"
		Case "GHF010"
			'selectbox value‚Ì’l‚ª"“X•ÜCD + “X•Ü‹æ•ª"
			xSql = xSql & "SELECT M_“X•Ü.“X•ÜCD"
			xSql = xSql & "     , M_“X•Ü.“X•Ü–¼Ì"
			xSql = xSql & "     , Right('0000' + Convert(Varchar, M_“X•Ü.“X•ÜCD), 4) + Convert(Varchar, M_“X•Ü.“X•Ü‹æ•ª) AS ƒR[ƒh"
			xSql = xSql & "  FROM M_“X•Ü"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       M_“X•ÜÚ×"
			xSql = xSql & "    ON M_“X•Ü.Šé‹ÆCD = M_“X•ÜÚ×.Šé‹ÆCD"
			xSql = xSql & "   AND M_“X•Ü.“X•ÜCD = M_“X•ÜÚ×.“X•ÜCD"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       M_Šé‹ÆC³"
			xSql = xSql & "    ON M_“X•Ü.Šé‹ÆCD = M_Šé‹ÆC³.Šé‹ÆCD"
			xSql = xSql & " WHERE M_“X•Ü.Šé‹ÆCD = " & apSearchTenpo_KigyoCode
			xSql = xSql & "   AND M_“X•Ü.“X•ÜCD >= " & apSearchTenpo_CodeFrom
			xSql = xSql & "   AND M_“X•Ü.“X•ÜCD <= " & apSearchTenpo_CodeTo
			If apSearchTenpo_Name <> "" Then
				xSql = xSql & "   AND M_“X•Ü.“X•Ü–¼Ì LIKE '%" & apSearchTenpo_Name & "%'"
			End If
			xSql = xSql & "   AND (CASE WHEN M_“X•ÜÚ×.aspitƒf[ƒ^I—¹“ú•t<>'9999/99/99' "
			xSql = xSql & "             THEN CONVERT(VARCHAR, DATEADD(MONTH, M_Šé‹ÆC³.I—¹“X•Ü•\¦ŠúŠÔ, M_“X•ÜÚ×.aspitƒf[ƒ^I—¹“ú•t),111) "
			xSql = xSql & "             ELSE '9999/99/99'"
			xSql = xSql & "         END ) >= '" & Format(now, "yyyy/mm/dd") & "'"
			xSql = xSql & "  ORDER BY"
			xSql = xSql & "        M_“X•Ü.“X•ÜCD"
		Case Else
			'selectbox value‚Ì’l‚ª"“X•ÜCD"
			xSql = xSql & "SELECT M_“X•Ü.“X•ÜCD"
			xSql = xSql & "     , M_“X•Ü.“X•Ü–¼Ì"
			xSql = xSql & "     , M_“X•Ü.“X•ÜCD AS ƒR[ƒh"
			xSql = xSql & "  FROM M_“X•Ü"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       M_“X•ÜÚ×"
			xSql = xSql & "    ON M_“X•Ü.Šé‹ÆCD = M_“X•ÜÚ×.Šé‹ÆCD"
			xSql = xSql & "   AND M_“X•Ü.“X•ÜCD = M_“X•ÜÚ×.“X•ÜCD"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       M_Šé‹ÆC³"
			xSql = xSql & "    ON M_“X•Ü.Šé‹ÆCD = M_Šé‹ÆC³.Šé‹ÆCD"
			xSql = xSql & " WHERE M_“X•Ü.Šé‹ÆCD = " & apSearchTenpo_KigyoCode
			xSql = xSql & "   AND M_“X•Ü.“X•ÜCD >= " & apSearchTenpo_CodeFrom
			xSql = xSql & "   AND M_“X•Ü.“X•ÜCD <= " & apSearchTenpo_CodeTo
			If apSearchTenpo_Name <> "" Then
				xSql = xSql & "   AND M_“X•Ü.“X•Ü–¼Ì LIKE '%" & apSearchTenpo_Name & "%'"
			End If
			xSql = xSql & "   AND (CASE WHEN M_“X•ÜÚ×.aspitƒf[ƒ^I—¹“ú•t<>'9999/99/99' "
			xSql = xSql & "             THEN CONVERT(VARCHAR, DATEADD(MONTH, M_Šé‹ÆC³.I—¹“X•Ü•\¦ŠúŠÔ, M_“X•ÜÚ×.aspitƒf[ƒ^I—¹“ú•t),111) "
			xSql = xSql & "             ELSE '9999/99/99'"
			xSql = xSql & "         END ) >= '" & Format(now, "yyyy/mm/dd") & "'"
			xSql = xSql & "  ORDER BY"
			xSql = xSql & "        M_“X•Ü.“X•ÜCD"
	End Select
	'SQLÀs
	xResult = cfMkSearchTbl(xSql, apSearchTenpo_KensakuHoukou, apSearchTenpo_DispMaxCnt, apSearchTenpo_StartNum, apSearchTenpo_TenpoCnt, apSearchTenpo_TenpoTbl, True)
	
	'Œ‹‰Ê•Ô‹p
	afSearchTenpo_GetTenpoList = xResult
	
End Function
%>
