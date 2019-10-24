<!-- Tenpo_tafb30_Select.asp -->

<%
'************************************************************************
'*  ƒ‚ƒWƒ…[ƒ‹–¼    : Tenpo_tafb30_Select.asp
'*  ‹@”\ŠT—v        : “X•ÜƒZƒŒƒNƒg‹¤’Êˆ—
'*  ”õl            : 
'*  XV—š—ð        : Rev 15.1.20   No.14_011 ƒEƒCƒ“ƒYƒWƒƒƒpƒ“‰c‹Æ“ú•ñ V‹Kì¬ by ˆÀ“c
'************************************************************************


Function cfIsExistTenpo_tafb30_List_Param(ByVal vintMode, ByVal vlngLogonKigyoCd, ByVal vstrLogonUserId, ByVal vintTenpoKubun, ByVal vstrKitenDay, ByVal vblnLogFlg)
'************************************************************************
'*  ŠÖ”–¼      : Function cfIsExistTenpo_tafb30_List_Param
'*  ‹@”\ŠT—v    : “X•ÜƒŠƒXƒgƒf[ƒ^‚Ì‘¶Ýƒ`ƒFƒbƒN
'*  ˆø”        : ByVal vintMode               : 0:’ÊíA1:¼Þ°Šé‹Æ–{•”A2:»Þ°Šé‹Æ–{•”A3:SVR(IN)
'*              : ByVal vlngLogonKigyoCd       : ƒƒOƒIƒ“Šé‹ÆCD(IN)
'*              : ByVal vstrLogonUserId        : ƒƒOƒIƒ“ƒ†[ƒUID(IN)
'*              : ByVal vintTenpoKubun         : 0:“X•ÜA1:“X•Ü+–{•”A2:“X•Ü+”z‘—A3:–{•”+”z‘—A4:”z‘—A9:‘S‚Ä(IN)
'*              : ByVal vstrKitenDay           : Šî“_“ú(IN)
'*              : ByVal vblnLogFlg             : ƒfƒoƒbƒOƒƒOo—Íƒtƒ‰ƒO(TrueŽž‚Ì‚ÝƒfƒoƒbƒOƒƒOo—Í)(IN)
'*  –ß‚è’l      : SQL_NG        ˆÙíI—¹
'*              : SQL_DATA_NONE ÃÞ°À–³‚µ
'*              : SQL_SUCCESS   ¬Œ÷(ƒf[ƒ^‚ ‚è)
'*  ”õl        : 
'*  XV—š—ð    : Rev 15.1.20   No.14_011 ƒEƒCƒ“ƒYƒWƒƒƒpƒ“‰c‹Æ“ú•ñ V‹Kì¬ by ˆÀ“c
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xlngLogonKigyoCd
	Dim xstrLogonUserId
	Dim xstrWkComType
	xlngLogonKigyoCd   = cfTryCLng(Trim(Session("wk_ComCd")), 0)
	xstrLogonUserId    = Trim(Session("LogonId"))
	xstrWkComType      = Trim(Session("wk_ComType"))
	
	
	Set xParameterList = New ParameterList
	xSql = "SELECT"
	xSql = xSql & " WK_“X•Ü.“X•ÜCD "
	xSql = xSql & " FROM [M_“X•Ü]"
	xSql = xSql & " INNER JOIN "
	xSql = xSql & "("
	xSql = xSql & cfGetSelectedTenpoSubQuery_Param(vintMode, vlngLogonKigyoCd, vstrLogonUserId, vintTenpoKubun, vstrKitenDay, "0", "0", xParameterList)
	xSql = xSql & ") AS WK_“X•Ü"
	xSql = xSql & " ON WK_“X•Ü.Šé‹ÆCD = [M_“X•Ü].[Šé‹ÆCD]"
	xSql = xSql & " AND WK_“X•Ü.“X•ÜCD = [M_“X•Ü].[“X•ÜCD]"
	If xstrWkComType = CON_TENPO Then	
		xSql = xSql & " WHERE EXISTS( "
		xSql = xSql & "     SELECT ŽQÆ“X•Ü‹æ•ª "
		xSql = xSql & "     FROM ( "
		xSql = xSql & "         SELECT"
		xSql = xSql & "           M_ÌßÛ¸Þ×ÑŒ ŒÀ.ŽQÆ“X•Ü‹æ•ª"
		xSql = xSql & "           , M_Õ°»Þ.Šé‹ÆCD Ž©Šé‹ÆCD"
		xSql = xSql & "           , M_Õ°»Þ.“X•ÜCD Ž©“X•ÜCD"
		xSql = xSql & "           , M_‰{——‰Â”\“X•Ü.Œ ŒÀ‘ÎÛŠé‹ÆCD ‘¼“X•ÜŠé‹ÆCD"
		xSql = xSql & "           , M_‰{——‰Â”\“X•Ü.Œ ŒÀ‘ÎÛ“X•ÜCD ‘¼“X•Ü“X•ÜCD"
		xSql = xSql & "           , M_“X•Ü.Šé‹ÆCD ‘S“X•ÜŠé‹ÆCD"
		xSql = xSql & "           , M_“X•Ü.“X•ÜCD ‘S“X•Ü“X•ÜCD"
		xSql = xSql & "           , M_ÌßÛ¸Þ×ÑŒ ŒÀ.Œ ŒÀ‘ÎÛŠé‹ÆCD"
		xSql = xSql & "           , M_ÌßÛ¸Þ×ÑŒ ŒÀ.Œ ŒÀ‘ÎÛ“X•ÜCD "
		xSql = xSql & "         FROM M_ÌßÛ¸Þ×ÑŒ ŒÀ WITH (NOLOCK) "
		xSql = xSql & "           LEFT JOIN M_‰{——‰Â”\“X•Ü WITH (NOLOCK) "
		xSql = xSql & "             ON M_ÌßÛ¸Þ×ÑŒ ŒÀ.Šé‹ÆCD = M_‰{——‰Â”\“X•Ü.Šé‹ÆCD "
		xSql = xSql & "             AND M_ÌßÛ¸Þ×ÑŒ ŒÀ.Õ°»ÞID = M_‰{——‰Â”\“X•Ü.Õ°»ÞID "
		xSql = xSql & "           INNER JOIN M_Õ°»Þ "
		xSql = xSql & "             ON M_Õ°»Þ.Šé‹ÆCD = M_ÌßÛ¸Þ×ÑŒ ŒÀ.Šé‹ÆCD "
		xSql = xSql & "             AND M_Õ°»Þ.Õ°»ÞID = M_ÌßÛ¸Þ×ÑŒ ŒÀ.Õ°»ÞID "
		xSql = xSql & "           INNER JOIN M_“X•Ü "
		xSql = xSql & "             ON M_“X•Ü.Šé‹ÆCD = M_ÌßÛ¸Þ×ÑŒ ŒÀ.Šé‹ÆCD "
		xSql = xSql & "         WHERE M_ÌßÛ¸Þ×ÑŒ ŒÀ.ÌßÛ¸Þ×ÑID = 'tafb30' "
		xSql = xSql & "           AND M_ÌßÛ¸Þ×ÑŒ ŒÀ.Šé‹ÆCD = ? "
		xSql = xSql & "           AND M_ÌßÛ¸Þ×ÑŒ ŒÀ.Õ°»ÞID = ? "
		Call xParameterList.AddNumeric(xlngLogonKigyoCd, 8, 0)	'Û¸Þ²ÝŠé‹ÆCDcNumeric(8, 0)
		Call xParameterList.AddVarchar(xstrLogonUserId, 8)		'Û¸Þ²ÝÕ°»ÞIDcVarchar(8)
		xSql = xSql & "         UNION ALL "
		xSql = xSql & "         SELECT M_ÌßÛ¸Þ×ÑŒ ŒÀ.ŽQÆ“X•Ü‹æ•ª"
		xSql = xSql & "           , M_Õ°»Þ.Šé‹ÆCD Ž©Šé‹ÆCD"
		xSql = xSql & "           , M_Õ°»Þ.“X•ÜCD Ž©“X•ÜCD"
		xSql = xSql & "           , M_‰{——‰Â”\“X•Ü.Œ ŒÀ‘ÎÛŠé‹ÆCD ‘¼“X•ÜŠé‹ÆCD"
		xSql = xSql & "           , M_‰{——‰Â”\“X•Ü.Œ ŒÀ‘ÎÛ“X•ÜCD ‘¼“X•Ü“X•ÜCD"
		xSql = xSql & "           , M_“X•Ü.Šé‹ÆCD ‘S“X•ÜŠé‹ÆCD"
		xSql = xSql & "           , M_“X•Ü.“X•ÜCD ‘S“X•Ü“X•ÜCD"
		xSql = xSql & "           , M_ÌßÛ¸Þ×ÑŒ ŒÀ.Œ ŒÀ‘ÎÛŠé‹ÆCD"
		xSql = xSql & "           , M_ÌßÛ¸Þ×ÑŒ ŒÀ.Œ ŒÀ‘ÎÛ“X•ÜCD "
		xSql = xSql & "         FROM M_ÌßÛ¸Þ×ÑŒ ŒÀ WITH (NOLOCK) "
		xSql = xSql & "           INNER JOIN M_Œ ŒÀ¸ÞÙ°ÌßŠÖ˜A•t‚¯ "
		xSql = xSql & "             ON M_ÌßÛ¸Þ×ÑŒ ŒÀ.Œ ŒÀ‘ÎÛŠé‹ÆCD = M_Œ ŒÀ¸ÞÙ°ÌßŠÖ˜A•t‚¯.Šé‹ÆCD "
		xSql = xSql & "             AND M_ÌßÛ¸Þ×ÑŒ ŒÀ.Œ ŒÀ¸ÞÙ°ÌßCD = M_Œ ŒÀ¸ÞÙ°ÌßŠÖ˜A•t‚¯.Œ ŒÀ¸ÞÙ°ÌßCD_ÌßÛ¸Þ×Ñ§Œä "
		xSql = xSql & "           LEFT JOIN M_‰{——‰Â”\“X•Ü WITH (NOLOCK) "
		xSql = xSql & "             ON M_Œ ŒÀ¸ÞÙ°ÌßŠÖ˜A•t‚¯.Šé‹ÆCD = M_‰{——‰Â”\“X•Ü.Šé‹ÆCD "
		xSql = xSql & "             AND M_Œ ŒÀ¸ÞÙ°ÌßŠÖ˜A•t‚¯.Œ ŒÀ¸ÞÙ°ÌßCD_ÌßÛ¸Þ×Ñ§Œä = M_‰{——‰Â”\“X•Ü.Œ ŒÀ¸ÞÙ°ÌßCD "
		xSql = xSql & "           INNER JOIN M_Õ°»Þ "
		xSql = xSql & "             ON M_Õ°»Þ.Šé‹ÆCD = M_Œ ŒÀ¸ÞÙ°ÌßŠÖ˜A•t‚¯.Šé‹ÆCD "
		xSql = xSql & "             AND M_Õ°»Þ.Õ°»ÞID = M_Œ ŒÀ¸ÞÙ°ÌßŠÖ˜A•t‚¯.Ý’èÕ°»ÞID "
		xSql = xSql & "           INNER JOIN M_“X•Ü "
		xSql = xSql & "             ON M_“X•Ü.Šé‹ÆCD = M_Œ ŒÀ¸ÞÙ°ÌßŠÖ˜A•t‚¯.Šé‹ÆCD "
		xSql = xSql & "         WHERE M_ÌßÛ¸Þ×ÑŒ ŒÀ.ÌßÛ¸Þ×ÑID = 'tafb30' "
		xSql = xSql & "           AND M_Œ ŒÀ¸ÞÙ°ÌßŠÖ˜A•t‚¯.Šé‹ÆCD = ? "
		xSql = xSql & "           AND M_Œ ŒÀ¸ÞÙ°ÌßŠÖ˜A•t‚¯.Ý’èÕ°»ÞID = ? "
		Call xParameterList.AddNumeric(xlngLogonKigyoCd, 8, 0)	'Û¸Þ²ÝŠé‹ÆCDcNumeric(8, 0)
		Call xParameterList.AddVarchar(xstrLogonUserId, 8)		'Û¸Þ²ÝÕ°»ÞIDcVarchar(8)
		xSql = xSql & "           AND NOT EXISTS( "
		xSql = xSql & "             SELECT"
		xSql = xSql & "               M_ÌßÛ¸Þ×ÑŒ ŒÀ.ŽQÆ“X•Ü‹æ•ª"
		xSql = xSql & "               , M_Õ°»Þ.Šé‹ÆCD"
		xSql = xSql & "               , M_‰{——‰Â”\“X•Ü.Œ ŒÀ‘ÎÛŠé‹ÆCD"
		xSql = xSql & "               , M_“X•Ü.Šé‹ÆCD"
		xSql = xSql & "               , M_ÌßÛ¸Þ×ÑŒ ŒÀ.Œ ŒÀ‘ÎÛŠé‹ÆCD "
		xSql = xSql & "             FROM M_ÌßÛ¸Þ×ÑŒ ŒÀ WITH (NOLOCK) "
		xSql = xSql & "               LEFT JOIN M_‰{——‰Â”\“X•Ü WITH (NOLOCK) "
		xSql = xSql & "                 ON M_ÌßÛ¸Þ×ÑŒ ŒÀ.Šé‹ÆCD = M_‰{——‰Â”\“X•Ü.Šé‹ÆCD "
		xSql = xSql & "                 AND M_ÌßÛ¸Þ×ÑŒ ŒÀ.Õ°»ÞID = M_‰{——‰Â”\“X•Ü.Õ°»ÞID "
		xSql = xSql & "               INNER JOIN M_Õ°»Þ "
		xSql = xSql & "                 ON M_Õ°»Þ.Šé‹ÆCD = M_ÌßÛ¸Þ×ÑŒ ŒÀ.Šé‹ÆCD "
		xSql = xSql & "                 AND M_Õ°»Þ.Õ°»ÞID = M_ÌßÛ¸Þ×ÑŒ ŒÀ.Õ°»ÞID "
		xSql = xSql & "               INNER JOIN M_“X•Ü "
		xSql = xSql & "                 ON M_“X•Ü.Šé‹ÆCD = M_ÌßÛ¸Þ×ÑŒ ŒÀ.Šé‹ÆCD "
		xSql = xSql & "             WHERE M_ÌßÛ¸Þ×ÑŒ ŒÀ.ÌßÛ¸Þ×ÑID = 'tafb30' "
		xSql = xSql & "               AND M_ÌßÛ¸Þ×ÑŒ ŒÀ.Šé‹ÆCD = ? "
		xSql = xSql & "               AND M_ÌßÛ¸Þ×ÑŒ ŒÀ.Õ°»ÞID = ?"
		Call xParameterList.AddNumeric(xlngLogonKigyoCd, 8, 0)	'Û¸Þ²ÝŠé‹ÆCDcNumeric(8, 0)
		Call xParameterList.AddVarchar(xstrLogonUserId, 8)		'Û¸Þ²ÝÕ°»ÞIDcVarchar(8)
		xSql = xSql & "           )"
		xSql = xSql & "       ) WKŒ ŒÀ "
		xSql = xSql & "     WHERE WK_“X•Ü.Šé‹ÆCD = CASE WHEN ŽQÆ“X•Ü‹æ•ª = 0 THEN Ž©Šé‹ÆCD "
		xSql = xSql & "         WHEN ŽQÆ“X•Ü‹æ•ª = 1 THEN ‘¼“X•ÜŠé‹ÆCD "
		xSql = xSql & "         WHEN ŽQÆ“X•Ü‹æ•ª = 2 THEN ‘S“X•ÜŠé‹ÆCD "
		xSql = xSql & "         WHEN ŽQÆ“X•Ü‹æ•ª = 9 THEN Œ ŒÀ‘ÎÛŠé‹ÆCD "
		xSql = xSql & "         END "
		xSql = xSql & "       AND WK_“X•Ü.“X•ÜCD = CASE WHEN ŽQÆ“X•Ü‹æ•ª = 0 THEN Ž©“X•ÜCD "
		xSql = xSql & "         WHEN ŽQÆ“X•Ü‹æ•ª = 1 THEN ‘¼“X•Ü“X•ÜCD "
		xSql = xSql & "         WHEN ŽQÆ“X•Ü‹æ•ª = 2 THEN ‘S“X•Ü“X•ÜCD "
		xSql = xSql & "         WHEN ŽQÆ“X•Ü‹æ•ª = 9 THEN Œ ŒÀ‘ÎÛ“X•ÜCD "
		xSql = xSql & "         END"
		xSql = xSql & "   ) "
	End If

	'SQLŽÀs
	cfIsExistTenpo_tafb30_List_Param = cfIsExistData_Param(xSql, xParameterList, "cfIsExistTenpo_tafb30_List_Param(Tenpo_tafb30_Select.asp)", "selectbox_param", vblnLogFlg)

	Set xParameterList = Nothing
	
End Function
%>
