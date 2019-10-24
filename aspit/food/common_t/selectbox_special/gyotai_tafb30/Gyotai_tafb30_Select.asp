<!-- Gyotai_tafb30_Select.asp -->

<%
'************************************************************************
'*  ƒ‚ƒWƒ…[ƒ‹–¼    : Gyotai_tafb30_Select.asp
'*  ‹@”\ŠT—v        : ‹Æ‘ÔƒZƒŒƒNƒg‹¤’Êˆ—
'*  ”õl            : 
'*  XV—š—ð        : Rev 15.2.13   No.14_011 ƒEƒCƒ“ƒYƒWƒƒƒpƒ“‰c‹Æ“ú•ñ V‹Kì¬ by ]è
'************************************************************************


Function cfIsExistGyotai_tafb30_List_Param(ByVal vintMode, ByVal vlngLogonKigyoCd, ByVal vstrLogonUserId, ByVal vintTenpoKubun, ByVal vstrKitenDay, ByVal vblnLogFlg)
'************************************************************************
'*  ŠÖ”–¼      : Function cfIsExistGyotai_tafb30_List_Param
'*  ‹@”\ŠT—v    : ‹Æ‘ÔƒŠƒXƒgƒf[ƒ^‚Ì‘¶Ýƒ`ƒFƒbƒN
'*  ˆø”        : ByVal vintMode               : 0:’ÊíA1:¼Þ°Šé‹Æ–{•”A2:»Þ°Šé‹Æ–{•”A3:SVR(IN)
'*              : ByVal vlngLogonKigyoCd       : ƒƒOƒIƒ“Šé‹ÆCD(IN)
'*              : ByVal vstrLogonUserId        : ƒƒOƒIƒ“ƒ†[ƒUID(IN)
'*              : ByVal vintTenpoKubun         : 0:“X•ÜA1:“X•Ü+–{•”A2:“X•Ü+”z‘—A3:–{•”+”z‘—A4:”z‘—A9:‘S‚Ä(IN)
'*              : ByVal vstrKitenDay           : Šî“_“ú(IN)
'*              : ByVal vblnLogFlg             : ƒfƒoƒbƒOƒƒOo—Íƒtƒ‰ƒO(TrueŽž‚Ì‚ÝƒfƒoƒbƒOƒƒOo—Í)(IN)
'*  –ß‚è’l      : True:‘¶Ý‚·‚é False:‘¶Ý‚µ‚È‚¢
'*  ”õl        : 
'*  XV—š—ð    : Rev 15.2.13   No.14_011 ƒEƒCƒ“ƒYƒWƒƒƒpƒ“‰c‹Æ“ú•ñ V‹Kì¬ by ]è
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xstrWkComType
	
	cfIsExistGyotai_tafb30_List_Param = False
	
	xstrWkComType      = Trim(Session("wk_ComType"))

	Set xParameterList = New ParameterList
	xSql = "SELECT TOP 1"
	xSql = xSql & " *"
	xSql = xSql & " FROM [M_‹Æ‘Ô]"
	xSql = xSql & " INNER JOIN "
	xSql = xSql & " [M_“X•Ü]"
	xSql = xSql & "  ON [M_“X•Ü].[Šé‹ÆCD] = [M_‹Æ‘Ô].[Šé‹ÆCD]"
	xSql = xSql & " AND [M_“X•Ü].[‹Æ‘ÔCD] = [M_‹Æ‘Ô].[‹Æ‘ÔCD]"
	xSql = xSql & " INNER JOIN "
	xSql = xSql & " ("
	xSql = xSql & cfGetSelectedTenpoSubQuery_Param(vintMode, vlngLogonKigyoCd, vstrLogonUserId, vintTenpoKubun, vstrKitenDay, "0", "0", xParameterList)
	xSql = xSql & ") AS [WK_“X•Ü]"
	xSql = xSql & "  ON [WK_“X•Ü].[Šé‹ÆCD] = [M_“X•Ü].[Šé‹ÆCD]"
	xSql = xSql & " AND [WK_“X•Ü].[“X•ÜCD] = [M_“X•Ü].[“X•ÜCD]"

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
		Call xParameterList.AddNumeric(vlngLogonKigyoCd, 8, 0)	'Û¸Þ²ÝŠé‹ÆCDcNumeric(8, 0)
		Call xParameterList.AddVarchar(vstrLogonUserId, 8)		'Û¸Þ²ÝÕ°»ÞIDcVarchar(8)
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
		Call xParameterList.AddNumeric(vlngLogonKigyoCd, 8, 0)	'Û¸Þ²ÝŠé‹ÆCDcNumeric(8, 0)
		Call xParameterList.AddVarchar(vstrLogonUserId, 8)		'Û¸Þ²ÝÕ°»ÞIDcVarchar(8)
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
		Call xParameterList.AddNumeric(vlngLogonKigyoCd, 8, 0)	'Û¸Þ²ÝŠé‹ÆCDcNumeric(8, 0)
		Call xParameterList.AddVarchar(vstrLogonUserId, 8)		'Û¸Þ²ÝÕ°»ÞIDcVarchar(8)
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
	If cfIsExistData_Param(xSql, xParameterList, "cfIsExistGyotai_tafb30_List_Param(Gyotai_tafb30_Select.asp)", "selectbox_special", vblnLogFlg) = SQL_SUCCESS Then
	    cfIsExistGyotai_tafb30_List_Param = True
    Else
    	If xstrWkComType = CON_TENPO Then
    	    xParameterList.Clear()
	        xSql = "SELECT TOP 1"
	        xSql = xSql & " *"
	        xSql = xSql & " FROM [M_‹Æ‘Ô]"
	        xSql = xSql & " WHERE EXISTS "
	        xSql = xSql & "(SELECT * FROM ("
	        xSql = xSql & cfGetSelectedTenpoSubQuery_Param(vintMode, vlngLogonKigyoCd, vstrLogonUserId, vintTenpoKubun, vstrKitenDay, "0", "0", xParameterList)
	        xSql = xSql & ") AS WK_“X•Ü"
	        xSql = xSql & " WHERE WK_“X•Ü.Šé‹ÆCD = [M_‹Æ‘Ô].[Šé‹ÆCD]"
	        xSql = xSql & ")"
	        If cfIsExistData_Param(xSql, xParameterList, "cfIsExistGyotai_tafb30_List_Param(Gyotai_tafb30_Select.asp)", "selectbox_special", vblnLogFlg) = SQL_SUCCESS Then
		        cfIsExistGyotai_tafb30_List_Param = True
            End If
	    End If
	End If
	Set xParameterList = Nothing
	
End Function
%>
