<%
'************************************************************************
'*  ƒtƒ@ƒCƒ‹–¼  : sql.asp
'*  ‹@”\ŠT—v    : “X•ÜŒŸõƒEƒBƒ“ƒhƒEiSQLj
'*  ”õl        : 
'*  XV—š—ð    : Rev 20.11.16 No.165 H‚ÌˆÀSî•ñƒT[ƒrƒX‚Ö‚ÌƒAƒŒƒ‹ƒQƒ“ˆê——•\‚Ì‹@”\’Ç‰Áis-1037j by —é–Ø
'************************************************************************

Function afGetTenpoSelectSql(vKigyoCd, vCodeFrom, vCodeTo, vName, vKitenDay)
'************************************************************************
'*  ŠÖ”–¼    : Function afGetTenpoSelectSql()
'*  ‹@”\ŠT—v  : “X•Ü’ŠoSQLŽæ“¾
'*  ˆø”      : vKigyoCd
'*            : vCodeFrom
'*            : vCodeTo
'*            : vName
'*            : vKitenDay
'*  –ß‚è’l    : ƒNƒGƒŠ•¶Žš—ñ
'*  ”õl      : 
'*  XV—š—ð  : Rev 20.11.16 V‹Kì¬ by —é–Ø
'************************************************************************
	Dim xSql
	
	xSql = ""
	xSql = xSql & "SELECT M_“X•Ü.“X•ÜCD"
	xSql = xSql & "     , M_“X•Ü.“X•Ü–¼Ì"
	xSql = xSql & "  FROM MT_“X•Ü‘I‘ð•\Ž¦"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       M_“X•Ü"
	xSql = xSql & "    ON M_“X•Ü.Šé‹ÆCD = MT_“X•Ü‘I‘ð•\Ž¦.•\Ž¦Šé‹ÆCD"
	xSql = xSql & "   AND M_“X•Ü.“X•ÜCD = MT_“X•Ü‘I‘ð•\Ž¦.•\Ž¦“X•ÜCD"
	xSql = xSql & " WHERE MT_“X•Ü‘I‘ð•\Ž¦.Û¸ÞµÝŠé‹ÆCD = " & vKigyoCd
	If vKitenDay <> "" Then
		xSql = xSql & "   AND MT_“X•Ü‘I‘ð•\Ž¦.•\Ž¦Ø‘Ö“ú >= '" & vKitenDay & "'"
	End If
	If vCodeFrom <> "" Then
		xSql = xSql & "   AND M_“X•Ü.“X•ÜCD >= " & vCodeFrom
	End If
	If vCodeTo <> "" Then
		xSql = xSql & "   AND M_“X•Ü.“X•ÜCD <= " & vCodeTo
	End If
	If vName <> "" Then
		xSql = xSql & "   AND (   M_“X•Ü.“X•Ü–¼Ì LIKE '%" & vName & "%'"
		xSql = xSql & "        OR M_“X•Ü.“X•Ü¶Å–¼Ì LIKE '%" & vName & "%'"
		xSql = xSql & "        )"
	End If
	xSql = xSql & " ORDER BY 1"
	
	afGetTenpoSelectSql = xSql
	
End Function
%>
