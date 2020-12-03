<%
'************************************************************************
'*  ファイル名  : sql.asp
'*  機能概要    : 部門検索ウィンドウ（SQL）
'*  備考        : 
'*  更新履歴    : Rev 20.11.16 No.165 食の安心情報サービスへのアレルゲン一覧表の機能追加（s-1037） by 鈴木
'************************************************************************

Function afGetBumonSelectSql(vKigyoCd, vCodeFrom, vCodeTo, vName, vKitenDay)
'************************************************************************
'*  関数名    : Function afGetBumonSelectSql()
'*  機能概要  : 部門抽出SQL取得
'*  引数      : vKigyoCd
'*            : vCodeFrom
'*            : vCodeTo
'*            : vName
'*            : vKitenDay
'*  戻り値    : クエリ文字列
'*  備考      : 
'*  更新履歴  : Rev 20.11.16 新規作成 by 鈴木
'************************************************************************
	Dim xSql
	
	xSql = ""
	xSql = xSql & "SELECT DISTINCT M_部門.部門CD"
	xSql = xSql & "     , M_部門.部門名称"
	xSql = xSql & "     , Right('0000' + Convert(Varchar, M_部門.部門CD), 4) + M_部門.部門名称"
	xSql = xSql & "  FROM MT_店舗選択表示"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       M_部門"
	xSql = xSql & "    ON M_部門.企業CD = MT_店舗選択表示.表示企業CD"
	xSql = xSql & "   AND M_部門.店舗CD = MT_店舗選択表示.表示店舗CD"
	xSql = xSql & " WHERE MT_店舗選択表示.ﾛｸﾞｵﾝ企業CD = " & vKigyoCd
	If Trim(CStr(Session("WK_ComType"))) = "4" Then
		xSql = xSql & "   AND MT_店舗選択表示.表示店舗CD = " & Trim(CStr(Session("WK_BrcCd")))
	End If
	If vKitenDay <> "" Then
		xSql = xSql & "   AND MT_店舗選択表示.表示切替日 >= '" & vKitenDay & "'"
	End If
	If vCodeFrom <> "" Then
		xSql = xSql & "   AND M_部門.部門CD >= " & vCodeFrom
	End If
	If vCodeTo <> "" Then
		xSql = xSql & "   AND M_部門.部門CD <= " & vCodeTo
	End If
	If vName <> "" Then
		xSql = xSql & "   AND (   M_部門.部門名称 LIKE '%" & vName & "%'"
		xSql = xSql & "        OR M_部門.部門ｶﾅ名称 LIKE '%" & vName & "%'"
		xSql = xSql & "        )"
	End If
	If vKitenDay <> "" Then
		xSql = xSql & "   AND M_部門.終了日付 >= '" & vKitenDay & "'"
	End If
	xSql = xSql & " ORDER BY 1"
	
	afGetBumonSelectSql = xSql
	
End Function
%>
