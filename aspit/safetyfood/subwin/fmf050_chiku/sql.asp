<%
'************************************************************************
'*  ファイル名  : sql.asp
'*  機能概要    : 地区検索ウィンドウ（SQL）
'*  備考        : 
'*  更新履歴    : Rev 20.11.16 No.165 食の安心情報サービスへのアレルゲン一覧表の機能追加（s-1037） by 鈴木
'************************************************************************

Function afGetChikuSelectSql(vKigyoCd, vCodeFrom, vCodeTo, vName, vKitenDay)
'************************************************************************
'*  関数名    : Function afGetChikuSelectSql()
'*  機能概要  : 地区抽出SQL取得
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
	
	xSql = xSql & "SELECT 地区CD"
	xSql = xSql & "     , 地区名称"
	xSql = xSql & "  FROM M_地区"
	xSql = xSql & " WHERE EXISTS"
	xSql = xSql & "       (SELECT *"
	xSql = xSql & "          FROM MT_店舗選択表示"
	xSql = xSql & "          LEFT JOIN"
	xSql = xSql & "               M_店舗"
	xSql = xSql & "            ON M_店舗.企業CD = MT_店舗選択表示.表示企業CD"
	xSql = xSql & "           AND M_店舗.店舗CD = MT_店舗選択表示.表示店舗CD"
	xSql = xSql & "         WHERE MT_店舗選択表示.ﾛｸﾞｵﾝ企業CD = " & vKigyoCd
	If vKitenDay <> "" Then
		xSql = xSql & "           AND MT_店舗選択表示.表示切替日 >= '" & vKitenDay & "'"
	End If
	xSql = xSql & "           AND M_店舗.企業CD = M_地区.企業CD"
	xSql = xSql & "           AND M_店舗.地区CD = M_地区.地区CD"
	xSql = xSql & "       )"
	If vCodeFrom <> "" Then
		xSql = xSql & "   AND M_地区.地区CD >= " & vCodeFrom
	End If
	If vCodeTo <> "" Then
		xSql = xSql & "   AND M_地区.地区CD <= " & vCodeTo
	End If
	If vName <> "" Then
		xSql = xSql & "   AND M_地区.地区名称 LIKE '%" & vName & "%'"
	End If
	xSql = xSql & " ORDER BY 1"
	
	afGetChikuSelectSql = xSql
	
End Function
%>
