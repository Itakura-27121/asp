<%
'************************************************************************
'*  ファイル名　  : vbscript.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 掲示板での共通使用関数をモジュール化
'*  備考　　　　　:
'*  更新履歴	  : 2009/08/31 Rev 9.8.31 新規作成 by 鈴木
'************************************************************************


'□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□
'                              SQL取得
'□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□

Function afGetSqlTorihiisaki(vintKigyoKbn)
'************************************************************************
'*  関数名　　: function afGetSqlTorihiisaki()
'*  版数　　　: 001
'*  機能概要　: ログイン者と関係する取引先を全て抽出するSQLを取得する
'*  引数　　　: vintKigyoKbn : 取得データの企業区分(2:仕入先 3:企業 6:メーカー その他:全て)
'*  戻り値　　: SQL文(対象データがない場合、空文字)
'*  備考　　　:
'*  更新履歴　: 2009/08/31 Ver 001  版数を001とする  by 鈴木
'*          　: 2009/09/01 Rev9.9.1 MNT版に修正		 by Seike
'************************************************************************
	Dim xSql
	Dim xSqlKigyo
	Dim xSqlShiire
	Dim xSqlMaker
	
	'SQL文字列を作成
	xSqlKigyo  = ""
	xSqlShiire = ""
	xSqlMaker  = ""
	'★会員様情報の場合
	Select Case CInt(Session("ComType"))
		Case CInt(CON_SIIRE)	'☆ 仕入先ログインの場合
			'○ メーカー
			xSqlMaker = xSqlMaker & "SELECT 6                  AS 企業区分"
			xSqlMaker = xSqlMaker & "     , M_ﾒｰｶｰ.ASPITﾒｰｶｰCD AS 企業CD"
			xSqlMaker = xSqlMaker & "     , 0                  AS 店舗CD"
			xSqlMaker = xSqlMaker & "     , M_ﾒｰｶｰ.ﾒｰｶｰ名称    AS 企業名称"
			xSqlMaker = xSqlMaker & "     , ''                 AS 店舗名称"
			xSqlMaker = xSqlMaker & "  FROM M_ﾒｰｶｰ仕入先"
			xSqlMaker = xSqlMaker & " INNER JOIN"
			xSqlMaker = xSqlMaker & "       M_ﾒｰｶｰ"
			xSqlMaker = xSqlMaker & "    ON M_ﾒｰｶｰ仕入先.ASPITﾒｰｶｰCD = M_ﾒｰｶｰ.ASPITﾒｰｶｰCD"
			xSqlMaker = xSqlMaker & " WHERE M_ﾒｰｶｰ仕入先.関連仕入先CD = " & Session("ComCd")
			'○ 企業
			If Session("BrcCd") = "0" Then
				'営業所指定無しログインの場合
				xSqlKigyo = xSqlKigyo & "SELECT 3               AS 企業区分"
				xSqlKigyo = xSqlKigyo & "     , M_企業.企業CD   AS 企業CD"
				xSqlKigyo = xSqlKigyo & "     , M_店舗.店舗CD   AS 店舗CD"
				xSqlKigyo = xSqlKigyo & "     , M_企業.企業略称 AS 企業名称"
				xSqlKigyo = xSqlKigyo & "     , M_店舗.店舗名称 AS 店舗名称"
				xSqlKigyo = xSqlKigyo & "  FROM M_企業選択"
				xSqlKigyo = xSqlKigyo & " INNER JOIN"
				xSqlKigyo = xSqlKigyo & "       M_企業仕入先"
				xSqlKigyo = xSqlKigyo & "    ON M_企業選択.企業CD   = M_企業仕入先.企業CD"
				xSqlKigyo = xSqlKigyo & "   AND M_企業選択.仕入先CD = M_企業仕入先.仕入先CD"
				xSqlKigyo = xSqlKigyo & " INNER JOIN"
				xSqlKigyo = xSqlKigyo & "       M_企業"
				xSqlKigyo = xSqlKigyo & "    ON M_企業仕入先.企業CD = M_企業.企業CD"
				xSqlKigyo = xSqlKigyo & " INNER JOIN"
				xSqlKigyo = xSqlKigyo & "       M_店舗"
				xSqlKigyo = xSqlKigyo & "    ON M_企業.企業CD = M_店舗.企業CD"
				xSqlKigyo = xSqlKigyo & " WHERE M_企業選択.仕入先CD = " & Session("ComCd")
				xSqlKigyo = xSqlKigyo & "   AND M_店舗.店舗区分 = 1"
				xSqlKigyo = xSqlKigyo & " UNION "
				xSqlKigyo = xSqlKigyo & "SELECT 3               AS 企業区分"
				xSqlKigyo = xSqlKigyo & "     , M_企業.企業CD   AS 企業CD"
				xSqlKigyo = xSqlKigyo & "     , M_店舗.店舗CD   AS 店舗CD"
				xSqlKigyo = xSqlKigyo & "     , M_企業.企業略称 AS 企業名称"
				xSqlKigyo = xSqlKigyo & "     , M_店舗.店舗名称 AS 店舗名称"
				xSqlKigyo = xSqlKigyo & "  FROM M_企業選択"
				xSqlKigyo = xSqlKigyo & " INNER JOIN"
				xSqlKigyo = xSqlKigyo & "       M_企業仕入先"
				xSqlKigyo = xSqlKigyo & "    ON M_企業選択.企業CD   = M_企業仕入先.企業CD"
				xSqlKigyo = xSqlKigyo & "   AND M_企業選択.仕入先CD = M_企業仕入先.仕入先CD"
				xSqlKigyo = xSqlKigyo & " INNER JOIN"
				xSqlKigyo = xSqlKigyo & "       M_店舗仕入先選択"
				xSqlKigyo = xSqlKigyo & "    ON M_企業仕入先.企業CD   = M_店舗仕入先選択.企業CD"
				xSqlKigyo = xSqlKigyo & "   AND M_企業仕入先.仕入先CD = M_店舗仕入先選択.仕入先CD"
				xSqlKigyo = xSqlKigyo & " INNER JOIN"
				xSqlKigyo = xSqlKigyo & "       M_企業"
				xSqlKigyo = xSqlKigyo & "    ON M_企業仕入先.企業CD = M_企業.企業CD"
				xSqlKigyo = xSqlKigyo & " INNER JOIN"
				xSqlKigyo = xSqlKigyo & "       M_店舗"
				xSqlKigyo = xSqlKigyo & "    ON M_企業.企業CD = M_店舗.企業CD"
				xSqlKigyo = xSqlKigyo & "   AND M_店舗仕入先選択.店舗CD = M_店舗.店舗CD"
				xSqlKigyo = xSqlKigyo & " WHERE M_企業選択.仕入先CD = " & Session("ComCd")
				xSqlKigyo = xSqlKigyo & "   AND M_店舗.店舗区分 <> 1"
					
			Else
				'営業所指定ログインの場合
				xSqlKigyo = xSqlKigyo & "SELECT 3               AS 企業区分"
				xSqlKigyo = xSqlKigyo & "     , M_企業.企業CD   AS 企業CD"
				xSqlKigyo = xSqlKigyo & "     , M_店舗.店舗CD   AS 店舗CD"
				xSqlKigyo = xSqlKigyo & "     , M_企業.企業略称 AS 企業名称"
				xSqlKigyo = xSqlKigyo & "     , M_店舗.店舗名称 AS 店舗名称"
				xSqlKigyo = xSqlKigyo & "  FROM M_企業選択"
				xSqlKigyo = xSqlKigyo & " INNER JOIN"
				xSqlKigyo = xSqlKigyo & "       M_企業仕入先"
				xSqlKigyo = xSqlKigyo & "    ON M_企業選択.企業CD   = M_企業仕入先.企業CD"
				xSqlKigyo = xSqlKigyo & "   AND M_企業選択.仕入先CD = M_企業仕入先.仕入先CD"
				xSqlKigyo = xSqlKigyo & " INNER JOIN"
				xSqlKigyo = xSqlKigyo & "       M_仕入先営業所"
				xSqlKigyo = xSqlKigyo & "    ON M_企業選択.仕入先CD = M_仕入先営業所.仕入先CD"
				xSqlKigyo = xSqlKigyo & " INNER JOIN"
				xSqlKigyo = xSqlKigyo & "       M_仕入先営業所設定"
				xSqlKigyo = xSqlKigyo & "    ON M_仕入先営業所.仕入先CD = M_仕入先営業所設定.仕入先CD"
				xSqlKigyo = xSqlKigyo & "   AND M_仕入先営業所.営業所CD = M_仕入先営業所設定.営業所CD"
				xSqlKigyo = xSqlKigyo & " INNER JOIN"
				xSqlKigyo = xSqlKigyo & "       M_店舗仕入先選択"
				xSqlKigyo = xSqlKigyo & "    ON M_仕入先営業所設定.企業CD   = M_店舗仕入先選択.企業CD"
				xSqlKigyo = xSqlKigyo & "   AND M_仕入先営業所設定.仕入先CD = M_店舗仕入先選択.仕入先CD"
				xSqlKigyo = xSqlKigyo & "   AND M_仕入先営業所設定.店舗CD   = M_店舗仕入先選択.店舗CD"
				xSqlKigyo = xSqlKigyo & " INNER JOIN"
				xSqlKigyo = xSqlKigyo & "       M_企業"
				xSqlKigyo = xSqlKigyo & "    ON M_企業選択.企業CD = M_企業.企業CD"
				xSqlKigyo = xSqlKigyo & " INNER JOIN"
				xSqlKigyo = xSqlKigyo & "       M_店舗"
				xSqlKigyo = xSqlKigyo & "    ON M_企業.企業CD = M_店舗.企業CD"
				xSqlKigyo = xSqlKigyo & "   AND M_仕入先営業所設定.店舗CD = M_店舗.店舗CD"
				xSqlKigyo = xSqlKigyo & " WHERE M_企業選択.仕入先CD = " & Session("ComCd")
				xSqlKigyo = xSqlKigyo & "   AND M_仕入先営業所設定.営業所CD = " & Session("BrcCd")
				xSqlKigyo = xSqlKigyo & " UNION "
				xSqlKigyo = xSqlKigyo & "SELECT 3               AS 企業区分"
				xSqlKigyo = xSqlKigyo & "     , M_企業.企業CD   AS 企業CD"
				xSqlKigyo = xSqlKigyo & "     , M_店舗.店舗CD   AS 店舗CD"
				xSqlKigyo = xSqlKigyo & "     , M_企業.企業略称 AS 企業名称"
				xSqlKigyo = xSqlKigyo & "     , M_店舗.店舗名称 AS 店舗名称"
				xSqlKigyo = xSqlKigyo & "  FROM M_企業選択"
				xSqlKigyo = xSqlKigyo & " INNER JOIN"
				xSqlKigyo = xSqlKigyo & "       M_企業仕入先"
				xSqlKigyo = xSqlKigyo & "    ON M_企業選択.企業CD = M_企業仕入先.企業CD"
				xSqlKigyo = xSqlKigyo & "   AND M_企業選択.仕入先CD = M_企業仕入先.仕入先CD"
				xSqlKigyo = xSqlKigyo & " INNER JOIN"
				xSqlKigyo = xSqlKigyo & "       M_店舗仕入先選択"
				xSqlKigyo = xSqlKigyo & "    ON M_企業仕入先.企業CD = M_店舗仕入先選択.企業CD"
				xSqlKigyo = xSqlKigyo & "   AND M_企業仕入先.仕入先CD = M_店舗仕入先選択.仕入先CD"
				xSqlKigyo = xSqlKigyo & " INNER JOIN"
				xSqlKigyo = xSqlKigyo & "       M_企業"
				xSqlKigyo = xSqlKigyo & "    ON M_店舗仕入先選択.企業CD = M_企業.企業CD"
				xSqlKigyo = xSqlKigyo & " INNER JOIN"
				xSqlKigyo = xSqlKigyo & "       M_店舗"
				xSqlKigyo = xSqlKigyo & "    ON M_企業.企業CD = M_店舗.企業CD"
				xSqlKigyo = xSqlKigyo & "   AND M_店舗仕入先選択.店舗CD = M_店舗.店舗CD"
				xSqlKigyo = xSqlKigyo & " WHERE M_企業選択.仕入先CD = " & Session("ComCd")
				xSqlKigyo = xSqlKigyo & "   AND M_店舗.店舗区分 = 1"
					
			End If
				
		Case CInt(CON_HONBU)	'☆ 企業(本部)ログインの場合
			'○ 企業
			xSqlKigyo = xSqlKigyo & "SELECT 3               AS 企業区分"
			xSqlKigyo = xSqlKigyo & "     , M_企業.企業CD   AS 企業CD"
			xSqlKigyo = xSqlKigyo & "     , M_店舗.店舗CD   AS 店舗CD"
			xSqlKigyo = xSqlKigyo & "     , M_企業.企業略称 AS 企業名称"
			xSqlKigyo = xSqlKigyo & "     , M_店舗.店舗名称 AS 店舗名称"
			xSqlKigyo = xSqlKigyo & "  FROM M_企業"
			xSqlKigyo = xSqlKigyo & " INNER JOIN"
			xSqlKigyo = xSqlKigyo & "       M_店舗"
			xSqlKigyo = xSqlKigyo & "    ON M_企業.企業CD = M_店舗.企業CD"
			xSqlKigyo = xSqlKigyo & " WHERE M_店舗.店舗区分 = 1"
			xSqlKigyo = xSqlKigyo & "   AND M_企業.企業CD IN (SELECT M_店舗.企業CD"
			xSqlKigyo = xSqlKigyo & "                           FROM M_店舗"
			xSqlKigyo = xSqlKigyo & "                          WHERE M_店舗.FCｵｰﾅｰ企業CD = " & Session("ComCd")
			xSqlKigyo = xSqlKigyo & "                             OR M_店舗.FCｻﾞｰ企業CD = " & Session("ComCd")
			xSqlKigyo = xSqlKigyo & "                          UNION "
			xSqlKigyo = xSqlKigyo & "                         SELECT M_店舗.FCｵｰﾅｰ企業CD"
			xSqlKigyo = xSqlKigyo & "                           FROM M_店舗"
			xSqlKigyo = xSqlKigyo & "                          WHERE M_店舗.企業CD = " & Session("ComCd")
			xSqlKigyo = xSqlKigyo & "                          UNION "
			xSqlKigyo = xSqlKigyo & "                         SELECT M_店舗.FCｻﾞｰ企業CD"
			xSqlKigyo = xSqlKigyo & "                           FROM M_店舗"
			xSqlKigyo = xSqlKigyo & "                          WHERE M_店舗.企業CD = " & Session("ComCd")
			xSqlKigyo = xSqlKigyo & "                        )"
			'○ 仕入先
			xSqlShiire = xSqlShiire & "SELECT 2                   AS 企業区分"
			xSqlShiire = xSqlShiire & "     , M_仕入先.仕入先CD   AS 企業CD"
			xSqlShiire = xSqlShiire & "     , 0                   AS 店舗CD"
			xSqlShiire = xSqlShiire & "     , M_仕入先.仕入先名称 AS 企業名称"
			xSqlShiire = xSqlShiire & "     , ''                  AS 店舗名称"
			xSqlShiire = xSqlShiire & "  FROM M_企業選択"
			xSqlShiire = xSqlShiire & " INNER JOIN"
			xSqlShiire = xSqlShiire & "       M_企業仕入先"
			xSqlShiire = xSqlShiire & "    ON M_企業選択.企業CD   = M_企業仕入先.企業CD"
			xSqlShiire = xSqlShiire & "   AND M_企業選択.仕入先CD = M_企業仕入先.仕入先CD"
			xSqlShiire = xSqlShiire & " INNER JOIN"
			xSqlShiire = xSqlShiire & "       M_仕入先"
			xSqlShiire = xSqlShiire & "    ON M_企業仕入先.仕入先CD = M_仕入先.仕入先CD"
			xSqlShiire = xSqlShiire & " WHERE M_企業選択.企業CD = " & Session("ComCd")
			xSqlShiire = xSqlShiire & " UNION "
			xSqlShiire = xSqlShiire & "SELECT 2                         AS 企業区分"
			xSqlShiire = xSqlShiire & "     , M_仕入先.仕入先CD         AS 企業CD"
			xSqlShiire = xSqlShiire & "     , M_仕入先営業所.営業所CD   AS 店舗CD"
			xSqlShiire = xSqlShiire & "     , M_仕入先.仕入先名称       AS 企業名称"
			xSqlShiire = xSqlShiire & "     , M_仕入先営業所.営業所名称 AS 店舗名称"
			xSqlShiire = xSqlShiire & "  FROM M_企業選択"
			xSqlShiire = xSqlShiire & " INNER JOIN"
			xSqlShiire = xSqlShiire & "       M_企業仕入先"
			xSqlShiire = xSqlShiire & "    ON M_企業選択.企業CD   = M_企業仕入先.企業CD"
			xSqlShiire = xSqlShiire & "   AND M_企業選択.仕入先CD = M_企業仕入先.仕入先CD"
			xSqlShiire = xSqlShiire & " INNER JOIN"
			xSqlShiire = xSqlShiire & "       M_仕入先"
			xSqlShiire = xSqlShiire & "    ON M_企業仕入先.仕入先CD = M_仕入先.仕入先CD"
			xSqlShiire = xSqlShiire & " INNER JOIN"
			xSqlShiire = xSqlShiire & "       M_仕入先営業所"
			xSqlShiire = xSqlShiire & "    ON M_仕入先.仕入先CD = M_仕入先営業所.仕入先CD"
			xSqlShiire = xSqlShiire & " WHERE M_企業選択.企業CD = " & Session("ComCd")
				
		Case CInt(CON_TENPO)	'☆ 企業(店舗)ログインの場合
			'○ 仕入先
			xSqlShiire = xSqlShiire & "SELECT 2                   AS 企業区分"
			xSqlShiire = xSqlShiire & "     , M_仕入先.仕入先CD   AS 企業CD"
			xSqlShiire = xSqlShiire & "     , 0                   AS 店舗CD"
			xSqlShiire = xSqlShiire & "     , M_仕入先.仕入先名称 AS 企業名称"
			xSqlShiire = xSqlShiire & "     , ''                  AS 店舗名称"
			xSqlShiire = xSqlShiire & "  FROM M_企業選択"
			xSqlShiire = xSqlShiire & " INNER JOIN"
			xSqlShiire = xSqlShiire & "       M_企業仕入先"
			xSqlShiire = xSqlShiire & "    ON M_企業選択.企業CD   = M_企業仕入先.企業CD"
			xSqlShiire = xSqlShiire & "   AND M_企業選択.仕入先CD = M_企業仕入先.仕入先CD"
			xSqlShiire = xSqlShiire & " INNER JOIN"
			xSqlShiire = xSqlShiire & "       M_店舗仕入先選択"
			xSqlShiire = xSqlShiire & "    ON M_企業仕入先.企業CD   = M_店舗仕入先選択.企業CD"
			xSqlShiire = xSqlShiire & "   AND M_企業仕入先.仕入先CD = M_店舗仕入先選択.仕入先CD"
			xSqlShiire = xSqlShiire & " INNER JOIN"
			xSqlShiire = xSqlShiire & "       M_仕入先"
			xSqlShiire = xSqlShiire & "    ON M_店舗仕入先選択.仕入先CD = M_仕入先.仕入先CD"
			xSqlShiire = xSqlShiire & " WHERE M_店舗仕入先選択.企業CD = " & Session("ComCd")
			xSqlShiire = xSqlShiire & "   AND M_店舗仕入先選択.店舗CD = " & Session("BrcCd")
			xSqlShiire = xSqlShiire & " UNION "
			xSqlShiire = xSqlShiire & "SELECT 2                         AS 企業区分"
			xSqlShiire = xSqlShiire & "     , M_仕入先.仕入先CD         AS 企業CD"
			xSqlShiire = xSqlShiire & "     , M_仕入先営業所.営業所CD   AS 店舗CD"
			xSqlShiire = xSqlShiire & "     , M_仕入先.仕入先名称       AS 企業名称"
			xSqlShiire = xSqlShiire & "     , M_仕入先営業所.営業所名称 AS 店舗名称"
			xSqlShiire = xSqlShiire & "  FROM M_企業選択"
			xSqlShiire = xSqlShiire & " INNER JOIN"
			xSqlShiire = xSqlShiire & "       M_企業仕入先"
			xSqlShiire = xSqlShiire & "    ON M_企業選択.企業CD   = M_企業仕入先.企業CD"
			xSqlShiire = xSqlShiire & "   AND M_企業選択.仕入先CD = M_企業仕入先.仕入先CD"
			xSqlShiire = xSqlShiire & " INNER JOIN"
			xSqlShiire = xSqlShiire & "       M_店舗仕入先選択"
			xSqlShiire = xSqlShiire & "    ON M_企業仕入先.企業CD   = M_店舗仕入先選択.企業CD"
			xSqlShiire = xSqlShiire & "   AND M_企業仕入先.仕入先CD = M_店舗仕入先選択.仕入先CD"
			xSqlShiire = xSqlShiire & " INNER JOIN"
			xSqlShiire = xSqlShiire & "       M_仕入先営業所設定"
			xSqlShiire = xSqlShiire & "    ON M_店舗仕入先選択.企業CD   = M_仕入先営業所設定.企業CD"
			xSqlShiire = xSqlShiire & "   AND M_店舗仕入先選択.仕入先CD = M_仕入先営業所設定.仕入先CD"
			xSqlShiire = xSqlShiire & "   AND M_店舗仕入先選択.店舗CD   = M_仕入先営業所設定.店舗CD"
			xSqlShiire = xSqlShiire & " INNER JOIN"
			xSqlShiire = xSqlShiire & "       M_仕入先"
			xSqlShiire = xSqlShiire & "    ON M_仕入先営業所設定.仕入先CD = M_仕入先.仕入先CD"
			xSqlShiire = xSqlShiire & " INNER JOIN"
			xSqlShiire = xSqlShiire & "       M_仕入先営業所"
			xSqlShiire = xSqlShiire & "    ON M_仕入先.仕入先CD = M_仕入先営業所.仕入先CD"
			xSqlShiire = xSqlShiire & "   AND M_仕入先営業所設定.営業所CD = M_仕入先営業所.営業所CD"
			xSqlShiire = xSqlShiire & " WHERE M_店舗仕入先選択.企業CD = " & Session("ComCd")
			xSqlShiire = xSqlShiire & "   AND M_店舗仕入先選択.店舗CD = " & Session("BrcCd")
				
		Case CInt(CON_MAKERKBN)	'☆ メーカーログインの場合
			'○ 仕入先
			xSqlShiire = xSqlShiire & "SELECT 2                   AS 企業区分"
			xSqlShiire = xSqlShiire & "     , M_仕入先.仕入先CD   AS 企業CD"
			xSqlShiire = xSqlShiire & "     , 0                   AS 店舗CD"
			xSqlShiire = xSqlShiire & "     , M_仕入先.仕入先名称 AS 企業名称"
			xSqlShiire = xSqlShiire & "     , ''                  AS 店舗名称"
			xSqlShiire = xSqlShiire & "  FROM M_ﾒｰｶｰ仕入先"
			xSqlShiire = xSqlShiire & " INNER JOIN"
			xSqlShiire = xSqlShiire & "       M_仕入先"
			xSqlShiire = xSqlShiire & "    ON M_ﾒｰｶｰ仕入先.関連仕入先CD = M_仕入先.仕入先CD"
			xSqlShiire = xSqlShiire & " WHERE M_ﾒｰｶｰ仕入先.AspitﾒｰｶｰCD = " & Session("ComCd")
			xSqlShiire = xSqlShiire & " UNION "
			xSqlShiire = xSqlShiire & "SELECT 2                         AS 企業区分"
			xSqlShiire = xSqlShiire & "     , M_仕入先.仕入先CD         AS 企業CD"
			xSqlShiire = xSqlShiire & "     , M_仕入先営業所.営業所CD   AS 店舗CD"
			xSqlShiire = xSqlShiire & "     , M_仕入先.仕入先名称       AS 企業名称"
			xSqlShiire = xSqlShiire & "     , M_仕入先営業所.営業所名称 AS 店舗名称"
			xSqlShiire = xSqlShiire & "  FROM M_ﾒｰｶｰ仕入先"
			xSqlShiire = xSqlShiire & " INNER JOIN"
			xSqlShiire = xSqlShiire & "       M_仕入先営業所"
			xSqlShiire = xSqlShiire & "    ON M_ﾒｰｶｰ仕入先.関連仕入先CD = M_仕入先営業所.仕入先CD"
			xSqlShiire = xSqlShiire & " INNER JOIN"
			xSqlShiire = xSqlShiire & "       M_仕入先"
			xSqlShiire = xSqlShiire & "    ON M_仕入先営業所.仕入先CD = M_仕入先.仕入先CD"
			xSqlShiire = xSqlShiire & " WHERE M_ﾒｰｶｰ仕入先.AspitﾒｰｶｰCD = " & Session("ComCd")
	End Select
	
	'指定企業区分に応じてSQLを連結
	xSql = ""
	Select Case vintKigyoKbn
		Case 2
			xSql = xSqlShiire
		Case 3
			xSql = xSqlKigyo
		Case 6
			xSql = xSqlMaker
		Case Else
			xSql = xSqlKigyo
			If xSqlShiire <> "" Then
				If xSql <> "" Then
					xSql = xSql & " UNION "
				End If
				xSql = xSql & xSqlShiire
			End If
			If xSqlMaker <> "" Then
				If xSql <> "" Then
					xSql = xSql & " UNION "
				End If
				xSql = xSql & xSqlMaker
			End If
	End Select
	
	'SQL文字列を返却
	afGetSqlTorihiisaki = xSql
	
End Function


Function afGetSqlToukouSelectList(vintKigyoKbn, vblnFlgAll)
'************************************************************************
'*  関数名　　: function afGetSqlToukouSelectList()
'*  版数　　　: 001
'*  機能概要　: ログイン者が選択可能な投稿先のリストを取得する
'*  引数　　　: vintKigyoKbn : 企業区分(2:仕入先 3:企業 6:メーカー)
'*      　　　: vblnFlgAll   : True時、『全て』をリストの最初に追加する
'*  戻り値　　: SQL文(対象データがない場合、空文字)
'*  備考　　　:
'*  更新履歴　: 2009/08/31 Ver 001 版数を001とする  by 鈴木
'************************************************************************
	Dim xSql
	Dim xblnFlgIntra
	
	'イントラフラグを設定
	xblnFlgIntra = Not (Session("PROCID") = "bbs")
	
	'仮で空文字を返却
	afGetSqlToukouSelectList = ""
	
	'取得対象リスト別処理
	Select Case vintKigyoKbn
		Case 2	'☆ 仕入先 ☆
			'仕入先を投稿先として利用可能な場合のみ返却する
			'　　⇒　掲示板に企業本部ログイン時
			'　　⇒　掲示板に企業店舗ログイン時
			'　　⇒　掲示板にメーカーログイン時
			'　　⇒　社内情報交換に仕入先ログイン時
			If (   ((Not xblnFlgIntra) And (CInt(Session("ComType")) = 3)) _
				Or ((Not xblnFlgIntra) And (CInt(Session("ComType")) = 4)) _
				Or ((Not xblnFlgIntra) And (CInt(Session("ComType")) = 6)) _
				Or ((xblnFlgIntra)     And (CInt(Session("ComType")) = 2))) Then
				
				'SQL作成
				xSql = xSql & "SELECT Right('000000000' + Convert(Varchar, M_投稿先.企業CD), 9) + Right('00000' + Convert(Varchar, M_投稿先.店舗CD), 5) AS ｺｰﾄﾞ"
				xSql = xSql & "     , CASE WHEN M_投稿先.店舗CD = 0"
				xSql = xSql & "            THEN M_投稿先.企業名称"
				xSql = xSql & "            ELSE M_投稿先.企業名称 + '(' + M_投稿先.店舗名称 + ')'"
				xSql = xSql & "        END AS 名称"
				xSql = xSql & "     , M_投稿先.企業CD AS ｿｰﾄ順1"
				xSql = xSql & "     , 2 AS ｿｰﾄ順2"
				xSql = xSql & "     , M_投稿先.企業CD"
				xSql = xSql & "     , M_投稿先.企業名称"
				xSql = xSql & "     , M_投稿先.店舗CD"
				xSql = xSql & "     , M_投稿先.店舗名称"
				xSql = xSql & "  FROM (" & afGetSqlTorihiisaki(vintKigyoKbn) & ") AS M_投稿先"
				'仕入先毎指定を行う場合、項目を追加
				'　　⇒　掲示板に企業本部ログイン時
				'　　⇒　掲示板にメーカーログイン時
				If (   ((Not xblnFlgIntra) And (CInt(Session("ComType")) = 3)) _
					Or ((Not xblnFlgIntra) And (CInt(Session("ComType")) = 6))) Then
					xSql = xSql & " UNION "
					xSql = xSql & "SELECT Right('000000000' + Convert(Varchar, M_投稿先.企業CD), 9) + '99999' AS ｺｰﾄﾞ"
					xSql = xSql & "     , M_投稿先.企業名称 + '(全営業所)' AS 名称"
					xSql = xSql & "     , M_投稿先.企業CD AS ｿｰﾄ順1"
					xSql = xSql & "     , 1 AS ｿｰﾄ順2"
					xSql = xSql & "     , M_投稿先.企業CD"
					xSql = xSql & "     , M_投稿先.企業名称"
					xSql = xSql & "     , 99999 AS 店舗ｺｰﾄﾞ"
					xSql = xSql & "     , '' AS 店舗名称"
					xSql = xSql & "  FROM (" & afGetSqlTorihiisaki(vintKigyoKbn) & ") AS M_投稿先"
					xSql = xSql & "  LEFT JOIN"
					xSql = xSql & "       M_仕入先営業所"
					xSql = xSql & "    ON M_投稿先.企業CD = M_仕入先営業所.仕入先CD"
					xSql = xSql & " WHERE M_仕入先営業所.仕入先CD Is Not Null"
					xSql = xSql & " GROUP BY"
					xSql = xSql & "       M_投稿先.企業CD"
					xSql = xSql & "     , M_投稿先.企業名称"
				End If
				
			Else
				'それ以外の場合処理を抜ける
				Exit Function
			End If
			
		Case 3	'☆ 企業 ☆
			'企業を投稿先として利用可能な場合のみ返却する
			'　　⇒　掲示板に仕入先ログイン時
			'　　⇒　掲示板に企業本部ログイン時
			'　　⇒　社内情報交換に企業本部ログイン時
			'　　⇒　社内情報交換に企業店舗ログイン時
			If (   ((Not xblnFlgIntra) And (CInt(Session("ComType")) = 2)) _
				Or ((Not xblnFlgIntra) And (CInt(Session("ComType")) = 3)) _
				Or ((xblnFlgIntra)     And (CInt(Session("ComType")) = 3)) _
				Or ((xblnFlgIntra)     And (CInt(Session("ComType")) = 4))) Then
				
				'SQL作成
				xSql = xSql & "SELECT Right('000000000' + Convert(Varchar, M_投稿先.企業CD), 9) + Right('00000' + Convert(Varchar, M_投稿先.店舗CD), 5) AS ｺｰﾄﾞ"
				xSql = xSql & "     , M_投稿先.企業名称 + '(' + M_投稿先.店舗名称 + ')' AS 名称"
				xSql = xSql & "     , M_投稿先.企業CD AS ｿｰﾄ順1"
				xSql = xSql & "     , 2 AS ｿｰﾄ順2"
				xSql = xSql & "     , M_投稿先.企業CD"
				xSql = xSql & "     , M_投稿先.企業名称"
				xSql = xSql & "     , M_投稿先.店舗CD"
				xSql = xSql & "     , M_投稿先.店舗名称"
				xSql = xSql & "  FROM (" & afGetSqlTorihiisaki(vintKigyoKbn) & ") AS M_投稿先"
				'企業毎指定を行う場合、項目を追加
				'　　⇒　掲示板に仕入先(営業所指定無し)ログイン時
				If ((Not xblnFlgIntra) And (CInt(Session("ComType")) = 2) And (CInt(Session("BrcCd")) = 0)) Then
					xSql = xSql & " UNION "	'▽企業別指定分▽
					xSql = xSql & "SELECT Right('000000000' + Convert(Varchar, M_投稿先.企業CD), 9) + '99999' AS ｺｰﾄﾞ"
					xSql = xSql & "     , M_投稿先.企業名称 AS 名称"
					xSql = xSql & "     , M_投稿先.企業CD AS ｿｰﾄ順1"
					xSql = xSql & "     , 1 AS ｿｰﾄ順2"
					xSql = xSql & "     , M_投稿先.企業CD"
					xSql = xSql & "     , M_投稿先.企業名称"
					xSql = xSql & "     , 99999 AS 店舗ｺｰﾄﾞ"
					xSql = xSql & "     , '' AS 店舗名称"
					xSql = xSql & "  FROM (" & afGetSqlTorihiisaki(vintKigyoKbn) & ") AS M_投稿先"
					xSql = xSql & " GROUP BY"
					xSql = xSql & "       M_投稿先.企業CD"
					xSql = xSql & "     , M_投稿先.企業名称"
				End If
				
			Else
				'それ以外の場合処理を抜ける
				Exit Function
			End If
			
		Case 6	'☆ メーカ ☆
			'メーカーを投稿先として利用可能な場合のみ返却する
			'　　⇒　掲示板に仕入先ログイン時
			If ((Not xblnFlgIntra) And (CInt(Session("ComType")) = 2)) Then
				'SQL作成
				xSql = xSql & "SELECT Right('000000000' + Convert(Varchar, M_投稿先.企業CD), 9) + '00000' AS ｺｰﾄﾞ"
				xSql = xSql & "     , M_投稿先.企業名称    AS 名称"
				xSql = xSql & "     , M_投稿先.企業CD AS ｿｰﾄ順1"
				xSql = xSql & "     , 1 AS ｿｰﾄ順2"
				xSql = xSql & "     , M_投稿先.企業CD"
				xSql = xSql & "     , M_投稿先.企業名称"
				xSql = xSql & "     , 0 AS 店舗ｺｰﾄﾞ"
				xSql = xSql & "     , '' AS 店舗名称"
				xSql = xSql & "  FROM (" & afGetSqlTorihiisaki(vintKigyoKbn) & ") AS M_投稿先"
			Else
				'それ以外の場合処理を抜ける
				Exit Function
			End If
			
	End Select
	
	'『全て』フラグが立っている場合、投稿対象リストに全てを追加する
	If vblnFlgAll Then
		xSql = xSql & " UNION "
		xSql = xSql & "SELECT '99999999999999' AS ｺｰﾄﾞ"
		xSql = xSql & "     , '全て' AS 名称"
		xSql = xSql & "     , 0 AS ｿｰﾄ順1"
		xSql = xSql & "     , 0 AS ｿｰﾄ順2"
		xSql = xSql & "     , 0 AS 企業CD"
		xSql = xSql & "     , '' AS 企業名称"
		xSql = xSql & "     , 0 AS 店舗ｺｰﾄﾞ"
		xSql = xSql & "     , '' AS 店舗名称"
	End If
	
	'SQL文字列を返却
	afGetSqlToukouSelectList = xSql
	
End Function




'□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□
'                             文字列操作
'□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□

Function afShiftLenB(vStr)
'************************************************************************
'*  関数名　　: function afShiftLenB()
'*  版数　　　: 001
'*  機能概要　: LenB関数のシフトJIS版
'*  引数　　　: vStr : 対象文字列
'*  戻り値　　: バイト数
'*  備考　　　:
'*  更新履歴　: 2009/08/31 Ver 001 版数を001とする  by 鈴木
'************************************************************************
	Dim xIdx
	Dim xAscCode
	Dim xLenCnt
	
	xLenCnt = 0
	
	'空文字の場合
	If Len(vStr) = 0 Then
		afShiftLenB = 0
		Exit Function
	End If
	
	For xIdx = 1 to Len(vStr)
		'Asc関数で文字コード取得
		xAscCode = Asc(Mid(vStr, xIdx, 1))
		
		'文字コードの長さを半角=2、全角=4(2以上)として判断
		If Len(Hex(xAscCode)) > 2 Then
			xLenCnt = xLenCnt + 2
		Else
			xLenCnt = xLenCnt + 1
		End If
	Next
	
	'結果返却
	afShiftLenB = xLenCnt
End Function


Function afShiftLeftB(xStr, xInt)
'************************************************************************
'*  関数名　　: function afShiftLeftB()
'*  版数　　　: 001
'*  機能概要　: LeftB関数のシフトJIS版
'*  引数　　　: vStr : 対象文字列
'*  引数　　　: xInt : 指定バイト数
'*  戻り値　　: 文字列
'*  備考　　　:
'*  更新履歴　: 2009/08/31 Ver 001 版数を001とする  by 鈴木
'************************************************************************
	Dim xIdx
	Dim xAscCode
	Dim xLenCnt
	Dim xstrLeft
	
	'初期化
	xLenCnt = 0
	xstrLeft = ""
	
	'空文字、0len指定の場合
	If (Len(xStr) = 0) Or (xInt = 0) Then
		afShiftLeftB = ""
		Exit Function
	End If

	For xIdx = 1 to Len(xStr)
		
		'Asc関数で文字コード取得
		xAscCode = Asc(Mid(xStr, xIdx, 1))
		
		'半角は文字コードの長さが2、全角は4(2以上)として判断
		If Len(Hex(xAscCode)) > 2 Then
			xLenCnt = xLenCnt + 2
		Else
			xLenCnt = xLenCnt + 1
		End If
		
		If xLenCnt > Cint(xInt) Then
			Exit For
		Else
			xstrLeft = xstrLeft + Mid(xStr, xIdx, 1)
		End If
	Next
	
	'結果返却
	afShiftLeftB = xstrLeft
End Function




'□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□
'                             HTML作成
'□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□

Sub asAddHiddenSearchItem()
'************************************************************************
'*  関数名　　: Sub asAddHiddenSearchItem() 
'*  版数　　　: 001
'*  機能概要　: 検索条件持ち回り用のhidden項目をフォームに追加する
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/08/31 Ver 001 版数を001とする  by 鈴木
'************************************************************************
%>
	<INPUT type="hidden" name="hidSrcKeyWord"          value="<%= Request("hidSrcKeyWord")%>">
	<INPUT type="hidden" name="hidSrcKeyWordRdoAnd"    value="<%= Request("hidSrcKeyWordRdoAnd")%>">
	<INPUT type="hidden" name="hidSrcKeyWordChkTitle"  value="<%= Request("hidSrcKeyWordChkTitle")%>">
	<INPUT type="hidden" name="hidSrcKeyWordChkNaiyou" value="<%= Request("hidSrcKeyWordChkNaiyou")%>">
	<INPUT type="hidden" name="hidSrcKeyWordChkToukou" value="<%= Request("hidSrcKeyWordChkToukou")%>">
	<INPUT type="hidden" name="hidSrcFromYear"         value="<%= Request("hidSrcFromYear")%>">
	<INPUT type="hidden" name="hidSrcFromMonth"        value="<%= Request("hidSrcFromMonth")%>">
	<INPUT type="hidden" name="hidSrcFromDay"          value="<%= Request("hidSrcFromDay")%>">
	<INPUT type="hidden" name="hidSrcToYear"           value="<%= Request("hidSrcToYear")%>">
	<INPUT type="hidden" name="hidSrcToMonth"          value="<%= Request("hidSrcToMonth")%>">
	<INPUT type="hidden" name="hidSrcToDay"            value="<%= Request("hidSrcToDay")%>">
	<INPUT type="hidden" name="hidSrcChkImportant"     value="<%= Request("hidSrcChkImportant")%>">
	<INPUT type="hidden" name="hidSrcChkFile"          value="<%= Request("hidSrcChkFile")%>">
	<INPUT type="hidden" name="hidSrcChkUnread"        value="<%= Request("hidSrcChkUnread")%>">
	<INPUT type="hidden" name="hidSrcChkUnanswer"      value="<%= Request("hidSrcChkUnanswer")%>">
	<INPUT type="hidden" name="hidSrcChkWait"          value="<%= Request("hidSrcChkWait")%>">
	<INPUT type="hidden" name="hidSrcPrevSqlWhere"     value="<%= Request("hidSrcPrevSqlWhere")%>">
<%
End Sub



'□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□
'                             文字列操作
'□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□

Sub asOutputDBErrLogBBS(vobjErr, vstrAspName, vstrMethodName, vstrSQL)
'************************************************************************
'*  関数名　　: Sub asOutputDBErrLogBBS()
'*  版数　　　: 001
'*  機能概要　: 掲示板のDBエラー用にログ出力共通関数をラッピング
'*  引数　　　: vobjErr        : エラーオブジェク
'*      　　　: vstrAspName    : エラー発生ASP名
'*      　　　: vstrMethodName : エラー発生関数名
'*      　　　: vstrSQL        : SQL文字列
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/08/31 Ver 001 版数を001とする  by 鈴木
'************************************************************************
	Call csOutputLogTxt(vobjErr.number, vstrMethodName & "(" & vstrAspName & "):" & vobjErr.Description & "【SQL】" & vstrSQL, "Error", Session("PROCID"))
End Sub


%>