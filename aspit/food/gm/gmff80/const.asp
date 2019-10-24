
<%
'■定数■
Const EIGYO_NON_NM = "未設定"	'営業所未設定時の表示名称
Const ROUTE_NON_NM = "未設定"	'ﾙｰﾄｸﾞﾙｰﾌﾟｺｰﾄﾞ未設定時の表示名称

'=============================================================
'							明細取得
'=============================================================

Function afGetSqlSelectRouteTbl(shiireCd, eigyouCd)
'************************************************************************
'*  関数名　　: afGetSqlSelectRouteTbl
'*  版数　　　: 001
'*  機能概要　: 配送ルートテーブル取得用SQL作成
'*  引数　　　: 仕入先CD、営業所CD
'*  戻り値　　: SQL文
'*  備考　　　:
'*  更新履歴　: 2009/02/12 Ver 001 版数を001とする  by Suzuki
'************************************************************************
	Dim xStr
	xStr = ""
	xStr = xStr & "SELECT M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ.配送ﾙｰﾄｸﾞﾙｰﾌﾟCD"
	xStr = xStr & "     , M_配送ﾙｰﾄ.配送ﾙｰﾄCD"
	xStr = xStr & "     , M_配送ﾙｰﾄ.配送ﾙｰﾄ名称"
	xStr = xStr & "     , M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ.配送ﾙｰﾄｸﾞﾙｰﾌﾟ名称"
	xStr = xStr & "  FROM M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ"
	xStr = xStr & "  LEFT JOIN"
	xStr = xStr & "       M_配送ﾙｰﾄ設定"
	xStr = xStr & "    ON M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ.仕入先CD = M_配送ﾙｰﾄ設定.仕入先CD"
	xStr = xStr & "   AND M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ.営業所CD = M_配送ﾙｰﾄ設定.営業所CD"
	xStr = xStr & "   AND M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ.配送ﾙｰﾄｸﾞﾙｰﾌﾟCD = M_配送ﾙｰﾄ設定.配送ﾙｰﾄｸﾞﾙｰﾌﾟCD"
	xStr = xStr & "  LEFT JOIN"
	xStr = xStr & "       M_配送ﾙｰﾄ"
	xStr = xStr & "    ON M_配送ﾙｰﾄ設定.仕入先CD = M_配送ﾙｰﾄ.仕入先CD"
	xStr = xStr & "   AND M_配送ﾙｰﾄ設定.営業所CD = M_配送ﾙｰﾄ.営業所CD"
	xStr = xStr & "   AND M_配送ﾙｰﾄ設定.配送ﾙｰﾄCD = M_配送ﾙｰﾄ.配送ﾙｰﾄCD"
	xStr = xStr & " WHERE M_配送ﾙｰﾄ設定.仕入先CD = " & shiireCd
	xStr = xStr & "   AND M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ.営業所CD = " & eigyouCd
	'配送ﾙｰﾄｸﾞﾙｰﾌﾟが未設定の配送ﾙｰﾄ
	xStr = xStr & " UNION "
	xStr = xStr & "SELECT 0"
	xStr = xStr & "     , M_配送ﾙｰﾄ.配送ﾙｰﾄCD"
	xStr = xStr & "     , M_配送ﾙｰﾄ.配送ﾙｰﾄ名称"
	xStr = xStr & "     , '" & ROUTE_NON_NM & "'"
	xStr = xStr & "  FROM M_配送ﾙｰﾄ設定"
	xStr = xStr & "  LEFT JOIN"
	xStr = xStr & "       M_配送ﾙｰﾄ"
	xStr = xStr & "    ON M_配送ﾙｰﾄ設定.仕入先CD = M_配送ﾙｰﾄ.仕入先CD"
	xStr = xStr & "   AND M_配送ﾙｰﾄ設定.営業所CD = M_配送ﾙｰﾄ.営業所CD"
	xStr = xStr & "   AND M_配送ﾙｰﾄ設定.配送ﾙｰﾄCD = M_配送ﾙｰﾄ.配送ﾙｰﾄCD"
	xStr = xStr & " WHERE M_配送ﾙｰﾄ設定.配送ﾙｰﾄｸﾞﾙｰﾌﾟCD = 0"
	xStr = xStr & "   AND M_配送ﾙｰﾄ設定.仕入先CD = " & shiireCd
	xStr = xStr & "   AND M_配送ﾙｰﾄ設定.営業所CD = " & eigyouCd
	
	afGetSqlSelectRouteTbl = xStr
End Function

Function afGetSqlSelectWorkRoutePtnTbl(shiireCd, eigyouCd, sysDate)
'************************************************************************
'*  関数名　　: afGetSqlSelectWorkRoutePtnTbl
'*  版数　　　: 001
'*  機能概要　: 配送ルートパターン作業テーブル取得用SQL作成
'*  引数　　　: 支入先CD、営業所CD、システム日付
'*  戻り値　　: SQL文
'*  備考　　　:
'*  更新履歴　: 2009/02/12 Ver 001 版数を001とする  by Suzuki
'************************************************************************
	Dim xStr
	xStr = ""
	xStr = xStr & "	SELECT WM_配送ﾙｰﾄﾊﾟﾀｰﾝ.企業CD"
	xStr = xStr & "	     , M_企業.企業略称"
	xStr = xStr & "	     , WM_配送ﾙｰﾄﾊﾟﾀｰﾝ.店舗CD"
	xStr = xStr & "	     , M_店舗.店舗名称"
	xStr = xStr & "      , WM_配送ﾙｰﾄﾊﾟﾀｰﾝ.時間"
	xStr = xStr & "      , WM_配送ﾙｰﾄﾊﾟﾀｰﾝ.優先順位"
	xStr = xStr & "   FROM WM_配送ﾙｰﾄﾊﾟﾀｰﾝ"
	xStr = xStr & "   LEFT JOIN M_企業"
	xStr = xStr & "     ON WM_配送ﾙｰﾄﾊﾟﾀｰﾝ.企業CD = M_企業.企業CD"
	xStr = xStr & "   LEFT JOIN M_店舗"
	xStr = xStr & "     ON WM_配送ﾙｰﾄﾊﾟﾀｰﾝ.企業CD = M_店舗.企業CD"
	xStr = xStr & "    AND WM_配送ﾙｰﾄﾊﾟﾀｰﾝ.店舗CD = M_店舗.店舗CD"
	xStr = xStr & "  WHERE WM_配送ﾙｰﾄﾊﾟﾀｰﾝ.SESSIONID = " & Session.SessionID
	xStr = xStr & "    AND WM_配送ﾙｰﾄﾊﾟﾀｰﾝ.作成日時 = '" & sysDate & "'"
	xStr = xStr & "    AND WM_配送ﾙｰﾄﾊﾟﾀｰﾝ.仕入先CD = " & shiireCd
	xStr = xStr & "    AND WM_配送ﾙｰﾄﾊﾟﾀｰﾝ.営業所CD = " & eigyouCd
	xStr = xStr & "  ORDER BY WM_配送ﾙｰﾄﾊﾟﾀｰﾝ.優先順位"
	
	afGetSqlSelectWorkRoutePtnTbl = xStr
End Function

Function afGetSqlSelectRouteGpSettingTbl(shiireCd, eigyouCd, routeCd, sessionId, wkDate)
'************************************************************************
'*  関数名　　: afGetSqlSelectRouteGpSettingTbl
'*  版数　　　: 001
'*  機能概要　: 配送ルートグループの情報取得用SQL作成
'*  引数　　　: 支入先CD、営業所CD、配送ﾙｰﾄCD、セッションID、システ日付
'*  戻り値　　: SQL文
'*  備考　　　:
'*  更新履歴　: 2009/02/12 Ver 001 版数を001とする  by Suzuki
'************************************************************************
	Dim xStr
	xStr = ""
	xStr = xStr & "SELECT M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ.配送ﾙｰﾄｸﾞﾙｰﾌﾟCD"
	xStr = xStr & "     , M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ.配送ﾙｰﾄｸﾞﾙｰﾌﾟ名称"
	xStr = xStr & "     , ISNULL(WK_設定店舗数.設定店舗数, 0)"
	If routeCd <> "" Then
		xStr = xStr & "     , WK_配送ﾙｰﾄ設定有無.設定有無"
	Else
		xStr = xStr & "     , 0"
	End If
	xStr = xStr & "  FROM M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ"
	'=====設定店舗数====
	xStr = xStr & "  LEFT JOIN"
	xStr = xStr & "       (SELECT M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ.仕入先CD"
	xStr = xStr & "             , M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ.営業所CD"
	xStr = xStr & "             , M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ.配送ﾙｰﾄｸﾞﾙｰﾌﾟCD"
	xStr = xStr & "             , COUNT(M_配送ﾙｰﾄﾊﾟﾀｰﾝ.店舗CD) AS 設定店舗数"
	xStr = xStr & "          FROM M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ"
	xStr = xStr & "          LEFT JOIN"
	xStr = xStr & "               M_配送ﾙｰﾄ設定"
	xStr = xStr & "            ON M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ.仕入先CD = M_配送ﾙｰﾄ設定.仕入先CD"
	xStr = xStr & "           AND M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ.営業所CD = M_配送ﾙｰﾄ設定.営業所CD"
	xStr = xStr & "           AND M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ.配送ﾙｰﾄｸﾞﾙｰﾌﾟCD = M_配送ﾙｰﾄ設定.配送ﾙｰﾄｸﾞﾙｰﾌﾟCD"
	xStr = xStr & "          LEFT JOIN"
	xStr = xStr & "               M_配送ﾙｰﾄﾊﾟﾀｰﾝ"
	xStr = xStr & "            ON M_配送ﾙｰﾄ設定.仕入先CD = M_配送ﾙｰﾄﾊﾟﾀｰﾝ.仕入先CD"
	xStr = xStr & "           AND M_配送ﾙｰﾄ設定.営業所CD = M_配送ﾙｰﾄﾊﾟﾀｰﾝ.営業所CD"
	xStr = xStr & "           AND M_配送ﾙｰﾄ設定.配送ﾙｰﾄCD = M_配送ﾙｰﾄﾊﾟﾀｰﾝ.配送ﾙｰﾄCD"
	'                      ============== 閉店店舗対応(ここから) ==============
	xStr = xStr & "         INNER JOIN"
	xStr = xStr & "               (SELECT M_企業.企業CD"
	xStr = xStr & "                     , M_企業.企業略称"
	xStr = xStr & "                     , M_店舗.店舗CD"
	xStr = xStr & "                     , M_店舗.店舗名称"
	xStr = xStr & "                  FROM M_企業"
	xStr = xStr & "                 INNER JOIN"
	xStr = xStr & "                       M_店舗"
	xStr = xStr & "                    ON M_企業.企業CD = M_店舗.企業CD"
	xStr = xStr & "                  LEFT JOIN"
	xStr = xStr & "                       M_店舗詳細"
	xStr = xStr & "                    ON M_店舗.企業CD = M_店舗詳細.企業CD"
	xStr = xStr & "                   AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	xStr = xStr & "                  LEFT JOIN"
	xStr = xStr & "                       M_企業修正"
	xStr = xStr & "                    ON M_店舗.企業CD = M_企業修正.企業CD"
	xStr = xStr & "                 WHERE (CASE WHEN M_店舗詳細.aspitデータ終了日付 <> '9999/99/99'"
	xStr = xStr & "                             THEN CONVERT(VARCHAR, DATEADD(MONTH, M_企業修正.終了店舗表示期間, M_店舗詳細.aspitデータ終了日付), 111)"   
	xStr = xStr & "                             ELSE '9999/99/99' END"
	xStr = xStr & "                       ) >= '" & format(now(),"yyyy/mm/dd") & "'"
	xStr = xStr & "               ) WK_使用可能店舗"
	xStr = xStr & "            ON M_配送ﾙｰﾄﾊﾟﾀｰﾝ.企業CD = WK_使用可能店舗.企業CD"
	xStr = xStr & "           AND M_配送ﾙｰﾄﾊﾟﾀｰﾝ.店舗CD = WK_使用可能店舗.店舗CD"
	'                      ============== 閉店店舗対応(ここまで) ==============
	xStr = xStr & "         GROUP BY"
	xStr = xStr & "               M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ.仕入先CD"
	xStr = xStr & "             , M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ.営業所CD"
	xStr = xStr & "             , M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ.配送ﾙｰﾄｸﾞﾙｰﾌﾟCD"
	xStr = xStr & "       ) WK_設定店舗数"
	xStr = xStr & "    ON M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ.仕入先CD = WK_設定店舗数.仕入先CD"
	xStr = xStr & "   AND M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ.営業所CD = WK_設定店舗数.営業所CD"
	xStr = xStr & "   AND M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ.配送ﾙｰﾄｸﾞﾙｰﾌﾟCD = WK_設定店舗数.配送ﾙｰﾄｸﾞﾙｰﾌﾟCD"
	'=====配送ルート設定====
	If routeCd <> "" Then
		xStr = xStr & "  LEFT JOIN"
		xStr = xStr & "       (SELECT M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ.仕入先CD"
		xStr = xStr & "             , M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ.営業所CD"
		xStr = xStr & "             , M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ.配送ﾙｰﾄｸﾞﾙｰﾌﾟCD"
		xStr = xStr & "             , CASE WHEN M_配送ﾙｰﾄ設定.配送ﾙｰﾄCD IS NULL THEN 0"
		xStr = xStr & "                    ELSE 1 END AS 設定有無" 
		xStr = xStr & "          FROM M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ"
		xStr = xStr & "          LEFT JOIN"
		xStr = xStr & "               M_配送ﾙｰﾄ設定"
		xStr = xStr & "            ON M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ.仕入先CD = M_配送ﾙｰﾄ設定.仕入先CD"
		xStr = xStr & "           AND M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ.営業所CD = M_配送ﾙｰﾄ設定.営業所CD"
		xStr = xStr & "           AND M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ.配送ﾙｰﾄｸﾞﾙｰﾌﾟCD = M_配送ﾙｰﾄ設定.配送ﾙｰﾄｸﾞﾙｰﾌﾟCD"
		xStr = xStr & "           AND M_配送ﾙｰﾄ設定.配送ﾙｰﾄCD = " & routeCd
		xStr = xStr & "       ) WK_配送ﾙｰﾄ設定有無"
		xStr = xStr & "    ON M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ.仕入先CD = WK_配送ﾙｰﾄ設定有無.仕入先CD"
		xStr = xStr & "   AND M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ.営業所CD = WK_配送ﾙｰﾄ設定有無.営業所CD"
		xStr = xStr & "   AND M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ.配送ﾙｰﾄｸﾞﾙｰﾌﾟCD = WK_配送ﾙｰﾄ設定有無.配送ﾙｰﾄｸﾞﾙｰﾌﾟCD"
	End If
	'=====以降where句====
	xStr = xStr & " WHERE M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ.仕入先CD = " & shiireCd
	xStr = xStr & "   AND M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ.営業所CD = " & eigyouCd
	xStr = xStr & " ORDER BY"
	xStr = xStr & "       M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ.配送ﾙｰﾄｸﾞﾙｰﾌﾟCD"
	
	afGetSqlSelectRouteGpSettingTbl = xStr
End Function


Function afGetSqlSelectTotalStoreNum(shiireCd, eigyouCd)
'************************************************************************
'*  関数名　　: afGetSqlSelectTotalStoreNum
'*  版数　　　: 001
'*  機能概要　: 店舗検索用に企業のリストを取得する
'*  引数　　　: 仕入先CD、営業所CD
'*  戻り値　　: SQL文
'*  備考　　　:
'*  更新履歴　: 2009/02/12 Ver 001 版数を001とする  by Suzuki
'************************************************************************
	Dim xStr
	xStr = ""
	xStr = xStr & "SELECT COUNT(M_店舗仕入先選択.店舗CD)"
	xStr = xStr & "  FROM M_店舗仕入先選択"
	xStr = xStr & "  LEFT JOIN M_仕入先営業所設定"
	xStr = xStr & "    ON M_店舗仕入先選択.企業CD = M_仕入先営業所設定.企業CD"
	xStr = xStr & "   AND M_店舗仕入先選択.店舗CD = M_仕入先営業所設定.店舗CD"
	xStr = xStr & "   AND M_店舗仕入先選択.仕入先CD = M_仕入先営業所設定.仕入先CD"
	'              ============== 閉店店舗対応(ここから) ==============
	xStr = xStr & " INNER JOIN"
	xStr = xStr & "       (SELECT M_企業.企業CD"
	xStr = xStr & "             , M_企業.企業略称"
	xStr = xStr & "             , M_店舗.店舗CD"
	xStr = xStr & "             , M_店舗.店舗名称"
	xStr = xStr & "          FROM M_企業"
	xStr = xStr & "         INNER JOIN"
	xStr = xStr & "               M_店舗"
	xStr = xStr & "            ON M_企業.企業CD = M_店舗.企業CD"
	xStr = xStr & "          LEFT JOIN"
	xStr = xStr & "               M_店舗詳細"
	xStr = xStr & "            ON M_店舗.企業CD = M_店舗詳細.企業CD"
	xStr = xStr & "           AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	xStr = xStr & "          LEFT JOIN"
	xStr = xStr & "               M_企業修正"
	xStr = xStr & "            ON M_店舗.企業CD = M_企業修正.企業CD"
	xStr = xStr & "         WHERE (CASE WHEN M_店舗詳細.aspitデータ終了日付 <> '9999/99/99'"
	xStr = xStr & "                     THEN CONVERT(VARCHAR, DATEADD(MONTH, M_企業修正.終了店舗表示期間, M_店舗詳細.aspitデータ終了日付), 111)"   
	xStr = xStr & "                     ELSE '9999/99/99' END"
	xStr = xStr & "               ) >= '" & format(now(),"yyyy/mm/dd") & "'"
	xStr = xStr & "       ) WK_使用可能店舗"
	xStr = xStr & "    ON M_店舗仕入先選択.企業CD = WK_使用可能店舗.企業CD"
	xStr = xStr & "   AND M_店舗仕入先選択.店舗CD = WK_使用可能店舗.店舗CD"
	'              ============== 閉店店舗対応(ここまで) ==============
	xStr = xStr & " WHERE M_店舗仕入先選択.仕入先CD = " & shiireCd
	If CLng(eigyouCd) = 0 Then
		xStr = xStr & " AND	M_仕入先営業所設定.営業所CD IS NULL "
	Else
		xStr = xStr & " AND	M_仕入先営業所設定.営業所CD = " & eigyouCd
	End If
	xStr = xStr & " GROUP BY M_店舗仕入先選択.仕入先CD, M_仕入先営業所設定.営業所CD"
	afGetSqlSelectTotalStoreNum = xStr
End Function

'=============================================================
'						店舗検索条件・結果
'=============================================================

Function afGetSqlSelectKigyoList(shiireCd, eigyouCd)
'************************************************************************
'*  関数名　　: afGetSqlSelectKigyoList
'*  版数　　　: 001
'*  機能概要　: 店舗検索用に企業のリストを取得する
'*  引数　　　: 仕入先CD、営業所CD
'*  戻り値　　: SQL文
'*  備考　　　:
'*  更新履歴　: 2009/02/12 Ver 001 版数を001とする  by Suzuki
'************************************************************************
	Dim xStr
	xStr = ""
	xStr = xStr & " SELECT DISTINCT"
	xStr = xStr & "        M_店舗仕入先選択.企業CD"
	xStr = xStr & "	     , M_企業.企業略称"
	xStr = xStr & "   FROM M_店舗仕入先選択"
	xStr = xStr & "  INNER JOIN M_企業仕入先"
	xStr = xStr & "     ON M_店舗仕入先選択.企業CD = M_企業仕入先.企業CD"
	xStr = xStr & "    AND M_店舗仕入先選択.仕入先CD = M_企業仕入先.仕入先CD"
	xStr = xStr & "  INNER JOIN M_企業"
	xStr = xStr & "     ON M_店舗仕入先選択.企業CD = M_企業.企業CD"
	xStr = xStr & "  INNER JOIN M_店舗"
	xStr = xStr & "     ON M_店舗仕入先選択.企業CD = M_店舗.企業CD"
	xStr = xStr & "    AND M_店舗仕入先選択.店舗CD = M_店舗.店舗CD"
	xStr = xStr & "   LEFT JOIN M_仕入先営業所設定"
	xStr = xStr & "     ON M_店舗仕入先選択.企業CD = M_仕入先営業所設定.企業CD"
	xStr = xStr & "    AND M_店舗仕入先選択.店舗CD = M_仕入先営業所設定.店舗CD"
	xStr = xStr & "    AND M_店舗仕入先選択.仕入先CD = M_仕入先営業所設定.仕入先CD"
	xStr = xStr & "  WHERE M_店舗仕入先選択.仕入先CD = " & shiireCd
	If eigyouCd = "0" Then
		xStr = xStr & " AND	M_仕入先営業所設定.営業所CD IS NULL "
	Else
		xStr = xStr & " AND	M_仕入先営業所設定.営業所CD = " & eigyouCd
	End If
	xStr = xStr & "  UNION SELECT 0, '選択無し'"
	xStr = xStr & "  ORDER BY M_店舗仕入先選択.企業CD"
	
	afGetSqlSelectKigyoList = xStr
End Function

Function afGetSqlSelectGyoutaiList(shiireCd, eigyouCd)
'************************************************************************
'*  関数名　　: afGetSqlSelectGyoutaiList
'*  版数　　　: 001
'*  機能概要　: 店舗検索用に業態のリストを取得する
'*  引数　　　: 仕入先CD、営業所CD
'*  戻り値　　: SQL文
'*  備考　　　:
'*  更新履歴　: 2009/02/12 Ver 001 版数を001とする  by Suzuki
'************************************************************************
	Dim xStr
	xStr = ""
	xStr = xStr & " SELECT DISTINCT"
	xStr = xStr & "        M_店舗仕入先選択.企業CD"
	xStr = xStr & "	     , M_業態.業態CD"
	xStr = xStr & "	     , M_業態.業態名称"
	xStr = xStr & "   FROM M_店舗仕入先選択"
	xStr = xStr & "   LEFT JOIN M_仕入先営業所設定"
	xStr = xStr & "     ON M_店舗仕入先選択.企業CD = M_仕入先営業所設定.企業CD"
	xStr = xStr & "    AND M_店舗仕入先選択.店舗CD = M_仕入先営業所設定.店舗CD"
	xStr = xStr & "    AND M_店舗仕入先選択.仕入先CD = M_仕入先営業所設定.仕入先CD"
	xStr = xStr & "  INNER JOIN M_企業仕入先"
	xStr = xStr & "     ON M_店舗仕入先選択.企業CD = M_企業仕入先.企業CD"
	xStr = xStr & "    AND M_店舗仕入先選択.仕入先CD = M_企業仕入先.仕入先CD"
	xStr = xStr & "  INNER JOIN M_企業"
	xStr = xStr & "     ON M_店舗仕入先選択.企業CD = M_企業.企業CD"
	xStr = xStr & "  INNER JOIN M_店舗"
	xStr = xStr & "     ON M_店舗仕入先選択.企業CD = M_店舗.企業CD"
	xStr = xStr & "    AND M_店舗仕入先選択.店舗CD = M_店舗.店舗CD"
	xStr = xStr & "  INNER JOIN M_業態"
	xStr = xStr & "     ON M_店舗.企業CD = M_業態.企業CD"
	xStr = xStr & "    AND M_店舗.業態CD = M_業態.業態CD"
	xStr = xStr & "  WHERE M_店舗仕入先選択.仕入先CD = " & shiireCd
	If CLng(eigyouCd) = 0 Then
		xStr = xStr & " AND	M_仕入先営業所設定.営業所CD IS NULL "
	Else
		xStr = xStr & " AND	M_仕入先営業所設定.営業所CD = " & eigyouCd
	End If
	'各企業コードごとに空白欄を追加
	xStr = xStr & "  UNION "
	xStr = xStr & " SELECT DISTINCT"
	xStr = xStr & "        M_店舗仕入先選択.企業CD"
	xStr = xStr & "	     , 0"
	xStr = xStr & "	     , '選択無し'"
	xStr = xStr & "   FROM M_店舗仕入先選択"
	xStr = xStr & "   LEFT JOIN M_仕入先営業所設定"
	xStr = xStr & "     ON M_店舗仕入先選択.企業CD = M_仕入先営業所設定.企業CD"
	xStr = xStr & "    AND M_店舗仕入先選択.店舗CD = M_仕入先営業所設定.店舗CD"
	xStr = xStr & "    AND M_店舗仕入先選択.仕入先CD = M_仕入先営業所設定.仕入先CD"
	xStr = xStr & "  INNER JOIN M_企業仕入先"
	xStr = xStr & "     ON M_店舗仕入先選択.企業CD = M_企業仕入先.企業CD"
	xStr = xStr & "    AND M_店舗仕入先選択.仕入先CD = M_企業仕入先.仕入先CD"
	xStr = xStr & "  INNER JOIN M_企業"
	xStr = xStr & "     ON M_店舗仕入先選択.企業CD = M_企業.企業CD"
	xStr = xStr & "  WHERE M_店舗仕入先選択.仕入先CD = " & shiireCd
	If CLng(eigyouCd) = 0 Then
		xStr = xStr & " AND	M_仕入先営業所設定.営業所CD IS NULL "
	Else
		xStr = xStr & " AND	M_仕入先営業所設定.営業所CD = " & eigyouCd
	End If
	xStr = xStr & "  UNION SELECT 0, 0, '選択無し'"
	xStr = xStr & "  ORDER BY M_店舗仕入先選択.企業CD, M_業態.業態CD"
	
	afGetSqlSelectGyoutaiList = xStr
End Function

Function afGetSqlSelectAreaList(shiireCd, eigyouCd)
'************************************************************************
'*  関数名　　: afGetSqlSelectAreaList
'*  版数　　　: 001
'*  機能概要　: 店舗検索用に地区のリストを取得する
'*  引数　　　: 支入先CD、営業所CD
'*  戻り値　　: SQL文
'*  備考　　　:
'*  更新履歴　: 2009/02/12 Ver 001 版数を001とする  by Suzuki
'************************************************************************
	Dim xStr
	xStr = ""
	xStr = xStr & " SELECT DISTINCT"
	xStr = xStr & "        M_店舗仕入先選択.企業CD"
	xStr = xStr & "	     , M_地区.地区CD"
	xStr = xStr & "	     , M_地区.地区名称"
	xStr = xStr & "   FROM M_店舗仕入先選択"
	xStr = xStr & "   LEFT JOIN M_仕入先営業所設定"
	xStr = xStr & "     ON M_店舗仕入先選択.企業CD = M_仕入先営業所設定.企業CD"
	xStr = xStr & "    AND M_店舗仕入先選択.店舗CD = M_仕入先営業所設定.店舗CD"
	xStr = xStr & "    AND M_店舗仕入先選択.仕入先CD = M_仕入先営業所設定.仕入先CD"
	xStr = xStr & "  INNER JOIN M_企業仕入先"
	xStr = xStr & "     ON M_店舗仕入先選択.企業CD = M_企業仕入先.企業CD"
	xStr = xStr & "    AND M_店舗仕入先選択.仕入先CD = M_企業仕入先.仕入先CD"
	xStr = xStr & "  INNER JOIN M_企業"
	xStr = xStr & "     ON M_店舗仕入先選択.企業CD = M_企業.企業CD"
	xStr = xStr & "  INNER JOIN M_店舗"
	xStr = xStr & "     ON M_店舗仕入先選択.企業CD = M_店舗.企業CD"
	xStr = xStr & "    AND M_店舗仕入先選択.店舗CD = M_店舗.店舗CD"
	xStr = xStr & "  INNER JOIN M_地区"
	xStr = xStr & "     ON M_店舗.企業CD = M_地区.企業CD"
	xStr = xStr & "    AND M_店舗.地区CD = M_地区.地区CD"
	xStr = xStr & "  WHERE M_店舗仕入先選択.仕入先CD = " & shiireCd
	If CLng(eigyouCd) = 0 Then
		xStr = xStr & " AND	M_仕入先営業所設定.営業所CD IS NULL "
	Else
		xStr = xStr & " AND	M_仕入先営業所設定.営業所CD = " & eigyouCd
	End If
	'各企業コードごとに空白欄を追加
	xStr = xStr & "  UNION "
	xStr = xStr & " SELECT DISTINCT"
	xStr = xStr & "        M_店舗仕入先選択.企業CD"
	xStr = xStr & "	     , 0"
	xStr = xStr & "	     , '選択無し'"
	xStr = xStr & "   FROM M_店舗仕入先選択"
	xStr = xStr & "   LEFT JOIN M_仕入先営業所設定"
	xStr = xStr & "     ON M_店舗仕入先選択.企業CD = M_仕入先営業所設定.企業CD"
	xStr = xStr & "    AND M_店舗仕入先選択.店舗CD = M_仕入先営業所設定.店舗CD"
	xStr = xStr & "    AND M_店舗仕入先選択.仕入先CD = M_仕入先営業所設定.仕入先CD"
	xStr = xStr & "  INNER JOIN M_企業仕入先"
	xStr = xStr & "     ON M_店舗仕入先選択.企業CD = M_企業仕入先.企業CD"
	xStr = xStr & "    AND M_店舗仕入先選択.仕入先CD = M_企業仕入先.仕入先CD"
	xStr = xStr & "  INNER JOIN M_企業"
	xStr = xStr & "     ON M_店舗仕入先選択.企業CD = M_企業.企業CD"
	xStr = xStr & "  WHERE M_店舗仕入先選択.仕入先CD = " & shiireCd
	If CLng(eigyouCd) = 0 Then
		xStr = xStr & " AND	M_仕入先営業所設定.営業所CD IS NULL "
	Else
		xStr = xStr & " AND	M_仕入先営業所設定.営業所CD = " & eigyouCd
	End If
	xStr = xStr & "  UNION SELECT 0, 0, '選択無し'"
	xStr = xStr & "  ORDER BY M_店舗仕入先選択.企業CD, M_地区.地区CD"
	
	afGetSqlSelectAreaList = xStr
End Function

Function afGetSqlSelectRouteGpList(shiireCd, eigyouCd)
'************************************************************************
'*  関数名　　: afGetSqlSelectRouteGpList
'*  版数　　　: 001
'*  機能概要　: 店舗検索用に配送ルートグループのリストを取得する
'*  引数　　　: 支入先CD、営業所CD
'*  戻り値　　: SQL文
'*  備考　　　:
'*  更新履歴　: 2009/02/12 Ver 001 版数を001とする  by Suzuki
'************************************************************************
	Dim xStr
	xStr = ""
	xStr = xStr & " SELECT 配送ﾙｰﾄｸﾞﾙｰﾌﾟCD"
	xStr = xStr & "	     , 配送ﾙｰﾄｸﾞﾙｰﾌﾟ名称"
	xStr = xStr & "   FROM M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ"
	xStr = xStr & "  WHERE 仕入先CD = " & shiireCd
	xStr = xStr & "    AND 営業所CD = " & eigyouCd
	xStr = xStr & "  UNION SELECT 0, '選択無し'"
	xStr = xStr & "  ORDER BY 配送ﾙｰﾄｸﾞﾙｰﾌﾟCD"
	
	afGetSqlSelectRouteGpList = xStr
End Function

Function afGetSqlSelectSrcStoreResultTbl(shiireCd, eigyouCd, sysDate, kigyoCd, gyotaiCd, areaCd, routeGpCd)
'************************************************************************
'*  関数名　　: afGetSqlSelectSrcStoreResultTbl
'*  版数　　　: 001
'*  機能概要　: 店舗検索の結果を取得する
'*  引数　　　: 支入先CD、営業所CD、システム日付、企業CD、業態CD、地区CD、配送ﾙｰﾄｸﾞﾙｰﾌﾟCD
'*  戻り値　　: SQL文
'*  備考　　　: 検索条件に用いない場合は空文字を入力
'*  更新履歴　: 2009/02/12 Ver 001 版数を001とする  by Suzuki
'************************************************************************
	Dim xStr
	xStr = ""
	xStr = xStr & " SELECT DISTINCT"
	xStr = xStr & "        M_店舗仕入先選択.企業CD"
	xStr = xStr & "	     , WK_使用可能店舗.企業略称"
	xStr = xStr & "	     , M_店舗仕入先選択.店舗CD"
	xStr = xStr & "	     , WK_使用可能店舗.店舗名称"
	xStr = xStr & "   FROM M_店舗仕入先選択"
	xStr = xStr & "   LEFT JOIN M_仕入先営業所設定"
	xStr = xStr & "     ON M_店舗仕入先選択.企業CD = M_仕入先営業所設定.企業CD"
	xStr = xStr & "    AND M_店舗仕入先選択.店舗CD = M_仕入先営業所設定.店舗CD"
	xStr = xStr & "    AND M_店舗仕入先選択.仕入先CD = M_仕入先営業所設定.仕入先CD"
	xStr = xStr & "  INNER JOIN M_企業仕入先"
	xStr = xStr & "     ON M_店舗仕入先選択.企業CD = M_企業仕入先.企業CD"
	xStr = xStr & "    AND M_店舗仕入先選択.仕入先CD = M_企業仕入先.仕入先CD"
	'              ============== 閉店店舗対応(ここから) ==============
	xStr = xStr & " INNER JOIN"
	xStr = xStr & "       (SELECT M_企業.企業CD"
	xStr = xStr & "             , M_企業.企業略称"
	xStr = xStr & "             , M_店舗.店舗CD"
	xStr = xStr & "             , M_店舗.店舗名称"
	xStr = xStr & "             , M_店舗.地区CD"
	xStr = xStr & "             , M_店舗.業態CD"
	xStr = xStr & "          FROM M_企業"
	xStr = xStr & "         INNER JOIN"
	xStr = xStr & "               M_店舗"
	xStr = xStr & "            ON M_企業.企業CD = M_店舗.企業CD"
	xStr = xStr & "          LEFT JOIN"
	xStr = xStr & "               M_店舗詳細"
	xStr = xStr & "            ON M_店舗.企業CD = M_店舗詳細.企業CD"
	xStr = xStr & "           AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	xStr = xStr & "          LEFT JOIN"
	xStr = xStr & "               M_企業修正"
	xStr = xStr & "            ON M_店舗.企業CD = M_企業修正.企業CD"
	xStr = xStr & "         WHERE (CASE WHEN M_店舗詳細.aspitデータ終了日付 <> '9999/99/99'"
	xStr = xStr & "                     THEN CONVERT(VARCHAR, DATEADD(MONTH, M_企業修正.終了店舗表示期間, M_店舗詳細.aspitデータ終了日付), 111)"   
	xStr = xStr & "                     ELSE '9999/99/99' END"
	xStr = xStr & "               ) >= '" & format(now(),"yyyy/mm/dd") & "'"
	xStr = xStr & "       ) WK_使用可能店舗"
	xStr = xStr & "    ON M_店舗仕入先選択.企業CD = WK_使用可能店舗.企業CD"
	xStr = xStr & "   AND M_店舗仕入先選択.店舗CD = WK_使用可能店舗.店舗CD"
	'              ============== 閉店店舗対応(ここまで) ==============
	'検索条件 ---- 業態
	If (gyotaiCd <> "") And (gyotaiCd <> "0") Then
		xStr = xStr & "  INNER JOIN M_業態"
		xStr = xStr & "     ON WK_使用可能店舗.企業CD = M_業態.企業CD"
		xStr = xStr & "    AND WK_使用可能店舗.業態CD = M_業態.業態CD"
		xStr = xStr & "    AND M_業態.業態CD = " & gyotaiCd
	End If
	'検索条件 ---- 地区
	If (areaCd <> "") And (areaCd <> "0") Then
		xStr = xStr & "  INNER JOIN M_地区"
		xStr = xStr & "     ON WK_使用可能店舗.企業CD = M_地区.企業CD"
		xStr = xStr & "    AND WK_使用可能店舗.地区CD = M_地区.地区CD"
		xStr = xStr & "    AND M_地区.地区CD = " & areaCd
	End If
	'検索条件 ---- 配送ﾙｰﾄｸﾞﾙｰﾌﾟ①
	If (routeGpCd <> "") And (routeGpCd <> "0") Then
		xStr = xStr & "   LEFT JOIN (SELECT DISTINCT"
		xStr = xStr & "                     M_配送ﾙｰﾄﾊﾟﾀｰﾝ.企業CD"
		xStr = xStr & "                   , M_配送ﾙｰﾄﾊﾟﾀｰﾝ.店舗CD"
		xStr = xStr & "                FROM M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ"
		xStr = xStr & "                LEFT JOIN M_配送ﾙｰﾄ設定"
		xStr = xStr & "                  ON M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ.仕入先CD = M_配送ﾙｰﾄ設定.仕入先CD"
		xStr = xStr & "                 AND M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ.営業所CD = M_配送ﾙｰﾄ設定.営業所CD"
		xStr = xStr & "                 AND M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ.配送ﾙｰﾄｸﾞﾙｰﾌﾟCD = M_配送ﾙｰﾄ設定.配送ﾙｰﾄｸﾞﾙｰﾌﾟCD"
		xStr = xStr & "                LEFT JOIN M_配送ﾙｰﾄﾊﾟﾀｰﾝ"
		xStr = xStr & "                  ON M_配送ﾙｰﾄ設定.仕入先CD = M_配送ﾙｰﾄﾊﾟﾀｰﾝ.仕入先CD"
		xStr = xStr & "                 AND M_配送ﾙｰﾄ設定.営業所CD = M_配送ﾙｰﾄﾊﾟﾀｰﾝ.営業所CD"
		xStr = xStr & "                 AND M_配送ﾙｰﾄ設定.配送ﾙｰﾄCD = M_配送ﾙｰﾄﾊﾟﾀｰﾝ.配送ﾙｰﾄCD"
		xStr = xStr & "               WHERE M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ.仕入先CD = " & shiireCd
		xStr = xStr & "                 AND M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ.営業所CD = " & eigyouCd
		xStr = xStr & "                 AND M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ.配送ﾙｰﾄｸﾞﾙｰﾌﾟCD = " & routeGpCd
		xStr = xStr & "        ) WK_配送ﾙｰﾄ設定"
		xStr = xStr & "     ON M_店舗仕入先選択.企業CD = WK_配送ﾙｰﾄ設定.企業CD"
		xStr = xStr & "    AND M_店舗仕入先選択.店舗CD = WK_配送ﾙｰﾄ設定.店舗CD"
	End If
	'              WK_配送ﾙｰﾄﾊﾟﾀｰﾝに存在しない店舗のみを選ぶ
	xStr = xStr & "   LEFT JOIN (SELECT WM_配送ﾙｰﾄﾊﾟﾀｰﾝ.企業CD"
	xStr = xStr & "                   , WM_配送ﾙｰﾄﾊﾟﾀｰﾝ.店舗CD"
	xStr = xStr & "                FROM WM_配送ﾙｰﾄﾊﾟﾀｰﾝ"
	xStr = xStr & "               WHERE WM_配送ﾙｰﾄﾊﾟﾀｰﾝ.SESSIONID = " & Session.SessionID
	xStr = xStr & "                 AND WM_配送ﾙｰﾄﾊﾟﾀｰﾝ.作成日時 = '" & sysDate & "'"
	xStr = xStr & "                 AND WM_配送ﾙｰﾄﾊﾟﾀｰﾝ.仕入先CD = " & shiireCd
	xStr = xStr & "                 AND WM_配送ﾙｰﾄﾊﾟﾀｰﾝ.営業所CD = " & eigyouCd
	xStr = xStr & "        ) WK_配送ﾙｰﾄﾊﾟﾀｰﾝ"
	xStr = xStr & "     ON M_店舗仕入先選択.企業CD = WK_配送ﾙｰﾄﾊﾟﾀｰﾝ.企業CD"
	xStr = xStr & "    AND M_店舗仕入先選択.店舗CD = WK_配送ﾙｰﾄﾊﾟﾀｰﾝ.店舗CD"
	xStr = xStr & "  WHERE M_店舗仕入先選択.仕入先CD = " & shiireCd
	xStr = xStr & "    AND WK_配送ﾙｰﾄﾊﾟﾀｰﾝ.店舗CD IS NULL"
	If CLng(eigyouCd) = 0 Then
		xStr = xStr & " AND	M_仕入先営業所設定.営業所CD IS NULL "
	Else
		xStr = xStr & " AND	M_仕入先営業所設定.営業所CD = " & eigyouCd
	End If
	'検索条件 ---- 企業コード
	If (kigyoCd <> "") And (kigyoCd <> "0") Then
		xStr = xStr & " AND M_店舗仕入先選択.企業CD = " & kigyoCd
	End If
	'検索条件 ---- 配送ﾙｰﾄｸﾞﾙｰﾌﾟ②
	If (routeGpCd <> "") And (routeGpCd <> "0") Then
		xStr = xStr & "    AND WK_配送ﾙｰﾄ設定.店舗CD IS NULL"
	End If
	
	afGetSqlSelectSrcStoreResultTbl = xStr
End Function


'=============================================================
'						WK_配送ﾙｰﾄﾊﾟﾀｰﾝ操作
'=============================================================

Function afGetSqlClearWorkTbl()
'************************************************************************
'*  関数名　　: afGetSqlClearWorkTbl
'*  版数　　　: 001
'*  機能概要　: WK_配送ﾙｰﾄﾊﾟﾀｰﾝのデータをクリアする
'*  引数　　　: システム日付
'*  戻り値　　: SQL文
'*  備考　　　: 
'*  更新履歴　: 2009/02/12 Ver 001 版数を001とする  by Suzuki
'************************************************************************
	Dim xStr
	xStr = ""
	xStr = xStr & "DELETE "
	xStr = xStr & "  FROM WM_配送ﾙｰﾄﾊﾟﾀｰﾝ"
	xStr = xStr & " WHERE SESSIONID = " & Session.SessionID
	afGetSqlClearWorkTbl = xStr
End Function

Function afGetSqlSetupWorkTbl(shiireCd, eigyouCd, routeCd, sysDate)
'************************************************************************
'*  関数名　　: afGetSqlSetupWorkTbl
'*  版数　　　: 001
'*  機能概要　: WK_配送ﾙｰﾄﾊﾟﾀｰﾝに初期データをセットする
'*  引数　　　: 仕入先CD、営業所CD、配送ﾙｰﾄCD、システム日付
'*  戻り値　　: SQL文
'*  備考　　　: 
'*  更新履歴　: 2009/02/12 Ver 001 版数を001とする  by Suzuki
'************************************************************************
	Dim xStr
	xStr = ""
	xStr = xStr & "INSERT INTO WM_配送ﾙｰﾄﾊﾟﾀｰﾝ "
	xStr = xStr & "SELECT " & Session.SessionID
	xStr = xStr & "     , '" & sysDate & "'"
	xStr = xStr & "     , M_配送ﾙｰﾄﾊﾟﾀｰﾝ.仕入先CD"
	xStr = xStr & "     , M_配送ﾙｰﾄﾊﾟﾀｰﾝ.営業所CD"
	xStr = xStr & "     , M_配送ﾙｰﾄﾊﾟﾀｰﾝ.企業CD"
	xStr = xStr & "     , M_配送ﾙｰﾄﾊﾟﾀｰﾝ.店舗CD"
	xStr = xStr & "     , M_配送ﾙｰﾄﾊﾟﾀｰﾝ.配送ﾙｰﾄCD"
	xStr = xStr & "     , M_配送ﾙｰﾄﾊﾟﾀｰﾝ.優先順位"
	xStr = xStr & "     , M_配送ﾙｰﾄﾊﾟﾀｰﾝ.時間"
	xStr = xStr & "  FROM M_配送ﾙｰﾄﾊﾟﾀｰﾝ"
	'              ============== 閉店店舗対応(ここから) ==============
	xStr = xStr & " INNER JOIN"
	xStr = xStr & "       (SELECT M_企業.企業CD"
	xStr = xStr & "             , M_企業.企業略称"
	xStr = xStr & "             , M_店舗.店舗CD"
	xStr = xStr & "             , M_店舗.店舗名称"
	xStr = xStr & "          FROM M_企業"
	xStr = xStr & "         INNER JOIN"
	xStr = xStr & "               M_店舗"
	xStr = xStr & "            ON M_企業.企業CD = M_店舗.企業CD"
	xStr = xStr & "          LEFT JOIN"
	xStr = xStr & "               M_店舗詳細"
	xStr = xStr & "            ON M_店舗.企業CD = M_店舗詳細.企業CD"
	xStr = xStr & "           AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	xStr = xStr & "          LEFT JOIN"
	xStr = xStr & "               M_企業修正"
	xStr = xStr & "            ON M_店舗.企業CD = M_企業修正.企業CD"
	xStr = xStr & "         WHERE (CASE WHEN M_店舗詳細.aspitデータ終了日付 <> '9999/99/99'"
	xStr = xStr & "                     THEN CONVERT(VARCHAR, DATEADD(MONTH, M_企業修正.終了店舗表示期間, M_店舗詳細.aspitデータ終了日付), 111)"   
	xStr = xStr & "                     ELSE '9999/99/99' END"
	xStr = xStr & "               ) >= '" & format(now(),"yyyy/mm/dd") & "'"
	xStr = xStr & "       ) WK_使用可能店舗"
	xStr = xStr & "    ON M_配送ﾙｰﾄﾊﾟﾀｰﾝ.企業CD = WK_使用可能店舗.企業CD"
	xStr = xStr & "   AND M_配送ﾙｰﾄﾊﾟﾀｰﾝ.店舗CD = WK_使用可能店舗.店舗CD"
	'              ============== 閉店店舗対応(ここまで) ==============
	xStr = xStr & " WHERE 仕入先CD = " & shiireCd
	xStr = xStr & "   AND 営業所CD = " & eigyouCd
	xStr = xStr & "   AND 配送ﾙｰﾄCD = " & routeCd
	afGetSqlSetupWorkTbl = xStr
End Function

Function afGetSqlAddStoreToWorkTbl(shiireCd, eigyouCd, kigyoCd, storeCd, sysDate)
'************************************************************************
'*  関数名　　: afGetSqlAddStoreToWorkTbl
'*  版数　　　: 001
'*  機能概要　: WK_配送ﾙｰﾄﾊﾟﾀｰﾝに店舗を追加する
'*  引数　　　: 仕入先CD、営業所CD、企業CD、店舗CD、システム日付
'*  戻り値　　: SQL文
'*  備考　　　: 
'*  更新履歴　: 2009/02/12 Ver 001 版数を001とする  by Suzuki
'************************************************************************
	Dim xStr
	xStr = ""
	xStr = xStr & "INSERT INTO WM_配送ﾙｰﾄﾊﾟﾀｰﾝ " 
	xStr = xStr & "SELECT  " & Session.SessionID
	xStr = xStr & "     , '" & sysDate & "'" 
	xStr = xStr & "     ,  " & shiireCd
	xStr = xStr & "     ,  " & eigyouCd
	xStr = xStr & "     ,  " & kigyoCd
	xStr = xStr & "     ,  " & storeCd
	xStr = xStr & "     , 0"
	xStr = xStr & "     , ISNULL((SELECT ISNULL(MAX(優先順位), -1) + 1"
	xStr = xStr & "                 FROM WM_配送ﾙｰﾄﾊﾟﾀｰﾝ"
	xStr = xStr & "                WHERE SESSIONID = " & Session.SessionID
	xStr = xStr & "                  AND 作成日時 = '" & sysDate & "'"
	xStr = xStr & "                  AND 仕入先CD = " & shiireCd
	xStr = xStr & "                  AND 営業所CD = " & eigyouCd
	xStr = xStr & "                GROUP BY SESSIONID), 0)"
	xStr = xStr & "     , ''"
	afGetSqlAddStoreToWorkTbl = xStr
End Function

Function afGetSqlUpdateWorkTblSetTime(strTime, shiireCd, eigyouCd, priority, sysDate)
'************************************************************************
'*  関数名　　: afGetSqlUpdateWorkTblSetTime
'*  版数　　　: 001
'*  機能概要　: WK_配送ﾙｰﾄﾊﾟﾀｰﾝの時間を変更する
'*  引数　　　: 時間、仕入先CD、営業所CD、優先順位、システム日付
'*  戻り値　　: SQL文
'*  備考　　　: 
'*  更新履歴　: 2009/02/12 Ver 001 版数を001とする  by Suzuki
'************************************************************************
	Dim xStr
	xStr = ""
	xStr = xStr & "UPDATE WM_配送ﾙｰﾄﾊﾟﾀｰﾝ "
	xStr = xStr & "   SET 時間 = '" & strTime & "'" 
	xStr = xStr & " WHERE SESSIONID = " & Session.SessionID
	xStr = xStr & "   AND 作成日時 = '" & sysDate & "'"
	xStr = xStr & "   AND 仕入先CD = " & shiireCd
	xStr = xStr & "   AND 営業所CD = " & eigyouCd
	xStr = xStr & "   AND 優先順位 = " & priority
	afGetSqlUpdateWorkTblSetTime = xStr
End Function

Function afGetSqlUpdateWorkTblPriorityUp(shiireCd, eigyouCd, kigyoCd, storeCd, sysDate)
'************************************************************************
'*  関数名　　: afGetSqlUpdateWorkTblPriorityUp
'*  版数　　　: 001
'*  機能概要　: WK_配送ﾙｰﾄﾊﾟﾀｰﾝの指定データの優先順位を一つ上げる
'*  引数　　　: 仕入先CD、営業所CD、企業CD、店舗CD、システム日付
'*  戻り値　　: SQL文
'*  備考　　　: 
'*  更新履歴　: 2009/02/12 Ver 001 版数を001とする  by Suzuki
'************************************************************************
	Dim xSubStr
	Dim xStr
	xSubStr = ""
	xSubStr = xSubStr & "(SELECT 優先順位"
	xSubStr = xSubStr & "   FROM WM_配送ﾙｰﾄﾊﾟﾀｰﾝ"
	xSubStr = xSubStr & "  WHERE SESSIONID = " & Session.SessionID
	xSubStr = xSubStr & "    AND 作成日時 = '" & sysDate & "'"
	xSubStr = xSubStr & "    AND 仕入先CD = " & shiireCd
	xSubStr = xSubStr & "    AND 営業所CD = " & eigyouCd
	xSubStr = xSubStr & "    AND 企業CD = " & kigyoCd
	xSubStr = xSubStr & "    AND 店舗CD = " & storeCd
	xSubStr = xSubStr & ")"
	xStr = ""
	xStr = xStr & "UPDATE WM_配送ﾙｰﾄﾊﾟﾀｰﾝ "
	xStr = xStr & "   SET 優先順位 = CASE WHEN 優先順位 =  " & xSubStr & "      THEN (優先順位 - 1)"
	xStr = xStr & "                       WHEN 優先順位 = (" & xSubStr & " - 1) THEN (優先順位 + 1)"
	xStr = xStr & "                       ELSE 優先順位 END"
	afGetSqlUpdateWorkTblPriorityUp = xStr
End Function

Function afGetSqlUpdateWorkTblPriorityDown(shiireCd, eigyouCd, kigyoCd, storeCd, sysDate)
'************************************************************************
'*  関数名　　: afGetSqlUpdateWorkTblPriorityDown
'*  版数　　　: 001
'*  機能概要　: WK_配送ﾙｰﾄﾊﾟﾀｰﾝの指定データの優先順位を一つ下げる
'*  引数　　　: 仕入先CD、営業所CD、企業CD、店舗CD、システム日付
'*  戻り値　　: SQL文
'*  備考　　　: 
'*  更新履歴　: 2009/02/12 Ver 001 版数を001とする  by Suzuki
'************************************************************************
	Dim xSubStr
	Dim xStr
	xSubStr = ""
	xSubStr = xSubStr & "(SELECT 優先順位"
	xSubStr = xSubStr & "   FROM WM_配送ﾙｰﾄﾊﾟﾀｰﾝ"
	xSubStr = xSubStr & "  WHERE SESSIONID = " & Session.SessionID
	xSubStr = xSubStr & "    AND 作成日時 = '" & sysDate & "'"
	xSubStr = xSubStr & "    AND 仕入先CD = " & shiireCd
	xSubStr = xSubStr & "    AND 営業所CD = " & eigyouCd
	xSubStr = xSubStr & "    AND 企業CD = " & kigyoCd
	xSubStr = xSubStr & "    AND 店舗CD = " & storeCd
	xSubStr = xSubStr & ")"
	xStr = ""
	xStr = xStr & "UPDATE WM_配送ﾙｰﾄﾊﾟﾀｰﾝ "
	xStr = xStr & "   SET 優先順位 = CASE WHEN 優先順位 =  " & xSubStr & "      THEN (優先順位 + 1)"
	xStr = xStr & "                       WHEN 優先順位 = (" & xSubStr & " + 1) THEN (優先順位 - 1)"
	xStr = xStr & "                       ELSE 優先順位 END"
	afGetSqlUpdateWorkTblPriorityDown = xStr
End Function

Function afGetSqlPreDeleteWorkTbl(shiireCd, eigyouCd, kigyoCd, storeCd, sysDate)
'************************************************************************
'*  関数名　　: afGetSqlPreDeleteWorkTbl
'*  版数　　　: 001
'*  機能概要　: WK_配送ﾙｰﾄﾊﾟﾀｰﾝの指定データの削除準備をする
'*  引数　　　: 仕入先CD、営業所CD、企業CD、店舗CD、システム日付
'*  戻り値　　: SQL文
'*  備考　　　: 
'*  更新履歴　: 2009/02/12 Ver 001 版数を001とする  by Suzuki
'************************************************************************
	Dim xStr
	xStr = ""
	xStr = xStr & "UPDATE WM_配送ﾙｰﾄﾊﾟﾀｰﾝ "
	xStr = xStr & "   SET 優先順位 = 優先順位 - 1"
	xStr = xStr & " WHERE 優先順位 > (SELECT 優先順位"
	xStr = xStr & "                     FROM WM_配送ﾙｰﾄﾊﾟﾀｰﾝ"
	xStr = xStr & "                    WHERE SESSIONID = " & Session.SessionID
	xStr = xStr & "                      AND 作成日時 = '" & sysDate & "'"
	xStr = xStr & "                      AND 仕入先CD = " & shiireCd
	xStr = xStr & "                      AND 営業所CD = " & eigyouCd
	xStr = xStr & "                      AND 企業CD = " & kigyoCd
	xStr = xStr & "                      AND 店舗CD = " & storeCd
	xStr = xStr & "                  )"
	afGetSqlPreDeleteWorkTbl = xStr
End Function

Function afGetSqlDeleteWorkTbl(shiireCd, eigyouCd, kigyoCd, storeCd, sysDate)
'************************************************************************
'*  関数名　　: afGetSqlDeleteWorkTbl
'*  版数　　　: 001
'*  機能概要　: WK_配送ﾙｰﾄﾊﾟﾀｰﾝの指定データを削除する
'*  引数　　　: 仕入先CD、営業所CD、企業CD、店舗CD、システム日付
'*  戻り値　　: SQL文
'*  備考　　　: 
'*  更新履歴　: 2009/02/12 Ver 001 版数を001とする  by Suzuki
'************************************************************************
	Dim xStr
	xStr = ""
	xStr = xStr & "DELETE "
	xStr = xStr & "  FROM WM_配送ﾙｰﾄﾊﾟﾀｰﾝ"
	xStr = xStr & " WHERE SESSIONID = " & Session.SessionID
	xStr = xStr & "   AND 作成日時 = '" & sysDate & "'"
	xStr = xStr & "   AND 仕入先CD = " & shiireCd
	xStr = xStr & "   AND 営業所CD = " & eigyouCd
	xStr = xStr & "   AND 企業CD = " & kigyoCd
	xStr = xStr & "   AND 店舗CD = " & storeCd
	afGetSqlDeleteWorkTbl = xStr
End Function

'=============================================================
'							チェック
'=============================================================

Function afGetSqlChkExisitsShiiresaki(shiireCd)
'************************************************************************
'*  関数名　　: afGetSqlChkExisitsShiiresaki
'*  版数　　　: 001
'*  機能概要　: M_仕入先のデータ存在チェックを行うSQL文を取得する
'*  引数　　　: 仕入先CD
'*  戻り値　　: SQL文
'*  備考　　　: 
'*  更新履歴　: 2009/02/12 Ver 001 版数を001とする  by Suzuki
'************************************************************************
	Dim xStr
	xStr = ""
	xStr = xStr & "SELECT 仕入先CD"
	xStr = xStr & "  FROM M_仕入先"
	xStr = xStr & " WHERE 仕入先CD = " & shiireCd 
	afGetSqlChkExisitsShiiresaki = xStr
End Function

Function afGetSqlChkExisitsRoutePtnTbl(shiireCd, eigyouCd, routeCd)
'************************************************************************
'*  関数名　　: afGetSqlChkExisitsRoutePtnTbl
'*  版数　　　: 001
'*  機能概要　: M_配送ﾙｰﾄﾊﾟﾀｰﾝのデータ存在チェックを行うSQL文を取得する
'*  引数　　　: 仕入先CD、営業所CD、配送ﾙｰﾄCD
'*  戻り値　　: SQL文
'*  備考　　　: 
'*  更新履歴　: 2009/02/12 Ver 001 版数を001とする  by Suzuki
'************************************************************************
	Dim xStr
	xStr = ""
	xStr = xStr & "SELECT 仕入先CD"
	xStr = xStr & "  FROM M_配送ﾙｰﾄﾊﾟﾀｰﾝ"
	xStr = xStr & " WHERE 仕入先CD = " & shiireCd
	xStr = xStr & "   AND 営業所CD = " & eigyouCd
	xStr = xStr & "   AND 配送ﾙｰﾄCD = " & routeCd
	afGetSqlChkExisitsRoutePtnTbl = xStr
End Function

Function afGetSqlChkTyouhukuStore(shiireCd, eigyouCd, routeCd, routeGpCd, sysDate)
'************************************************************************
'*  関数名　　: afGetSqlChkTyouhukuStore
'*  版数　　　: 001
'*  機能概要　: 店舗重複チェックを行う
'*  引数　　　: 仕入先CD、営業所CD、配送ﾙｰﾄCD、配送ﾙｰﾄｸﾞﾙｰﾌﾟCD、システム日付
'*  戻り値　　: SQL文
'*  備考　　　: 
'*  更新履歴　: 2009/02/12 Ver 001 版数を001とする  by Suzuki
'************************************************************************
	Dim xStr
	xStr = ""
	xStr = xStr & "SELECT M_配送ﾙｰﾄﾊﾟﾀｰﾝ.店舗CD"
	xStr = xStr & "  FROM M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ"
	xStr = xStr & "  LEFT JOIN" 
	xStr = xStr & "       M_配送ﾙｰﾄ設定"
	xStr = xStr & "    ON M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ.仕入先CD = M_配送ﾙｰﾄ設定.仕入先CD"
	xStr = xStr & "   AND M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ.営業所CD = M_配送ﾙｰﾄ設定.営業所CD"
	xStr = xStr & "   AND M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ.配送ﾙｰﾄｸﾞﾙｰﾌﾟCD = M_配送ﾙｰﾄ設定.配送ﾙｰﾄｸﾞﾙｰﾌﾟCD"
	xStr = xStr & "   AND M_配送ﾙｰﾄ設定.配送ﾙｰﾄCD <> " & routeCd
	xStr = xStr & "  LEFT JOIN"
	xStr = xStr & "       M_配送ﾙｰﾄﾊﾟﾀｰﾝ"
	xStr = xStr & "    ON M_配送ﾙｰﾄ設定.仕入先CD = M_配送ﾙｰﾄﾊﾟﾀｰﾝ.仕入先CD"
	xStr = xStr & "   AND M_配送ﾙｰﾄ設定.営業所CD = M_配送ﾙｰﾄﾊﾟﾀｰﾝ.営業所CD"
	xStr = xStr & "   AND M_配送ﾙｰﾄ設定.配送ﾙｰﾄCD = M_配送ﾙｰﾄﾊﾟﾀｰﾝ.配送ﾙｰﾄCD"
	'              ============== 閉店店舗対応(ここから) ==============
	xStr = xStr & " INNER JOIN"
	xStr = xStr & "       (SELECT M_企業.企業CD"
	xStr = xStr & "             , M_企業.企業略称"
	xStr = xStr & "             , M_店舗.店舗CD"
	xStr = xStr & "             , M_店舗.店舗名称"
	xStr = xStr & "          FROM M_企業"
	xStr = xStr & "         INNER JOIN"
	xStr = xStr & "               M_店舗"
	xStr = xStr & "            ON M_企業.企業CD = M_店舗.企業CD"
	xStr = xStr & "          LEFT JOIN"
	xStr = xStr & "               M_店舗詳細"
	xStr = xStr & "            ON M_店舗.企業CD = M_店舗詳細.企業CD"
	xStr = xStr & "           AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	xStr = xStr & "          LEFT JOIN"
	xStr = xStr & "               M_企業修正"
	xStr = xStr & "            ON M_店舗.企業CD = M_企業修正.企業CD"
	xStr = xStr & "         WHERE (CASE WHEN M_店舗詳細.aspitデータ終了日付 <> '9999/99/99'"
	xStr = xStr & "                     THEN CONVERT(VARCHAR, DATEADD(MONTH, M_企業修正.終了店舗表示期間, M_店舗詳細.aspitデータ終了日付), 111)"   
	xStr = xStr & "                     ELSE '9999/99/99' END"
	xStr = xStr & "               ) >= '" & format(now(),"yyyy/mm/dd") & "'"
	xStr = xStr & "       ) WK_使用可能店舗"
	xStr = xStr & "    ON M_配送ﾙｰﾄﾊﾟﾀｰﾝ.企業CD = WK_使用可能店舗.企業CD"
	xStr = xStr & "   AND M_配送ﾙｰﾄﾊﾟﾀｰﾝ.店舗CD = WK_使用可能店舗.店舗CD"
	'              ============== 閉店店舗対応(ここまで) ==============
	'              ワーク内のデータで絞込み
	xStr = xStr & " INNER JOIN"
	xStr = xStr & "       WM_配送ﾙｰﾄﾊﾟﾀｰﾝ"
	xStr = xStr & "    ON M_配送ﾙｰﾄﾊﾟﾀｰﾝ.仕入先CD = WM_配送ﾙｰﾄﾊﾟﾀｰﾝ.仕入先CD"
	xStr = xStr & "   AND M_配送ﾙｰﾄﾊﾟﾀｰﾝ.営業所CD = WM_配送ﾙｰﾄﾊﾟﾀｰﾝ.営業所CD"
	xStr = xStr & "   AND M_配送ﾙｰﾄﾊﾟﾀｰﾝ.企業CD = WM_配送ﾙｰﾄﾊﾟﾀｰﾝ.企業CD"
	xStr = xStr & "   AND M_配送ﾙｰﾄﾊﾟﾀｰﾝ.店舗CD = WM_配送ﾙｰﾄﾊﾟﾀｰﾝ.店舗CD"
	xStr = xStr & "   AND WM_配送ﾙｰﾄﾊﾟﾀｰﾝ.SESSIONID = " & Session.SessionID
	xStr = xStr & "   AND WM_配送ﾙｰﾄﾊﾟﾀｰﾝ.作成日時 = '" & sysDate & "'"
	xStr = xStr & " WHERE M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ.仕入先CD = " & shiireCd
	xStr = xStr & "   AND M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ.営業所CD = " & eigyouCd
	xStr = xStr & "   AND M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ.配送ﾙｰﾄｸﾞﾙｰﾌﾟCD = " & routeGpCd
	afGetSqlChkTyouhukuStore = xStr
End Function

'=============================================================
'						登録・更新・削除
'=============================================================

Function afGetSqlInsertIntoRuteTbl(shiireCd, eigyouCd, routeCd, routeNm)
'************************************************************************
'*  関数名　　: afGetSqlInsertIntoRuteTbl
'*  版数　　　: 001
'*  機能概要　: M_配送ﾙｰﾄにデータの挿入を行うSQL文を取得する
'*  引数　　　: 仕入先CD、営業所CD、配送ﾙｰﾄCD、配送ﾙｰﾄ名称
'*  戻り値　　: SQL文
'*  備考　　　: 
'*  更新履歴　: 2009/02/12 Ver 001 版数を001とする  by Suzuki
'************************************************************************
	Dim xStr
	xStr = ""
	xStr = xStr & "INSERT INTO M_配送ﾙｰﾄ ("
	xStr = xStr & "       仕入先CD"
	xStr = xStr & "     , 営業所CD"
	xStr = xStr & "     , 配送ﾙｰﾄCD"
	xStr = xStr & "     , 配送ﾙｰﾄ名称"
	xStr = xStr & "     , ﾕｰｻﾞID"
	xStr = xStr & "     , 更新日付"
	xStr = xStr & ") VALUES ("
	xStr = xStr & "        " & shiireCd
	xStr = xStr & "     ,  " & eigyouCd
	xStr = xStr & "     ,  " & routeCd
	xStr = xStr & "     , '" & routeNm &"'"
	xStr = xStr & "     , '" & Session("LogonID") & "'"
	xStr = xStr & "     , '" & cfSetdatetime() & "'"
	xStr = xStr & ")"
	afGetSqlInsertIntoRuteTbl = xStr
End Function

Function afGetSqlUpdateRuteTbl(shiireCd, eigyouCd, routeCd, routeNm)
'************************************************************************
'*  関数名　　: afGetSqlUpdateRuteTbl
'*  版数　　　: 001
'*  機能概要　: M_配送ﾙｰﾄの更新を行うSQL文を取得する
'*  引数　　　: 仕入先CD、営業所CD、配送ﾙｰﾄCD、配送ﾙｰﾄ名称
'*  戻り値　　: SQL文
'*  備考　　　: 
'*  更新履歴　: 2009/02/12 Ver 001 版数を001とする  by Suzuki
'************************************************************************
	Dim xStr
	xStr = ""
	xStr = xStr & "UPDATE M_配送ﾙｰﾄ "
	xStr = xStr & "   SET 配送ﾙｰﾄ名称 = '" & routeNm & "'"
	xStr = xStr & "     , ﾕｰｻﾞID = '" & Session("LogonID") & "'"
	xStr = xStr & "     , 更新日付 = '" & cfSetdatetime() & "'"
	xStr = xStr & " WHERE 仕入先CD = " & shiireCd
	xStr = xStr & "   AND 営業所CD = " & eigyouCd
	xStr = xStr & "   AND 配送ﾙｰﾄCD = " & routeCd
	afGetSqlUpdateRuteTbl = xStr
End Function

Function afGetSqlDeleteRuteTbl(shiireCd, eigyouCd, routeCd)
'************************************************************************
'*  関数名　　: afGetSqlDeleteRuteTbl
'*  版数　　　: 001
'*  機能概要　: M_配送ﾙｰﾄの削除を行うSQL文を取得する
'*  引数　　　: 仕入先CD、営業所CD、配送ﾙｰﾄCD
'*  戻り値　　: SQL文
'*  備考　　　: 
'*  更新履歴　: 2009/02/12 Ver 001 版数を001とする  by Suzuki
'************************************************************************
	Dim xStr
	xStr = ""
	xStr = xStr & "DELETE "
	xStr = xStr & "  FROM M_配送ﾙｰﾄ "
	xStr = xStr & " WHERE 仕入先CD = " & shiireCd
	xStr = xStr & "   AND 営業所CD = " & eigyouCd
	xStr = xStr & "   AND 配送ﾙｰﾄCD = " & routeCd
	afGetSqlDeleteRuteTbl = xStr
End Function

Function afGetSqlInsertIntoRutePtnTbl(shiireCd, eigyouCd, routeCd, sysDate)
'************************************************************************
'*  関数名　　: afGetSqlInsertIntoRutePtnTbl
'*  版数　　　: 001
'*  機能概要　: M_配送ﾙｰﾄﾊﾟﾀｰﾝにWK_配送ﾙｰﾄﾊﾟﾀｰﾝからデータの挿入を行うSQL文を取得する
'*  引数　　　: 仕入先CD、営業所CD、配送ﾙｰﾄCD、システム日付
'*  戻り値　　: SQL文
'*  備考　　　: 
'*  更新履歴　: 2009/02/12 Ver 001 版数を001とする  by Suzuki
'************************************************************************
	Dim xStr
	xStr = ""
	xStr = xStr & "INSERT INTO M_配送ﾙｰﾄﾊﾟﾀｰﾝ "
	xStr = xStr & "SELECT 仕入先CD"
	xStr = xStr & "     , 営業所CD"
	xStr = xStr & "     , 企業CD"
	xStr = xStr & "     , 店舗CD"
	xStr = xStr & "     , " & routeCd
	xStr = xStr & "     , 優先順位"
	xStr = xStr & "     , 時間"
	xStr = xStr & "     , '" & Session("LogonID") & "'"
	xStr = xStr & "     , '" & cfSetdatetime() & "'"
	xStr = xStr & "  FROM WM_配送ﾙｰﾄﾊﾟﾀｰﾝ"
	xStr = xStr & " WHERE SESSIONID = " & Session.SessionID
	xStr = xStr & "   AND 作成日時 = '" & sysDate & "'"
	xStr = xStr & "   AND 仕入先CD = " & shiireCd
	xStr = xStr & "   AND 営業所CD = " & eigyouCd
	afGetSqlInsertIntoRutePtnTbl = xStr
End Function

Function afGetSqlDeleteRutePtnTbl(shiireCd, eigyouCd, routeCd)
'************************************************************************
'*  関数名　　: afGetSqlDeleteRutePtnTbl
'*  版数　　　: 001
'*  機能概要　: M_配送ﾙｰﾄﾊﾟﾀｰﾝのデータ削除を行うSQL文を取得する
'*  引数　　　: 仕入先CD、営業所CD、配送ﾙｰﾄCD
'*  戻り値　　: SQL文
'*  備考　　　: 
'*  更新履歴　: 2009/02/12 Ver 001 版数を001とする  by Suzuki
'************************************************************************
	Dim xStr
	xStr = ""
	xStr = xStr & "DELETE "
	xStr = xStr & "  FROM M_配送ﾙｰﾄﾊﾟﾀｰﾝ"
	xStr = xStr & " WHERE 仕入先CD = " & shiireCd
	xStr = xStr & "   AND 営業所CD = " & eigyouCd
	xStr = xStr & "   AND 配送ﾙｰﾄCD = " & routeCd
	afGetSqlDeleteRutePtnTbl = xStr
End Function

Function afGetSqlDeleteRouteSetTbl(shiireCd, eigyouCd, routeCd)
'************************************************************************
'*  関数名　　: afGetSqlDeleteRouteSetTbl
'*  版数　　　: 001
'*  機能概要　: M_配送ﾙｰﾄ設定から指定データの削除を行うSQL文を取得する
'*  引数　　　: 仕入先CD、営業所CD、配送ﾙｰﾄCD
'*  戻り値　　: SQL文
'*  備考　　　: 
'*  更新履歴　: 2009/02/12 Ver 001 版数を001とする  by Suzuki
'************************************************************************
	Dim xStr
	xStr = ""
	xStr = xStr & "DELETE "
	xStr = xStr & "  FROM M_配送ﾙｰﾄ設定"
	xStr = xStr & " WHERE 仕入先CD = " & shiireCd
	xStr = xStr & "   AND 営業所CD = " & eigyouCd
	xStr = xStr & "   AND 配送ﾙｰﾄCD = " & routeCd
	afGetSqlDeleteRouteSetTbl = xStr
End Function

Function afGetSqlInsertRouteSetTbl(shiireCd, eigyouCd, routeCd, routeGpCd)
'************************************************************************
'*  関数名　　: afGetSqlInsertRouteSetTbl
'*  版数　　　: 001
'*  機能概要　: M_配送ﾙｰﾄ設定へ指定データの挿入を行うSQL文を取得する
'*  引数　　　: 仕入先CD、営業所CD、配送ﾙｰﾄCD、配送ﾙｰﾄｸﾞﾙｰﾌﾟCD
'*  戻り値　　: SQL文
'*  備考　　　: 
'*  更新履歴　: 2009/02/12 Ver 001 版数を001とする  by Suzuki
'************************************************************************
	Dim xStr
	xStr = ""
	xStr = xStr & "INSERT INTO M_配送ﾙｰﾄ設定 ("
	xStr = xStr & "       仕入先CD"
	xStr = xStr & "     , 営業所CD"
	xStr = xStr & "     , 配送ﾙｰﾄｸﾞﾙｰﾌﾟCD"
	xStr = xStr & "     , 配送ﾙｰﾄCD"
	xStr = xStr & "     , ﾕｰｻﾞID"
	xStr = xStr & "     , 更新日付"
	xStr = xStr & ") VALUES ("
	xStr = xStr & "        " & shiireCd
	xStr = xStr & "     ,  " & eigyouCd
	xStr = xStr & "     ,  " & routeGpCd
	xStr = xStr & "     ,  " & routeCd
	xStr = xStr & "     , '" & Session("LogonID") & "'"
	xStr = xStr & "     , '" & cfSetdatetime() & "'"
	xStr = xStr & ")"
	afGetSqlInsertRouteSetTbl = xStr
End Function

%>