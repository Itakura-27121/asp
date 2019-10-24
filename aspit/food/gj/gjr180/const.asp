<%
'営業所ｾﾚｸﾄ
Const CON_EIGYO_NON_CD = 0			'未設定CD
Const CON_EIGYO_NON_NM = "未設定"	'未設定名称
'配送ﾙｰﾄｸﾞﾙｰﾌﾟｾﾚｸﾄ
Const CON_ROUTEGP_NON_CD = 0			'未設定CD
Const CON_ROUTEGP_NON_ORDER_CD = 99999	'未設定整列用CD
Const CON_ROUTEGP_NON_NM = "未設定"		'未設定名称
'配送ﾙｰﾄｾﾚｸﾄ
Const CON_ROUTE_NOSET_CD = 99999				'未設定店舗CD
Const CON_ROUTE_NOSET_NM = "配送ﾙｰﾄ未設定店舗"	'未設定店舗名称
'仕分ｸﾞﾙｰﾌﾟｾﾚｸﾄ
Const CON_SWK_NODISP_CD = 0			'非表示CD
Const CON_SWK_NODISP_NM = "非表示"	'非表示名称
Const CON_SWK_ONLY_CD = 99999									'全表示(除未設定)CD
Const CON_SWK_ONLY_NM = "全仕分ｸﾞﾙｰﾌﾟ表示(設定分食材のみ)"		'全表示(除未設定)名称
Const CON_SWK_INCLUDE_CD = 99998								'全表示(含未設定)CD
Const CON_SWK_INCLUDE_NM = "全仕分ｸﾞﾙｰﾌﾟ表示(未設定分食材含む)"	'全表示(含未設定)名称
Const CON_SWK_ALL_PLUS = 50000									'全営業所使用可能仕分CDに加算する数値
'ﾛｹｰｼｮﾝｾﾚｸﾄ
Const CON_LCT_NOSEL_CD = 0			'選択無しCD
Const CON_LCT_NOSEL_NM = "選択無し"	'選択無し名称
Const CON_LCT_NOSET_CD = 99999		'未設定CD
Const CON_LCT_NOSET_NM = "未設定"	'未設定名称

%>

<%
Function afGetSqlSelectEigyouList(shiireCd, eigyouCd, orderFlag)
'************************************************************************
'*  関数名		: afGetSqlSelectEigyouList
'*  版数		: 001
'*  機能概要	: 営業所のリストを取得する
'*  引数		: shiireCd  : 仕入先CD
'*				: eigyouCd  : 営業所CD
'*				: orderFlag : 並べ替えフラグ
'*  戻り値		: SQL文
'*  備考		:
'*  更新履歴	: 2009/02/18 Ver 001 版数を001とする  by Suzuki
'************************************************************************
	Dim xStr
	xStr = ""
	xStr = xStr & " SELECT 営業所CD"
	xStr = xStr & "	     , 営業所略称"
	xStr = xStr & "   FROM M_仕入先営業所"
	xStr = xStr & "  WHERE 仕入先CD = " & shiireCd
	If eigyouCd <> "0" Then
		'営業所指定ログインの場合、指定営業所のみ表示
		xStr = xStr & " AND	営業所CD = " & eigyouCd
	Else
		'営業所未指定ログインの場合、全ての営業所と、未選択を表示
		xStr = xStr & "  UNION SELECT  " & CON_EIGYO_NON_CD
		xStr = xStr & "             , '" & CON_EIGYO_NON_NM &"'"
	End If
	If orderFlag Then
		xStr = xStr & "  ORDER BY 営業所CD"
	End If
	
	afGetSqlSelectEigyouList = xStr
End Function
%>

<%
Function afGetSqlSelectRouteGpList(shiireCd, eigyouCd, orderFlag)
'************************************************************************
'*  関数名		: afGetSqlSelectRouteGpList
'*  版数		: 001
'*  機能概要	: 配送ﾙｰﾄｸﾞﾙｰﾌﾟのリストを取得する
'*  引数		: shiireCd  : 仕入先CD
'*				: eigyouCd  : 営業所CD
'*				: orderFlag : 並べ替えフラグ
'*  戻り値		: SQL文
'*  備考		:
'*  更新履歴	: 2009/02/18 Ver 001 版数を001とする  by Suzuki
'************************************************************************
	Dim xStr
	xStr = ""
	xStr = xStr & "SELECT 営業所CD"
	xStr = xStr & "     , 配送ﾙｰﾄｸﾞﾙｰﾌﾟCD"
	xStr = xStr & "     , 配送ﾙｰﾄｸﾞﾙｰﾌﾟ名称"
	xStr = xStr & "  FROM (SELECT 営業所CD"
	xStr = xStr & "             , 配送ﾙｰﾄｸﾞﾙｰﾌﾟCD"
	xStr = xStr & "             , 配送ﾙｰﾄｸﾞﾙｰﾌﾟ名称"
	xStr = xStr & "             , 配送ﾙｰﾄｸﾞﾙｰﾌﾟCD AS 整列CD"
	xStr = xStr & "          FROM M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ"
	xStr = xStr & "         WHERE 仕入先CD = " & shiireCd
	If eigyouCd <> "0" Then
		xStr = xStr & "       AND 営業所CD = " & eigyouCd
	End IF
	'各営業所ごとに『未設定』項目を追加する
	xStr = xStr & "         UNION "
	xStr = xStr & "        SELECT WK_営業所.営業所CD"
	xStr = xStr & "             ,  " & CON_ROUTEGP_NON_CD & " AS 配送ﾙｰﾄｸﾞﾙｰﾌﾟCD"
	xStr = xStr & "             , '" & CON_ROUTEGP_NON_NM & "' AS 配送ﾙｰﾄｸﾞﾙｰﾌﾟ名称"
	xStr = xStr & "             ,  " & CON_ROUTEGP_NON_ORDER_CD & " AS 整列CD"
	xStr = xStr & "          FROM (" & afGetSqlSelectEigyouList(shiireCd, eigyouCd, False) & ") WK_営業所"
	xStr = xStr & "       ) MAIN "
	If orderFlag Then
		xStr = xStr & " ORDER BY 営業所CD, 整列CD"
	End If
	afGetSqlSelectRouteGpList = xStr
End Function
%>

<%
Function afGetSqlSelectRouteList(shiireCd, eigyouCd)
'************************************************************************
'*  関数名		: afGetSqlSelectRouteList
'*  版数		: 001
'*  機能概要	: 配送ﾙｰﾄのリストを取得する
'*  引数		: shiireCd : 仕入先CD
'*				: eigyouCd : 営業所CD
'*  戻り値		: SQL文
'*  備考		:
'*  更新履歴	: 2009/02/18 Ver 001 版数を001とする  by Suzuki
'************************************************************************
	Dim xStr
	xStr = ""
	xStr = xStr & "SELECT 営業所CD"
	xStr = xStr & "     , 配送ﾙｰﾄｸﾞﾙｰﾌﾟCD"
	xStr = xStr & "     , 配送ﾙｰﾄCD"
	xStr = xStr & "     , 配送ﾙｰﾄ名称"
	xStr = xStr & "  FROM (SELECT M_配送ﾙｰﾄ.営業所CD"
	xStr = xStr & "             , M_配送ﾙｰﾄ設定.配送ﾙｰﾄｸﾞﾙｰﾌﾟCD"
	xStr = xStr & "             , M_配送ﾙｰﾄ.配送ﾙｰﾄCD"
	xStr = xStr & "             , M_配送ﾙｰﾄ.配送ﾙｰﾄ名称"
	xStr = xStr & "             , CASE M_配送ﾙｰﾄ設定.配送ﾙｰﾄｸﾞﾙｰﾌﾟCD"
	xStr = xStr & "                    WHEN " & CON_ROUTEGP_NON_CD & " THEN " & CON_ROUTEGP_NON_ORDER_CD
	xStr = xStr & "                    ELSE M_配送ﾙｰﾄ設定.配送ﾙｰﾄｸﾞﾙｰﾌﾟCD"
	xStr = xStr & "                END AS 整列CD"
	xStr = xStr & "          FROM M_配送ﾙｰﾄ"
	xStr = xStr & "         INNER JOIN"
	xStr = xStr & "               M_配送ﾙｰﾄ設定"
	xStr = xStr & "            ON M_配送ﾙｰﾄ.仕入先CD = M_配送ﾙｰﾄ設定.仕入先CD"
	xStr = xStr & "           AND M_配送ﾙｰﾄ.営業所CD = M_配送ﾙｰﾄ設定.営業所CD"
	xStr = xStr & "           AND M_配送ﾙｰﾄ.配送ﾙｰﾄCD = M_配送ﾙｰﾄ設定.配送ﾙｰﾄCD"
	xStr = xStr & "         WHERE M_配送ﾙｰﾄ.仕入先CD = " & shiireCd
	If eigyouCd <> "0" Then
		xStr = xStr & "       AND M_配送ﾙｰﾄ.営業所CD = " & eigyouCd
	End If
	'各営業所、配送ﾙｰﾄｸﾞﾙｰﾌﾟごとに『配送ﾙｰﾄ未設定』を追加する
	xStr = xStr & "         UNION "
	xStr = xStr & "        SELECT WK_配送ﾙｰﾄ.営業所CD"
	xStr = xStr & "             , WK_配送ﾙｰﾄ.配送ﾙｰﾄｸﾞﾙｰﾌﾟCD"
	xStr = xStr & "             , " & CON_ROUTE_NOSET_CD & " AS 配送ﾙｰﾄCD"
	xStr = xStr & "             , '" & CON_ROUTE_NOSET_NM & "' AS 配送ﾙｰﾄ名称"
	xStr = xStr & "             , CASE WK_配送ﾙｰﾄ.配送ﾙｰﾄｸﾞﾙｰﾌﾟCD"
	xStr = xStr & "                    WHEN " & CON_ROUTEGP_NON_CD & " THEN " & CON_ROUTEGP_NON_ORDER_CD
	xStr = xStr & "                    ELSE WK_配送ﾙｰﾄ.配送ﾙｰﾄｸﾞﾙｰﾌﾟCD"
	xStr = xStr & "                END AS 整列CD"
	xStr = xStr & "          FROM (" & afGetSqlSelectRouteGpList(shiireCd, eigyouCd, False) & ") WK_配送ﾙｰﾄ"
	xStr = xStr & "       ) MAIN"
	xStr = xStr & " ORDER BY"
	xStr = xStr & "       営業所CD"
	xStr = xStr & "     , 整列CD"
	'xStr = xStr & "     , 配送ﾙｰﾄｸﾞﾙｰﾌﾟCD"
	xStr = xStr & "     , 配送ﾙｰﾄCD"
	
	afGetSqlSelectRouteList = xStr
End Function
%>

<%
Function afGetSqlSelectShiwakeGpList(shiireCd, eigyouCd)
'************************************************************************
'*  関数名		: afGetSqlSelectShiwakeGpList
'*  版数		: 001
'*  機能概要	: 仕分ｸﾞﾙｰﾌﾟのリストを取得する
'*  引数		: shiireCd : 仕入先CD
'*				: eigyouCd : 営業所CD
'*  戻り値		: SQL文
'*  備考		:
'*  更新履歴	: 2009/02/18 Ver 001 版数を001とする  by Suzuki
'************************************************************************
	Dim xStr
	xStr = ""
	xStr = xStr & " SELECT 営業所CD"
	xStr = xStr & "	     , 仕分ｸﾞﾙｰﾌﾟCD"
	xStr = xStr & "	     , 仕分ｸﾞﾙｰﾌﾟ名称"
	xStr = xStr & "   FROM M_仕分ｸﾞﾙｰﾌﾟ"
	xStr = xStr & "  WHERE 仕入先CD = " & shiireCd
	If eigyouCd <> "0" Then
		xStr = xStr & " AND	営業所CD = " & eigyouCd
	End If
	'各営業所ごとに『非表示』、『全仕分(除未設定食材)』、『全仕分(含未設定食材)』項目を追加する
	xStr = xStr & "  UNION "
	xStr = xStr & " SELECT WK_営業所.営業所CD"
	xStr = xStr & "	     ,  " & CON_SWK_NODISP_CD
	xStr = xStr & "	     , '" & CON_SWK_NODISP_NM &"'"
	xStr = xStr & "   FROM (" & afGetSqlSelectEigyouList(shiireCd, eigyouCd, False) & ") WK_営業所"
	xStr = xStr & "  UNION "
	xStr = xStr & " SELECT WK_営業所.営業所CD"
	xStr = xStr & "	     ,  " & CON_SWK_ONLY_CD
	xStr = xStr & "	     , '" & CON_SWK_ONLY_NM &"'"
	xStr = xStr & "   FROM (" & afGetSqlSelectEigyouList(shiireCd, eigyouCd, False) & ") WK_営業所"
	xStr = xStr & "  UNION "
	xStr = xStr & " SELECT WK_営業所.営業所CD"
	xStr = xStr & "	     ,  " & CON_SWK_INCLUDE_CD
	xStr = xStr & "	     , '" & CON_SWK_INCLUDE_NM &"'"
	xStr = xStr & "   FROM (" & afGetSqlSelectEigyouList(shiireCd, eigyouCd, False) & ") WK_営業所"
	'各営業所ごとに、全営業所で使用可能な仕分ｸﾞﾙｰﾌﾟ項目を追加する
	xStr = xStr & "  UNION "
	xStr = xStr & " SELECT WK_営業所.営業所CD"
	xStr = xStr & "	     , " & CON_SWK_ALL_PLUS & " + 仕分ｸﾞﾙｰﾌﾟCD"
	xStr = xStr & "	     , 仕分ｸﾞﾙｰﾌﾟ名称"
	xStr = xStr & "   FROM (" & afGetSqlSelectEigyouList(shiireCd, eigyouCd, False) & ") WK_営業所"
	xStr = xStr & "      , M_仕分ｸﾞﾙｰﾌﾟ"
	xStr = xStr & "  WHERE M_仕分ｸﾞﾙｰﾌﾟ.仕入先CD = " & shiireCd
	xStr = xStr & "    AND M_仕分ｸﾞﾙｰﾌﾟ.営業所CD = 9999"
	'order句
	xStr = xStr & "  ORDER BY 営業所CD, 仕分ｸﾞﾙｰﾌﾟCD"
	afGetSqlSelectShiwakeGpList = xStr
End Function
%>

<%
Function afGetSqlSelectKigyouList(shiireCd, eigyouCd)
'************************************************************************
'*  関数名		: afGetSqlSelectKigyouList
'*  版数		: 001
'*  機能概要	: 企業のリストを取得する
'*  引数		: shiireCd : 仕入先CD
'*				: eigyouCd : 営業所CD
'*  戻り値		: SQL文
'*  備考		:
'*  更新履歴	: 2009/02/18 Ver 001 版数を001とする  by Suzuki
'************************************************************************
	Dim xStr
	xStr = ""
	xStr = xStr & " SELECT DISTINCT"
	xStr = xStr & "	       M_企業.企業CD"
	xStr = xStr & "	     , M_企業.企業略称"
	xStr = xStr & "   FROM M_店舗仕入先選択"
	xStr = xStr & "   LEFT JOIN"
	xStr = xStr & "        M_仕入先営業所設定"
	xStr = xStr & "     ON M_店舗仕入先選択.企業CD = M_仕入先営業所設定.企業CD"
	xStr = xStr & "    AND M_店舗仕入先選択.店舗CD = M_仕入先営業所設定.店舗CD"
	xStr = xStr & "    AND M_店舗仕入先選択.仕入先CD = M_仕入先営業所設定.仕入先CD"
	xStr = xStr & "  INNER JOIN"
	xStr = xStr & "        M_企業仕入先"
	xStr = xStr & "     ON M_店舗仕入先選択.企業CD = M_企業仕入先.企業CD"
	xStr = xStr & "    AND M_店舗仕入先選択.仕入先CD = M_企業仕入先.仕入先CD"
	xStr = xStr & "  INNER JOIN"
	xStr = xStr & "        M_企業"
	xStr = xStr & "     ON M_店舗仕入先選択.企業CD = M_企業.企業CD"
	xStr = xStr & "  WHERE M_店舗仕入先選択.仕入先CD = " & shiireCd
	If eigyouCd <> "0" Then
		xStr = xStr & " AND	M_仕入先営業所設定.営業所CD = " & eigyouCd
	End If
	'選択無しを追加
	xStr = xStr & "  UNION "
	xStr = xStr & " SELECT 0, '選択無し'"
	xStr = xStr & "  ORDER BY M_企業.企業CD"
	
	afGetSqlSelectKigyouList = xStr
End Function
%>

<%
Function afGetSqlSelectLocationList(shiireCd, eigyouCd)
'************************************************************************
'*  関数名		: afGetSqlSelectLocationList
'*  版数		: 001
'*  機能概要	: ロケーションのリストを取得する
'*  引数		: shiireCd : 仕入先CD
'*				: eigyouCd : 営業所CD
'*  戻り値		: SQL文
'*  備考		:
'*  更新履歴	: 2010/11/18 Ver 001 版数を001とする by 鈴木
'************************************************************************
	Dim xStr
	xStr = ""
	xStr = xStr & " SELECT 営業所CD"
	xStr = xStr & "	     , 棚番"
	xStr = xStr & "	     , ﾛｹｰｼｮﾝ名称"
	xStr = xStr & "	     , 表示順"
	xStr = xStr & "   FROM M_ﾛｹｰｼｮﾝ"
	xStr = xStr & "  WHERE 仕入先CD = " & shiireCd
	'各営業所ごとに『選択無し』、『未設定』項目を追加する
	xStr = xStr & "  UNION "
	xStr = xStr & " SELECT WK_営業所.営業所CD"
	xStr = xStr & "	     ,  " & CON_LCT_NOSEL_CD & " AS 棚番"
	xStr = xStr & "	     , '" & CON_LCT_NOSEL_NM & "' AS ﾛｹｰｼｮﾝ名称"
	xStr = xStr & "	     , 0 AS 表示順"
	xStr = xStr & "   FROM (" & afGetSqlSelectEigyouList(shiireCd, eigyouCd, False) & ") WK_営業所"
	xStr = xStr & "  UNION "
	xStr = xStr & " SELECT WK_営業所.営業所CD"
	xStr = xStr & "	     ,  " & CON_LCT_NOSET_CD & " AS 棚番"
	xStr = xStr & "	     , '" & CON_LCT_NOSET_NM & "' AS ﾛｹｰｼｮﾝ名称"
	xStr = xStr & "	     , 99999 AS 表示順"
	xStr = xStr & "   FROM (" & afGetSqlSelectEigyouList(shiireCd, eigyouCd, False) & ") WK_営業所"
	xStr = xStr & "  ORDER BY"
	xStr = xStr & "        営業所CD, 表示順, 棚番"
	
	afGetSqlSelectLocationList = xStr
End Function
%>
