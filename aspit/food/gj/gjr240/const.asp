<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名　  : const.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 共通関数
'*  備考　　　　　:
'*  更新履歴　　　: 2009/06/12 Rev 9.6.12 版数を001とする by 北原
'*  更新履歴　　　: 2010/03/04 Rev 10.3.4 発注時とは仕入先が変わった場合、明細表示でエラーとなるバグ修正 by M.Iiduka
'*				  : 2010/06/07 Rev 10.6.7 検索条件の追加による修正 by 西野
'*				　: Rev 13.2.22 納品先追加対応(広島駅弁当) by 福岡
'*                : Rev 18.9.3  【保守対応】タイムアウトエラー対応(help-3049) loop join 追加 by tamura
'************************************************************************
%>

<%
Function afGetSqlSelectKigyouList(shiireCd, eigyouCd,AddFlg)
'************************************************************************
'*  関数名　　: afGetSqlSelectKigyouList
'*  版数　　　: 001
'*  機能概要　: 企業のﾘｽﾄを取得する
'*  引数　　　: 仕入先ｺｰﾄﾞ、営業所ｺｰﾄﾞ,追加ﾌﾗｸﾞ
'*  戻り値　　: SQL文
'*  備考　　　:
'*  更新履歴　: 2009/06/12 Rev 9.6.12 版数を001とする by 北原
'************************************************************************
	Dim xSql
	xSql = ""
	xSql = xSql & " SELECT DISTINCT"
	xSql = xSql & "	       M_企業.企業CD"
	xSql = xSql & "	     , M_企業.企業略称"
	xSql = xSql & "   FROM M_店舗仕入先選択"
	xSql = xSql & "   LEFT JOIN"
	xSql = xSql & "        M_仕入先営業所設定"
	xSql = xSql & "     ON M_店舗仕入先選択.企業CD = M_仕入先営業所設定.企業CD"
	xSql = xSql & "    AND M_店舗仕入先選択.店舗CD = M_仕入先営業所設定.店舗CD"
	xSql = xSql & "    AND M_店舗仕入先選択.仕入先CD = M_仕入先営業所設定.仕入先CD"
	xSql = xSql & "  INNER JOIN"
	xSql = xSql & "        M_企業仕入先"
	xSql = xSql & "     ON M_店舗仕入先選択.企業CD = M_企業仕入先.企業CD"
	xSql = xSql & "    AND M_店舗仕入先選択.仕入先CD = M_企業仕入先.仕入先CD"
	xSql = xSql & "  INNER JOIN"
	xSql = xSql & "        M_企業"
	xSql = xSql & "     ON M_店舗仕入先選択.企業CD = M_企業.企業CD"
	xSql = xSql & "  WHERE M_店舗仕入先選択.仕入先CD = " & shiireCd
	If eigyouCd <> "0" Then
		xSql = xSql & " AND	M_仕入先営業所設定.営業所CD = " & eigyouCd
	End If
	'選択無しを追加
	If AddFlg = "1" Then
		xSql = xSql & "  UNION "
		xSql = xSql & " SELECT 0, '選択無し'"
		xSql = xSql & "  ORDER BY M_企業.企業CD"
	End If

	afGetSqlSelectKigyouList = xSql

End Function
%>

<%
' Upd -S- Rev 13.2.22
'Function afInsData(agstrSessionID,agstrDateTime,agstrNouhinbi,agstrNouhinbiTo,aglngShiireCd,aglngEigyouCd,aglngKigyouCd,aglngTenpoCd,agintWorkError)
Function afInsData(agstrSessionID,agstrDateTime,agstrNouhinbi,agstrNouhinbiTo, _
                   aglngShiireCd,aglngEigyouCd,aglngKigyouCd,aglngTenpoCd, _
                   vTokusyuFlg,vNouhinFlg,agintWorkError)
' Upd -E- Rev 13.2.22
'************************************************************************
'*  関数名		: Function afInsData() 
'*  版数		: 003
'*  機能概要	: ﾜｰｸﾃｰﾌﾞﾙ作成
'*  引数		: (SESSIONID,引継日時,納品日,
'*  　　		:  仕入先ｺｰﾄﾞ,営業所ｺｰﾄﾞ,企業ｺｰﾄﾞ,店舗ｺｰﾄﾞ,
'*  　　		:  食材特殊フォーマット使用フラグ,納品先使用フラグ,ｴﾗｰｺｰﾄﾞ)
'*  戻り値		: True:取得成功、False:失敗(agintWorkErrorｺｰﾄﾞを返す)
'*  備考		:
'*  更新履歴	: 2009/06/12 Rev 9.6.12 版数を001とする by 北原
'*				: 2010/03/04 Rev 10.3.4 発注時とは仕入先が変わった場合、明細表示でエラーとなるバグ修正 by M.Iiduka
'*				: 2010/03/18 Ver 003 SVF化、閉店店舗対応 by 鈴木
'*				: 2010/06/07 Rev 10.6.7 検索条件の追加による修正 by 西野
'*			　　: Rev 13.2.22 納品先追加対応(広島駅弁当) by 福岡
'*              : Rev 18.9.3  【保守対応】タイムアウトエラー対応(help-3049) loop join 追加 by tamura
'************************************************************************
	Dim xCnt
	Dim xSql
	
On Error Resume Next
	
	afInsData = False

	'SQL文作成
	xSql = ""
	xSql = xSql & "INSERT INTO SVJ_受注予定照会"
	xSql = xSql & "     ( SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , 企業CD"
	xSql = xSql & "     , 企業名称"
	xSql = xSql & "     , 店舗CD"
	xSql = xSql & "     , 店舗名称"
	xSql = xSql & "     , 仕入先CD"
	xSql = xSql & "     , 営業所CD"
	xSql = xSql & "     , 納品日"
	xSql = xSql & "     , 曜日"
	xSql = xSql & "     , 企業食材CD"
	xSql = xSql & "     , 業者食材CD"
	xSql = xSql & "     , 業者食材名称"
	xSql = xSql & "     , 規格"
	xSql = xSql & "     , 入数"
	xSql = xSql & "     , 受注予定数量"
	xSql = xSql & "     , 発注単位"
	xSql = xSql & "     , 受注予定金額"
' Add -S- Rev 13.2.22
	xSql = xSql & "     , 自社管理項目"
	xSql = xSql & "     , 部門CD"
	xSql = xSql & "     , 納品先CD"
	xSql = xSql & "     , 納品先名称"
	xSql = xSql & "     , 納品先住所"
' Add -E- Rev 13.2.22
	xSql = xSql & "     ) "
	xSql = xSql & "SELECT '" & agstrSessionID & "'"
	xSql = xSql & "     , '" & agstrDateTime & "'"
	xSql = xSql & "     , 発注企業CD"
	xSql = xSql & "     , 企業略称"
	xSql = xSql & "     , 発注店舗CD"
	xSql = xSql & "     , 店舗名称"
	xSql = xSql & "     , 発注仕入先CD"
	xSql = xSql & "     , " & aglngEigyouCd
	xSql = xSql & "     , 納品日"
	xSql = xSql & "     , '(' + LEFT(DATENAME(WEEKDAY,発注F.納品日),1) + ')'"
	xSql = xSql & "     , 発注企業食材CD"
' Upd -S- Rev 13.2.22
'	xSql = xSql & "     , ISNULL( CASE WHEN 新仕入先開始日 > 発注F.納品日 THEN 業者食材CD ELSE 新業者食材CD END , '' )"
'	xSql = xSql & "     , ISNULL( CASE WHEN 新仕入先開始日 > 発注F.納品日 THEN 業者食材名称  ELSE 新業者食材名称 END , '' )"
'	xSql = xSql & "     , ISNULL( CASE WHEN 新仕入先開始日 > 発注F.納品日 THEN 規格  ELSE 新規格 END , '' )"
'	xSql = xSql & "     , ISNULL( CASE WHEN 新仕入先開始日 > 発注F.納品日 THEN 発注入数 ELSE 新発注入数 END , '' )"
	xSql = xSql & "     , ISNULL( CASE WHEN VM_企業店舗食材.新仕入先開始日 > 発注F.納品日 THEN 業者食材CD ELSE 新業者食材CD END , '' )"
	xSql = xSql & "     , ISNULL( CASE WHEN VM_企業店舗食材.新仕入先開始日 > 発注F.納品日 THEN 業者食材名称  ELSE 新業者食材名称 END , '' )"
	xSql = xSql & "     , ISNULL( CASE WHEN VM_企業店舗食材.新仕入先開始日 > 発注F.納品日 THEN 規格  ELSE 新規格 END , '' )"
	xSql = xSql & "     , ISNULL( CASE WHEN VM_企業店舗食材.新仕入先開始日 > 発注F.納品日 THEN 発注入数 ELSE 新発注入数 END , '' )"
' Upd -E- Rev 13.2.22
	xSql = xSql & "     , 発注数量"
	xSql = xSql & "     , ISNULL(単位名称, '')"
	xSql = xSql & "     , 発注金額 "
' Add -S- Rev 13.2.22
	If vTokusyuFlg = 1 Then
		xSql = xSql & " , M_企業食材.自社管理項目"
	Else
		xSql = xSql & " , NULL"	
	End If
	If vNouhinFlg = 1 Then
		xSql = xSql & " , ISNULL(発注F.発注部門CD, 0)"
		xSql = xSql & " , M_納品先.納品先CD"
		xSql = xSql & " , M_納品先.納品先名称"
		xSql = xSql & " , M_納品先.納品先住所"
	Else
		xSql = xSql & " , 0"
		xSql = xSql & " , ''"
		xSql = xSql & " , NULL"	
		xSql = xSql & " , NULL"	
	End If
' Add -E- Rev 13.2.22
	xSql = xSql & "  FROM (SELECT 発注企業CD"
	xSql = xSql & "             , 発注店舗CD"
	xSql = xSql & "             , 発注仕入先CD"
	xSql = xSql & "             , 納品日"
	xSql = xSql & "             , 発注企業食材CD"
' Add -S- Rev 13.2.22
	If vNouhinFlg = 1 Then
		xSql = xSql & "             , 発注部門CD"
	End If
' Add -E- Rev 13.2.22
	xSql = xSql & "             , SUM( 発注数量 ) AS 発注数量"
	xSql = xSql & "             , SUM( 発注金額 ) AS 発注金額"
	xSql = xSql & "          FROM (SELECT H_発注F.企業CD     AS 発注企業CD"
	xSql = xSql & "                     , H_発注F.店舗CD     AS 発注店舗CD"
	xSql = xSql & "                     , H_発注F.仕入先CD   AS 発注仕入先CD"
	xSql = xSql & "                     , H_発注F.納品日     AS 納品日"
	xSql = xSql & "                     , H_発注F.企業食材CD AS 発注企業食材CD"
' Add -S- Rev 13.2.22
	If vNouhinFlg = 1 Then
		xSql = xSql & "                 , H_発注F.部門CD     AS 発注部門CD"
	End If
' Add -E- Rev 13.2.22
	xSql = xSql & "                     , SUM( 発注数量 )    AS 発注数量"
	xSql = xSql & "                     , SUM( 発注金額 )    AS 発注金額"
	xSql = xSql & "                  FROM H_発注F "
	xSql = xSql & "                 WHERE 納品日 >= '" & agstrNouhinbi & "'"
	xSql = xSql & "                   AND 納品日 <= '" & agstrNouhinbiTo & "'"
	xSql = xSql & "                   AND H_発注F.仕入先CD = " & aglngShiireCd
	xSql = xSql & "                   AND H_発注F.営業所CD = " & aglngEigyouCd
	xSql = xSql & "                   AND 発注締フラグ = 0 "
	xSql = xSql & "                   AND 発注数量 <> 0"
	If aglngKigyouCd <> "0" Then
	xSql = xSql & "					  AND H_発注F.企業CD IN (" & aglngKigyouCd & ") " 
	End If
	If aglngTenpoCd <> "" Then
	xSql = xSql & "                   AND H_発注F.店舗CD IN (" & aglngTenpoCd & ") "
	End If
	xSql = xSql & "                 GROUP BY"
	xSql = xSql & "                       H_発注F.企業CD"
	xSql = xSql & "                     , H_発注F.店舗CD"
	xSql = xSql & "                     , H_発注F.仕入先CD"
	xSql = xSql & "                     , H_発注F.納品日"
	xSql = xSql & "                     , H_発注F.企業食材CD"
' Add -S- Rev 13.2.22
	If vNouhinFlg = 1 Then
		xSql = xSql & "                 , H_発注F.部門CD"
	End If
' Add -E- Rev 13.2.22
	xSql = xSql & "                 UNION ALL"
	xSql = xSql & "                SELECT H_発注予定F.企業CD     AS 発注企業CD"
	xSql = xSql & "                     , H_発注予定F.店舗CD     AS 発注店舗CD"
	xSql = xSql & "                     , H_発注予定F.仕入先CD   AS 発注仕入先CD"
	xSql = xSql & "                     , H_発注予定F.納品日     AS 納品日"
	xSql = xSql & "                     , H_発注予定F.企業食材CD AS 発注企業食材CD"
' Add -S- Rev 13.2.22
	If vNouhinFlg = 1 Then
		xSql = xSql & "                 , H_発注予定F.部門CD     AS 発注部門CD"
	End If
' Add -E- Rev 13.2.22
	xSql = xSql & "                     , SUM( 発注予定数量 )    AS 発注数量"
	xSql = xSql & "                     , SUM( 発注予定金額 )    AS 発注金額"
	xSql = xSql & "                  FROM H_発注予定F"
	xSql = xSql & "                 WHERE 納品日 >= '" & agstrNouhinbi & "'"
	xSql = xSql & "                   AND 納品日 <= '" & agstrNouhinbiTo & "'"
	xSql = xSql & "                   AND H_発注予定F.仕入先CD = " & aglngShiireCd
	xSql = xSql & "                   AND H_発注予定F.営業所CD = " & aglngEigyouCd
	xSql = xSql & "                   AND 発注日 = ''"
	xSql = xSql & "                   AND 発注予定数量 <> 0"
	If aglngKigyouCd <> "0" Then
	xSql = xSql & "					  AND H_発注予定F.企業CD IN (" & aglngKigyouCd & ") " 
	End If
	If aglngTenpoCd <> "" Then
	xSql = xSql & "                   AND H_発注予定F.店舗CD IN (" & aglngTenpoCd & ") "
	End If
	xSql = xSql & "                 GROUP BY "
	xSql = xSql & "                       H_発注予定F.企業CD"
	xSql = xSql & "                     , H_発注予定F.店舗CD"
	xSql = xSql & "                     , H_発注予定F.仕入先CD"
	xSql = xSql & "                     , H_発注予定F.納品日"
	xSql = xSql & "                     , H_発注予定F.企業食材CD"
' Add -S- Rev 13.2.22
	If vNouhinFlg = 1 Then
		xSql = xSql & "                 , H_発注予定F.部門CD"
	End If
' Add -E- Rev 13.2.22
	xSql = xSql & "               )発注F1 "
	xSql = xSql & "         GROUP BY "
	xSql = xSql & "               発注企業CD"
	xSql = xSql & "             , 発注店舗CD"
	xSql = xSql & "             , 発注仕入先CD"
	xSql = xSql & "             , 納品日"
	xSql = xSql & "             , 発注企業食材CD"
' Add -S- Rev 13.2.22
	If vNouhinFlg = 1 Then
		xSql = xSql & "         , 発注部門CD"
	End If
' Add -E- Rev 13.2.22
	xSql = xSql & "       )発注F"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       M_企業"
	xSql = xSql & "    ON 発注F.発注企業CD = M_企業.企業CD"
	xSql = xSql & " INNER JOIN"	
	xSql = xSql & "       M_店舗"
	xSql = xSql & "    ON 発注F.発注企業CD = M_店舗.企業CD"
	xSql = xSql & "   AND 発注F.発注店舗CD = M_店舗.店舗CD"
	xSql = xSql & "  LEFT LOOP JOIN "
	xSql = xSql & "       (SELECT 業者食材CD"
	xSql = xSql & "				, 新業者食材CD"
	xSql = xSql & "             , 業者食材名称"
	xSql = xSql & "				, 新業者食材名称"
	xSql = xSql & "             , 規格"
	xSql = xSql & "				, 新規格"
	xSql = xSql & "             , 発注入数"
	xSql = xSql & "				, 新発注入数"
	xSql = xSql & "             , 発注単位"
	xSql = xSql & "				, 新発注単位"
	xSql = xSql & "             , 仕入先CD"
	xSql = xSql & "             , 新仕入先CD"
	xSql = xSql & "             , 企業CD"
	xSql = xSql & "             , 店舗CD"
	xSql = xSql & "             , 企業食材CD"
	xSql = xSql & "             , 新仕入先開始日"
	xSql = xSql & "          FROM VM_企業店舗食材 "
	xSql = xSql & "         WHERE (   仕入先CD = " & aglngShiireCd
	xSql = xSql & "                OR 新仕入先CD = " & aglngShiireCd
	xSql = xSql & "               )"
	If aglngKigyouCd <> "0" Then
	xSql = xSql & "           AND 企業CD IN (" & aglngKigyouCd & ") "
	End If
	If aglngTenpoCd <> "" Then
	xSql = xSql & "           AND 店舗CD IN (" & aglngTenpoCd & ") "
	End If
	xSql = xSql & "       ) VM_企業店舗食材 ON "
	xSql = xSql & "       発注F.発注仕入先CD = CASE WHEN 新仕入先開始日 > 発注F.納品日 THEN 仕入先CD ELSE 新仕入先CD END "
	xSql = xSql & "   AND 発注F.発注企業CD = VM_企業店舗食材.企業CD "
	xSql = xSql & "   AND 発注F.発注店舗CD = VM_企業店舗食材.店舗CD "
	xSql = xSql & "   AND 発注F.発注企業食材CD = VM_企業店舗食材.企業食材CD "
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_単位"
	xSql = xSql & "    ON M_単位.単位CD = CASE WHEN 新仕入先開始日 > 発注F.納品日 THEN 発注単位 ELSE 新発注単位 END "
' Add -S- Rev 13.2.22
	If vTokusyuFlg = 1 Then
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "       M_企業食材"
		xSql = xSql & "    ON 発注F.発注企業CD = M_企業食材.企業CD "
		xSql = xSql & "   AND 発注F.発注企業食材CD = M_企業食材.企業食材CD "
	End If
	If vNouhinFlg = 1 Then
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "       M_納品先部門関連付け"
		xSql = xSql & "    ON 発注F.発注企業CD = M_納品先部門関連付け.企業CD "
		xSql = xSql & "   AND 発注F.発注店舗CD = M_納品先部門関連付け.店舗CD "
		xSql = xSql & "   AND 発注F.発注部門CD = M_納品先部門関連付け.部門CD "
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "       M_納品先"
		xSql = xSql & "    ON M_納品先部門関連付け.企業CD = M_納品先.企業CD "
		xSql = xSql & "   AND M_納品先部門関連付け.納品先CD = M_納品先.納品先CD "
	End If
' Add -E- Rev 13.2.22

	'SQL実行
	objConn.execute xSql,xCnt						
	If err<>0 Then
		Call csOutputLogTxt(err.number, "afInsData(const.asp):" & err.Description & "【SQL】" & xSql, "Error","gjr240")
		agintWorkError = 999
		Exit function
	End if
	
	If xCnt=0 Then
		agintWorkError = 0
	End If
	
	'正常終了
	afInsData = True

End Function
%>

<%
' Add -S- Rev 13.2.22
Function afGetHKihonData(ByVal vKigyouCd, ByVal vEigyouCd, ByRef rTokusyuFlg, ByRef rNouhinFlg)
'************************************************************************
'*  関数名		: Function afGetHKihonData()
'*  機能概要	: 発注基本データ取得
'*  引数		: vKigyouCd   : 選択企業CD
'*      		: vEigyouCd   : 選択営業所CD
'*      		: rTokusyuFlg : 食材特殊フォーマット使用フラグ(1:使用する / 0:使用しない)
'*  　　		: rNouhinFlg  : 納品先使用フラグ(1:使用する / 0:使用しない)
'*  戻り値		: True:成功 False:失敗
'*  備考		: 
'*	更新履歴  　: Rev 13.2.22 納品先追加対応(広島駅弁当) by 福岡
'************************************************************************
	Dim xSql
	Dim xTemp
	Dim xResult()
	
	afGetHKihonData = False
	
	'M_発注基本
	xSql = ""
	xSql = xSql & " SELECT	ISNULL(MAX(食材特殊フォーマット使用フラグ),0) as 食材特殊フォーマット使用フラグ,"
	xSql = xSql & "			ISNULL(MAX(納品先使用フラグ),0) as 納品先使用フラグ"
	xSql = xSql & " FROM	M_発注基本 with(NOLOCK)"
	xSql = xSql & " WHERE	企業CD IN ("
	xSql = xSql & " SELECT	DISTINCT M_企業仕入先.企業CD"							
	xSql = xSql & " FROM	M_企業仕入先"									
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "         M_店舗仕入先選択"
	xSql = xSql & "      ON M_企業仕入先.企業CD   = M_店舗仕入先選択.企業CD"
	xSql = xSql & "     AND M_企業仕入先.仕入先CD = M_店舗仕入先選択.仕入先CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "        M_仕入先営業所設定"
	xSql = xSql & "     ON M_店舗仕入先選択.企業CD = M_仕入先営業所設定.企業CD"
	xSql = xSql & "    AND M_店舗仕入先選択.店舗CD = M_仕入先営業所設定.店舗CD"
	xSql = xSql & "    AND M_店舗仕入先選択.仕入先CD = M_仕入先営業所設定.仕入先CD"
	xSql = xSql & " WHERE  M_企業仕入先.仕入先CD = " & Session("wk_ComCD") 
	If vKigyouCd Then
		xSql = xSql & " AND M_企業仕入先.企業CD IN (" & vKigyouCd & ")"
	End If
	If vEigyouCd Then
		xSql = xSql & " AND M_仕入先営業所設定.営業所CD IN (" & vEigyouCd & ")"
	End If
	xSql = xSql & " )"

	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTemp, xResult, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetHKihonData(const.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			Exit Function
		Case SQL_DATA_NONE
			rTokusyuFlg = 0
			rNouhinFlg  = 0
		Case SQL_SUCCESS
			rTokusyuFlg = Cint(xResult(0,0))
			rNouhinFlg  = Cint(xResult(1,0))
	End Select	
	
	
	'正常終了
	afGetHKihonData = True
	
End Function
' Add -E- Rev 13.2.22
%>