<!-- Rev12.11.6 common_sql.asp -->
<%
Response.Charset = "Shift_JIS"
%>

<%
'************************************************************************
'*  ファイル名  : common_sql.asp
'*  機能概要    : 共通SQLを作成
'*  備考        : 
'*  更新履歴    : Rev 12.11.6 新規作成 by 神田
'*              : Rev 20.7.10  No.148 商品情報検索機能の税率項目追加とデータ連携仕様改修（s-1064） by 鈴木
'************************************************************************
%>

<%
Function afCreateSql_InsertWorkTable(ByVal vSessionID, ByVal vWorkDateTime, ByVal vMeisaiKubun, ByVal vKaikeiTanni, ByVal MAX_COUNT, _
                                     ByRef rSqlAll, ByRef rSqlFrom, ByRef rSqlCommon, ByVal vSelectedFlag)
'************************************************************************
'*  関数名　　　: Function afCreateSql_InsertWorkTable() 
'*  機能概要　　: WUR_K_見積検索結果に登録するSQL作成
'*  引数　　　　: vSessionID    : SESSIONID
'*  　　　　　　: vWorkDateTime : 作成日時
'*  　　　　　　: vMeisaiKubun  : 出力区分
'*  　　　　　　: vKaikeiTanni  : 検索対象(会計単位)
'*  　　　　　　: MAX_COUNT     : 最大件数
'*  　　　　　　: rSqlAll       : SQL文
'*  　　　　　　: rSqlFrom      : FROMのSQL文
'*  　　　　　　: rSqlCommon    : WHEREのSQL文
'*  　　　　　　: vSelectedFlag : 登録する選択フラグ
'*  戻り値　　　: True:成功 False:失敗
'*  備考　　　　: 検索実行時とダウンロード出力時に使用する
'*  　　　　　　:※sff230/jyoken/include.asp をIncludeしていること！
'*  更新履歴　　: Rev12.11.6 新規作成 by 神田
'*              : Rev 20.7.10  No.148 商品情報検索機能の税率項目追加とデータ連携仕様改修（s-1064） by 鈴木
'************************************************************************
Dim xSql
Dim xSqlFrom
Dim xSqlCommon

	afCreateSql_InsertWorkTable = False

	xSql = ""
	xSql = xSql & "INSERT INTO WUR_K_見積検索結果"
	xSql = xSql & "     ( SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , 見積書番号"
	xSql = xSql & "     , 行番号"
	xSql = xSql & "     , 表示順"
	xSql = xSql & "     , 表示番号"
	xSql = xSql & "     , 選択フラグ"
	xSql = xSql & "     ) "
	xSql = xSql & "SELECT TOP " & (MAX_COUNT + 1) '← 表示可能最大件数+1のみ登録処理を行う(件数が多い場合の高速化のため)
	Select Case vMeisaiKubun
		Case P_CON_MEISAI_KUBUN_MITUMORI
			xSql = xSql & "       '" & vSessionID & "'"
			xSql = xSql & "     , '" & vWorkDateTime & "'"
			xSql = xSql & "     , TBL_検索対象_H.見積書番号"
			xSql = xSql & "     , 0 AS 行番号"
			xSql = xSql & "     , 0 AS 表示順"
			xSql = xSql & "     , 0 AS 表示番号"
			xSql = xSql & "     , " & vSelectedFlag & " AS 選択フラグ"
		Case P_CON_MEISAI_KUBUN_SHOHIN
			xSql = xSql & "       '" & vSessionID & "'"
			xSql = xSql & "     , '" & vWorkDateTime & "'"
			xSql = xSql & "     , TBL_検索対象_H.見積書番号"
			xSql = xSql & "     , TBL_検索対象_M.行番号"
			xSql = xSql & "     , 0 AS 表示順"
			xSql = xSql & "     , 0 AS 表示番号"
			xSql = xSql & "     , " & vSelectedFlag & " AS 選択フラグ"
	End Select
	'********** FROM 句 **********
	xSqlFrom = ""
	xSqlFrom = xSqlFrom & "  FROM UR_K見積書HF AS TBL_検索対象_H WITH(NOLOCK) "
	
	xSqlFrom = xSqlFrom & "  LEFT JOIN "
	xSqlFrom = xSqlFrom & "       UR_K見積書MF AS TBL_検索対象_M WITH(NOLOCK) "
	xSqlFrom = xSqlFrom & "    ON TBL_検索対象_H.仕入先CD   = TBL_検索対象_M.仕入先CD"
	xSqlFrom = xSqlFrom & "   AND TBL_検索対象_H.見積書番号 = TBL_検索対象_M.見積書番号"
	
	xSqlFrom = xSqlFrom & "  LEFT JOIN"
	xSqlFrom = xSqlFrom & "       UM_K会計単位マスタ WITH(NOLOCK) "
	xSqlFrom = xSqlFrom & "    ON UM_K会計単位マスタ.仕入先CD = TBL_検索対象_H.仕入先CD"
	xSqlFrom = xSqlFrom & "   AND UM_K会計単位マスタ.会計単位 = TBL_検索対象_H.会計単位"
	
	xSqlFrom = xSqlFrom & "  LEFT JOIN "
	xSqlFrom = xSqlFrom & "       M_DFS_U商品情報_検索 AS TBL_検索対象_S WITH(NOLOCK) "
	xSqlFrom = xSqlFrom & "    ON TBL_検索対象_S.グループコード = UM_K会計単位マスタ.グループコード"
	xSqlFrom = xSqlFrom & "   AND TBL_検索対象_S.自社商品コード = TBL_検索対象_M.国分商品コード"
	xSqlFrom = xSqlFrom & "   AND ISNULL(TBL_検索対象_M.国分商品コード,'') <> ''"
	'SQLを結合
	xSql = xSql & xSqlFrom
	'********** WHERE 句 **********
	xSql = xSql & "  WHERE 1 = 1 "
	xSqlCommon = ""
	xSqlCommon = xSqlCommon & "   AND TBL_検索対象_H.削除フラグ = 0"
	xSqlCommon = xSqlCommon & "   AND TBL_検索対象_H.仕入先CD = " & Session("wk_ComCD")
	xSqlCommon = xSqlCommon & "   AND TBL_検索対象_H.会計単位 = '" & vKaikeiTanni & "'"
	'ワークテーブルに存在しないデータのみ
	Select Case vMeisaiKubun
		Case P_CON_MEISAI_KUBUN_MITUMORI
			xSql = xSql & "   AND NOT EXISTS (SELECT 'X'"
			xSql = xSql & "                     FROM WUR_K_見積検索結果 WITH(NOLOCK) "
			xSql = xSql & "                    WHERE WUR_K_見積検索結果.SESSIONID = '" & vSessionID & "'"
			xSql = xSql & "                      AND WUR_K_見積検索結果.作成日時  = '" & vWorkDateTime & "'"
			xSql = xSql & "                      AND WUR_K_見積検索結果.行番号    = 0"
			xSql = xSql & "                  )"
		Case P_CON_MEISAI_KUBUN_SHOHIN
			xSql = xSql & "   AND NOT EXISTS (SELECT 'X'"
			xSql = xSql & "                     FROM WUR_K_見積検索結果 WITH(NOLOCK) "
			xSql = xSql & "                    WHERE WUR_K_見積検索結果.SESSIONID = '" & vSessionID & "'"
			xSql = xSql & "                      AND WUR_K_見積検索結果.作成日時  = '" & vWorkDateTime & "'"
			xSql = xSql & "                      AND WUR_K_見積検索結果.行番号    <> 0"
			xSql = xSql & "                  )"
			xSql = xSql & "   AND TBL_検索対象_M.行番号 IS NOT NULL"
	End Select
	'画面入力された検索条件を元にWHERE句を作成する
	xSqlCommon = xSqlCommon & afCreateSQL_Where_AllJyoken(vSessionID, vWorkDateTime)
	If err <> 0 Then
		Call csOutputLogTxt(err.number, "(ajax_execute_search_display.asp):検索条件作成時エラー(" & err.Description & ")", "Error", SESSION("PROCID"))	
		Call asReturn(-99)
	End If
	'********** GROUP BY 句 **********
	Select Case vMeisaiKubun
		Case P_CON_MEISAI_KUBUN_MITUMORI
			'見積一覧
			xSqlCommon = xSqlCommon & " GROUP BY"
			xSqlCommon = xSqlCommon & "       TBL_検索対象_H.見積書番号"
		Case P_CON_MEISAI_KUBUN_SHOHIN
			'商品一覧
			xSqlCommon = xSqlCommon & " GROUP BY"
			xSqlCommon = xSqlCommon & "       TBL_検索対象_H.見積書番号"
			xSqlCommon = xSqlCommon & "     , TBL_検索対象_M.行番号"
	End Select
	'SQLを結合
	xSql = xSql & xSqlCommon
	
	'返還SQLをセット
	rSqlAll    = xSql
	rSqlFrom   = xSqlFrom
	rSqlCommon = xSqlCommon
	
	afCreateSql_InsertWorkTable = True
	
End Function
%>

<%
Function afCreateSql_UpdateWorkTable(ByVal vSessionID, ByVal vWorkDateTime, ByVal vMeisaiKubun, ByVal vOrderKubun, ByVal vOutputOrder, ByVal vOutputTanni)
'************************************************************************
'*  関数名　　　: Function afCreateSql_UpdateWorkTable()
'*  機能概要　　: WUR_K_見積検索結果を更新するSQL作成
'*  引数　　　　: vSessionID    : SESSIONID
'*  　　　　　　: vWorkDateTime : 作成日時
'*  　　　　　　: vMeisaiKubun  : 出力区分
'*  　　　　　　: vOrderKubun   : 出力順[昇順/降順]
'*  　　　　　　: vOutputOrder  : 出力順
'*  　　　　　　: vOutputTanni  : 出力単位
'*  戻り値　　　: SQL文字列
'*  備考　　　　: 検索実行時とダウンロード出力時に使用する
'*  　　　　　　:※sff230/jyoken/include.asp をIncludeしていること！
'*  更新履歴　　: Rev12.11.6 新規作成 by 神田
'************************************************************************
Dim xSql
Dim xOrder
Dim xOutputOrder
Dim xRowNum
Dim xJoinSql


	'出力順[納品日/納価/限界利益]
	xOutputOrder = ""
	If vMeisaiKubun = P_CON_MEISAI_KUBUN_SHOHIN Then
		If vOrderKubun = "1" Then
			xOrder = "ASC"
		Else
			xOrder = "DESC"
		End If
		Select Case CInt(vOutputOrder)
			Case P_CON_OUTPUT_ORDER_DATE
				xOutputOrder = ", UR_K見積書HF.提出日 " & xOrder
			Case P_CON_OUTPUT_ORDER_PRICE
				xOutputOrder = ", UR_K見積書MF.納価 " & xOrder
			Case P_CON_OUTPUT_ORDER_PROFIT
				xOutputOrder = ", UR_K見積書MF.限界利益 " & xOrder
		End Select
	End If
	'出力単位
	Select Case vOutputTanni
		Case P_CON_OUTPUT_TANNI_NOTHING
		'なし
			xRowNum  = ""
			xRowNum  = xRowNum & " ROW_NUMBER() "
			xRowNum  = xRowNum & " OVER( ORDER BY "
			If vMeisaiKubun = P_CON_MEISAI_KUBUN_SHOHIN Then
				xRowNum = xRowNum & "    WK_TABLE2.ROWNUM2 "
				xRowNum = xRowNum &      xOutputOrder
				xRowNum = xRowNum & ","
			End If
			xRowNum  = xRowNum & "       WUR_K_見積検索結果.見積書番号 "
			xRowNum  = xRowNum & " ) "
			xJoinSql = ""
			xJoinSql = xJoinSql & " LEFT JOIN UR_K見積書HF WITH(NOLOCK) "
			xJoinSql = xJoinSql & "   ON WUR_K_見積検索結果.見積書番号 = UR_K見積書HF.見積書番号"
			xJoinSql = xJoinSql & "  AND UR_K見積書HF.仕入先CD         = " & Session("wk_ComCD")
		Case P_CON_OUTPUT_TANNI_TANTOU
		'担当者別
			xRowNum = ""
			xRowNum = xRowNum & " ROW_NUMBER() "
			xRowNum = xRowNum & " OVER( ORDER BY "
			If vMeisaiKubun = P_CON_MEISAI_KUBUN_SHOHIN Then
				xRowNum = xRowNum & "   WK_TABLE2.ROWNUM2 , "
			End If
			xRowNum = xRowNum & "       ISNULL(UM_Kユーザーマスタ.ユーザーID, 'ZZZZZZZZZ') "
			xRowNum = xRowNum &         xOutputOrder
			xRowNum = xRowNum & "     , WUR_K_見積検索結果.見積書番号 "
			xRowNum = xRowNum & " ) "
			xJoinSql = ""
			xJoinSql = xJoinSql & " LEFT JOIN"
			xJoinSql = xJoinSql & "      UR_K見積書HF WITH(NOLOCK) "
			xJoinSql = xJoinSql & "   ON WUR_K_見積検索結果.見積書番号 = UR_K見積書HF.見積書番号"
			xJoinSql = xJoinSql & "  AND UR_K見積書HF.仕入先CD         = " & Session("wk_ComCD")
			xJoinSql = xJoinSql & " LEFT JOIN"
			xJoinSql = xJoinSql & "      UM_Kユーザーマスタ WITH(NOLOCK) "
			xJoinSql = xJoinSql & "   ON UR_K見積書HF.仕入先CD     = UM_Kユーザーマスタ.仕入先CD"
			xJoinSql = xJoinSql & "  AND UR_K見積書HF.見積ユーザID = UM_Kユーザーマスタ.ユーザーID"

		Case P_CON_OUTPUT_TANNI_TOKUISAKI
		'得意先別
			xRowNum = ""
			xRowNum = xRowNum & " ROW_NUMBER() "
			xRowNum = xRowNum & " OVER( ORDER BY "
			If vMeisaiKubun = P_CON_MEISAI_KUBUN_SHOHIN Then
				xRowNum = xRowNum & "   WK_TABLE2.ROWNUM2 , "
			End If
			xRowNum = xRowNum & "       CASE WHEN UR_K見積書HF.見積先 = 1"
			xRowNum = xRowNum & "            THEN CASE WHEN UM_K得意先マスタ.得意先コード IS NULL THEN 3 ELSE UR_K見積書HF.見積先 END"
			xRowNum = xRowNum & "            ELSE CASE WHEN UM_K量販店マスタ.量販店コード IS NULL THEN 4 ELSE UR_K見積書HF.見積先 END"
			xRowNum = xRowNum & "       END"
			xRowNum = xRowNum & "     , CASE WHEN UR_K見積書HF.見積先 = 1"
			xRowNum = xRowNum & "            THEN CASE WHEN UM_K得意先マスタ.得意先コード IS NULL THEN 'ZZZZZZZZZ' ELSE UM_K得意先マスタ.得意先コード END"
			xRowNum = xRowNum & "            ELSE CASE WHEN UM_K量販店マスタ.量販店コード IS NULL THEN 'ZZZZZZZZZ' ELSE UM_K量販店マスタ.量販店コード END"
			xRowNum = xRowNum & "       END"
			xRowNum = xRowNum &         xOutputOrder
			xRowNum = xRowNum & "     , WUR_K_見積検索結果.見積書番号 "
			xRowNum = xRowNum & " ) "
			xJoinSql = ""
			xJoinSql = xJoinSql & " LEFT JOIN"
			xJoinSql = xJoinSql & "      UR_K見積書HF WITH(NOLOCK) "
			xJoinSql = xJoinSql & "   ON WUR_K_見積検索結果.見積書番号 = UR_K見積書HF.見積書番号"
			xJoinSql = xJoinSql & "  AND UR_K見積書HF.仕入先CD         = " & Session("wk_ComCD")
			xJoinSql = xJoinSql & " LEFT JOIN"
			xJoinSql = xJoinSql & "      UM_K得意先マスタ WITH(NOLOCK) "
			xJoinSql = xJoinSql & "   ON UR_K見積書HF.仕入先CD     = UM_K得意先マスタ.仕入先CD"
			xJoinSql = xJoinSql & "  AND UR_K見積書HF.会計単位     = UM_K得意先マスタ.会計単位"
			xJoinSql = xJoinSql & "  AND UR_K見積書HF.得意先コード = UM_K得意先マスタ.得意先コード"
			xJoinSql = xJoinSql & " LEFT JOIN"
			xJoinSql = xJoinSql & "      UM_K量販店マスタ WITH(NOLOCK) "
			xJoinSql = xJoinSql & "   ON UR_K見積書HF.仕入先CD     = UM_K量販店マスタ.仕入先CD"
			xJoinSql = xJoinSql & "  AND UR_K見積書HF.会計単位     = UM_K量販店マスタ.会計単位"
			xJoinSql = xJoinSql & "  AND UR_K見積書HF.得意先コード = UM_K量販店マスタ.量販店コード"

		Case P_CON_OUTPUT_TANNI_GYOTAI
		'業態別
			xRowNum = ""
			xRowNum = xRowNum & " ROW_NUMBER() "
			xRowNum = xRowNum & " OVER( ORDER BY "
			If vMeisaiKubun = P_CON_MEISAI_KUBUN_SHOHIN Then
				xRowNum = xRowNum & "   WK_TABLE2.ROWNUM2 , "
			End If
			xRowNum = xRowNum & "       CASE WHEN CASE WHEN UM_K得意先マスタ.[新 適用開始日] <= REPLACE(UR_K見積書HF.単価基準日,'/','') THEN UM_K得意先マスタ.[新 業態コード]"
			xRowNum = xRowNum & "                      WHEN UM_K得意先マスタ.[旧 適用開始日] <= REPLACE(UR_K見積書HF.単価基準日,'/','')"
			xRowNum = xRowNum & "                           AND"
			xRowNum = xRowNum & "                           REPLACE(UR_K見積書HF.単価基準日,'/','') < UM_K得意先マスタ.[新 適用開始日] THEN UM_K得意先マスタ.[旧 業態コード]"
			xRowNum = xRowNum & "                 END IS NULL THEN '999'"
			xRowNum = xRowNum & "            ELSE"
			xRowNum = xRowNum & "                 CASE WHEN UM_K得意先マスタ.[新 適用開始日] <= REPLACE(UR_K見積書HF.単価基準日,'/','') THEN UM_K得意先マスタ.[新 業態コード]"
			xRowNum = xRowNum & "                      WHEN UM_K得意先マスタ.[旧 適用開始日] <= REPLACE(UR_K見積書HF.単価基準日,'/','')"
			xRowNum = xRowNum & "                           AND"
			xRowNum = xRowNum & "                           REPLACE(UR_K見積書HF.単価基準日,'/','') < UM_K得意先マスタ.[新 適用開始日] THEN UM_K得意先マスタ.[旧 業態コード]"
			xRowNum = xRowNum & "                 END"
			xRowNum = xRowNum & "       END "
			xRowNum = xRowNum &         xOutputOrder
			xRowNum = xRowNum & "     , WUR_K_見積検索結果.見積書番号 "
			xRowNum = xRowNum & " ) "
			xJoinSql = ""
			xJoinSql = xJoinSql & " LEFT JOIN UR_K見積書HF WITH(NOLOCK) "
			xJoinSql = xJoinSql & "   ON WUR_K_見積検索結果.見積書番号 = UR_K見積書HF.見積書番号"
			xJoinSql = xJoinSql & "  AND UR_K見積書HF.仕入先CD         = " & Session("wk_ComCD")
			xJoinSql = xJoinSql & " LEFT JOIN UM_K得意先マスタ WITH(NOLOCK) "
			xJoinSql = xJoinSql & "   ON UR_K見積書HF.仕入先CD     = UM_K得意先マスタ.仕入先CD"
			xJoinSql = xJoinSql & "  AND UR_K見積書HF.会計単位     = UM_K得意先マスタ.会計単位"
			xJoinSql = xJoinSql & "  AND UR_K見積書HF.得意先コード = UM_K得意先マスタ.得意先コード"
	End Select
	xSql = ""
	xSql = xSql & "UPDATE WUR_K_見積検索結果"
	xSql = xSql & "   SET WUR_K_見積検索結果.表示順   = WK_TABLE.ROWNUM"
	xSql = xSql & "     , WUR_K_見積検索結果.表示番号 = WK_TABLE.ROWNUM2"
	Select Case vMeisaiKubun
		Case P_CON_MEISAI_KUBUN_MITUMORI
			'見積一覧
			xSql = xSql & "  FROM WUR_K_見積検索結果 WITH(NOLOCK) "
			xSql = xSql & "  LEFT JOIN "
			xSql = xSql & "  ( SELECT WUR_K_見積検索結果.SESSIONID"
			xSql = xSql & "         , WUR_K_見積検索結果.作成日時"
			xSql = xSql & "         , WUR_K_見積検索結果.見積書番号"
			xSql = xSql & "         , WUR_K_見積検索結果.行番号"
			xSql = xSql & "         , " & xRowNum & " AS ROWNUM "
			xSql = xSql & "         , " & xRowNum & " AS ROWNUM2 "
			xSql = xSql & "      FROM WUR_K_見積検索結果 WITH(NOLOCK) "
			xSql = xSql &       xJoinSql
			xSql = xSql & "     WHERE SESSIONID = '" & vSessionID & "'"
			xSql = xSql & "       AND 作成日時  = '" & vWorkDateTime & "'"
			xSql = xSql & "       AND 行番号    = 0 "
			xSql = xSql & "  ) WK_TABLE"
		Case P_CON_MEISAI_KUBUN_SHOHIN
			'商品一覧
			xSql = xSql & "  FROM WUR_K_見積検索結果 WITH(NOLOCK) "
			xSql = xSql & " INNER JOIN "
			xSql = xSql & "  ( SELECT WUR_K_見積検索結果.SESSIONID"
			xSql = xSql & "         , WUR_K_見積検索結果.作成日時"
			xSql = xSql & "         , WUR_K_見積検索結果.見積書番号"
			xSql = xSql & "         , WUR_K_見積検索結果.行番号"
			xSql = xSql & "         , " & xRowNum & " AS ROWNUM "
			xSql = xSql & "         , WK_TABLE2.ROWNUM2 "
			xSql = xSql & "      FROM ( SELECT * "
			xSql = xSql & "               FROM WUR_K_見積検索結果 WITH(NOLOCK) "
			xSql = xSql & "              WHERE WUR_K_見積検索結果.SESSIONID = '" & vSessionID & "'"
			xSql = xSql & "                AND WUR_K_見積検索結果.作成日時  = '" & vWorkDateTime & "'"
			xSql = xSql & "                AND WUR_K_見積検索結果.行番号    <> 0 "
			xSql = xSql & "           ) WUR_K_見積検索結果"
			xSql = xSql & "      LEFT JOIN UR_K見積書MF WITH(NOLOCK) "
			xSql = xSql & "        ON WUR_K_見積検索結果.見積書番号 = UR_K見積書MF.見積書番号"
			xSql = xSql & "       AND WUR_K_見積検索結果.行番号     = UR_K見積書MF.行番号"
			xSql = xSql & "       AND UR_K見積書MF.仕入先CD         = " & Session("wk_ComCD")
			xSql = xSql & "      LEFT JOIN "
			xSql = xSql & "         ( SELECT WUR_K_見積検索結果.SESSIONID"
			xSql = xSql & "                , WUR_K_見積検索結果.作成日時"
			xSql = xSql & "                , CASE WHEN ISNULL(UR_K見積書MF.国分商品コード,'') <> '' THEN UR_K見積書MF.国分商品コード ELSE UR_K見積書MF.商品名称 END AS 国分商品コード "
			xSql = xSql & "                , ROW_NUMBER() "
			xSql = xSql & "                  OVER( ORDER BY "
			xSql = xSql & "                        CASE WHEN ISNULL(UR_K見積書MF.国分商品コード,'') <> '' THEN 0 ELSE 1 END"
			xSql = xSql & "                      , CASE WHEN ISNULL(UR_K見積書MF.国分商品コード,'') <> '' THEN UR_K見積書MF.国分商品コード ELSE UR_K見積書MF.商品名称 END"
			xSql = xSql & "                      ) AS ROWNUM2"
			xSql = xSql & "             FROM WUR_K_見積検索結果 WITH(NOLOCK) "
			xSql = xSql & "             LEFT JOIN UR_K見積書MF WITH(NOLOCK) "
			xSql = xSql & "               ON WUR_K_見積検索結果.見積書番号 = UR_K見積書MF.見積書番号"
			xSql = xSql & "              AND WUR_K_見積検索結果.行番号     = UR_K見積書MF.行番号"
			xSql = xSql & "              AND UR_K見積書MF.仕入先CD         = " & Session("wk_ComCD")
			xSql = xSql & "            WHERE WUR_K_見積検索結果.SESSIONID = '" & vSessionID & "'"
			xSql = xSql & "              AND WUR_K_見積検索結果.作成日時  = '" & vWorkDateTime & "'"
			xSql = xSql & "              AND WUR_K_見積検索結果.行番号    <> 0 "
			xSql = xSql & "            GROUP BY WUR_K_見積検索結果.SESSIONID"
			xSql = xSql & "                   , WUR_K_見積検索結果.作成日時"
			xSql = xSql & "                   , CASE WHEN ISNULL(UR_K見積書MF.国分商品コード,'') <> '' THEN 0 ELSE 1 END"
			xSql = xSql & "                   , CASE WHEN ISNULL(UR_K見積書MF.国分商品コード,'') <> '' THEN UR_K見積書MF.国分商品コード ELSE UR_K見積書MF.商品名称 END "
			xSql = xSql & "         ) WK_TABLE2"
			xSql = xSql & "     ON WUR_K_見積検索結果.SESSIONID = WK_TABLE2.SESSIONID"
			xSql = xSql & "    AND WUR_K_見積検索結果.作成日時  = WK_TABLE2.作成日時"
			xSql = xSql & "    AND CASE WHEN ISNULL(UR_K見積書MF.国分商品コード,'') <> '' THEN UR_K見積書MF.国分商品コード ELSE UR_K見積書MF.商品名称 END"
			xSql = xSql & "         = WK_TABLE2.国分商品コード"
			xSql = xSql &       xJoinSql
			xSql = xSql & "     WHERE WUR_K_見積検索結果.SESSIONID = '" & vSessionID & "'"
			xSql = xSql & "       AND WUR_K_見積検索結果.作成日時  = '" & vWorkDateTime & "'"
			xSql = xSql & "       AND WUR_K_見積検索結果.行番号    <> 0 "
			xSql = xSql & "  ) WK_TABLE"
	End Select
	xSql = xSql & "    ON WUR_K_見積検索結果.SESSIONID  = WK_TABLE.SESSIONID"
	xSql = xSql & "   AND WUR_K_見積検索結果.作成日時   = WK_TABLE.作成日時"
	xSql = xSql & "   AND WUR_K_見積検索結果.見積書番号 = WK_TABLE.見積書番号"
	xSql = xSql & "   AND WUR_K_見積検索結果.行番号     = WK_TABLE.行番号"
	xSql = xSql & " WHERE WUR_K_見積検索結果.SESSIONID = '" & vSessionID & "'"
	xSql = xSql & "   AND WUR_K_見積検索結果.作成日時  = '" & vWorkDateTime & "'"
	Select Case vMeisaiKubun
		Case P_CON_MEISAI_KUBUN_MITUMORI
			xSql = xSql & " AND WUR_K_見積検索結果.行番号 = 0 "
		Case P_CON_MEISAI_KUBUN_SHOHIN
			xSql = xSql & " AND WUR_K_見積検索結果.行番号 <> 0 "
	End Select
	xSql = xSql & " AND WUR_K_見積検索結果.表示順 = 0 "


	afCreateSql_UpdateWorkTable = xSql

End Function
%>