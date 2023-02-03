<!-- kensaku_nyushukko_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : kensaku_nyushukko_vbs.asp
'*  機能概要    : 「入出庫一覧」検索画面のVBScript
'*  備考        : 
'*  更新履歴    : Rev 15.2.19 新規作成 by末永
'*              : Rev 23.2.1   V2A9-398 棚卸関連機能の改修（s-1172）※先行着手分 by 吉村
'************************************************************************

Sub asInitialize_NyuShukko()
'************************************************************************
'*  関数名      : Function asInitialize_NyuShukko()
'*  機能概要    : 「入出庫一覧」検索画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 15.2.19 新規作成 by末永
'************************************************************************

    '--------------------------------------------------
    'セレクトボックス・検索レイヤー用
    '--------------------------------------------------
 	
	'店舗マスタ存在チェック
	If Not cfIsExistTenpoList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, False) Then
	    apintDefault_ErrCd = 2
	    Exit Sub
	End If
	
	'業態マスタ存在チェック
	If Not cfIsExistGyotaiList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, False) Then
	    apintDefault_ErrCd = 3
	    Exit Sub
	End If
		
	'地区マスタ存在チェック
	If Not cfIsExistChikuList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, False) Then
	    apintDefault_ErrCd = 5
	    Exit Sub
	End If		
End Sub


Function afGetSqlNyuShukko(ByVal vMeisaiGyoKbn, ByVal vMeisaiValueKbn, ByVal vShukeiFlg, ByVal vTenpoCd, ByVal vBumonCd, ByVal vShokuzaiCd _
							, ByVal vHyojijun, ByVal vSortMode, ByVal vSortFlg, ByVal vSessionId, ByVal vCreateDate, ByVal vServerName, ByRef rParameterList)
'************************************************************************
'*  関数名      : Function afGetSqlNyuShukko
'*  機能概要    : 入出庫一覧データ表示用のSQLを取得
'*  引数        : ByVal vMeisaiGyoKbn	: 明細行区分 0:食材明細 1:店舗部門明細
'*				: ByVal vMeisaiValueKbn	: 明細値区分 1:金額 2:金額(千円以下四捨五入) 3:数量 4:数量(小数点以下四捨五入)
'*				: ByVal vShukeiFlg		: 集計フラグ 0:集計なし 1:集計あり
'*				: ByVal vTenpoCd		: 店舗CD
'*				: ByVal vBumonCd		: 部門CD
'*				: ByVal vShokuzaiCd		: 企業食材CD
'*				: ByVal vHyojijun		: 表示順	
'*				: ByVal vSortMode		: ソート順	0:昇順 1:降順
'*				: ByVal vSortFlg		: ソートフラグ 0:ソートしない 1:ソートする
'*				: ByVal vSessionId		: SESSIONID
'*				: ByVal vCreateDate		: 作成日時
'*				: ByVal vServerName		: サーバー名(IN)
'*				: ByRef rParameterList  : パラメータリスト(OUT)
'*  戻り値      : SQL文字列
'*  備考        :
'*  更新履歴    : Rev 15.2.19 新規作成 by末永
'*              : Rev 23.2.1   V2A9-398 棚卸関連機能の改修（s-1172）※先行着手分 by 吉村
'************************************************************************
	Dim xSql
	Dim xWrapType
	If vShukeiFlg = 1 Then 
		'集計ありの場合
		If vMeisaiValueKbn = P_CON_KBN_MEISAI_VALUE_MONEY Or vMeisaiValueKbn = P_CON_KBN_MEISAI_VALUE_AMOUNT Then
			xWrapType = 1
		ElseIf vMeisaiValueKbn = P_CON_KBN_MEISAI_VALUE_MONEY_ROUND Then
			xWrapType = 2
		Else
			xWrapType = 3
		End If
	Else
		If vMeisaiValueKbn = P_CON_KBN_MEISAI_VALUE_MONEY Or vMeisaiValueKbn = P_CON_KBN_MEISAI_VALUE_AMOUNT Then
			xWrapType = 0
		ElseIf vMeisaiValueKbn = P_CON_KBN_MEISAI_VALUE_MONEY_ROUND Then
			xWrapType = 4
		Else
			xWrapType = 5
		End If
	End If
	xSql = ""	
	
	xSql = xSql & "SELECT "
	If vMeisaiGyoKbn = P_CON_KBN_MEISAI_GYO_SHOKUZAI Then
		'明細行区分:食材明細の場合
		xSql = xSql & "		  実績.企業食材CD"
		xSql = xSql & "		 ,食材.企業食材名称"
		If vShukeiFlg = 0 Then '集計なしの場合
			xSql = xSql & "		  , 実績.部門CD"
		Else
			xSql = xSql & "		  , 0 AS 部門CD"
		End If
		xSql = xSql & "		  , '' AS 部門名称"
		xSql = xSql & "		  , 食材.単位"
		If vShukeiFlg = 0 Then '集計なしの場合
			xSql = xSql & "		 ,実績.単価_出力用 AS 単価"
		Else
			xSql = xSql & "		 ,0 AS 単価"
		End If
		If vMeisaiValueKbn = P_CON_KBN_MEISAI_VALUE_MONEY Or vMeisaiValueKbn = P_CON_KBN_MEISAI_VALUE_MONEY_ROUND Then
			xSql = xSql & "		 ," & afWrapFunc("実績.指定期間前理論在庫金額_出力用",xWrapType) & " AS 指定期間前理論在庫計"
			xSql = xSql & "		 ," & afWrapFunc("実績.仕入入庫金額_出力用",xWrapType) & " AS 仕入入庫計"
			xSql = xSql & "		 ," & afWrapFunc("実績.振替入庫金額_出力用",xWrapType) & " AS 振替入庫計"
			If vShukeiFlg = 0 Then
				xSql = xSql & "		 ,CASE WHEN [M_企業食材].[半製品区分] = 0 THEN NULL ELSE " & afWrapFunc("実績.生産入庫金額_出力用",xWrapType) & " END AS 生産入庫計"
			Else
				xSql = xSql & "		 ,CASE WHEN MAX([M_企業食材].[半製品区分]) = 1 THEN " & afWrapFunc("実績.生産入庫金額_出力用",xWrapType) & " ELSE NULL END AS 生産入庫計"
			End If
			xSql = xSql & "		 ," & afWrapFunc("実績.振替出庫金額_出力用",xWrapType) & " AS 振替出庫計"
			xSql = xSql & "		 ," & afWrapFunc("実績.売上出庫金額_出力用",xWrapType) & " AS 売上出庫計"
			xSql = xSql & "		 ," & afWrapFunc("実績.生産出庫金額_出力用",xWrapType) & " AS 生産出庫計"
			xSql = xSql & "		 ," & afWrapFunc("実績.廃棄出庫金額_出力用",xWrapType) & " AS 廃棄出庫計"
			xSql = xSql & "		 ," & afWrapFunc(afGetSqlTanaoroshiShukkoKingaku,xWrapType) & "AS 棚卸出庫計"
			If vShukeiFlg = 0 Then
				xSql = xSql & "		 ," & afWrapFunc("実績.棚卸金額_出力用",xWrapType) & " AS 棚卸計"
			Else
				xSql = xSql & "		 ,CASE WHEN COUNT(CASE WHEN 棚卸金額_出力用 IS NULL THEN 1 END) > 0 THEN NULL ELSE " & afWrapFunc("実績.棚卸金額_出力用",xWrapType) & " END AS 棚卸計"
			End If
			xSql = xSql & "		 ," & afWrapFunc("実績.指定期間終了時理論在庫金額_出力用",xWrapType) & " AS 指定期間終了時理論在庫計"
			xSql = xSql & "		 ,NULL AS 回転数"
		Else
			xSql = xSql & "		 ," & afWrapFunc("実績.指定期間前理論在庫数",xWrapType) & " AS 指定期間前理論在庫計"
			xSql = xSql & "		 ," & afWrapFunc("実績.仕入入庫数",xWrapType) & " AS 仕入入庫計"
			xSql = xSql & "		 ," & afWrapFunc("実績.振替入庫数",xWrapType) & " AS 振替入庫計"
			If vShukeiFlg = 0 Then
				xSql = xSql & "		 ,CASE WHEN [M_企業食材].[半製品区分] = 0 THEN NULL ELSE " & afWrapFunc("実績.生産入庫数",xWrapType) & " END AS 生産入庫計"
			Else
				xSql = xSql & "		 ,CASE WHEN MAX([M_企業食材].[半製品区分]) = 1 THEN " & afWrapFunc("実績.生産入庫数",xWrapType) & " ELSE NULL END AS 生産入庫計"
			End If
			xSql = xSql & "		 ," & afWrapFunc("実績.振替出庫数",xWrapType) & " AS 振替出庫計"
			xSql = xSql & "		 ," & afWrapFunc("実績.売上出庫数",xWrapType) & " AS 売上出庫計"
			xSql = xSql & "		 ," & afWrapFunc("実績.生産出庫数",xWrapType) & " AS 生産出庫計"
			xSql = xSql & "		 ," & afWrapFunc("実績.廃棄出庫数",xWrapType) & " AS 廃棄出庫計"
			xSql = xSql & "		 ," & afWrapFunc(afGetSqlTanaoroshiShukkoSuu,xWrapType) & " AS 棚卸出庫計"
			If vShukeiFlg = 0 Then
				xSql = xSql & "		 ," & afWrapFunc("実績.棚卸数",xWrapType) & " AS 棚卸計"
				xSql = xSql & "		 ," & afWrapFunc("実績.指定期間終了時理論在庫数",xWrapType) & " AS 指定期間終了時理論在庫計"
				xSql = xSql & "		 ,CASE WHEN " & afWrapFunc("実績.棚卸数",xWrapType) & " > 0 AND " & afWrapFunc("CASE WHEN 実績.棚卸数 IS NULL THEN 実績.指定期間前理論在庫数 + 実績.仕入入庫数 + 実績.振替入庫数 + 実績.生産入庫数 - 実績.指定期間終了時理論在庫数 ELSE 実績.振替出庫数 + 実績.売上出庫数 + 実績.生産出庫数 + 実績.廃棄出庫数 + 実績.指定期間終了時理論在庫数 - 実績.棚卸数 END ",xWrapType) & " >= 0"
				xSql = xSql & "		  THEN (" & afWrapFunc("CASE WHEN 実績.棚卸数 IS NULL THEN 実績.指定期間前理論在庫数 + 実績.仕入入庫数 + 実績.振替入庫数 + 実績.生産入庫数 - 実績.指定期間終了時理論在庫数 ELSE 実績.振替出庫数 + 実績.売上出庫数 + 実績.生産出庫数 + 実績.廃棄出庫数 + 実績.指定期間終了時理論在庫数 - 実績.棚卸数 END ",xWrapType) & ") / " & afWrapFunc("実績.棚卸数",xWrapType)
				xSql = xSql & "		       WHEN " & afWrapFunc("実績.指定期間終了時理論在庫数",xWrapType) & " > 0 AND " & afWrapFunc("CASE WHEN 実績.棚卸数 IS NULL THEN 実績.指定期間前理論在庫数 + 実績.仕入入庫数 + 実績.振替入庫数 + 実績.生産入庫数 - 実績.指定期間終了時理論在庫数 ELSE 実績.振替出庫数 + 実績.売上出庫数 + 実績.生産出庫数 + 実績.廃棄出庫数 + 実績.指定期間終了時理論在庫数 - 実績.棚卸数 END ",xWrapType) & " >= 0"
				xSql = xSql & "		  THEN (" & afWrapFunc("CASE WHEN 実績.棚卸数 IS NULL THEN 実績.指定期間前理論在庫数 + 実績.仕入入庫数 + 実績.振替入庫数 + 実績.生産入庫数 - 実績.指定期間終了時理論在庫数 ELSE 実績.振替出庫数 + 実績.売上出庫数 + 実績.生産出庫数 + 実績.廃棄出庫数 + 実績.指定期間終了時理論在庫数 - 実績.棚卸数 END ",xWrapType) & ") / " & afWrapFunc("実績.指定期間終了時理論在庫数",xWrapType)
				xSql = xSql & "		  ELSE NULL"
				xSql = xSql & "		  END AS 回転数"
			Else
				xSql = xSql & "		 ,CASE WHEN COUNT(CASE WHEN 棚卸数 IS NULL THEN 1 END) > 0 THEN NULL ELSE " & afWrapFunc("実績.棚卸数",xWrapType) & " END AS 棚卸計"
				xSql = xSql & "		 ," & afWrapFunc("実績.指定期間終了時理論在庫数",xWrapType) & " AS 指定期間終了時理論在庫計"
				xSql = xSql & "		 ,CASE WHEN (CASE WHEN COUNT(CASE WHEN 棚卸数 IS NULL THEN 1 END) > 0 THEN 0 ELSE " & afWrapFunc("実績.棚卸数",xWrapType) & " END) > 0 AND " & afWrapFunc("CASE WHEN 実績.棚卸数 IS NULL THEN 実績.指定期間前理論在庫数 + 実績.仕入入庫数 + 実績.振替入庫数 + 実績.生産入庫数 - 実績.指定期間終了時理論在庫数 ELSE 実績.振替出庫数 + 実績.売上出庫数 + 実績.生産出庫数 + 実績.廃棄出庫数 + 実績.指定期間終了時理論在庫数 - 実績.棚卸数 END ",xWrapType) & " >= 0"
				xSql = xSql & "		  THEN (" & afWrapFunc("CASE WHEN 実績.棚卸数 IS NULL THEN 実績.指定期間前理論在庫数 + 実績.仕入入庫数 + 実績.振替入庫数 + 実績.生産入庫数 - 実績.指定期間終了時理論在庫数 ELSE 実績.振替出庫数 + 実績.売上出庫数 + 実績.生産出庫数 + 実績.廃棄出庫数 + 実績.指定期間終了時理論在庫数 - 実績.棚卸数 END ",xWrapType) & ") / " & afWrapFunc("実績.棚卸数",xWrapType)
				xSql = xSql & "		       WHEN " & afWrapFunc("実績.指定期間終了時理論在庫数",xWrapType) & " > 0 AND " & afWrapFunc("CASE WHEN 実績.棚卸数 IS NULL THEN 実績.指定期間前理論在庫数 + 実績.仕入入庫数 + 実績.振替入庫数 + 実績.生産入庫数 - 実績.指定期間終了時理論在庫数 ELSE 実績.振替出庫数 + 実績.売上出庫数 + 実績.生産出庫数 + 実績.廃棄出庫数 + 実績.指定期間終了時理論在庫数 - 実績.棚卸数 END ",xWrapType) & " >= 0"
				xSql = xSql & "		  THEN (" & afWrapFunc("CASE WHEN 実績.棚卸数 IS NULL THEN 実績.指定期間前理論在庫数 + 実績.仕入入庫数 + 実績.振替入庫数 + 実績.生産入庫数 - 実績.指定期間終了時理論在庫数 ELSE 実績.振替出庫数 + 実績.売上出庫数 + 実績.生産出庫数 + 実績.廃棄出庫数 + 実績.指定期間終了時理論在庫数 - 実績.棚卸数 END ",xWrapType) & ") / " & afWrapFunc("実績.指定期間終了時理論在庫数",xWrapType)
				xSql = xSql & "		  ELSE NULL"
				xSql = xSql & "		  END AS 回転数"
				
			End If
		End If
		xSql = xSql & "				 ,実績.企業CD AS 企業CD "
		If vShukeiFlg = 0 And vSortFlg = 1 Then
			xSql = xSql & "				 ,WK_店舗.表示順"
		Else
			xSql = xSql & "				 ,0 AS 表示順"
		End If
        xSql = xSql & "  FROM [WTG_在庫照会_実績] AS 実績 WITH (NOLOCK, INDEX(PK_WTG_在庫照会_実績)) "
        xSql = xSql & "  LEFT JOIN [WTG_在庫照会_食材] AS 食材 WITH (NOLOCK, INDEX(PK_WTG_在庫照会_食材)) "
        xSql = xSql & "    ON 実績.[SESSIONID]  = 食材.[SESSIONID] "
        xSql = xSql & "   AND 実績.[作成日時]   = 食材.[作成日時] "
        xSql = xSql & "   AND 実績.[サーバー名] = 食材.[サーバー名] "
        xSql = xSql & "   AND 実績.[企業CD]     = 食材.[企業CD] "
        xSql = xSql & "   AND 実績.[企業食材CD] = 食材.[企業食材CD] "
		xSql = xSql & "  LEFT JOIN [M_企業食材] WITH (NOLOCK, INDEX(PK_M_企業食材)) "
		xSql = xSql & "   ON  [M_企業食材].[企業CD]     = 食材.[企業CD] "
		xSql = xSql & "   AND  [M_企業食材].[企業食材CD] = 食材.[企業食材CD] "
		If vShukeiFlg = 0 And vSortFlg = 1 Then
			xSql = xSql & "  LEFT JOIN (" & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, "", 0, 0, rParameterList)
			xSql = xSql & "            ) AS WK_店舗"
			xSql = xSql & "    ON [WK_店舗].[企業CD] = 実績.企業CD"
			xSql = xSql & "   AND [WK_店舗].[店舗CD] = 実績.店舗CD"		
        End If
        xSql = xSql & " WHERE 実績.[SESSIONID]  = ? "
        xSql = xSql & "   AND 実績.[作成日時]   = ? "
        xSql = xSql & "   AND 実績.[サーバー名] = ? "
        Call rParameterList.AddVarchar(vSessionId, 20)				'SESSIONID, varchar(20)
        Call rParameterList.AddVarchar(vCreateDate, 19)			'作成日時, varchar(19)	
        Call rParameterList.AddVarchar(vServerName, 20)			'サーバー名, varchar(20)

        If vShukeiFlg = 1 Then '集計ありの場合
            xSql = xSql & " GROUP BY 実績.企業CD, 実績.企業食材CD, 食材.企業食材名称, 食材.単位, [M_企業食材].[半製品区分]"
        Else
			If vShokuzaiCd <> "" Then
				xSql = xSql & " AND 実績.企業食材CD = ?"
				Call rParameterList.AddVarchar(vShokuzaiCd, 13)         '企業食材CD, varchar(13)
			End If
            If vTenpoCd <> "" And vBumonCd <> "" Then
                xSql = xSql & " AND 実績.店舗CD = ?"
                Call rParameterList.AddNumeric(vTenpoCd, 4, 0)         '店舗CD, numeric(4,0)
                xSql = xSql & " AND 実績.部門CD = ?"
                Call rParameterList.AddNumeric(vBumonCd, 4, 0)         '部門CD, numeric(4,0)
            End If
        End If
        If vSortFlg = 1 Then
			xSql = xSql & " ORDER BY 実績.企業CD, 実績.企業食材CD "
		End If
	Else
		'明細行区分:店舗部門明細の場合
		xSql = xSql & "		  実績.店舗CD"
		xSql = xSql & "		 ,店舗部門.店舗名称"
		xSql = xSql & "		  , 実績.部門CD"
		xSql = xSql & "		  , 店舗部門.部門名称"
		
		If vShukeiFlg = 0 Then '集計なしの場合
			xSql = xSql & "		 , 食材.単位"
			xSql = xSql & "		 , 実績.単価_出力用 AS 単価"
		Else
			xSql = xSql & "		 ,'' AS 単位"
			xSql = xSql & "		 ,0 AS 単価"
		End If
		If vMeisaiValueKbn = P_CON_KBN_MEISAI_VALUE_MONEY Or vMeisaiValueKbn = P_CON_KBN_MEISAI_VALUE_MONEY_ROUND Then
			xSql = xSql & "		 ," & afWrapFunc("実績.指定期間前理論在庫金額_出力用",xWrapType) & " AS 指定期間前理論在庫計"
			xSql = xSql & "		 ," & afWrapFunc("実績.仕入入庫金額_出力用",xWrapType) & " AS 仕入入庫計"
			xSql = xSql & "		 ," & afWrapFunc("実績.振替入庫金額_出力用",xWrapType) & " AS 振替入庫計"
			If vShukeiFlg = 0 Then
				xSql = xSql & "		 ,CASE WHEN [M_企業食材].[半製品区分] = 0 THEN NULL ELSE " & afWrapFunc("実績.生産入庫金額_出力用",xWrapType) & " END AS 生産入庫計"
			Else
				xSql = xSql & "		 ,CASE WHEN MAX([M_企業食材].[半製品区分]) = 1 THEN " & afWrapFunc("実績.生産入庫金額_出力用",xWrapType) & " ELSE NULL END AS 生産入庫計"
			End If
			xSql = xSql & "		 ," & afWrapFunc("実績.振替出庫金額_出力用",xWrapType) & " AS 振替出庫計"
			xSql = xSql & "		 ," & afWrapFunc("実績.売上出庫金額_出力用",xWrapType) & " AS 売上出庫計"
			xSql = xSql & "		 ," & afWrapFunc("実績.生産出庫金額_出力用",xWrapType) & " AS 生産出庫計"
			xSql = xSql & "		 ," & afWrapFunc("実績.廃棄出庫金額_出力用",xWrapType) & " AS 廃棄出庫計"
			xSql = xSql & "		 ," & afWrapFunc(afGetSqlTanaoroshiShukkoKingaku,xWrapType) & "AS 棚卸出庫計"
			If vShukeiFlg = 0 Then
				xSql = xSql & "		 ," & afWrapFunc("実績.棚卸金額_出力用",xWrapType) & " AS 棚卸計"
			Else
				xSql = xSql & "		 ,CASE WHEN COUNT(CASE WHEN 棚卸金額_出力用 IS NULL THEN 1 END) > 0 THEN NULL ELSE " & afWrapFunc("実績.棚卸金額_出力用",xWrapType) & " END AS 棚卸計"
			End If
			xSql = xSql & "		 ," & afWrapFunc("実績.指定期間終了時理論在庫金額_出力用",xWrapType) & " AS 指定期間終了時理論在庫計"
			xSql = xSql & "		 ,NULL AS 回転数"
		Else
			xSql = xSql & "		 ," & afWrapFunc("実績.指定期間前理論在庫数",xWrapType) & " AS 指定期間前理論在庫計"
			xSql = xSql & "		 ," & afWrapFunc("実績.仕入入庫数",xWrapType) & " AS 仕入入庫計"
			xSql = xSql & "		 ," & afWrapFunc("実績.振替入庫数",xWrapType) & " AS 振替入庫計"
			If vShukeiFlg = 0 Then
				xSql = xSql & "		 ,CASE WHEN [M_企業食材].[半製品区分] = 0 THEN NULL ELSE " & afWrapFunc("実績.生産入庫数",xWrapType) & " END AS 生産入庫計"
			Else
				xSql = xSql & "		 ,CASE WHEN MAX([M_企業食材].[半製品区分]) = 1 THEN " & afWrapFunc("実績.生産入庫数",xWrapType) & " ELSE NULL END AS 生産入庫計"
			End If
			xSql = xSql & "		 ," & afWrapFunc("実績.振替出庫数",xWrapType) & " AS 振替出庫計"
			xSql = xSql & "		 ," & afWrapFunc("実績.売上出庫数",xWrapType) & " AS 売上出庫計"
			xSql = xSql & "		 ," & afWrapFunc("実績.生産出庫数",xWrapType) & " AS 生産出庫計"
			xSql = xSql & "		 ," & afWrapFunc("実績.廃棄出庫数",xWrapType) & " AS 廃棄出庫計"
			xSql = xSql & "		 ," & afWrapFunc(afGetSqlTanaoroshiShukkoSuu,xWrapType) & " AS 棚卸出庫計"
			If vShukeiFlg = 0 Then
				xSql = xSql & "		 ," & afWrapFunc("実績.棚卸数",xWrapType) & " AS 棚卸計"
				xSql = xSql & "		 ," & afWrapFunc("実績.指定期間終了時理論在庫数",xWrapType) & " AS 指定期間終了時理論在庫計"
				xSql = xSql & "		 ,CASE WHEN " & afWrapFunc("実績.棚卸数",xWrapType) & " > 0 AND " & afWrapFunc("CASE WHEN 実績.棚卸数 IS NULL THEN 実績.指定期間前理論在庫数 + 実績.仕入入庫数 + 実績.振替入庫数 + 実績.生産入庫数 - 実績.指定期間終了時理論在庫数 ELSE 実績.振替出庫数 + 実績.売上出庫数 + 実績.生産出庫数 + 実績.廃棄出庫数 + 実績.指定期間終了時理論在庫数 - 実績.棚卸数 END ",xWrapType) & " >= 0"
				xSql = xSql & "		  THEN (" & afWrapFunc("CASE WHEN 実績.棚卸数 IS NULL THEN 実績.指定期間前理論在庫数 + 実績.仕入入庫数 + 実績.振替入庫数 + 実績.生産入庫数 - 実績.指定期間終了時理論在庫数 ELSE 実績.振替出庫数 + 実績.売上出庫数 + 実績.生産出庫数 + 実績.廃棄出庫数 + 実績.指定期間終了時理論在庫数 - 実績.棚卸数 END ",xWrapType) & ") / " & afWrapFunc("実績.棚卸数",xWrapType)
				xSql = xSql & "		       WHEN " & afWrapFunc("実績.指定期間終了時理論在庫数",xWrapType) & " > 0 AND " & afWrapFunc("CASE WHEN 実績.棚卸数 IS NULL THEN 実績.指定期間前理論在庫数 + 実績.仕入入庫数 + 実績.振替入庫数 + 実績.生産入庫数 - 実績.指定期間終了時理論在庫数 ELSE 実績.振替出庫数 + 実績.売上出庫数 + 実績.生産出庫数 + 実績.廃棄出庫数 + 実績.指定期間終了時理論在庫数 - 実績.棚卸数 END ",xWrapType) & " >= 0"
				xSql = xSql & "		  THEN (" & afWrapFunc("CASE WHEN 実績.棚卸数 IS NULL THEN 実績.指定期間前理論在庫数 + 実績.仕入入庫数 + 実績.振替入庫数 + 実績.生産入庫数 - 実績.指定期間終了時理論在庫数 ELSE 実績.振替出庫数 + 実績.売上出庫数 + 実績.生産出庫数 + 実績.廃棄出庫数 + 実績.指定期間終了時理論在庫数 - 実績.棚卸数 END ",xWrapType) & ") / " & afWrapFunc("実績.指定期間終了時理論在庫数",xWrapType)
				xSql = xSql & "		  ELSE NULL"
				xSql = xSql & "		  END AS 回転数"
			Else
				xSql = xSql & "		 ,CASE WHEN COUNT(CASE WHEN 棚卸数 IS NULL THEN 1 END) > 0 THEN NULL ELSE " & afWrapFunc("実績.棚卸数",xWrapType) & " END AS 棚卸計"
				xSql = xSql & "		 ," & afWrapFunc("実績.指定期間終了時理論在庫数",xWrapType) & " AS 指定期間終了時理論在庫計"
				xSql = xSql & "		 ,CASE WHEN (CASE WHEN COUNT(CASE WHEN 棚卸数 IS NULL THEN 1 END) > 0 THEN 0 ELSE " & afWrapFunc("実績.棚卸数",xWrapType) & " END) > 0 AND " & afWrapFunc("CASE WHEN 実績.棚卸数 IS NULL THEN 実績.指定期間前理論在庫数 + 実績.仕入入庫数 + 実績.振替入庫数 + 実績.生産入庫数 - 実績.指定期間終了時理論在庫数 ELSE 実績.振替出庫数 + 実績.売上出庫数 + 実績.生産出庫数 + 実績.廃棄出庫数 + 実績.指定期間終了時理論在庫数 - 実績.棚卸数 END ",xWrapType) & " >= 0"
				xSql = xSql & "		  THEN (" & afWrapFunc("CASE WHEN 実績.棚卸数 IS NULL THEN 実績.指定期間前理論在庫数 + 実績.仕入入庫数 + 実績.振替入庫数 + 実績.生産入庫数 - 実績.指定期間終了時理論在庫数 ELSE 実績.振替出庫数 + 実績.売上出庫数 + 実績.生産出庫数 + 実績.廃棄出庫数 + 実績.指定期間終了時理論在庫数 - 実績.棚卸数 END ",xWrapType) & ") / " & afWrapFunc("実績.棚卸数",xWrapType)
				xSql = xSql & "		       WHEN " & afWrapFunc("実績.指定期間終了時理論在庫数",xWrapType) & " > 0 AND " & afWrapFunc("CASE WHEN 実績.棚卸数 IS NULL THEN 実績.指定期間前理論在庫数 + 実績.仕入入庫数 + 実績.振替入庫数 + 実績.生産入庫数 - 実績.指定期間終了時理論在庫数 ELSE 実績.振替出庫数 + 実績.売上出庫数 + 実績.生産出庫数 + 実績.廃棄出庫数 + 実績.指定期間終了時理論在庫数 - 実績.棚卸数 END ",xWrapType) & " >= 0"
				xSql = xSql & "		  THEN (" & afWrapFunc("CASE WHEN 実績.棚卸数 IS NULL THEN 実績.指定期間前理論在庫数 + 実績.仕入入庫数 + 実績.振替入庫数 + 実績.生産入庫数 - 実績.指定期間終了時理論在庫数 ELSE 実績.振替出庫数 + 実績.売上出庫数 + 実績.生産出庫数 + 実績.廃棄出庫数 + 実績.指定期間終了時理論在庫数 - 実績.棚卸数 END ",xWrapType) & ") / " & afWrapFunc("実績.指定期間終了時理論在庫数",xWrapType)
				xSql = xSql & "		  ELSE NULL"
				xSql = xSql & "		  END AS 回転数"
				
			End If
		End If

		xSql = xSql & " 			 ,実績.企業CD AS 企業CD "
		If vShukeiFlg = 0 And vSortFlg = 1 Then
			xSql = xSql & "				 ,WK_店舗.表示順"
		Else
			xSql = xSql & "				 ,0 AS 表示順"
		End If
		xSql = xSql & "  FROM [WTG_在庫照会_実績] AS 実績 WITH (NOLOCK, INDEX(PK_WTG_在庫照会_実績)) "
		xSql = xSql & "  LEFT JOIN [WTG_在庫照会_店舗部門] AS 店舗部門 WITH (NOLOCK, INDEX(PK_WTG_在庫照会_店舗部門)) "
		xSql = xSql & "    ON 実績.[SESSIONID] = 店舗部門.[SESSIONID] "
		xSql = xSql & "   AND 実績.[作成日時] = 店舗部門.[作成日時] "
		xSql = xSql & "   AND 実績.[サーバー名] = 店舗部門.[サーバー名] "
		xSql = xSql & "   AND 実績.[企業CD] = 店舗部門.[企業CD] "
		xSql = xSql & "   AND 実績.[店舗CD] = 店舗部門.[店舗CD] "
		xSql = xSql & "   AND 実績.[部門CD] = 店舗部門.[部門CD] "	
		xSql = xSql & "  LEFT JOIN [WTG_在庫照会_食材] AS 食材 WITH (NOLOCK, INDEX(PK_WTG_在庫照会_食材)) "
		xSql = xSql & "    ON 実績.[SESSIONID] = 食材.[SESSIONID] "
		xSql = xSql & "   AND 実績.[作成日時] = 食材.[作成日時] "
		xSql = xSql & "   AND 実績.[サーバー名] = 食材.[サーバー名] "
		xSql = xSql & "   AND 実績.[企業CD] = 食材.[企業CD] "
		xSql = xSql & "   AND 実績.[企業食材CD] = 食材.[企業食材CD] "
		xSql = xSql & "  LEFT JOIN [M_企業食材] WITH (NOLOCK, INDEX(PK_M_企業食材)) "
		xSql = xSql & "   ON  [M_企業食材].[企業CD]     = 食材.[企業CD] "
		xSql = xSql & "   AND  [M_企業食材].[企業食材CD] = 食材.[企業食材CD] "
		If vShukeiFlg = 0 And vSortFlg = 1 Then
			xSql = xSql & "  LEFT JOIN (" & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, "", 0, 0, rParameterList)
			xSql = xSql & "            ) AS WK_店舗"
			xSql = xSql & "    ON [WK_店舗].[企業CD] = 実績.企業CD"
			xSql = xSql & "   AND [WK_店舗].[店舗CD] = 実績.店舗CD"		
        End If
		xSql = xSql & " WHERE 実績.[SESSIONID] = ? "
		xSql = xSql & "   AND 実績.[作成日時] = ? "
		xSql = xSql & "   AND 実績.[サーバー名] = ? "
		Call rParameterList.AddVarchar(vSessionId, 20)			'SESSIONID, varchar(20)
		Call rParameterList.AddVarchar(vCreateDate, 19)			'作成日時, varchar(19)	
		Call rParameterList.AddVarchar(vServerName, 20)			'サーバー名, varchar(20)

		If vShukeiFlg = 1 Then '集計ありの場合
			xSql = xSql & " GROUP BY 実績.企業CD, 実績.店舗CD, 店舗部門.店舗名称, 実績.部門CD, 店舗部門.部門名称"
		Else
			If vShokuzaiCd <> "" Then
				xSql = xSql & " AND 実績.企業食材CD = ?"
				Call rParameterList.AddVarchar(vShokuzaiCd, 13)         '企業食材CD, varchar(13)
			End If
            If vTenpoCd <> "" And vBumonCd <> "" Then
                xSql = xSql & " AND 実績.店舗CD = ?"
                Call rParameterList.AddNumeric(vTenpoCd, 4, 0)         '店舗CD, numeric(4,0)
                xSql = xSql & " AND 実績.部門CD = ?"
                Call rParameterList.AddNumeric(vBumonCd, 4, 0)         '部門CD, numeric(4,0)
            End If
		End If
		If vSortFlg = 1 Then
			xSql = xSql & " ORDER BY 実績.企業CD, 実績.店舗CD "
		End If
	End If
	
	
	afGetSqlNyuShukko = xSql
End Function

Function afGetSqlTanaoroshiShukkoSuu()
'************************************************************************
'*  関数名      : Function afGetSqlTanaoroshiShukkoSuu
'*  機能概要    : 棚卸出庫数の計算SQLを取得
'*  引数        : なし
'*  戻り値      : Sql
'*  備考        :
'*  更新履歴    : Rev 15.2.19 新規作成 by末永
'************************************************************************
	Dim xSql
	xSql = "CASE WHEN 実績.棚卸数 IS NULL"
	xSql = xSql & "			   THEN 実績.指定期間前理論在庫数 + 実績.仕入入庫数 + 実績.振替入庫数 + 実績.生産入庫数 - 実績.振替出庫数 - 実績.売上出庫数 - 実績.生産出庫数 - 実績.廃棄出庫数 - 実績.指定期間終了時理論在庫数"
	xSql = xSql & "			   ELSE 実績.指定期間終了時理論在庫数 - 実績.棚卸数"
	xSql = xSql & "		  END "

	afGetSqlTanaoroshiShukkoSuu = xSql 
End Function


Function afGetSqlTanaoroshiShukkoKingaku()
'************************************************************************
'*  関数名      : Function afGetSqlTanaoroshiShukkoKingaku
'*  機能概要    : 棚卸出庫金額の計算SQLを取得
'*  引数        : なし
'*  戻り値      : Sql
'*  備考        :
'*  更新履歴    : Rev 15.2.19 新規作成 by末永
'*              : Rev 23.2.1   V2A9-398 棚卸関連機能の改修（s-1172）※先行着手分 by 吉村
'************************************************************************
	Dim xSql
	xSql = "CASE WHEN 実績.棚卸金額_出力用 IS NULL"
	xSql = xSql & "			   THEN 実績.指定期間前理論在庫金額_出力用 + 実績.仕入入庫金額_出力用 + 実績.振替入庫金額_出力用 + 実績.生産入庫金額_出力用 - 実績.振替出庫金額_出力用 - 実績.売上出庫金額_出力用 - 実績.生産出庫金額_出力用 - 実績.廃棄出庫金額_出力用 - 実績.指定期間終了時理論在庫金額_出力用"
	xSql = xSql & "			   ELSE 実績.指定期間終了時理論在庫金額_出力用 - 実績.棚卸金額_出力用"
	xSql = xSql & "		  END "

	afGetSqlTanaoroshiShukkoKingaku = xSql 
End Function
%>
