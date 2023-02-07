<!-- kensaku_loss_rate_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : kensaku_loss_rate_vbs.asp
'*  機能概要    : 「ロス率」検索画面のVBScript
'*  備考        : 
'*  更新履歴    : Rev 15.2.19 新規作成 by末永
'*              : Rev 16.12.26 ロス率マイナス表示対応 by 鈴木
'*              : Rev 23.2.1   V2A9-398 棚卸関連機能の改修（s-1172）※先行着手分 by 吉村
'************************************************************************


Sub asInitialize_LossRate()
'************************************************************************
'*  関数名      : Function asInitialize_LossRate()
'*  機能概要    : 「ロス率」検索画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 15.2.19 新規作成 by末永
'************************************************************************
    

End Sub


Function afGetSqlLossRate(ByVal vMeisaiGyoKbn, ByVal vMeisaiValueKbn, ByVal vShukeiFlg, ByVal vTenpoCd, ByVal vBumonCd, ByVal vShokuzaiCd _
							, ByVal vHyojijun, ByVal vSortMode, ByVal vSortFlg, ByVal vSessionId, ByVal vCreateDate, ByVal vServerName, ByRef rParameterList)
'************************************************************************
'*  関数名      : Function afGetSqlLossRate
'*  機能概要    : ロス率データ表示用のSQLを取得
'*  引数        : ByVal vMeisaiGyoKbn	: 明細行区分 0:食材明細 1:店舗部門明細
'*				: ByVal vMeisaiValueKbn	: 明細値区分 0:金額 1:数量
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
	Dim xWrapType_NotRound
	If vShukeiFlg = 1 Then 
		'集計ありの場合
		xWrapType_NotRound = 1
		If vMeisaiValueKbn = P_CON_KBN_MEISAI_VALUE_MONEY Or vMeisaiValueKbn = P_CON_KBN_MEISAI_VALUE_AMOUNT Then
			xWrapType = 1
		ElseIf vMeisaiValueKbn = P_CON_KBN_MEISAI_VALUE_MONEY_ROUND Then
			xWrapType = 2
		Else
			xWrapType = 3
		End If
	Else
		xWrapType_NotRound = 0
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
		xSql = xSql & "		  , 0 AS 部門CD"
		xSql = xSql & "		  , 0 AS 部門名称"
		If vMeisaiValueKbn = P_CON_KBN_MEISAI_VALUE_MONEY Or vMeisaiValueKbn = P_CON_KBN_MEISAI_VALUE_MONEY_ROUND Then
			If vShukeiFlg = 0 Then '集計なしの場合
				xSql = xSql & "  ,実績.単価_出力用 AS 単価"
			Else
				xSql = xSql & "  ,0 AS 単価"
			End If
		Else
			xSql = xSql & "      ,食材.単位"
		End If
		xSql = xSql & "		 ,食材.ロス管理対象区分"
		If vMeisaiValueKbn = P_CON_KBN_MEISAI_VALUE_MONEY Or vMeisaiValueKbn = P_CON_KBN_MEISAI_VALUE_MONEY_ROUND Then
			xSql = xSql & "		 ," & afWrapFunc("CASE WHEN 店舗部門.[店舗区分] = 2 THEN 実績.振替出庫金額_出力用 ELSE 実績.売上出庫金額_出力用 END",xWrapType) & " AS 売上出庫計"
			xSql = xSql & "		 ," & afWrapFunc("実績.生産出庫金額_出力用",xWrapType) & " AS 生産出庫計"
			xSql = xSql & "		 ," & afWrapFunc("実績.廃棄出庫金額_出力用",xWrapType) & " AS 廃棄出庫計"
			xSql = xSql & "		 ," & afWrapFunc(afGetSqlTanaoroshiShukkoKingaku,xWrapType) & "AS 棚卸出庫計"
			xSql = xSql & "		 ," & afWrapFunc("CASE WHEN 店舗部門.[店舗区分] = 2 THEN 実績.振替出庫金額_出力用 ELSE 実績.売上出庫金額_出力用 END + 実績.生産出庫金額_出力用 + 実績.廃棄出庫金額_出力用 + " & afGetSqlTanaoroshiShukkoKingaku,xWrapType) & " AS 出庫計"
			xSql = xSql & "		 ," & afWrapFunc("WK_ロス計.ロス金額",xWrapType) & " AS ロス計"
		Else
			xSql = xSql & "		 ," & afWrapFunc("CASE WHEN 店舗部門.[店舗区分] = 2 THEN 実績.振替出庫数 ELSE 実績.売上出庫数 END",xWrapType) & " AS 売上出庫計"
			xSql = xSql & "		 ," & afWrapFunc("実績.生産出庫数",xWrapType) & " AS 生産出庫計"
			xSql = xSql & "		 ," & afWrapFunc("実績.廃棄出庫数",xWrapType) & " AS 廃棄出庫計"
			xSql = xSql & "		 ," & afWrapFunc(afGetSqlTanaoroshiShukkoSuu,xWrapType) & " AS 棚卸出庫計"
			xSql = xSql & "		 ," & afWrapFunc("CASE WHEN 店舗部門.[店舗区分] = 2 THEN 実績.振替出庫数 ELSE 実績.売上出庫数 END + 実績.生産出庫数 + 実績.廃棄出庫数 + " & afGetSqlTanaoroshiShukkoSuu,xWrapType) & " AS 出庫計"
			xSql = xSql & "		 ," & afWrapFunc("WK_ロス計.ロス数",xWrapType) & " AS ロス計"
		End If
        xSql = xSql & "		 ," & afGetSqlLossRateFormula(vMeisaiValueKbn, xWrapType, xWrapType_NotRound, True) & "AS ロス率"	
		xSql = xSql & "		 , 実績.企業CD AS 企業CD"
		xSql = xSql & "  FROM [WTG_在庫照会_実績] AS 実績"
		xSql = xSql & "  LEFT JOIN [WTG_在庫照会_食材] AS 食材"
		xSql = xSql & "    ON 実績.[SESSIONID] = 食材.[SESSIONID]"
		xSql = xSql & "   AND 実績.[作成日時] = 食材.[作成日時]"
		xSql = xSql & "   AND 実績.[サーバー名] = 食材.[サーバー名]"
		xSql = xSql & "   AND 実績.[企業CD] = 食材.[企業CD]"
		xSql = xSql & "   AND 実績.[企業食材CD] = 食材.[企業食材CD]"
		xSql = xSql & "  LEFT JOIN [WTG_在庫照会_店舗部門] AS 店舗部門"
		xSql = xSql & "    ON 店舗部門.[SESSIONID] = 実績.[SESSIONID]"
		xSql = xSql & "   AND 店舗部門.[作成日時] = 実績.[作成日時]"
		xSql = xSql & "   AND 店舗部門.[サーバー名] = 実績.[サーバー名]"
		xSql = xSql & "   AND 店舗部門.[企業CD] = 実績.[企業CD]"
		xSql = xSql & "   AND 店舗部門.[店舗CD] = 実績.[店舗CD]"
		xSql = xSql & "   AND 店舗部門.[部門CD] = 実績.[部門CD]"

		xSql = xSql & " LEFT JOIN ( "
		xSql = xSql & "		SELECT "
		xSql = xSql & "			 Sub実績.[SESSIONID] "
		xSql = xSql & "			,Sub実績.[作成日時] "
		xSql = xSql & "			,Sub実績.[サーバー名] "
		xSql = xSql & "			,Sub実績.[企業CD] "
		xSql = xSql & "			,Sub実績.[店舗CD] "
		xSql = xSql & "			,Sub実績.[部門CD] "
		xSql = xSql & "			,Sub実績.[企業食材CD] "
		xSql = xSql & "			,CASE Sub食材.[ロス管理対象区分] "
		xSql = xSql & "			WHEN 1 "
		xSql = xSql & "			THEN Sub実績.廃棄出庫金額_出力用 + " & afGetSqlTanaoroshiShukkoKingaku
		xSql = xSql & "			WHEN 2 "
		xSql = xSql & "			THEN Sub実績.廃棄出庫金額_出力用 "
		xSql = xSql & "			END AS ロス金額"
		xSql = xSql & "			,CASE Sub食材.[ロス管理対象区分] "
		xSql = xSql & "			WHEN 1 "
		xSql = xSql & "			THEN Sub実績.廃棄出庫数 + " & afGetSqlTanaoroshiShukkoSuu
		xSql = xSql & "			WHEN 2 "
		xSql = xSql & "			THEN Sub実績.廃棄出庫数 "
		xSql = xSql & "			END AS ロス数"	
		xSql = xSql & "		FROM [WTG_在庫照会_実績] AS Sub実績 "
		xSql = xSql & "		LEFT JOIN [WTG_在庫照会_食材] AS Sub食材 "
		xSql = xSql & "			 ON Sub実績.[SESSIONID] = Sub食材.[SESSIONID] "
		xSql = xSql & " 		AND Sub実績.[作成日時] = Sub食材.[作成日時] "
		xSql = xSql & " 		AND Sub実績.[サーバー名] = Sub食材.[サーバー名] "
		xSql = xSql & " 		AND Sub実績.[企業CD] = Sub食材.[企業CD] "
		xSql = xSql & " 		AND Sub実績.[企業食材CD] = Sub食材.[企業食材CD] "
		xSql = xSql & "		LEFT JOIN [WTG_在庫照会_店舗部門] AS Sub店舗部門 "
		xSql = xSql & "			 ON Sub実績.[SESSIONID] = Sub店舗部門.[SESSIONID] "
		xSql = xSql & " 		AND Sub実績.[作成日時] = Sub店舗部門.[作成日時] "
		xSql = xSql & " 		AND Sub実績.[サーバー名] = Sub店舗部門.[サーバー名] "
		xSql = xSql & " 		AND Sub実績.[企業CD] = Sub店舗部門.[企業CD] "
		xSql = xSql & " 		AND Sub実績.[店舗CD] = Sub店舗部門.[店舗CD] "
		xSql = xSql & " 		AND Sub実績.[部門CD] = Sub店舗部門.[部門CD] "
		xSql = xSql & "		WHERE Sub実績.[SESSIONID] = ? "
		xSql = xSql & "		  AND Sub実績.[作成日時] = ? "
		xSql = xSql & "		  AND Sub実績.[サーバー名] = ? "
		Call rParameterList.AddVarchar(vSessionId, 20)			'SESSIONID, varchar(20)
		Call rParameterList.AddVarchar(vCreateDate, 19)			'作成日時, varchar(19)	
		Call rParameterList.AddVarchar(vServerName, 20)			'サーバー名, varchar(20)
		xSql = xSql & " ) AS WK_ロス計 "
		xSql = xSql & "  ON WK_ロス計.[SESSIONID] = 実績.[SESSIONID] "
		xSql = xSql & " AND WK_ロス計.[作成日時] = 実績.[作成日時] "
		xSql = xSql & " AND WK_ロス計.[サーバー名] = 実績.[サーバー名] "
		xSql = xSql & " AND WK_ロス計.[企業CD] = 実績.[企業CD] "
		xSql = xSql & " AND WK_ロス計.[店舗CD] = 実績.[店舗CD]"
		xSql = xSql & " AND WK_ロス計.[部門CD] = 実績.[部門CD] "
		xSql = xSql & " AND WK_ロス計.[企業食材CD] = 実績.[企業食材CD] "	

		xSql = xSql & " WHERE 実績.[SESSIONID] = ? "
		xSql = xSql & "   AND 実績.[作成日時] = ? "
		xSql = xSql & "   AND 実績.[サーバー名] = ? "
		Call rParameterList.AddVarchar(vSessionId, 20)			'SESSIONID, varchar(20)
		Call rParameterList.AddVarchar(vCreateDate, 19)			'作成日時, varchar(19)	
		Call rParameterList.AddVarchar(vServerName, 20)			'サーバー名, varchar(20)
		
		
		If vShukeiFlg = 1 Then '集計ありの場合
			xSql = xSql & " GROUP BY 実績.企業CD, 実績.企業食材CD, 食材.企業食材名称, 食材.ロス管理対象区分"
			If vMeisaiValueKbn = P_CON_KBN_MEISAI_VALUE_AMOUNT Or vMeisaiValueKbn = P_CON_KBN_MEISAI_VALUE_AMOUNT_ROUND Then
			    xSql = xSql & "		 ,食材.単位"
			End If
		Else
			If vTenpoCd <> "" And vBumonCd <> "" Then
				xSql = xSql & " AND 実績.店舗CD = ?"
				Call rParameterList.AddNumeric(vTenpoCd, 4, 0)         '店舗CD, numeric(4,0)
				xSql = xSql & " AND 実績.部門CD = ?"
				Call rParameterList.AddNumeric(vBumonCd, 4, 0)         '部門CD, numeric(4,0)			
			End If
		End If
		'ロス率絞込
		If Not IsNull(cfIIf(apstrSourceId <> "Link",aplngLossRate, null)) Then
			If vShukeiFlg = 1 Then
				xSql = xSql & " HAVING"
			Else
				xSql = xSql & " AND"
			End If
			If apintLossRateKbn = P_CON_KBN_LOSS_RATE_KBN_RATE Then
				xSql = xSql & "	" & afGetSqlLossRateFormula(vMeisaiValueKbn, xWrapType, xWrapType_NotRound, True)
			Else
				xSql = xSql & " " & afWrapFunc("WK_ロス計.ロス金額",xWrapType)
			End If

			Select Case apintLossRateBorderKbn
			Case P_CON_KBN_LOSS_RATE_IJOU
				xSql = xSql & " >= ?"
			Case P_CON_KBN_LOSS_RATE_IKA
				xSql = xSql & " <= ?"
			Case P_CON_KBN_LOSS_RATE_YORIUE
				xSql = xSql & " > ?"
			Case P_CON_KBN_LOSS_RATE_MIMAN
				xSql = xSql & " < ?"
			End Select
			Call rParameterList.AddNumeric(aplngLossRate, 9,0)			'ロス率, numeric(9,0)
		End If
		If vSortFlg = 1 Then
			If vMeisaiValueKbn = P_CON_KBN_MEISAI_VALUE_MONEY Or vMeisaiValueKbn = P_CON_KBN_MEISAI_VALUE_MONEY_ROUND Then
				Select Case vHyojijun
				Case P_CON_KBN_SORT_SHOKUZAICD
					xSql = xSql & " ORDER BY 実績.企業CD"
				Case P_CON_KBN_SORT_LOSS_COUNT
					xSql = xSql & " ORDER BY 実績.企業CD "
					xSql = xSql & "			," & afWrapFunc("WK_ロス計.ロス金額",xWrapType)
				Case P_CON_KBN_SORT_LOSS_RATE
					xSql = xSql & " ORDER BY 実績.企業CD "
					xSql = xSql & "			," & afGetSqlLossRateFormula(vMeisaiValueKbn, xWrapType, xWrapType_NotRound, True)
				Case P_CON_KBN_SORT_SHUKKO_COUNT
					xSql = xSql & " ORDER BY 実績.企業CD "
					xSql = xSql & "			," & afWrapFunc("CASE WHEN 店舗部門.[店舗区分] = 2 THEN 実績.振替出庫金額_出力用 ELSE 実績.売上出庫金額_出力用 END + 実績.生産出庫金額_出力用 + 実績.廃棄出庫金額_出力用 + " & afGetSqlTanaoroshiShukkoKingaku,xWrapType)
				Case P_CON_KBN_SORT_HAIKI_SHUKKO
					xSql = xSql & " ORDER BY 実績.企業CD "
					xSql = xSql & "			," & afWrapFunc("実績.廃棄出庫金額_出力用",xWrapType)
				Case P_CON_KBN_SORT_TANAOROSHI_SHUKKO
					xSql = xSql & " ORDER BY 実績.企業CD "
					xSql = xSql & "		 ," & afWrapFunc(afGetSqlTanaoroshiShukkoKingaku,xWrapType)
				End Select		
			Else
				Select Case vHyojijun
				Case P_CON_KBN_SORT_SHOKUZAICD
					xSql = xSql & " ORDER BY 実績.企業CD"
				Case P_CON_KBN_SORT_LOSS_COUNT
					xSql = xSql & " ORDER BY 実績.企業CD "
					xSql = xSql & "			," & afWrapFunc("WK_ロス計.ロス数",xWrapType)
				Case P_CON_KBN_SORT_LOSS_RATE
					xSql = xSql & " ORDER BY 実績.企業CD "
					xSql = xSql & "			," & afGetSqlLossRateFormula(vMeisaiValueKbn, xWrapType, xWrapType_NotRound, True)
				Case P_CON_KBN_SORT_SHUKKO_COUNT
					xSql = xSql & " ORDER BY 実績.企業CD "
					xSql = xSql & "			," & afWrapFunc("CASE WHEN 店舗部門.[店舗区分] = 2 THEN 実績.振替出庫数 ELSE 実績.売上出庫数 END + 実績.生産出庫数 + 実績.廃棄出庫数 + " & afGetSqlTanaoroshiShukkoSuu,xWrapType)
				Case P_CON_KBN_SORT_HAIKI_SHUKKO
					xSql = xSql & " ORDER BY 実績.企業CD "
					xSql = xSql & "			," & afWrapFunc("実績.廃棄出庫数",xWrapType)
				Case P_CON_KBN_SORT_TANAOROSHI_SHUKKO
					xSql = xSql & " ORDER BY 実績.企業CD "
					xSql = xSql & "			," & afWrapFunc(afGetSqlTanaoroshiShukkoSuu,xWrapType)
				End Select
			End If
			If vHyojijun = P_CON_KBN_SORT_SHOKUZAICD And vSortMode = 1 Then
				xSql = xSql & " , 実績.企業食材CD"
				xSql = xSql & " DESC "
			ElseIf vHyojijun <> P_CON_KBN_SORT_SHOKUZAICD And vSortMode = 1 Then
				xSql = xSql & " DESC "
			End If
		End If
	Else
		'明細行区分:店舗部門明細の場合
		xSql = xSql & "		  実績.店舗CD"
		xSql = xSql & "		 ,店舗部門.店舗名称"
		xSql = xSql & "		 ,実績.部門CD"
		xSql = xSql & "		 ,店舗部門.部門名称"
		If vMeisaiValueKbn = P_CON_KBN_MEISAI_VALUE_MONEY Or vMeisaiValueKbn = P_CON_KBN_MEISAI_VALUE_MONEY_ROUND Then
			If vShukeiFlg = 0 Then '集計なしの場合
				xSql = xSql & "  ,実績.単価_出力用 AS 単価"
			Else
				xSql = xSql & "  , 0 AS 単価"
			End If
		Else
		    If vShukeiFlg = 0 Then '集計なしの場合
				xSql = xSql & "  ,食材.単位"
			Else
				xSql = xSql & "  ,'' AS 単位"
			End If
		End If
		xSql = xSql & "		 ,0 AS ロス管理対象区分"
		If vMeisaiValueKbn = P_CON_KBN_MEISAI_VALUE_MONEY Or vMeisaiValueKbn = P_CON_KBN_MEISAI_VALUE_MONEY_ROUND Then
			xSql = xSql & "		 ," & afWrapFunc("CASE WHEN 店舗部門.[店舗区分] = 2 THEN 実績.振替出庫金額_出力用 ELSE 実績.売上出庫金額_出力用 END",xWrapType) & " AS 売上出庫計"
			xSql = xSql & "		 ,NULL AS 生産出庫計"
			xSql = xSql & "		 ," & afWrapFunc("実績.廃棄出庫金額_出力用",xWrapType) & " AS 廃棄出庫計"
			xSql = xSql & "		 ," & afWrapFunc(afGetSqlTanaoroshiShukkoKingaku,xWrapType) & "AS 棚卸出庫計"
			xSql = xSql & "		 ," & afWrapFunc("CASE WHEN 店舗部門.[店舗区分] = 2 THEN 実績.振替出庫金額_出力用 ELSE 実績.売上出庫金額_出力用 END + 実績.廃棄出庫金額_出力用 + " & afGetSqlTanaoroshiShukkoKingaku,xWrapType) & " AS 出庫計"
			xSql = xSql & "		 ," & afWrapFunc("WK_ロス計.ロス金額",xWrapType) & " AS ロス計"
		Else
			xSql = xSql & "		 ," & afWrapFunc("CASE WHEN 店舗部門.[店舗区分] = 2 THEN 実績.振替出庫数 ELSE 実績.売上出庫数 END",xWrapType) & " AS 売上出庫計"
			xSql = xSql & "		 ,NULL AS 生産出庫計"
			xSql = xSql & "		 ," & afWrapFunc("実績.廃棄出庫数",xWrapType) & " AS 廃棄出庫計"
			xSql = xSql & "		 ," & afWrapFunc(afGetSqlTanaoroshiShukkoSuu,xWrapType) & " AS 棚卸出庫計"
			xSql = xSql & "		 ," & afWrapFunc("CASE WHEN 店舗部門.[店舗区分] = 2 THEN 実績.振替出庫数 ELSE 実績.売上出庫数 END + 実績.廃棄出庫数 + " & afGetSqlTanaoroshiShukkoSuu,xWrapType) & " AS 出庫計"
			xSql = xSql & "		 ," & afWrapFunc("WK_ロス計.ロス数",xWrapType) & " AS ロス計"
		End If
        xSql = xSql & "		 ," & afGetSqlLossRateFormula(vMeisaiValueKbn, xWrapType, xWrapType_NotRound, False) & " AS ロス率"
		xSql = xSql & "      , 実績.企業CD AS 企業CD " 
		xSql = xSql & "  FROM [WTG_在庫照会_実績] AS 実績 "
		xSql = xSql & "  LEFT JOIN [WTG_在庫照会_食材] AS 食材 "
		xSql = xSql & "    ON 実績.[SESSIONID] = 食材.[SESSIONID] "
		xSql = xSql & "   AND 実績.[作成日時] = 食材.[作成日時] "
		xSql = xSql & "   AND 実績.[サーバー名] = 食材.[サーバー名] "
		xSql = xSql & "   AND 実績.[企業CD] = 食材.[企業CD] "
		xSql = xSql & "   AND 実績.[企業食材CD] = 食材.[企業食材CD] "
		xSql = xSql & "  LEFT JOIN [WTG_在庫照会_店舗部門] AS 店舗部門 "
		xSql = xSql & "    ON 店舗部門.[SESSIONID] = 実績.[SESSIONID] "
		xSql = xSql & "   AND 店舗部門.[作成日時] = 実績.[作成日時] "
		xSql = xSql & "   AND 店舗部門.[サーバー名] = 実績.[サーバー名] "
		xSql = xSql & "   AND 店舗部門.[企業CD] = 実績.[企業CD] "
		xSql = xSql & "   AND 店舗部門.[店舗CD] = 実績.[店舗CD] "
		xSql = xSql & "   AND 店舗部門.[部門CD] = 実績.[部門CD] "

		xSql = xSql & " LEFT JOIN ( "
		xSql = xSql & "		SELECT "
		xSql = xSql & "			 Sub実績.[SESSIONID] "
		xSql = xSql & "			,Sub実績.[作成日時] "
		xSql = xSql & "			,Sub実績.[サーバー名] "
		xSql = xSql & "			,Sub実績.[企業CD] "
		xSql = xSql & "			,Sub実績.[店舗CD] "
		xSql = xSql & "			,Sub実績.[部門CD] "
		xSql = xSql & "			,Sub実績.[企業食材CD] "
		xSql = xSql & "			,CASE Sub食材.[ロス管理対象区分] "
		xSql = xSql & "			WHEN 1 "
		xSql = xSql & "			THEN Sub実績.廃棄出庫金額_出力用 + " & afGetSqlTanaoroshiShukkoKingaku
		xSql = xSql & "			WHEN 2 "
		xSql = xSql & "			THEN Sub実績.廃棄出庫金額_出力用 "
		xSql = xSql & "			END AS ロス金額"
		xSql = xSql & "			,CASE Sub食材.[ロス管理対象区分] "
		xSql = xSql & "			WHEN 1 "
		xSql = xSql & "			THEN Sub実績.廃棄出庫数 + " & afGetSqlTanaoroshiShukkoSuu
		xSql = xSql & "			WHEN 2 "
		xSql = xSql & "			THEN Sub実績.廃棄出庫数 "
		xSql = xSql & "			END AS ロス数"	
		xSql = xSql & "		FROM [WTG_在庫照会_実績] AS Sub実績 "
		xSql = xSql & "		LEFT JOIN [WTG_在庫照会_食材] AS Sub食材 "
		xSql = xSql & "			 ON Sub実績.[SESSIONID] = Sub食材.[SESSIONID] "
		xSql = xSql & " 		AND Sub実績.[作成日時] = Sub食材.[作成日時] "
		xSql = xSql & " 		AND Sub実績.[サーバー名] = Sub食材.[サーバー名] "
		xSql = xSql & " 		AND Sub実績.[企業CD] = Sub食材.[企業CD] "
		xSql = xSql & " 		AND Sub実績.[企業食材CD] = Sub食材.[企業食材CD] "
		xSql = xSql & "		LEFT JOIN [WTG_在庫照会_店舗部門] AS Sub店舗部門 "
		xSql = xSql & "			 ON Sub実績.[SESSIONID] = Sub店舗部門.[SESSIONID] "
		xSql = xSql & " 		AND Sub実績.[作成日時] = Sub店舗部門.[作成日時] "
		xSql = xSql & " 		AND Sub実績.[サーバー名] = Sub店舗部門.[サーバー名] "
		xSql = xSql & " 		AND Sub実績.[企業CD] = Sub店舗部門.[企業CD] "
		xSql = xSql & " 		AND Sub実績.[店舗CD] = Sub店舗部門.[店舗CD] "
		xSql = xSql & " 		AND Sub実績.[部門CD] = Sub店舗部門.[部門CD] "
		xSql = xSql & "		WHERE Sub実績.[SESSIONID] = ? "
		xSql = xSql & "		  AND Sub実績.[作成日時] = ? "
		xSql = xSql & "		  AND Sub実績.[サーバー名] = ? "
		Call rParameterList.AddVarchar(vSessionId, 20)			'SESSIONID, varchar(20)
		Call rParameterList.AddVarchar(vCreateDate, 19)			'作成日時, varchar(19)	
		Call rParameterList.AddVarchar(vServerName, 20)			'サーバー名, varchar(20)
		xSql = xSql & " ) AS WK_ロス計 "
		xSql = xSql & "  ON WK_ロス計.[SESSIONID] = 実績.[SESSIONID] "
		xSql = xSql & " AND WK_ロス計.[作成日時] = 実績.[作成日時] "
		xSql = xSql & " AND WK_ロス計.[サーバー名] = 実績.[サーバー名] "
		xSql = xSql & " AND WK_ロス計.[企業CD] = 実績.[企業CD] "
		xSql = xSql & " AND WK_ロス計.[店舗CD] = 実績.[店舗CD]"
		xSql = xSql & " AND WK_ロス計.[部門CD] = 実績.[部門CD] "
		xSql = xSql & " AND WK_ロス計.[企業食材CD] = 実績.[企業食材CD] "	

		xSql = xSql & " WHERE 実績.[SESSIONID] = ? "
		xSql = xSql & "   AND 実績.[作成日時] = ? "
		xSql = xSql & "   AND 実績.[サーバー名] = ? "
		Call rParameterList.AddVarchar(vSessionId, 20)			'SESSIONID, varchar(20)
		Call rParameterList.AddVarchar(vCreateDate, 19)			'作成日時, varchar(19)	
		Call rParameterList.AddVarchar(vServerName, 20)			'サーバー名, varchar(20)
		If vShukeiFlg = 1 Then
			xSql = xSql & " GROUP BY 実績.企業CD, 実績.店舗CD, 店舗部門.店舗名称, 実績.部門CD, 店舗部門.部門名称"
		Else
			If vShokuzaiCd <> "" Then
				xSql = xSql & " AND 実績.企業食材CD = ?"
				Call rParameterList.AddVarchar(vShokuzaiCd, 13)         '企業食材CD, varchar(13)
			End If
		End If
		'ロス率絞込
		If Not IsNull(cfIIf(apstrSourceId <> "Link",aplngLossRate, null)) Then
			If vShukeiFlg = 1 Then
				xSql = xSql & " HAVING"
			Else
				xSql = xSql & " AND"
			End If
			If apintLossRateKbn = P_CON_KBN_LOSS_RATE_KBN_RATE Then
				xSql = xSql & "	" & afGetSqlLossRateFormula(vMeisaiValueKbn, xWrapType, xWrapType_NotRound, False)
			Else
				xSql = xSql & " " & afWrapFunc("WK_ロス計.ロス金額",xWrapType)
			End If
			Select Case apintLossRateBorderKbn
			Case P_CON_KBN_LOSS_RATE_IJOU
				xSql = xSql & " >= ?"
			Case P_CON_KBN_LOSS_RATE_IKA
				xSql = xSql & " <= ?"
			Case P_CON_KBN_LOSS_RATE_YORIUE
				xSql = xSql & " > ?"
			Case P_CON_KBN_LOSS_RATE_MIMAN
				xSql = xSql & " < ?"
			End Select
			Call rParameterList.AddNumeric(aplngLossRate, 9,0)			'ロス率, numeric(9,0)
		End If
		If vSortFlg = 1 Then
			If vMeisaiValueKbn = P_CON_KBN_MEISAI_VALUE_MONEY Or vMeisaiValueKbn = P_CON_KBN_MEISAI_VALUE_MONEY_ROUND Then
				Select Case vHyojijun
				Case P_CON_KBN_SORT_SHOKUZAICD
					xSql = xSql & " ORDER BY 実績.企業CD, 実績.店舗CD "
				Case P_CON_KBN_SORT_LOSS_COUNT
					xSql = xSql & " ORDER BY 実績.企業CD "
					xSql = xSql & "			," & afWrapFunc("WK_ロス計.ロス金額",xWrapType)
				Case P_CON_KBN_SORT_LOSS_RATE
					xSql = xSql & " ORDER BY 実績.企業CD "
					xSql = xSql & "			," & afGetSqlLossRateFormula(vMeisaiValueKbn, xWrapType, xWrapType_NotRound, False)
				Case P_CON_KBN_SORT_SHUKKO_COUNT
					xSql = xSql & " ORDER BY 実績.企業CD "
					xSql = xSql & "		 ," & afWrapFunc("CASE WHEN 店舗部門.[店舗区分] = 2 THEN 実績.振替出庫金額_出力用 ELSE 実績.売上出庫金額_出力用 END + 実績.生産出庫金額_出力用 + 実績.廃棄出庫金額_出力用 + " & afGetSqlTanaoroshiShukkoSuu,xWrapType)	
				Case P_CON_KBN_SORT_HAIKI_SHUKKO
					xSql = xSql & " ORDER BY 実績.企業CD "
					xSql = xSql & "		 ," & afWrapFunc("実績.廃棄出庫金額_出力用",xWrapType)
				Case P_CON_KBN_SORT_TANAOROSHI_SHUKKO
					xSql = xSql & " ORDER BY 実績.企業CD "
					xSql = xSql & "		 ," & afWrapFunc(afGetSqlTanaoroshiShukkoKingaku,xWrapType)
				End Select	
			Else
				Select Case vHyojijun
				Case P_CON_KBN_SORT_SHOKUZAICD
					xSql = xSql & " ORDER BY 実績.企業CD, 実績.店舗CD "
				Case P_CON_KBN_SORT_LOSS_COUNT
					xSql = xSql & " ORDER BY 実績.企業CD "
					xSql = xSql & "			," & afWrapFunc("WK_ロス計.ロス数",xWrapType)
				Case P_CON_KBN_SORT_LOSS_RATE
					xSql = xSql & " ORDER BY 実績.企業CD "
					xSql = xSql & "			," & afGetSqlLossRateFormula(vMeisaiValueKbn, xWrapType, xWrapType_NotRound, False)
				Case P_CON_KBN_SORT_SHUKKO_COUNT
					xSql = xSql & " ORDER BY 実績.企業CD "
					xSql = xSql & "		 ," & afWrapFunc("CASE WHEN 店舗部門.[店舗区分] = 2 THEN 実績.振替出庫数 ELSE 実績.売上出庫数 END + 実績.生産出庫数 + 実績.廃棄出庫数 + " & afGetSqlTanaoroshiShukkoSuu,xWrapType)	
				Case P_CON_KBN_SORT_HAIKI_SHUKKO
					xSql = xSql & " ORDER BY 実績.企業CD "
					xSql = xSql & "		 ," & afWrapFunc("実績.廃棄出庫数",xWrapType)
				Case P_CON_KBN_SORT_TANAOROSHI_SHUKKO
					xSql = xSql & " ORDER BY 実績.企業CD "
					xSql = xSql & "		 ," & afWrapFunc(afGetSqlTanaoroshiShukkoSuu,xWrapType)
				End Select			
			End If
			If vSortMode = 1 Then
				xSql = xSql & " DESC "
			End If		
		End If
	End If
	
	afGetSqlLossRate = xSql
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
	xSql = "CASE WHEN 棚卸数 IS NULL"
	xSql = xSql & "			   THEN 指定期間前理論在庫数 + 仕入入庫数 + 振替入庫数 + 生産入庫数 - 振替出庫数 - 売上出庫数 - 生産出庫数 - 廃棄出庫数 - 指定期間終了時理論在庫数"
	xSql = xSql & "			   ELSE 指定期間終了時理論在庫数 - 棚卸数"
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
	xSql = "CASE WHEN 棚卸金額_出力用 IS NULL"
	xSql = xSql & "			   THEN 指定期間前理論在庫金額_出力用 + 仕入入庫金額_出力用 + 振替入庫金額_出力用 + 生産入庫金額_出力用 - 振替出庫金額_出力用 - 売上出庫金額_出力用 - 生産出庫金額_出力用 - 廃棄出庫金額_出力用 - 指定期間終了時理論在庫金額_出力用"
	xSql = xSql & "			   ELSE 指定期間終了時理論在庫金額_出力用 - 棚卸金額_出力用"
	xSql = xSql & "		  END "

	afGetSqlTanaoroshiShukkoKingaku = xSql 
End Function


Function afGetSqlLossRateFormula(ByVal vMeisaiValueKbn, ByVal vWrapType, ByVal vWrapType_NotRound, ByVal vIncludeSeisanFlag)
'************************************************************************
'*  関数名      : Function afGetSqlLossRateFormula
'*  機能概要    : ロス率の計算SQLを取得
'*  引数        : ByVal vMeisaiValueKbn     : 明細値区分 0:金額 1:数量
'*              : ByVal vWrapType           : 
'*              : ByVal vWrapType_NotRound  : 
'*              : ByVal vIncludeSeisanFlag  : 生産出庫を出庫計に含むかどうか
'*  戻り値      : Sql
'*  備考        :
'*  更新履歴    : Rev 16.12.26 新規作成 by 鈴木
'*              : Rev 23.2.1   V2A9-398 棚卸関連機能の改修（s-1172）※先行着手分 by 吉村
'************************************************************************
	Dim xSql
    xSql = ""
    xSql = xSql & " CASE WHEN " & afWrapFunc("CASE WHEN 店舗部門.[店舗区分] = 2 THEN 実績.振替出庫{1} ELSE 実績.売上出庫{1} END {0} + 実績.廃棄出庫{1} + {2}", vWrapType_NotRound) & " <= 0"
	If apintMinusLossRateFlg = 0 Then
        xSql = xSql & "           OR ISNULL(" & afWrapFunc("WK_ロス計.{3}", vWrapType_NotRound) & ",0) < 0"
    End If    
    xSql = xSql & "	     THEN NULL"
    xSql = xSql & "		 ELSE " & afWrapFunc("WK_ロス計.{3}", vWrapType) & " / NULLIF(" & afWrapFunc("CASE WHEN 店舗部門.[店舗区分] = 2 THEN 実績.振替出庫{1} ELSE 実績.売上出庫{1} END {0} + 実績.廃棄出庫{1} + {2}", vWrapType) & ",0) * 100"
    xSql = xSql & "  END "
	
    If vIncludeSeisanFlag Then
        xSql = Replace(xSql, "{0}", " + 実績.生産出庫{1} ")
    Else
        xSql = Replace(xSql, "{0}", "")
    End If
    If vMeisaiValueKbn = P_CON_KBN_MEISAI_VALUE_MONEY Or vMeisaiValueKbn = P_CON_KBN_MEISAI_VALUE_MONEY_ROUND Then
        xSql = Replace(xSql, "{1}", "金額_出力用")
        xSql = Replace(xSql, "{2}", afGetSqlTanaoroshiShukkoKingaku)
        xSql = Replace(xSql, "{3}", "ロス金額")
    Else
        xSql = Replace(xSql, "{1}", "数")
        xSql = Replace(xSql, "{2}", afGetSqlTanaoroshiShukkoSuu)
        xSql = Replace(xSql, "{3}", "ロス数")
    End If

	afGetSqlLossRateFormula = xSql 
End Function

%>
