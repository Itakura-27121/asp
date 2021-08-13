<!-- Shiiresaki_thf020_Select.asp -->

<%
'************************************************************************
'*  モジュール名    : Shiiresaki_thf020_Select.asp
'*  機能概要        : 仕入先セレクト共通処理
'*  備考            : 
'*  更新履歴        : Rev 13.12.26 新規作成 by 田坂
'*                  : Rev 16.9.8   No.16_028 スマホ一発発注　他 「仕入先グループCD」の追加 by 吉村
'*                  : Rev 21.8.11   No.253 接続APサーバー切替り対応_ASP発注入力 SESSIONID削除 AspitID追加 by 横尾
'************************************************************************


'************************************************************************
'*  関数名      : Function cfIsExistShiiresaki_thf020_TenpoShitei_List_Param
'*  機能概要    : 仕入先リストデータの存在チェック
'*  引数        : ByVal vDataType                   ：値の持ち方
'*              : ByVal vWorkCreateDateTime_THF100  ：ワーク作成日時(発注状況一覧)
'*              : ByVal vTenpoCD                    ：店舗CD
'*              : ByVal vKijunbi                    ：基準日
'*              : ByVal vblnLogFlg                  ：デバッグログ出力フラグ(True時のみデバッグログ出力)(IN)
'*  戻り値      : True:存在する False:存在しない
'*  備考        :
'*  更新履歴    : Rev 13.12.26 新規作成 by 田坂
'*              : Rev 16.9.8   No.16_028 スマホ一発発注　他 「仕入先グループCD」の追加 by 吉村
'************************************************************************
Function cfIsExistShiiresaki_thf020_TenpoShitei_List_Param(ByVal vDataType _
                                                          ,ByVal vWorkCreateDateTime_THF100 _
                                                          ,ByVal vTenpoCD _
                                                          ,ByVal vKijunbi _
                                                          ,ByVal vblnLogFlg)
	Dim xSql
	Dim xParameterList
	Set xParameterList = New ParameterList

    cfIsExistShiiresaki_thf020_TenpoShitei_List_Param = False

    'SQL生成
    Call afCreateSqlShiiresaki_thf020(xSql _
                                     ,xParameterList _
                                     ,vDataType _
                                     ,vWorkCreateDateTime_THF100 _
                                     ,vTenpoCD _
                                     ,0 _
                                     ,vKijunbi _
                                     ,False _
                                     ,False)    '存在チェック時は選択無しはカウントしない

	'SQL実行
	If cfIsExistData_Param(xSql, xParameterList, "cfIsExistShiiresaki_thf020_TenpoShitei_List_Param(Shiiresaki_thf020_Select.asp)", "selectbox_param", vblnLogFlg) = SQL_SUCCESS Then
		cfIsExistShiiresaki_thf020_TenpoShitei_List_Param = True
	End If
	Set xParameterList = Nothing
	
End Function

'************************************************************************
'*  関数名      : afCreateSqlShiiresaki_thf020
'*  機能概要    : SQL生成
'*  引数        : ByRef rSql                        ：SQL
'*              : ByRef rParameterList              ：パラメーターリスト
'*              : ByVal vDataType                   ：値の持ち方
'*              : ByVal vWorkCreateDateTime_THF100  ：ワーク作成日時(発注状況一覧)
'*              : ByVal vTenpoCD                    ：店舗CD
'*              : ByVal vlngShiiresakiGroup         ：仕入先グループCD
'*              : ByVal vKijunbi                    ：基準日
'*              : ByVal vIsSubQuery                 ：True：サブクエリとして使う、False：サブクエリとして使わない
'*              : ByVal vDisplayNoSelect            ：True：選択無しを表示する、False：選択無しを表示しない
'*  備考        :
'*  更新履歴    : Rev 13.12.26 新規作成 by 田坂
'*              : Rev 16.9.8   No.16_028 スマホ一発発注　他 「仕入先グループCD」の追加 by 吉村
'*              : Rev 21.8.11   No.253 SESSIONID、ｻｰﾊﾞｰ名削除 AspitID追加 by 横尾  
'************************************************************************
Sub afCreateSqlShiiresaki_thf020(ByRef rSql _
                                ,ByRef rParameterList _
                                ,ByVal vDataType _
                                ,ByVal vWorkCreateDateTime_THF100 _
                                ,ByVal vTenpoCD _
                                ,ByVal vlngShiiresakiGroup _
                                ,ByVal vKijunbi _
                                ,ByVal vIsSubQuery _
                                ,ByVal vDisplayNoSelect)

    If vDisplayNoSelect Then
        '選択無しを表示する場合
        If Len(vWorkCreateDateTime_THF100) = 0 Then
            rSql = rSql & "SELECT "
            rSql = rSql & "      0                           AS 仕入先CD "
            rSql = rSql & "    , '選択無し'                  AS 仕入先略称 "
            rSql = rSql & "    , 0                           AS 表示用仕入先CD "
            rSql = rSql & "    , 0                           AS 優先順位 "
            rSql = rSql & "    , 0                           AS 表示順  "
            rSql = rSql & "UNION "
        End If
    End If

	If vDataType = G_CON_SHIIRESAKI_THF020_SEARCH_DATA_TYPE_SHIIRESAKI Or vDataType = G_CON_SHIIRESAKI_THF020_SEARCH_DATA_TYPE_ALL Then
        '仕入先
        rSql = rSql & "SELECT DISTINCT "
        rSql = rSql & "      100000000 + M_店舗仕入先選択.仕入先CD AS 仕入先CD "
        rSql = rSql & "    , M_企業仕入先.仕入先略称 "
        rSql = rSql & "    , M_店舗仕入先選択.仕入先CD             AS 表示用仕入先CD "
        If vTenpoCD = "0" Then
        	rSql = rSql & "    , 1 AS 優先順位 "
        Else
        	rSql = rSql & "    , M_店舗仕入先選択.優先順位 "
        End If
        rSql = rSql & "    , 1                                     AS 表示順  "
        rSql = rSql & "FROM "
        rSql = rSql & "    M_店舗仕入先選択  "
        rSql = rSql & "    INNER JOIN M_企業仕入先  "
        rSql = rSql & "        ON M_企業仕入先.企業CD = M_店舗仕入先選択.企業CD  "
        rSql = rSql & "        AND M_企業仕入先.仕入先CD = M_店舗仕入先選択.仕入先CD  "
        rSql = rSql & "        AND M_企業仕入先.発注未使用区分 = 0 "

        If Len(vWorkCreateDateTime_THF100) Then
            rSql = rSql & "    INNER JOIN (  "
            rSql = rSql & "        SELECT "
            rSql = rSql & "              *  "
            rSql = rSql & "        FROM "
            rSql = rSql & "            WH_発注状況一覧2014  "
            rSql = rSql & "        WHERE "
            rSql = rSql & "            WH_発注状況一覧2014.作成日時 = ? "
            rSql = rSql & "            AND WH_発注状況一覧2014.AspitID = ? "
            rSql = rSql & "            AND WH_発注状況一覧2014.発注日 = ? "
            rSql = rSql & "            AND WH_発注状況一覧2014.選択 = 1  "
            rSql = rSql & "            AND WH_発注状況一覧2014.仕入先CD <> 999999999 "
            rSql = rSql & "    ) AS WH_指定仕入先  "
            rSql = rSql & "        ON M_店舗仕入先選択.仕入先CD = WH_指定仕入先.仕入先CD "
            Call rParameterList.AddVarchar(vWorkCreateDateTime_THF100, 19) '作成日時
            Call xParameterList.AddVarchar(SESSION("AspitID"), 60)         'AspitID
            Call rParameterList.AddVarchar(vKijunbi, 10)                   '基準日
        End If

        If vTenpoCD = "0" Then
	        rSql = rSql & "WHERE "
	        rSql = rSql & "    M_店舗仕入先選択.企業CD = ? "
	        rSql = rSql & "    AND M_店舗仕入先選択.取引終了日 >= ? "
	        rSql = rSql & "    AND EXISTS (  "
	        rSql = rSql & "        SELECT "
	        rSql = rSql & "              'X'  "
	        rSql = rSql & "        FROM "
	        rSql = rSql & "            M_配送基本2014  "
	        rSql = rSql & "        WHERE "
	        rSql = rSql & "            M_配送基本2014.企業CD = M_店舗仕入先選択.企業CD  "
	        rSql = rSql & "            AND M_配送基本2014.仕入先CD = M_店舗仕入先選択.仕入先CD "
	        rSql = rSql & "    )  "
		    Call rParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '企業CD
	        Call rParameterList.AddVarchar(vKijunbi, 10)                '基準日
        Else
	        rSql = rSql & "WHERE "
	        rSql = rSql & "    M_店舗仕入先選択.企業CD = ? "
	        rSql = rSql & "    AND M_店舗仕入先選択.店舗CD = ? "
	        rSql = rSql & "    AND M_店舗仕入先選択.取引終了日 >= ? "
	        rSql = rSql & "    AND EXISTS (  "
	        rSql = rSql & "        SELECT "
	        rSql = rSql & "              'X'  "
	        rSql = rSql & "        FROM "
	        rSql = rSql & "            M_配送基本2014  "
	        rSql = rSql & "        WHERE "
	        rSql = rSql & "            M_配送基本2014.企業CD = M_店舗仕入先選択.企業CD  "
	        rSql = rSql & "            AND M_配送基本2014.仕入先CD = M_店舗仕入先選択.仕入先CD "
	        rSql = rSql & "    )  "
		    Call rParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '企業CD
	        Call rParameterList.AddNumeric(vTenpoCD, 4, 0)	            '店舗CD
	        Call rParameterList.AddVarchar(vKijunbi, 10)                '基準日
	    End If
        If vlngShiiresakiGroup > 0 Then
            rSql = rSql & " AND EXISTS "
            rSql = rSql & "(SELECT * FROM [M_発注用仕入先ｸﾞﾙｰﾌﾟ] WITH(NOLOCK)"
            rSql = rSql & " WHERE [M_発注用仕入先ｸﾞﾙｰﾌﾟ].[企業CD] = M_店舗仕入先選択.企業CD"
            rSql = rSql & " AND [M_発注用仕入先ｸﾞﾙｰﾌﾟ].[店舗CD] = M_店舗仕入先選択.店舗CD"
            rSql = rSql & " AND [M_発注用仕入先ｸﾞﾙｰﾌﾟ].[仕入先ｸﾞﾙｰﾌﾟCD] = ?"
            rSql = rSql & " AND [M_発注用仕入先ｸﾞﾙｰﾌﾟ].[仕入先CD] = M_店舗仕入先選択.仕入先CD"
            rSql = rSql & " AND [M_発注用仕入先ｸﾞﾙｰﾌﾟ].[仕入先区分] = 1"
            rSql = rSql & ")"
            Call rParameterList.AddNumeric(vlngShiiresakiGroup, 4, 0)   '仕入先ｸﾞﾙｰﾌﾟCD
        End If
    End If

	If vDataType = G_CON_SHIIRESAKI_THF020_SEARCH_DATA_TYPE_ALL Then
        rSql = rSql & "UNION  "
    End If

    If vDataType = G_CON_SHIIRESAKI_THF020_SEARCH_DATA_TYPE_HAISOU Or vDataType = G_CON_SHIIRESAKI_THF020_SEARCH_DATA_TYPE_ALL Then
        '配送部門(配送店舗設定)
        rSql = rSql & "SELECT "
        rSql = rSql & "      200000000 + M_店舗.店舗CD   AS 仕入先CD "
        rSql = rSql & "    , '(配送)' + M_店舗.店舗名称  AS 仕入先略称 "
        rSql = rSql & "    , M_店舗.店舗CD               AS 表示用仕入先CD "
        rSql = rSql & "    , 0                           AS 優先順位 "
        rSql = rSql & "    , 2                           AS 表示順  "
        rSql = rSql & "FROM "
        rSql = rSql & "    M_店舗  "
        rSql = rSql & "    INNER JOIN (  "
        rSql = rSql & "        SELECT "
        rSql = rSql & "              M_配送店舗設定.企業CD "
        rSql = rSql & "            , M_配送店舗設定.配送部門CD "
        rSql = rSql & "        FROM "
        rSql = rSql & "            M_配送店舗設定  "
        rSql = rSql & "        WHERE "
        rSql = rSql & "            M_配送店舗設定.企業CD = ? "
        Call rParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '企業CD
        If vTenpoCD <> "0" Then
            rSql = rSql & "            AND M_配送店舗設定.店舗CD = ? "
            Call rParameterList.AddNumeric(vTenpoCD, 4, 0)          '店舗CD
        End If
        If vlngShiiresakiGroup > 0 Then
            rSql = rSql & " AND EXISTS "
            rSql = rSql & "(SELECT * FROM [M_発注用仕入先ｸﾞﾙｰﾌﾟ] WITH(NOLOCK)"
            rSql = rSql & " WHERE [M_発注用仕入先ｸﾞﾙｰﾌﾟ].[企業CD] = M_配送店舗設定.企業CD"
            rSql = rSql & " AND [M_発注用仕入先ｸﾞﾙｰﾌﾟ].[店舗CD] = M_配送店舗設定.店舗CD"
            rSql = rSql & " AND [M_発注用仕入先ｸﾞﾙｰﾌﾟ].[仕入先ｸﾞﾙｰﾌﾟCD] = ?"
            rSql = rSql & " AND [M_発注用仕入先ｸﾞﾙｰﾌﾟ].[仕入先CD] = M_配送店舗設定.配送部門CD"
            rSql = rSql & " AND [M_発注用仕入先ｸﾞﾙｰﾌﾟ].[仕入先区分] = 2"
            rSql = rSql & ")"
            Call rParameterList.AddNumeric(vlngShiiresakiGroup, 4, 0)   '仕入先ｸﾞﾙｰﾌﾟCD
        End If
        rSql = rSql & "    ) AS TMP_配送店舗設定  "
        rSql = rSql & "        ON TMP_配送店舗設定.企業CD = M_店舗.企業CD  "
        rSql = rSql & "        AND TMP_配送店舗設定.配送部門CD = M_店舗.店舗CD "


        If Len(vWorkCreateDateTime_THF100) Then
            rSql = rSql & "    INNER JOIN (  "
            rSql = rSql & "        SELECT "
            rSql = rSql & "              *  "
            rSql = rSql & "        FROM "
            rSql = rSql & "            WH_発注状況一覧2014  "
            rSql = rSql & "        WHERE "
            rSql = rSql & "            WH_発注状況一覧2014.作成日時 = ? "
            rSql = rSql & "            AND WH_発注状況一覧2014.AspitID = ? "
            rSql = rSql & "            AND WH_発注状況一覧2014.発注日 = ? "
            rSql = rSql & "            AND WH_発注状況一覧2014.選択 = 1  "
            rSql = rSql & "            AND WH_発注状況一覧2014.仕入先CD = 999999999  "
            rSql = rSql & "            AND WH_発注状況一覧2014.配送部門CD <> ? "
            rSql = rSql & "    ) AS WH_指定仕入先  "
            rSql = rSql & "        ON M_店舗.店舗CD = WH_指定仕入先.配送部門CD  "
            Call rParameterList.AddVarchar(vWorkCreateDateTime_THF100, 19)  '作成日時
            Call xParameterList.AddVarchar(SESSION("AspitID"), 60)          'AspitID
            Call rParameterList.AddVarchar(vKijunbi, 10)                    '基準日
    	    Call rParameterList.AddNumeric(vTenpoCD, 4, 0)	                '店舗CD
        End If

        If vTenpoCD = "0" Then
	        rSql = rSql & "WHERE "
	        rSql = rSql & "    M_店舗.企業CD = ? "
	        rSql = rSql & "    AND M_店舗.店舗区分 = 2  "
		    Call rParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '企業CD
        Else
	        rSql = rSql & "WHERE "
	        rSql = rSql & "    M_店舗.企業CD = ? "
	        rSql = rSql & "    AND M_店舗.店舗CD <> ? "
	        rSql = rSql & "    AND M_店舗.店舗区分 = 2  "
		    Call rParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '企業CD
		    Call rParameterList.AddNumeric(vTenpoCD, 4, 0)	            '店舗CD
		End If

        '配送部門(企業食材で配送部門設定あり)
        rSql = rSql & "UNION  "
        rSql = rSql & "SELECT "
        rSql = rSql & "      200000000 + VM_店舗.配送部門CD AS 仕入先CD "
        rSql = rSql & "    , '(配送)' + WK_配送.店舗名称    AS 仕入先略称 "
        rSql = rSql & "    , VM_店舗.配送部門CD             AS 表示用仕入先CD "
        rSql = rSql & "    , 0                              AS 優先順位 "
        rSql = rSql & "    , 2                              AS 表示順  "
        rSql = rSql & "FROM "
        rSql = rSql & "    (  "
        rSql = rSql & "        SELECT "
        rSql = rSql & "              企業CD "
        rSql = rSql & "            , 配送部門CD  "
        rSql = rSql & "        FROM "
        If vTenpoCD = "0" Then
        	rSql = rSql & "          M_企業食材 企業食材"
        Else
	        rSql = rSql & "            (  "
	        rSql = rSql & "                SELECT "
	        rSql = rSql & "                      M_企業食材.*  "
	        rSql = rSql & "                FROM "
	        rSql = rSql & "                    M_企業食材  "
	        rSql = rSql & "                    LEFT JOIN (SELECT * FROM M_使用食材選択 WHERE 区分 = 0) WK_業態食材  "
	        rSql = rSql & "                        ON M_企業食材.企業CD = WK_業態食材.企業CD  "
	        rSql = rSql & "                        AND WK_業態食材.KEYCD = (  "
	        rSql = rSql & "                            SELECT "
	        rSql = rSql & "                                  業態CD  "
	        rSql = rSql & "                            FROM "
	        rSql = rSql & "                                M_店舗  "
	        rSql = rSql & "                            WHERE "
	        rSql = rSql & "                                企業CD = ? "
	        rSql = rSql & "                                AND 店舗CD = ? "
	        Call rParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '企業CD
	        Call rParameterList.AddNumeric(vTenpoCD, 4, 0)	            '店舗CD
	        rSql = rSql & "                        )  "
	        rSql = rSql & "                        AND M_企業食材.企業食材CD = WK_業態食材.企業食材CD  "
	        rSql = rSql & "                    LEFT JOIN (SELECT * FROM M_使用食材選択 WHERE 区分 = 1) WK_店舗食材  "
	        rSql = rSql & "                        ON M_企業食材.企業CD = WK_店舗食材.企業CD  "
	        If vTenpoCD <> "0" Then
	        rSql = rSql & "                        AND WK_店舗食材.KEYCD = ? "
		    Call rParameterList.AddNumeric(vTenpoCD, 4, 0)	            '店舗CD
		    End If
	        rSql = rSql & "                        AND M_企業食材.企業食材CD = WK_業態食材.企業食材CD  "
	        rSql = rSql & "                WHERE "
	        rSql = rSql & "                    WK_業態食材.企業食材CD IS NULL  "
	        rSql = rSql & "                    AND WK_店舗食材.企業食材CD IS NULL "
	        rSql = rSql & "            ) 企業食材  "
        End If
        rSql = rSql & "        WHERE "
        rSql = rSql & "            企業CD = ? "
	    Call rParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '企業CD
        rSql = rSql & "            AND 配送部門CD <> 0  "
        If vlngShiiresakiGroup > 0 Then
            rSql = rSql & " AND EXISTS "
            rSql = rSql & "(SELECT * FROM [M_発注用仕入先ｸﾞﾙｰﾌﾟ] WITH(NOLOCK)"
            rSql = rSql & " WHERE [M_発注用仕入先ｸﾞﾙｰﾌﾟ].[企業CD] = 企業食材.企業CD"
            rSql = rSql & " AND [M_発注用仕入先ｸﾞﾙｰﾌﾟ].[店舗CD] = ?"
            rSql = rSql & " AND [M_発注用仕入先ｸﾞﾙｰﾌﾟ].[仕入先ｸﾞﾙｰﾌﾟCD] = ?"
            rSql = rSql & " AND [M_発注用仕入先ｸﾞﾙｰﾌﾟ].[仕入先CD] = 企業食材.配送部門CD"
            rSql = rSql & " AND [M_発注用仕入先ｸﾞﾙｰﾌﾟ].[仕入先区分] = 2"
            rSql = rSql & ")"
            Call rParameterList.AddNumeric(vTenpoCD, 4, 0)              '店舗CD
            Call rParameterList.AddNumeric(vlngShiiresakiGroup, 4, 0)   '仕入先ｸﾞﾙｰﾌﾟCD
        End If
        rSql = rSql & "        GROUP BY "
        rSql = rSql & "            企業CD "
        rSql = rSql & "            , 配送部門CD "
        rSql = rSql & "    ) VM_店舗  "
        rSql = rSql & "    LEFT JOIN (  "
        rSql = rSql & "        SELECT "
        rSql = rSql & "              *  "
        rSql = rSql & "        FROM "
        rSql = rSql & "            M_店舗  "
        rSql = rSql & "        WHERE "
        rSql = rSql & "            企業CD = ? "
	    Call rParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '企業CD
        rSql = rSql & "            AND 店舗区分 = 2 "
        rSql = rSql & "    ) WK_配送  "
        rSql = rSql & "        ON VM_店舗.企業CD = WK_配送.企業CD  "
        rSql = rSql & "        AND VM_店舗.配送部門CD = WK_配送.店舗CD  "

        If Len(vWorkCreateDateTime_THF100) Then
            rSql = rSql & "    INNER JOIN (  "
            rSql = rSql & "        SELECT "
            rSql = rSql & "              *  "
            rSql = rSql & "        FROM "
            rSql = rSql & "            WH_発注状況一覧2014  "
            rSql = rSql & "        WHERE "
            rSql = rSql & "            WH_発注状況一覧2014.作成日時 = ? "
            rSql = rSql & "            AND WH_発注状況一覧2014.AspitID = ? "
            rSql = rSql & "            AND WH_発注状況一覧2014.発注日 = ? "
            rSql = rSql & "            AND WH_発注状況一覧2014.選択 = 1  "
            rSql = rSql & "            AND WH_発注状況一覧2014.仕入先CD = 999999999  "
            rSql = rSql & "            AND WH_発注状況一覧2014.配送部門CD <> ? "
            rSql = rSql & "    ) AS WH_指定仕入先  "
            rSql = rSql & "        ON VM_店舗.配送部門CD = WH_指定仕入先.配送部門CD  "
            Call rParameterList.AddVarchar(vWorkCreateDateTime_THF100, 19)  '作成日時
            Call xParameterList.AddVarchar(SESSION("AspitID"), 60)          'AspitID
            Call rParameterList.AddVarchar(vKijunbi, 10)                    '基準日
    	    Call rParameterList.AddNumeric(vTenpoCD, 4, 0)	                '店舗CD
        End If
        
        If vTenpoCD = "0" Then
	        rSql = rSql & "WHERE "
	        rSql = rSql & "    VM_店舗.企業CD = ? "
		    Call rParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '企業CD
	        rSql = rSql & "    AND ISNULL(WK_配送.企業CD, 0) <> 0  "
        Else
	        rSql = rSql & "WHERE "
	        rSql = rSql & "    VM_店舗.企業CD = ? "
	        rSql = rSql & "    AND VM_店舗.配送部門CD <> ? "
		    Call rParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '企業CD
		    Call rParameterList.AddNumeric(vTenpoCD, 4, 0)	            '店舗CD
	        rSql = rSql & "    AND ISNULL(WK_配送.企業CD, 0) <> 0  "
	    End If
    End If

    If vIsSubQuery = False Then
        rSql = rSql & "ORDER BY "
        rSql = rSql & "    表示順 "
        rSql = rSql & "    , 優先順位 "
        rSql = rSql & "    , 仕入先CD "
    End If
End Sub
%>
