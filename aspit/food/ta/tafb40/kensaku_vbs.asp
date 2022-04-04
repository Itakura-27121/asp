<!-- kensaku_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : kensaku_vbs.asp
'*  機能概要    : 検索画面のVBScript
'*  備考        : 
'*  更新履歴    : Rev 15.1.19 新規作成 by 江崎
'*              : Rev 22.4.4  No.355 【保守対応】営業コメント照会で表示店舗がおかしい不具合(help-7651) by 松尾
'************************************************************************

Sub asInitialize_Kensaku()
'************************************************************************
'*  関数名      : Function asInitialize_Kensaku()
'*  機能概要    : 検索画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 15.1.19 新規作成 by 江崎
'************************************************************************
    
    '--------------------------------------------------
    '変数初期化処理
    '--------------------------------------------------
    apstrMoveFrom = Request("hidMoveFrom")

    apintSearchContent          = P_CON_SEARCH_CONTENT_ITIRAN
    apintSearchCondition        = P_CON_SEARCH_CONDITION_URIAGE
    apintTaishoKikan            = P_CON_TAISHO_KIKAN_RANGE
    If apstrMoveFrom = "" Then
        apdateTaishoKikanFrom       = cfFormatDateYMD(Now)
        apdateTaishoKikanTo         = cfFormatDateYMD(Now)
        apintTenpoIndex             = 0
    Else
        apdateTaishoKikanFrom       = Request("hidTaishoKikanFrom")
        apdateTaishoKikanTo         = Request("hidTaishoKikanTo")
        apstrSelUriageDate          = Request("hidUriageDate")
        apintSelTenpoCd             = Request("hidTenpoIdx")
        apintKensakuTenpo           = Request("hidSelTenpoCd")
        apintKensakuTenpo           = replace(apintKensakuTenpo,",","a")  
        apintKensakuChiku           = Request("hidSelChikuCd")
        apintKensakuChiku           = replace(apintKensakuChiku,",","a")  
        apintKensakuGyotai          = Request("hidSelGyotaiCd")
        apintKensakuGyotai          = replace(apintKensakuGyotai,",","a")    
    End If
    apintOutPutKbn              = P_CON_OUTPUT_KUBUN_TENPO
    apintTenpoIndex             = 0
    apintChikuCd                = 0
    apintChikuSelect            = P_CON_OUTPUT_CHIKU_SELECT_MEISAI
    apintGyotaiCd               = 0
    apintGyotaiSelect           = P_CON_OUTPUT_GYOTAI_SELECT_MEISAI
    apintCommentState           = P_CON_COMMENT_ALL
    apblnIsShowContent          = False
    apblnSelectDispFlg          = True
    apintCommentInput           = P_CON_COMMENT_EXIST
    apintPopupMode              = Request("popup")
    
    '--------------------------------------------------
    'セレクトボックス・検索レイヤー用
    '--------------------------------------------------
    '決算日＆月度ﾌﾗｸﾞを取得
    If Not(afGetKessanDayGatsudoFlg(apintKessanDay, apintGatsudoFlg)) Then
        Exit Sub
    End If
    
    '月度開始日を取得
    Call csGetGetudo(cfSetDatetime, apintKessanDay, apintGatsudoFlg, apstrGatsudo)
    Call csGetGetudoDate(apstrGatsudo, apintKessanDay, apintGatsudoFlg, apstrKitenDay, apstrEndDay)
    
    '表示店舗一覧のマスタテーブルをチェック
    If Not cfCheckSelectBoxMaster_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apblnConst_DebugMode) Then
        apintErrorCode = 102
        Exit Sub
    End If
    
    '地区リストの存在チェック
    If Not cfIsExistChiku_tafb30_List_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
        apintErrorCode = 102
        Exit Sub
    End If
    '業態リストの存在チェック
    If Not cfIsExistGyotai_tafb30_List_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
        apintErrorCode = 103
        Exit Sub
    End If
    '店舗リストの存在チェック
    Select Case cfIsExistTenpo_tafb30_List_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) 
        Case SQL_NG
            apintErrorCode = 104
            Exit Sub
        Case SQL_DATA_NONE
            If apblnIsTenpo Then
                apblnSelectDispFlg = False
	        Else
	            apintErrorCode = 104
                Exit Sub
            End If
    End Select

	'■店舗の妥当性ﾁｪｯｸ(閉店店舗ﾛｸﾞｲﾝ)
	If apblnIsTenpo then
		Select Case cfJudgeHeitenTenpo_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, "0", cfGetLogonTenpoIndex(apintFcMode, aplngLogonKigyoCd, apintLogonTenpoCd, apstrLogonUserId, false), apblnConst_DebugMode)
			Case SQL_NG			'--- ｴﾗｰ
				apintErrorCode = 99
				Exit Sub
			Case SQL_DATA_NONE	'--- 閉店店舗
				apintErrorCode = 106
				Exit Sub
			Case SQL_SUCCESS	'--- 閉店店舗でない
		End Select	
	End If

    'ログイン店舗の表示順を取得
    If Not afGetTenpoOrder() Then
        apintErrorCode = 104
    End If

    '初期選択店舗を設定(初期表示時)
    If (apstrMoveFrom = "") Then
        apintKensakuTenpo = apintDefaultTenpoIndex
    End If
    If apstrWkComType <> CON_TENPO And apintPopupMode = "1" And (apstrMoveFrom <> "tafb40" And apstrMoveFrom <> "tafb43") Then
        If Not(afGetAutomaticSearchSetting()) Then
            Exit Sub
        End If
    End If

End Sub


Function afGetKessanDayGatsudoFlg(ByRef rintKessanDay, ByRef rintGatsudoFlg)
'************************************************************************
'*  関数名      : Function afGetKessanDayGatsudoFlg
'*  機能概要    : 決算日と月度ﾌﾗｸﾞを取得
'*  引数        : ByRef rintKessanDay  : 決算日(OUT)
'*              : ByRef rintGatsudoFlg : 月度ﾌﾗｸﾞ(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.19 新規作成 by 江崎
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTempCnt
    Dim xTempTbl()
    
    afGetKessanDayGatsudoFlg = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [M_企業].[決算日]"
    xSql = xSql & ",[M_企業].[月度ﾌﾗｸﾞ]"
    xSql = xSql & " FROM [M_企業] WITH(NOLOCK)"
    xSql = xSql & " WHERE [M_企業].[企業CD] = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)         '企業CD:Numeric(8, 0)
    
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetKessanDayGatsudoFlg(kensaku_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        '企業マスタより決算月･決算日が取得できませんでした。
        apintErrorCode = 105
    Case SQL_DATA_NONE
        '企業マスタが登録されていません。
        apintErrorCode = 101
        Call csOutputSqlLogError_Param("afGetKessanDayGatsudoFlg(kensaku_vbs.asp):SQL_DATA_NONE", xSql, xParameterList)
    Case Else
        'SQL_SUCCESS
        rintKessanDay     = CInt(xTempTbl(0,0))
        rintGatsudoFlg    = CInt(xTempTbl(1,0))
        afGetKessanDayGatsudoFlg = True
    End Select
    Set xParameterList = Nothing
    
End Function

Function afGetTenpoOrder()
'************************************************************************
'*  関数名      : Function afGetTenpoOrder
'*  機能概要    : 初期選択店舗・業態・地区を取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.19 新規作成 by 江崎
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTempCnt
    Dim xTemp()
    Dim xIdx
    Dim xarrDefaultSelect()
    
    afGetTenpoOrder = False
    
    Set xParameterList = New ParameterList
    
    'SQL文
    xSql = ""
	xSql = xSql & "SELECT"
    xSql = xSql & " [WK_店舗].[表示順]"
    xSql = xSql & ",[M_店舗].[地区CD]"
    xSql = xSql & ",[M_店舗].[業態CD]"
    xSql = xSql & ",[WK_店舗].[企業CD]"
	xSql = xSql & " FROM [M_店舗] WITH (NOLOCK) "
	xSql = xSql & " INNER JOIN "
	xSql = xSql & " ("
	xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, "", "0", "0", xParameterList)
	xSql = xSql & " ) AS [WK_店舗]"
	xSql = xSql & "   ON [WK_店舗].[企業CD] = [M_店舗].[企業CD]"
	xSql = xSql & "  AND [WK_店舗].[店舗CD] = [M_店舗].[店舗CD]"

	xSql = xSql & " INNER JOIN "
	xSql = xSql & " ("
    xSql = xSql & "   SELECT"
    xSql = xSql & "     [M_ﾌﾟﾛｸﾞﾗﾑ権限].[参照店舗区分]"
    xSql = xSql & "    ,[M_ﾕｰｻﾞ].[企業CD] [自企業CD]"
    xSql = xSql & "    ,[M_ﾕｰｻﾞ].[店舗CD] [自店舗CD]"
    xSql = xSql & "    ,[M_閲覧可能店舗].[権限対象企業CD] [他店舗企業CD]"
    xSql = xSql & "    ,[M_閲覧可能店舗].[権限対象店舗CD] [他店舗店舗CD]"
    xSql = xSql & "    ,[M_店舗].[企業CD] [全店舗企業CD]"
    xSql = xSql & "    ,[M_店舗].[店舗CD] [全店舗店舗CD]"
    xSql = xSql & "    ,[M_ﾌﾟﾛｸﾞﾗﾑ権限].[権限対象企業CD]"
    xSql = xSql & "    ,[M_ﾌﾟﾛｸﾞﾗﾑ権限].[権限対象店舗CD] "
    xSql = xSql & "  FROM [M_ﾌﾟﾛｸﾞﾗﾑ権限] WITH (NOLOCK) "
    xSql = xSql & "  LEFT JOIN [M_閲覧可能店舗] WITH (NOLOCK) "
    xSql = xSql & "         ON [M_ﾌﾟﾛｸﾞﾗﾑ権限].[企業CD] = [M_閲覧可能店舗].[企業CD] "
    xSql = xSql & "        AND [M_ﾌﾟﾛｸﾞﾗﾑ権限].[ﾕｰｻﾞID] = [M_閲覧可能店舗].[ﾕｰｻﾞID] "
    xSql = xSql & " INNER JOIN [M_ﾕｰｻﾞ] "
    xSql = xSql & "         ON [M_ﾕｰｻﾞ].[企業CD] = [M_ﾌﾟﾛｸﾞﾗﾑ権限].[企業CD] "
    xSql = xSql & "        AND [M_ﾕｰｻﾞ].[ﾕｰｻﾞID] = [M_ﾌﾟﾛｸﾞﾗﾑ権限].[ﾕｰｻﾞID] "
    xSql = xSql & " INNER JOIN [M_店舗] "
    xSql = xSql & "         ON [M_店舗].[企業CD] = [M_ﾌﾟﾛｸﾞﾗﾑ権限].[企業CD] "
    xSql = xSql & "      WHERE [M_ﾌﾟﾛｸﾞﾗﾑ権限].[ﾌﾟﾛｸﾞﾗﾑID] = 'tafb30' "
    xSql = xSql & "        AND [M_ﾌﾟﾛｸﾞﾗﾑ権限].[企業CD] = ? "
    xSql = xSql & "        AND [M_ﾌﾟﾛｸﾞﾗﾑ権限].[ﾕｰｻﾞID] = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	'ﾛｸﾞｲﾝ企業CD…Numeric(8, 0)
    Call xParameterList.AddVarchar(apstrLogonUserId, 8)		'ﾛｸﾞｲﾝﾕｰｻﾞID…Varchar(8)
    xSql = xSql & " UNION ALL "
    xSql = xSql & "   SELECT [M_ﾌﾟﾛｸﾞﾗﾑ権限].[参照店舗区分]"
    xSql = xSql & "     ,[M_ﾕｰｻﾞ].[企業CD] [自企業CD]"
    xSql = xSql & "     , [M_ﾕｰｻﾞ].[店舗CD] [自店舗CD]"
    xSql = xSql & "     , [M_閲覧可能店舗].[権限対象企業CD] [他店舗企業CD]"
    xSql = xSql & "     , [M_閲覧可能店舗].[権限対象店舗CD] [他店舗店舗CD]"
    xSql = xSql & "     , [M_店舗].[企業CD] [全店舗企業CD]"
    xSql = xSql & "     , [M_店舗].[店舗CD] [全店舗店舗CD]"
    xSql = xSql & "     , [M_ﾌﾟﾛｸﾞﾗﾑ権限].[権限対象企業CD]"
    xSql = xSql & "     , [M_ﾌﾟﾛｸﾞﾗﾑ権限].[権限対象店舗CD] "
    xSql = xSql & "   FROM [M_ﾌﾟﾛｸﾞﾗﾑ権限] WITH (NOLOCK) "
    xSql = xSql & "  INNER JOIN [M_権限ｸﾞﾙｰﾌﾟ関連付け] "
    xSql = xSql & "          ON [M_ﾌﾟﾛｸﾞﾗﾑ権限].[権限対象企業CD] = [M_権限ｸﾞﾙｰﾌﾟ関連付け].[企業CD] "
    xSql = xSql & "         AND [M_ﾌﾟﾛｸﾞﾗﾑ権限].[権限ｸﾞﾙｰﾌﾟCD] = [M_権限ｸﾞﾙｰﾌﾟ関連付け].[権限ｸﾞﾙｰﾌﾟCD_ﾌﾟﾛｸﾞﾗﾑ制御] "
    xSql = xSql & "   LEFT JOIN [M_閲覧可能店舗] WITH (NOLOCK) "
    xSql = xSql & "          ON [M_権限ｸﾞﾙｰﾌﾟ関連付け].[企業CD] = [M_閲覧可能店舗].[企業CD] "
    xSql = xSql & "         AND [M_権限ｸﾞﾙｰﾌﾟ関連付け].[権限ｸﾞﾙｰﾌﾟCD_ﾌﾟﾛｸﾞﾗﾑ制御] = [M_閲覧可能店舗].[権限ｸﾞﾙｰﾌﾟCD] "
    xSql = xSql & "  INNER JOIN [M_ﾕｰｻﾞ] "
    xSql = xSql & "          ON [M_ﾕｰｻﾞ].[企業CD] = [M_権限ｸﾞﾙｰﾌﾟ関連付け].[企業CD] "
    xSql = xSql & "         AND [M_ﾕｰｻﾞ].[ﾕｰｻﾞID] = [M_権限ｸﾞﾙｰﾌﾟ関連付け].[設定ﾕｰｻﾞID] "
    xSql = xSql & "  INNER JOIN [M_店舗] "
    xSql = xSql & "          ON [M_店舗].[企業CD] = [M_権限ｸﾞﾙｰﾌﾟ関連付け].[企業CD] "
    xSql = xSql & "       WHERE [M_ﾌﾟﾛｸﾞﾗﾑ権限].[ﾌﾟﾛｸﾞﾗﾑID] = 'tafb30' "
    xSql = xSql & "         AND [M_権限ｸﾞﾙｰﾌﾟ関連付け].[企業CD] = ? "
    xSql = xSql & "         AND [M_権限ｸﾞﾙｰﾌﾟ関連付け].[設定ﾕｰｻﾞID] = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	'ﾛｸﾞｲﾝ企業CD…Numeric(8, 0)
    Call xParameterList.AddVarchar(apstrLogonUserId, 8)		'ﾛｸﾞｲﾝﾕｰｻﾞID…Varchar(8)
    xSql = xSql & "         AND NOT EXISTS( "
    xSql = xSql & "             SELECT"
    xSql = xSql & "               [M_ﾌﾟﾛｸﾞﾗﾑ権限].[参照店舗区分]"
    xSql = xSql & "               , [M_ﾕｰｻﾞ].[企業CD]"
    xSql = xSql & "               , [M_閲覧可能店舗].[権限対象企業CD]"
    xSql = xSql & "               , [M_店舗].[企業CD]"
    xSql = xSql & "               , [M_ﾌﾟﾛｸﾞﾗﾑ権限].[権限対象企業CD] "
    xSql = xSql & "             FROM [M_ﾌﾟﾛｸﾞﾗﾑ権限] WITH (NOLOCK) "
    xSql = xSql & "               LEFT JOIN [M_閲覧可能店舗] WITH (NOLOCK) "
    xSql = xSql & "                 ON [M_ﾌﾟﾛｸﾞﾗﾑ権限].[企業CD] = [M_閲覧可能店舗].[企業CD] "
    xSql = xSql & "                 AND [M_ﾌﾟﾛｸﾞﾗﾑ権限].[ﾕｰｻﾞID] = [M_閲覧可能店舗].[ﾕｰｻﾞID] "
    xSql = xSql & "               INNER JOIN [M_ﾕｰｻﾞ] "
    xSql = xSql & "                 ON [M_ﾕｰｻﾞ].[企業CD] = [M_ﾌﾟﾛｸﾞﾗﾑ権限].[企業CD] "
    xSql = xSql & "                 AND [M_ﾕｰｻﾞ].[ﾕｰｻﾞID] = [M_ﾌﾟﾛｸﾞﾗﾑ権限].[ﾕｰｻﾞID] "
    xSql = xSql & "               INNER JOIN [M_店舗] "
    xSql = xSql & "                 ON [M_店舗].[企業CD] = [M_ﾌﾟﾛｸﾞﾗﾑ権限].[企業CD] "
    xSql = xSql & "             WHERE [M_ﾌﾟﾛｸﾞﾗﾑ権限].[ﾌﾟﾛｸﾞﾗﾑID] = 'tafb30' "
    xSql = xSql & "               AND [M_ﾌﾟﾛｸﾞﾗﾑ権限].[企業CD] = ? "
    xSql = xSql & "               AND [M_ﾌﾟﾛｸﾞﾗﾑ権限].[ﾕｰｻﾞID] = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	'ﾛｸﾞｲﾝ企業CD…Numeric(8, 0)
    Call xParameterList.AddVarchar(apstrLogonUserId, 8)		'ﾛｸﾞｲﾝﾕｰｻﾞID…Varchar(8)
    xSql = xSql & "           )"
    xSql = xSql & "       ) [WK権限] "
    xSql = xSql & "   ON [WK_店舗].[企業CD] = CASE WHEN [参照店舗区分] = 0 THEN [自企業CD] "
    xSql = xSql & "      WHEN [参照店舗区分] = 1 THEN [他店舗企業CD] "
    xSql = xSql & "      WHEN [参照店舗区分] = 2 THEN [全店舗企業CD] "
    xSql = xSql & "      WHEN [参照店舗区分] = 9 THEN [権限対象企業CD] "
    xSql = xSql & "      END "
    xSql = xSql & "  AND [WK_店舗].[店舗CD] = CASE WHEN [参照店舗区分] = 0 THEN [自店舗CD] "
    xSql = xSql & "      WHEN [参照店舗区分] = 1 THEN [他店舗店舗CD] "
    xSql = xSql & "      WHEN [参照店舗区分] = 2 THEN [全店舗店舗CD] "
    xSql = xSql & "      WHEN [参照店舗区分] = 9 THEN [権限対象店舗CD] "
    xSql = xSql & "      END"

	xSql = xSql & " ORDER BY"
    xSql = xSql & " [WK_店舗].[表示順]"
	
    
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xarrDefaultSelect, "afGetTenpoOrder(kensaku_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        apintErrorCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    Case SQL_DATA_NONE
        apintDefaultTenpoIndex = 0
        apintDefaultChikuCd = 0
        apintDefaultGyotaiCd = 0
        
        '店舗起動の場合は自店舗をセット
        If apblnIsTenpo Then
            xParameterList.Clear()
            xSql = ""
	        xSql = xSql & "SELECT"
            xSql = xSql & " [WK_店舗].[表示順]"
            xSql = xSql & ",[M_店舗].[地区CD]"
            xSql = xSql & ",[M_店舗].[業態CD]"
            xSql = xSql & ",[WK_店舗].[企業CD]"
	        xSql = xSql & " FROM [M_店舗] WITH (NOLOCK) "
	        xSql = xSql & " INNER JOIN "
	        xSql = xSql & " ("
	        xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, "", "0", "0", xParameterList)
	        xSql = xSql & " ) AS [WK_店舗]"
	        xSql = xSql & "   ON [WK_店舗].[企業CD] = [M_店舗].[企業CD]"
	        xSql = xSql & "  AND [WK_店舗].[店舗CD] = [M_店舗].[店舗CD]"
	        xSql = xSql & " WHERE [M_店舗].[企業CD] =?"
	        xSql = xSql & "   AND [M_店舗].[店舗CD] =?"
            Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	'ﾛｸﾞｲﾝ企業CD…Numeric(8, 0)
            Call xParameterList.AddNumeric(apintLogonTenpoCd, 4, 0)	'ﾛｸﾞｲﾝ店舗CD…Numeric(4, 0)

            Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTemp, "afGetTenpoOrder11(kensaku_vbs.asp)", apstrLogName, apblnConst_DebugMode)
            Case SQL_SUCCESS
                apintDefaultTenpoIndex  = CInt(xTemp(0, 0))
			    apintDefaultChikuCd     = apintDefaultChikuCd & Right("00000000" & xTemp(3, 0), 8) & Right("0000" & xTemp(1, 0), 4)
			    apintDefaultGyotaiCd    = apintDefaultGyotaiCd & Right("00000000" & xTemp(3, 0), 8) & Right("0000" & xTemp(2, 0), 4)
            Case ELSE
                apintErrorCode = G_CON_RESULT_CODE_NG
                Set xParameterList = Nothing
                Exit Function
            End Select
        End If
    Case Else
        'SQL_SUCCESS
        For xIdx = 0 To Ubound(xarrDefaultSelect, 2)
            If xIdx <> 0 Then
                apintDefaultTenpoIndex = apintDefaultTenpoIndex & "a"
                apintDefaultChikuCd = apintDefaultChikuCd & "a"
                apintDefaultGyotaiCd = apintDefaultGyotaiCd & "a"
            End If
            apintDefaultTenpoIndex  = apintDefaultTenpoIndex & CInt(xarrDefaultSelect(0,xIdx))
			apintDefaultChikuCd     = apintDefaultChikuCd & Right("00000000" & xarrDefaultSelect(3,xIdx), 8) & Right("0000" & xarrDefaultSelect(1,xIdx), 4)
			apintDefaultGyotaiCd    = apintDefaultGyotaiCd & Right("00000000" & xarrDefaultSelect(3,xIdx), 8) & Right("0000" & xarrDefaultSelect(2,xIdx), 4)
        Next
    End Select

    Set xParameterList = Nothing

    afGetTenpoOrder = True
    
End Function

Function afGetAutomaticSearchSetting()
'************************************************************************
'*  関数名      : Function afGetAutomaticSearchSetting
'*  機能概要    : 自動検索設定情報を取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 19.3.29  No.18_057 BeBloom要望対応(s-900)  by 松尾み
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTempCnt
    Dim xTempTbl()
    
    afGetAutomaticSearchSetting = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [M_営業日報_自動検索設定].[検索内容]"
    xSql = xSql & ",[M_営業日報_自動検索設定].[減算日]"
    xSql = xSql & ",[M_営業日報_自動検索設定].[状況一覧_コメント状態]"
    xSql = xSql & ",[M_営業日報_自動検索設定].[実績項目集計_出力区分]"
    xSql = xSql & ",[M_営業日報_自動検索設定].[実績項目集計_表示区分]"
    xSql = xSql & ",[M_営業日報_自動検索設定].[実績項目集計_表示内容]"
    xSql = xSql & ",[M_営業日報_自動検索設定].[コメント一覧_コメント入力]"
    xSql = xSql & " FROM [M_営業日報_自動検索設定] WITH(NOLOCK)"
    xSql = xSql & " WHERE [M_営業日報_自動検索設定].[設定ﾕｰｻﾞID] = ?"
    xSql = xSql & " AND [M_営業日報_自動検索設定].[企業CD] = ?"
    Call xParameterList.AddVarchar(apstrLogonUserId, 8)             'ﾛｸﾞｲﾝﾕｰｻﾞID…Varchar(8)
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)         '企業CD:Numeric(8, 0)
    
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetAutomaticSearchSetting(kensaku_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        apintErrorCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    Case SQL_DATA_NONE
        apdateTaishoKikanFrom       = cfFormatDateYMD(Now)
        apdateTaishoKikanTo         = cfFormatDateYMD(Now)
        apintSearchContent          = P_CON_SEARCH_CONTENT_COMMENT_ITIRAN
        apintTaishoKikan            = P_CON_TAISHO_KIKAN_VALUE
        apintCommentInput           = P_CON_COMMENT_INPUT_ALL
        apintDefaultTenpoIndex      = 0
        apintDefaultChikuCd         = 0
        apintDefaultGyotaiCd        = 0
    Case Else
        'SQL_SUCCESS
         apintSearchContent         = CInt(xTempTbl(0, 0))
         apintTaishoKikan           = P_CON_TAISHO_KIKAN_VALUE
        Select Case apintSearchContent
        Case P_CON_SEARCH_CONTENT_ITIRAN
            apintCommentState       = CInt(xTempTbl(2, 0))
            apintSearchCondition    = P_CON_SEARCH_CONDITION_URIAGE
        Case P_CON_SEARCH_CONTENT_JISSEKI
            apintOutPutKbn          = CInt(xTempTbl(3, 0))
            '出力区分が地区別または業態別の場合
            If apintOutPutKbn = P_CON_OUTPUT_KUBUN_CHIKU Then
                apintChikuSelect    = CInt(xTempTbl(4, 0))
            ElseIf apintOutPutKbn = P_CON_OUTPUT_KUBUN_GYOTAI Then
                apintGyotaiSelect   = CInt(xTempTbl(4, 0))
            End If
            apblnIsShowContent      = CInt(xTempTbl(5, 0))
        Case P_CON_SEARCH_CONTENT_COMMENT_ITIRAN
            apintCommentInput       = CInt(xTempTbl(6, 0))
        End Select
        apdateTaishoKikanFrom       = DateAdd("d", -CInt(xTempTbl(1, 0)), cfFormatDateYMD(Now))
        apdateTaishoKikanTo         = DateAdd("d", -CInt(xTempTbl(1, 0)), cfFormatDateYMD(Now))
    End Select
    Set xParameterList = Nothing

    afGetAutomaticSearchSetting = True
    
End Function
%>
