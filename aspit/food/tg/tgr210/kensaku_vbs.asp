<!-- kensaku_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : kensaku_vbs.asp
'*  機能概要    : 検索画面のVBScript
'*  備考        : 
'*  更新履歴    : Rev 15.2.4 新規作成 by 藤本
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************

Sub asInitialize_Kensaku()
'************************************************************************
'*  関数名      : Function asInitialize_Kensaku()
'*  機能概要    : 検索画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 15.2.4 新規作成 by 藤本
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
    
    '--------------------------------------------------
    '変数初期化処理
    '--------------------------------------------------
    apintDisplayCount                = P_CON_MAX_COUNT_DEFAULT
    apintBumonListExistFlg           = 1
    apstrdateTanaoroshiDate             = cfFormatDateYMD(Now)
    apintHyojijun                    = P_CON_HYOJIJUN_SHOKUZAI_CODE
    apintShuturyokuTanni             = P_CON_SHUTURYOKU_TANNI_TENPO_SHOKUZAI
    apintJittanaHyojiKubun           = P_CON_JITTANA_HYOJI_KUBUN_NO
    apintJittanaMinyuryokuHyojiKubun = P_CON_JITTANA_MINYURYOKU_HYOJI_KUBUN_YES
    
    Call csCollectOperationLog("初期表示")
    '--------------------------------------------------
    'セレクトボックス・検索レイヤー用
    '--------------------------------------------------
    '決算日＆月度ﾌﾗｸﾞを取得
    If Not(afGetKessanDayGatsudoFlg(aplngLogonKigyoCd ,apintKessanDay, apintGatsudoFlg)) Then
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
    
    '企業リストの存在チェック
    If Not cfIsExistKigyoList_Param_2(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, G_CON_KIGYO_DATA_FILTER_REQUIRE_ZAIKO_MIGRATION , apblnConst_DebugMode) Then
        apintErrorCode = 101
        Exit sub
    End If
    '店舗リストの存在チェック
    If Not cfIsExistTenpoList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
        apintErrorCode = 102
        Exit Sub
    End If
    '大分類リストの存在チェック
    If Not cfIsExistShokuzaiDaiBunruiList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
        apintErrorCode = 103
        Exit Sub
    End If
	'M_在庫ｺﾝﾄﾛｰﾙのデータ取得
	If Not afGetZaikoControlM() Then
		Exit Sub
	End If
	
    '部門リストの存在チェック
    If Not cfIsExistBumonList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrZaikoShimeYMDfrom, apblnConst_DebugMode) Then
        apintBumonListExistFlg = 0
    End If
	
	'棚卸実施日のデータ取得
	If Not afGetTanaoroshiJisshibiList() Then
		Exit Sub
	End If
	
End Sub


Function afGetKessanDayGatsudoFlg(ByVal vlngKigyoCd , ByRef rintKessanDay, ByRef rintGatsudoFlg)
'************************************************************************
'*  関数名      : Function afGetKessanDayGatsudoFlg
'*  機能概要    : 決算日と月度ﾌﾗｸﾞを取得
'*  引数        : ByVal vlngKigyoCd    : 企業CD(IN)
'*              : ByRef rintKessanDay  : 決算日(OUT)
'*              : ByRef rintGatsudoFlg : 月度ﾌﾗｸﾞ(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.2.4 新規作成 by 藤本
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTempCnt
    Dim xTempTbl()
    Dim xResultCode    
    afGetKessanDayGatsudoFlg = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [M_企業].[決算日]"
    xSql = xSql & ",[M_企業].[月度ﾌﾗｸﾞ]"
    xSql = xSql & " FROM [M_企業] WITH(NOLOCK)"
    xSql = xSql & " WHERE [M_企業].[企業CD] = ?"
    Call xParameterList.AddNumeric(vlngKigyoCd, 8, 0)         '企業CD:Numeric(8, 0)
    

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetKessanDayGatsudoFlg(kensaku_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        rintKessanDay     = CLng(xTempTbl(0,0))
        rintGatsudoFlg    = CLng(xTempTbl(1,0))
        afGetKessanDayGatsudoFlg = True
    Case SQL_DATA_NONE
        Call csOutputSqlLogError_Param("afGetKessanDayGatsudoFlg(kensaku_vbs.asp):SQL_DATA_NONE", xSql, xParameterList)
        apintErrorCode = G_CON_RESULT_CODE_NG
    Case Else
        apintErrorCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
    End Select

    Set xParameterList = Nothing
    
End Function



Function afGetZaikoControlM()
'************************************************************************
'*  関数名      : Function afGetZaikoControlM
'*  機能概要    : 在庫基本マスタデータ(M_在庫ｺﾝﾄﾛｰﾙ)と発注分類表示制御使用ﾌﾗｸﾞ_部門(M_発注ｺﾝﾄﾛｰﾙ)を取得する
'*              : (※M_在庫ｺﾝﾄﾛｰﾙのﾃﾞｰﾀ移行済ﾌﾗｸﾞ=1のものに限る)
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.2.4 新規作成 by 藤本
'*              : Rev 15.6.11 店舗ﾛｸﾞｲﾝ時に発注分類セレクトが動かなくなるバグの修正 by 藤本
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xStrStartDay
    Dim xStrEndDay
    Dim xIdx
    Dim xResultCode
    
    Dim xintKessanDay
    Dim xintGatsudoFlg
    
    afGetZaikoControlM = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
	xSql = xSql & "   [M_在庫ｺﾝﾄﾛｰﾙ].[企業CD]"
	xSql = xSql & " , [M_在庫ｺﾝﾄﾛｰﾙ].[締年月]"
	xSql = xSql & " , [M_在庫ｺﾝﾄﾛｰﾙ].[棚卸理論値使用区分] "
    xSql = xSql & " , [M_発注ｺﾝﾄﾛｰﾙ].[発注分類表示制御使用ﾌﾗｸﾞ_部門]  "
    xSql = xSql & " FROM " & cfGetTargetMasterTableName_Param(apintFcMode) & " 店舗表示テーブル "
    xSql = xSql & " INNER JOIN [M_在庫ｺﾝﾄﾛｰﾙ]  WITH(NOLOCK)"
    xSql = xSql & "    ON M_在庫ｺﾝﾄﾛｰﾙ.企業CD = 店舗表示テーブル.表示企業CD "
    xSql = xSql & " INNER JOIN [M_発注ｺﾝﾄﾛｰﾙ]  "
    xSql = xSql & "    ON M_発注ｺﾝﾄﾛｰﾙ.企業CD = 店舗表示テーブル.表示企業CD  "
    xSql = xSql & " WHERE [店舗表示テーブル].[ﾛｸﾞｵﾝ企業CD] = ? "
    xSql = xSql & "   AND [M_在庫ｺﾝﾄﾛｰﾙ].[ﾃﾞｰﾀ移行済ﾌﾗｸﾞ] = 1 "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)         '企業CD:Numeric(8, 0)
    xSql = xSql & " GROUP BY "
	xSql = xSql & "   [M_在庫ｺﾝﾄﾛｰﾙ].[企業CD]"
	xSql = xSql & " , [M_在庫ｺﾝﾄﾛｰﾙ].[締年月]"
	xSql = xSql & " , [M_在庫ｺﾝﾄﾛｰﾙ].[棚卸理論値使用区分] "
    xSql = xSql & " , [M_発注ｺﾝﾄﾛｰﾙ].[発注分類表示制御使用ﾌﾗｸﾞ_部門]  "

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, aplngZaikoControlCnt, aparrZaikoControlTbl, "afGetZaikoControlM(kensaku_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        'ログインによって複数企業あったらその分ループで処理
        For xIdx = 0 to aplngZaikoControlCnt - 1
		    '企業ごとの決算日・月度フラグを取得
		    If Not(afGetKessanDayGatsudoFlg( CDbl(aparrZaikoControlTbl(0,xIdx)) , xintKessanDay, xintGatsudoFlg)) Then
		        Exit Function
		    End If
        	'締年月日を取得
	        Call csGetGetudoDate(CStr(aparrZaikoControlTbl(1,xIdx)), xintKessanDay, xintGatsudoFlg, xStrStartDay , xStrEndDay)
	        '締め年月日の最小を取得
	        If( xIdx = 0 OR xStrStartDay < apstrZaikoShimeYMDfrom)Then
		        apstrZaikoShimeYMDfrom = xStrStartDay
		        '最小の締め年月日開始日より２ヶ月後の締年月の終了日を取得
			    Call csGetGetudoDate(Left(DateAdd("m","2",CStr(aparrZaikoControlTbl(1,xIdx))),7), xintKessanDay, xintGatsudoFlg, xStrStartDay , apstrZaikoShimeYMDfrom_Next2)
		    End If
		    '棚卸理論値使用区分の最大を取得
	        If( xIdx = 0 OR CDbl(aparrZaikoControlTbl(2,xIdx)) > apintJittanaMinyuryokuHyojiControlFlg)Then
		        apintJittanaMinyuryokuHyojiControlFlg = CDbl(aparrZaikoControlTbl(2,xIdx))
		    End If
            '発注分類表示制御使用ﾌﾗｸﾞ_部門の最大を取得
	        If( xIdx = 0 OR CDbl(aparrZaikoControlTbl(3,xIdx)) > apintHacchuBunruiBumonRendoFlg)Then
		        apintHacchuBunruiBumonRendoFlg = CDbl(aparrZaikoControlTbl(3,xIdx))
		    End If
        Next
    Case SQL_DATA_NONE
		apintErrorCode = 104
        Call csOutputSqlLogError_Param("afGetZaikoControlM(kensaku_vbs.asp):SQL_DATA_NONE", xSql, xParameterList)
        Exit Function
    Case Else
        apintErrorCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Exit Function
    End Select
        
    Set xParameterList = Nothing
    
    afGetZaikoControlM = True
    
End Function


Function afGetTanaoroshiJisshibiList()
'************************************************************************
'*  関数名      : Function afGetTanaoroshiJisshibiList()
'*  機能概要    : 棚卸実施日(from G_棚卸F)を取得
'*  引数        : 
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.2.4 新規作成 by 藤本
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
        
    afGetTanaoroshiJisshibiList = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
	xSql = xSql & " DISTINCT(年月日) "
    xSql = xSql & " FROM " & cfGetTargetMasterTableName_Param(apintFcMode) & " 店舗表示テーブル "
    xSql = xSql & " INNER JOIN [G_棚卸F]  WITH(NOLOCK)"
    xSql = xSql & "    ON G_棚卸F.企業CD = 店舗表示テーブル.表示企業CD "
    xSql = xSql & "   AND G_棚卸F.店舗CD = 店舗表示テーブル.表示店舗CD "
    xSql = xSql & " INNER JOIN [M_在庫ｺﾝﾄﾛｰﾙ]  WITH(NOLOCK)"
    xSql = xSql & "    ON M_在庫ｺﾝﾄﾛｰﾙ.企業CD = 店舗表示テーブル.表示企業CD "
    xSql = xSql & "   AND M_在庫ｺﾝﾄﾛｰﾙ.ﾃﾞｰﾀ移行済ﾌﾗｸﾞ = 1 "
    
    xSql = xSql & " WHERE 店舗表示テーブル.ﾛｸﾞｵﾝ企業CD = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)         '企業CD:Numeric(8, 0)
    
    If( apblnIsTenpo )Then
    	xSql = xSql & "   AND 店舗表示テーブル.表示店舗CD = ? "
    	Call xParameterList.AddNumeric(apintLogonTenpoCd, 4, 0)     '店舗CD:Numeric(4, 0)
    End If
    
    If( apintFcMode = G_CON_FC_MODE_SVR )Then
    	xSql = xSql & " AND 店舗表示テーブル.ﾛｸﾞｵﾝﾕｰｻﾞID = ? "
    	Call xParameterList.AddVarchar(apstrLogonUserId, 8)          'ﾛｸﾞｵﾝﾕｰｻﾞID:Varchar(8)
    End If
    
    If( apstrZaikoShimeYMDfrom <> "" )Then
	    xSql = xSql & "   AND G_棚卸F.年月日 >= ? "
	    Call xParameterList.AddVarchar(apstrZaikoShimeYMDfrom,10)        '棚卸締年月日From, varchar(10)
	End If
    
    
	xSql = xSql & " ORDER BY 年月日 "
	

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, aplngTanaOroshiJisshibiListCnt, aparrTanaOroshiJisshibiListTbl, "afGetTanaoroshiJisshibiList(kensaku_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        Erase aparrTanaOroshiJisshibiListTbl
    Case Else
        apintErrorCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        afGetTanaoroshiJisshibiList = False
    End Select

    Set xParameterList = Nothing
    
    afGetTanaoroshiJisshibiList = True

End Function



Sub asMakeDateListTanaoroshiJisshibi()
'************************************************************************
'*  関数名      : Function asMakeDateListTanaoroshiJisshibi
'*  機能概要    : 棚卸実施日のセレクトのリストの<option>部分を生成
'*  引数        : 
'*  戻り値      :
'*  備考        :
'*  更新履歴    : Rev 15.2.4 新規作成 by 藤本
'************************************************************************
Dim xIdx
Dim xStrYear
Dim xStrMonth
Dim xStrDay
Dim xStrWeekname

	For xIdx = 0 to aplngTanaOroshiJisshibiListCnt - 1
		xStrYear      = Left(CStr(aparrTanaOroshiJisshibiListTbl(P_CON_COL_TANAOROSHI_JISSHI_YMD,xIdx)),4)
		xStrMonth     = Mid(CStr(aparrTanaOroshiJisshibiListTbl(P_CON_COL_TANAOROSHI_JISSHI_YMD,xIdx)),6,2)
		xStrDay       = Right(CStr(aparrTanaOroshiJisshibiListTbl(P_CON_COL_TANAOROSHI_JISSHI_YMD,xIdx)),2)
		xStrWeekname  = Format(CStr(aparrTanaOroshiJisshibiListTbl(P_CON_COL_TANAOROSHI_JISSHI_YMD,xIdx)), "aaa")
%>
		<option value="<% = xStrYear & "/" & xStrMonth & "/" & xStrDay %>"><% = xStrYear %>年<% = xStrMonth %>月<% = xStrDay %>日(<% = xStrWeekname %>)</option>
<%
	Next
%>
<option value="0" >日付指定</option>
<%

End Sub

%>
