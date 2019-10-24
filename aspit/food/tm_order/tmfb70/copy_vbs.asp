<!-- copy_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'■変数宣言
	Dim apintCopyFrom_FukushaKbn
	Dim apintCopyFrom_TenpoKbn
    Dim apintCopyFrom_BumonCD
    Dim apintCopyFrom_JChikuCD
    Dim apintCopyFrom_TenpoCD
    Dim apintCopyFrom_HaisoCD
    Dim apstrCopyFrom_Name
    Dim apintCopyTuikaHaisoKbn

	Dim aparrCopyFrom_List()		    '複写元配列
	Dim apintCopyFrom_ListCnt	        '複写元配列件数
	Dim aparrCopyFrom_HolidayList()	    '複写元休日設定配列
	Dim apintCopyFrom_HolidayListCnt	'複写元休日設定配列件数

Sub asInitialize_Copy()
'************************************************************************
'*  関数名      : Sub asInitialize_Copy()
'*  機能概要    : 明細検索・表示画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.10.23 新規作成 by 内田
'*              : Rev 14.6.4   追加配送設定機能追加 by 内田
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	
	
	
	'--------------------------------------------------
	'【tmfb70】前画面からの引継値を取得
	'--------------------------------------------------
	apintCopyFrom_FukushaKbn    = CInt(Trim(CStr(Request("hidFukushaKbn"))))
	apintCopyFrom_TenpoKbn      = CInt(Trim(CStr(Request("hidRTenpoKbn"))))
    apintCopyFrom_BumonCD       = CLng(Trim(CStr(Request("hidRBumonCD"))))
    apintCopyFrom_JChikuCD      = CLng(Trim(CStr(Request("hidRJChikuCD"))))
    apintCopyFrom_TenpoCD       = CInt(Trim(CStr(Request("hidRTenpoCD"))))
    apintCopyFrom_HaisoCD       = CInt(Trim(CStr(Request("hidRHaisoCD"))))
    apstrCopyFrom_Name          = Trim(CStr(Request("hidRSelfName")))
	apintCopyTuikaHaisoKbn      = CInt(Trim(CStr(Request("hidRTuikaHaisoKbn"))))
	
	'--------------------------------------------------
	'【tmfb70】セレクトボックス・検索レイヤー用
    '--------------------------------------------------
    '当年当月度を取得
    If Not(afGetKessanDayGatsudoFlg(apintKessanDay, apintGatsudoFlg)) Then
	    Exit Sub
    End If
    
    '基点日を取得
    Call csGetGetudo(cfSetDatetime, apintKessanDay, apintGatsudoFlg, apstrGatsudo)
    Call csGetGetudoDate(apstrGatsudo, apintKessanDay, apintGatsudoFlg, apstrKitenDay, apstrEndDay)
    	
	'表示店舗一覧のマスタテーブルをチェック
	If Not cfCheckSelectBoxMaster_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 2
		Exit Sub
	End If


	'--------------------------------------------------
	'【tmfb70】ログイン店舗が本部or配送センターかのチェックを行う。
	'--------------------------------------------------
	Set xParameterList = New ParameterList

	'SQL文
	xSql = ""
	xSql = xSql & "SELECT TOP 1 *"
	xSql = xSql & " FROM [M_店舗]"
	xSql = xSql & " WHERE [企業CD] = ? "
	xSql = xSql & "   AND [店舗CD] = ? "
	xSql = xSql & "   AND [店舗区分] IN (1, 2) "
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD:Numeric(8, 0)
	Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)			'店舗CD:Numeric(4, 0)
	'SQL実行
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "asInitialize_Copy(copy_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintDefault_ErrCd = 99
		Set xParameterList = Nothing
		Exit Sub
	Case SQL_DATA_NONE
		Call csOutputSqlLogError_Param("asInitialize_Meisai(meisai_vbs.asp):SQL_DATA_NONE", xSql, xParameterList)
		apintDefault_ErrCd = 5
		Set xParameterList = Nothing
		Exit Sub
	Case Else
		'SQL_SUCCESS
	End Select

    xParameterList.Clear()

	'店舗リストの存在チェック
	If Not cfIsExistTenpoList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, G_CON_TENPO_KBN_ALL, apstrKitenDay, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 2
		Exit Sub
	End If

	'配送部門リストの存在チェック
	If Not cfIsExistTenpoList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, G_CON_TENPO_KBN_HAISOU, apstrKitenDay, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 3
		Exit Sub
	End If

    '配送パターンセレクトボックス用データの取得
	xSql = ""
	xSql = xSql & "SELECT "
	xSql = xSql & "      [配送部門CD] "
	xSql = xSql & "     ,[配送ﾊﾟﾀｰﾝCD] "
	xSql = xSql & "     ,[配送ﾊﾟﾀｰﾝ名称] "
	xSql = xSql & " FROM [M_配送ﾊﾟﾀｰﾝ]"
	xSql = xSql & " WHERE [企業CD] = ? "
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD:Numeric(8, 0)
	xSql = xSql & " ORDER BY [配送部門CD],[配送ﾊﾟﾀｰﾝCD]"
	'SQL実行
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, apintHaiso_PatternCnt, aparrHaiso_Pattern, "asInitialize_Copy(copy_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintDefault_ErrCd = 99
		Set xParameterList = Nothing
		Exit Sub
	Case Else
		'SQL_SUCCESS
	End Select

    xParameterList.Clear()

    '配送部門ログイン時、ログイン店舗CDから表示順を取得(同一チェック用)
    If apstrWkComType = CON_TENPO Then
        '配送パターンセレクトボックス用データの取得
	    xSql = ""
	    xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, G_CON_TENPO_KBN_HAISOU, apstrKitenDay, "0", "0", xParameterList)
	    xSql = xSql & "   AND [表示店舗CD] = ? "
	    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)			'店舗CD:Numeric(4, 0)

	    'SQL実行
	    Select Case cfMkArraySearchData_Param(xSql, xParameterList, apintHaisoBumonIdxCnt, aparrHaisoBumonIdx, "asInitialize_Copy(copy_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	    Case SQL_NG
		    apintDefault_ErrCd = 99
		    Set xParameterList = Nothing
		    Exit Sub
	    Case Else
		    'SQL_SUCCESS
		    xLoginHaisoBumonIdx = aparrHaisoBumonIdx(2, 0)
	    End Select
    End If

    xParameterList.Clear()

	'--------------------------------------------------
	'【tmfb70】複写元表示用データを取得
	'--------------------------------------------------
	If apintCopyFrom_FukushaKbn = 1 Then
	'配送設定処理
	    'SQL文
        xSql = ""
        xSql = xSql & "SELECT "
        xSql = xSql & "	 [納品日1],[納品日2],[納品日3],[納品日4],[納品日5],[納品日6],[納品日7] "
        xSql = xSql & " ,TBL_配送ﾋﾟｯｷﾝｸﾞ日.[ﾋﾟｯｷﾝｸﾞ日] "
        If apintCopyTuikaHaisoKbn = P_CON_TUJYO_HAISO Then
            xSql = xSql & "FROM [M_配送部門用配送基本2014] AS 配送 WITH(NOLOCK) "
            xSql = xSql & "LEFT JOIN [M_配送ﾋﾟｯｷﾝｸﾞ日] AS TBL_配送ﾋﾟｯｷﾝｸﾞ日 WITH(NOLOCK) "
        Else
            xSql = xSql & "FROM [M_配送部門用配送基本2014_追加] AS 配送 WITH(NOLOCK) "
            xSql = xSql & "LEFT JOIN [M_配送ﾋﾟｯｷﾝｸﾞ日_追加] TBL_配送ﾋﾟｯｷﾝｸﾞ日 WITH(NOLOCK) "
        End If
        xSql = xSql & "	ON  配送.[企業CD] = TBL_配送ﾋﾟｯｷﾝｸﾞ日.[企業CD] "
        xSql = xSql & "	AND 配送.[配送部門CD] = TBL_配送ﾋﾟｯｷﾝｸﾞ日.[配送部門CD] "
        xSql = xSql & "	AND 配送.[配送ﾊﾟﾀｰﾝCD] = TBL_配送ﾋﾟｯｷﾝｸﾞ日.[配送ﾊﾟﾀｰﾝCD] "
        xSql = xSql & "	AND 配送.[地区CD] = TBL_配送ﾋﾟｯｷﾝｸﾞ日.[地区CD] "
        xSql = xSql & "	AND 配送.[店舗CD] = TBL_配送ﾋﾟｯｷﾝｸﾞ日.[店舗CD] "

        If apintCopyFrom_TenpoKbn = P_CON_KBN_KIHON Then
            '--基本データ
            xSql = xSql & "WHERE 配送.[企業CD] = ? "
            xSql = xSql & "	 AND 配送.[配送部門CD] = ? "
            xSql = xSql & "	 AND 配送.[配送ﾊﾟﾀｰﾝCD] = ? "
            xSql = xSql & "	 AND 配送.[地区CD] = 0 "
            xSql = xSql & "	 AND 配送.[店舗CD] = 0 "
            Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	        '企業CD:Numeric(8, 0)
            Call xParameterList.AddNumeric(apintCopyFrom_BumonCD, 4, 0)		'配送部門CD:Numeric(4, 0)
            Call xParameterList.AddNumeric(apintCopyFrom_HaisoCD, 4, 0)		'配送パターンCD:Numeric(4, 0)

        ElseIf apintCopyFrom_TenpoKbn = P_CON_KBN_CHIKU Then
            '--地区データ
            xSql = xSql & "WHERE 配送.[企業CD] = ? "
            xSql = xSql & "	 AND 配送.[配送部門CD] = ? "
            xSql = xSql & "	 AND 配送.[配送ﾊﾟﾀｰﾝCD] = ? "
            xSql = xSql & "	 AND 配送.[地区CD] = ? "
            xSql = xSql & "	 AND 配送.[店舗CD] = 0 "
            Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	        '企業CD:Numeric(8, 0)
            Call xParameterList.AddNumeric(apintCopyFrom_BumonCD, 4, 0)		'配送部門CD:Numeric(4, 0)
            Call xParameterList.AddNumeric(apintCopyFrom_HaisoCD, 4, 0)		'配送パターンCD:Numeric(4, 0)
            Call xParameterList.AddNumeric(apintCopyFrom_JChikuCD, 4, 0)	'地区CD:Numeric(4, 0)
        	
        Else
            '--店舗データ
            xSql = xSql & "WHERE 配送.[企業CD] = ? "
            xSql = xSql & "	 AND 配送.[配送部門CD] = ? "
            xSql = xSql & "	 AND 配送.[配送ﾊﾟﾀｰﾝCD] = ? "
            xSql = xSql & "	 AND 配送.[地区CD] = 0 "
            xSql = xSql & "	 AND 配送.[店舗CD] = ? "
            Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	        '企業CD:Numeric(8, 0)
            Call xParameterList.AddNumeric(apintCopyFrom_BumonCD, 4, 0)		'配送部門CD:Numeric(4, 0)
            Call xParameterList.AddNumeric(apintCopyFrom_HaisoCD, 4, 0)		'配送パターンCD:Numeric(4, 0)
            Call xParameterList.AddNumeric(apintCopyFrom_TenpoCD, 4, 0)		'店舗CD:Numeric(4, 0)
        	
        End If

	    'SQL実行
	    Select Case cfMkArraySearchData_Param(xSql, xParameterList, apintCopyFrom_ListCnt, aparrCopyFrom_List, "asInitialize_Copy(copy_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	    Case SQL_NG
		    apintDefault_ErrCd = 99
		    Set xParameterList = Nothing
		    Exit Sub
	    Case SQL_DATA_NONE
		    Call csOutputSqlLogError_Param("asInitialize_Copy(copy_vbs.asp):SQL_DATA_NONE", xSql, xParameterList)
		    apintDefault_ErrCd = 99
		    Set xParameterList = Nothing
		    Exit Sub
	    Case Else
		    'SQL_SUCCESS
		    xParameterList.Clear()
	    End Select

        '----------------------------------------------
        '　その他休日データ取得
        '----------------------------------------------
        xSql = ""
        xSql = xSql & "SELECT "
        xSql = xSql & "	 [第何曜日],[曜日] "
        xSql = xSql & "FROM [M_配送部門用配送休日設定] WITH(NOLOCK) "

        If apintCopyFrom_TenpoKbn = P_CON_KBN_KIHON Then
            '--基本データ
            xSql = xSql & "WHERE [企業CD] = ? "
            xSql = xSql & "	 AND [配送部門CD] = ? "
            xSql = xSql & "	 AND [配送ﾊﾟﾀｰﾝCD] = ? "
            xSql = xSql & "	 AND [地区CD] = 0 "
            xSql = xSql & "	 AND [店舗CD] = 0 "
            Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	        '企業CD:Numeric(8, 0)
            Call xParameterList.AddNumeric(apintCopyFrom_BumonCD, 4, 0)		'配送部門CD:Numeric(4, 0)
            Call xParameterList.AddNumeric(apintCopyFrom_HaisoCD, 4, 0)	    '配送パターンCD:Numeric(4, 0)

        ElseIf apintCopyFrom_TenpoKbn = P_CON_KBN_CHIKU Then
            '--地区データ
            xSql = xSql & "WHERE [企業CD] = ? "
            xSql = xSql & "	 AND [配送部門CD] = ? "
            xSql = xSql & "	 AND [配送ﾊﾟﾀｰﾝCD] = ? "
            xSql = xSql & "	 AND [地区CD] = ? "
            xSql = xSql & "	 AND [店舗CD] = 0 "
            Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	        '企業CD:Numeric(8, 0)
            Call xParameterList.AddNumeric(apintCopyFrom_BumonCD, 4, 0)		'配送部門CD:Numeric(4, 0)
            Call xParameterList.AddNumeric(apintCopyFrom_HaisoCD, 4, 0)	    '配送パターンCD:Numeric(4, 0)
            Call xParameterList.AddNumeric(apintCopyFrom_JChikuCD, 4, 0)    '地区CD:Numeric(4, 0)
        	
        Else
            '--店舗データ
            xSql = xSql & "WHERE [企業CD] = ? "
            xSql = xSql & "	 AND [配送部門CD] = ? "
            xSql = xSql & "	 AND [配送ﾊﾟﾀｰﾝCD] = ? "
            xSql = xSql & "	 AND [地区CD] = 0 "
            xSql = xSql & "	 AND [店舗CD] = ? "
            Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	        '企業CD:Numeric(8, 0)
            Call xParameterList.AddNumeric(apintCopyFrom_BumonCD, 4, 0)		'配送部門CD:Numeric(4, 0)
            Call xParameterList.AddNumeric(apintCopyFrom_HaisoCD, 4, 0)	    '配送パターンCD:Numeric(4, 0)
            Call xParameterList.AddNumeric(apintCopyFrom_TenpoCD, 4, 0)		'店舗CD:Numeric(4, 0)
        	
        End If
        xSql = xSql & "ORDER BY [第何曜日],[曜日] "

	    Select Case cfMkArraySearchData_Param(xSql, xParameterList, apintCopyFrom_HolidayListCnt, aparrCopyFrom_HolidayList, "asInitialize_Copy(copy_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	    Case SQL_NG
		    apintDefault_ErrCd = 99
		    Set xParameterList = Nothing
		    Exit Sub
	    Case Else
		    'SQL_SUCCESS
	    End Select

    Else
    '締時間設定処理
        xSql = ""
        xSql = xSql & "	SELECT "
        xSql = xSql & "		 [企業CD] "
        xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 1 THEN [発注締時間] END) AS 締時間1 "
        xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 2 THEN [発注締時間] END) AS 締時間2 "
        xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 3 THEN [発注締時間] END) AS 締時間3 "
        xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 4 THEN [発注締時間] END) AS 締時間4 "
        xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 5 THEN [発注締時間] END) AS 締時間5 "
        xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 6 THEN [発注締時間] END) AS 締時間6 "
        xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 7 THEN [発注締時間] END) AS 締時間7 "
        If apintCopyTuikaHaisoKbn = P_CON_TUJYO_HAISO Then
            xSql = xSql & "	FROM [M_発注締時間配送] WITH(NOLOCK) "
        Else
            xSql = xSql & "	FROM [M_発注締時間配送_追加] WITH(NOLOCK) "
        End If
            
        If apintCopyFrom_TenpoKbn = P_CON_KBN_KIHON Then
            '--基本設定データ
            xSql = xSql & "	WHERE [企業CD] = ? "
            xSql = xSql & "	AND   [配送部門CD] = ? "
            xSql = xSql & "	AND   [配送ﾊﾟﾀｰﾝCD] = ? "
            xSql = xSql & "	AND   [地区CD] = 0 "
            xSql = xSql & "	AND   [店舗CD] = 0 "
            xSql = xSql & "	AND   [発注日] = '9999/99/99' "
            xSql = xSql & "	AND   [当日納品区分] = 0 "
            xSql = xSql & "	GROUP BY "
            xSql = xSql & "		[企業CD] "
            Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	        '企業CD:Numeric(8, 0)
            Call xParameterList.AddNumeric(apintCopyFrom_BumonCD, 4, 0)		'配送部門CD:Numeric(4, 0)
            Call xParameterList.AddNumeric(apintCopyFrom_HaisoCD, 5, 0)		'配送パターンCD:Numeric(5, 0)

        ElseIf apintCopyFrom_TenpoKbn = P_CON_KBN_CHIKU Then
            '--地区データ
            xSql = xSql & "	WHERE [企業CD] = ? "
            xSql = xSql & "	AND   [配送部門CD] = ? "
            xSql = xSql & "	AND   [配送ﾊﾟﾀｰﾝCD] = ? "
            xSql = xSql & "	AND   [地区CD] = ? "
            xSql = xSql & "	AND   [店舗CD] = 0 "
            xSql = xSql & "	AND   [発注日] = '9999/99/99' "
            xSql = xSql & "	AND   [当日納品区分] = 0 "
            xSql = xSql & "	GROUP BY "
            xSql = xSql & "		[企業CD] "
            Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	        '企業CD:Numeric(8, 0)
            Call xParameterList.AddNumeric(apintCopyFrom_BumonCD, 4, 0)		'配送部門CD:Numeric(4, 0)
            Call xParameterList.AddNumeric(apintCopyFrom_HaisoCD, 5, 0)		'配送パターンCD:Numeric(5, 0)
            Call xParameterList.AddNumeric(apintCopyFrom_JChikuCD, 4, 0)	'地区CD:Numeric(4, 0)
        	
        Else
            '--店舗データ
            xSql = xSql & "	WHERE [企業CD] = ? "
            xSql = xSql & "	AND   [配送部門CD] = ? "
            xSql = xSql & "	AND   [配送ﾊﾟﾀｰﾝCD] = ? "
            xSql = xSql & "	AND   [地区CD] = 0 "
            xSql = xSql & "	AND   [店舗CD] = ? "
            xSql = xSql & "	AND   [発注日] = '9999/99/99' "
            xSql = xSql & "	AND   [当日納品区分] = 0 "
            xSql = xSql & "	GROUP BY "
            xSql = xSql & "		[企業CD] "
            Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	        '企業CD:Numeric(8, 0)
            Call xParameterList.AddNumeric(apintCopyFrom_BumonCD, 4, 0)		'配送部門CD:Numeric(4, 0)
            Call xParameterList.AddNumeric(apintCopyFrom_HaisoCD, 5, 0)		'配送パターンCD:Numeric(5, 0)
            Call xParameterList.AddNumeric(apintCopyFrom_TenpoCD, 4, 0)		'店舗CD:Numeric(4, 0)
        	
        End If

	    Select Case cfMkArraySearchData_Param(xSql, xParameterList, apintCopyFrom_ListCnt, aparrCopyFrom_List, "asInitialize_Copy(copy_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	    Case SQL_NG
		    apintDefault_ErrCd = 99
		    Set xParameterList = Nothing
		    Exit Sub
	    Case SQL_DATA_NONE
		    Call csOutputSqlLogError_Param("asInitialize_Copy(copy_vbs.asp):SQL_DATA_NONE", xSql, xParameterList)
		    apintDefault_ErrCd = 99
		    Set xParameterList = Nothing
		    Exit Sub
        Case Else
	        'SQL_SUCCESS
        End Select
    End If

	Set xParameterList = Nothing
	
	'ﾋﾟｯｷﾝｸﾞ日設定区分のセット
	If cfTryCInt(aparrCopyFrom_List(P_CON_COL_COPY_PICKINGBI, 0),-1) = -1 Then
	    apintPickingExistKbn = P_CON_PICKING_SETTEI_NONE
	Else
	    apintPickingExistKbn = P_CON_PICKING_SETTEI_EXIST
	End If
	
End Sub

%>
