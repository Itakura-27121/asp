<!-- meisai_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'■変数宣言
	Dim apintShokuzaiCDShiteiMethod	'コード(指定条件)
	Dim apstrKigyoSyokuzaiName		'名称
	Dim apintDisplayCount			'表示件数
	Dim apblnIsError				'エラー区分
	'■変数宣言(ajax処理用)
	Dim apintResultCode				'結果コード
	Dim apstrWorkCreateDate			'ワーク作成日時
	Dim apstrUpdateDate				'更新日付
	Dim aplngDataCount				'データ件数
	Dim aplngRecordCnt				'表示レコード件数
	Dim aparrRecordTbl()			'表示レコード配列
	Dim apintCurrentPage			'現在ページ
	Dim apstrSourceId				'イベント起動元ID
	Dim apRequestDataMap
	
	'-----------------------------------------------
	Dim apintHyojiJun				'日付指定ラジオボタン


Sub asInitialize_Meisai()
'************************************************************************
'*  関数名      : Function asInitialize_Meisai()
'*  機能概要    : 明細検索・表示画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 14. 5.14 新規作成 by安田
'*              : Rev 14. 9.9  商品情報表示レイヤの共通処理化 by 末永
'*              : Rev 16.6.14  No.16_007 ホンダ開発 by 力久
'************************************************************************
	
	'--------------------------------------------------
	'【thf170】変数初期化処理
	'--------------------------------------------------
	apintShokuzaiCDShiteiMethod	= G_CON_SHITEI_METHOD_VALUE_THF170
	apstrKigyoSyokuzaiName		= ""
	apintDisplayCount			= P_CON_MAX_COUNT_DEFAULT
	apblnIsError				= False
	
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	
	'--------------------------------------------------
	'発注基本マスタ情報を取得
	'--------------------------------------------------
    If Not afGetM_HatchuControl() Then
        Exit Sub
    End If
    
    '--------------------------------------------------
	'起動方法により、初期値をセット
	'--------------------------------------------------
	If Not afSetRequestValue() Then
		Exit Sub
	End If
    
	'--------------------------------------------------
	'アクションログ出力(画面起動)
	'--------------------------------------------------
    Call asPutUserActionLog_Start(apintReqTenpoCd)
    
    '--------------------------------------------------
	'発注想定日セット
	'--------------------------------------------------
     Dim xObjVbs_Order
     Set xObjVbs_Order = New vbs_order
     Call xObjVbs_Order.SetRequiredItem(apstrLogName,apblnConst_DebugMode)
     apstrReqHatchuSoteibi = xObjVbs_Order.cfGetHatchuSoteibi()
     If apstrReqHatchuSoteibi = "" Then
         apintDefault_ErrCd = P_CON_DEFAULT_ERRCD_SQLERROR
         Exit Sub
     End If
     Set xObjVbs_Order = Nothing
    Call asSetHatchuSoteibiForDisplay()	'表示用
    
    '--------------------------------------------------
	'検索部に表示するデータを取得
	'--------------------------------------------------	
    '表示用の表示順を取得
	If Not afGetHyojijunMeisho() Then
		Exit Sub
	End If
	
    '「納品日」置換ﾗﾍﾞﾙの取得
	If Not afGetNouhinbiLabel() Then
		Exit Sub
	End If


	'--------------------------------------------------
	'【thf170】セレクトボックス・検索レイヤー用
	'--------------------------------------------------
	
	'表示店舗一覧のマスタテーブルをチェック
	If Not cfCheckSelectBoxMaster_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apblnConst_DebugMode) Then
		apintDefault_ErrCd = P_CON_DEFAULT_ERRCD_TENPO_SELECT_NODATA
		Exit Sub
	End If
	
	'--------------------------------------------------
	'リスト内データの存在チェック
	'--------------------------------------------------
	'店舗リストの存在チェック
	If Not cfIsExistTenpoList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrReqHatchuSoteibi, apblnConst_DebugMode) Then
		apintDefault_ErrCd = P_CON_DEFAULT_ERRCD_TENPO_SELECT_NODATA
		Exit Sub
	End If
	
	'科目リストの存在チェック
	If Not cfIsExistKamokuList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrReqHatchuSoteibi, _
		G_CON_KAMOKU_SELECT_SUMMARY_KUBUN_NOT_SUM, G_CON_KAMOKU_SELECT_COST_KUBUN_ALL, G_CON_KAMOKU_SELECT_DISPLAY_GYOMU_KUBUN_ALL_GYOMU, apblnConst_DebugMode) Then
		apintDefault_ErrCd = P_CON_DEFAULT_ERRCD_KAMOKU_SELECT__NODATA
		Exit Sub
	End If
	
    '発注分類リストの存在チェック
    If Not cfIsExistHacchuBunruiHacchuList_Param(apintReqTenpoCd, "", "", "", "", apblnConst_DebugMode) Then
		apintDefault_ErrCd = P_CON_DEFAULT_ERRCD_HATCHUBUNRUI_SELECT_NODATA
		Exit Sub
	End If
	
	'仕入先リストの存在チェック※店舗ログイン時
    If Not cfIsExistShiiresaki_thf020_TenpoShitei_List_Param(G_CON_SHIIRESAKI_THF020_SEARCH_DATA_TYPE_ALL,"",apintReqTenpoCd,apstrReqHatchuSoteibi,apblnConst_DebugMode) Then
	    apintDefault_ErrCd = P_CON_DEFAULT_ERRCD_SHIIRESAKI_SELECT_NODATA
	    Exit Sub
    End If
	 
	'大分類リストの存在チェック
	If Not cfIsExistShokuzaiDaiBunruiList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrReqHatchuSoteibi, apblnConst_DebugMode) Then
		apintDefault_ErrCd = P_CON_DEFAULT_ERRCD_DAIBUNRUI_SELECT_NODATA
		Exit Sub
	End If
	
	
	'--------------------------------------------------
	'サーバーの時刻を取得
	'--------------------------------------------------
    If Not afGetCurrentTime(apstrCurrentTime) Then
        Exit Sub
    End If
    
	'--------------------------------------------------
	'抽出最大件数を取得
	'--------------------------------------------------
    If Not afGetSaidaiKensu() Then
        Exit Sub
    End If

	'--------------------------------------------------
	'FC区分を取得
	'--------------------------------------------------
    If Not afGet_FcKubun() Then
        Exit Sub
    End If
    
End Sub


Function afGetM_HatchuControl()
'************************************************************************
'*  関数名      : afGetM_HatchuControl
'*  機能概要    : 発注基本マスタ情報を取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 14. 5.14 新規作成 by安田
'*              : Rev 16.6.14  No.16_007 ホンダ開発 by 力久
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
    Dim xTempTable()
	
    afGetM_HatchuControl = False

	Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "      CASE M.食材中分類表示 WHEN 0 THEN 'False' ELSE 'True' END AS 食材中分類表示フラグ "
    xSql = xSql & "      ,CASE M.科目指定 WHEN 0 THEN 'disabled' ELSE ''       END AS 科目活性フラグ "
    xSql = xSql & "      , ｿﾌﾒﾘ使用ﾌﾗｸﾞ "
    xSql = xSql & "FROM "
    xSql = xSql & "    M_発注ｺﾝﾄﾛｰﾙ AS M WITH (NOLOCK) "
    xSql = xSql & "WHERE "
    xSql = xSql & "    M.企業CD = ? "
	Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '企業CD

	Select Case cfMkArraySearchData_Param(xSql, xParameterList,xTempCnt, xTempTable, "afGetM_HatchuControl(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
        apintDefault_ErrCd = P_CON_DEFAULT_ERRCD_SQLERROR
	Case SQL_DATA_NONE
        apintDefault_ErrCd = P_CON_DEFAULT_ERRCD_M_HATCHUCONTROL_NODATA
	Case Else
		'SQL_SUCCESS
        If xTempTable(2,0) = "0" Then
            apShokuzaiChubunruiDisplayFlag = CBool(xTempTable(0,0))
            apKamokuDisableFlg = xTempTable(1,0)
		    afGetM_HatchuControl = True
        Else
            apintDefault_ErrCd = P_CON_DEFAULT_ERRCD_USE_SOFT_MERIT
        End If
	End Select
	Set xParameterList = Nothing
	
End Function

Function afGetM_Control()
'************************************************************************
'*  関数名      : afGetM_Control
'*  機能概要    : 発注日切替時間を取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 14. 5.14 新規作成 by安田
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
    Dim xTempTable()
	
    afGetM_Control = False

	Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "      発注日切替時間 "
    xSql = xSql & "FROM "
    xSql = xSql & "    M_ｺﾝﾄﾛｰﾙ AS M WITH (NOLOCK) "
    xSql = xSql & "WHERE "
    xSql = xSql & "    M.ID = 1 "

	Select Case cfMkArraySearchData_Param(xSql, xParameterList,xTempCnt, xTempTable, "afGetM_Control(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
        apintDefault_ErrCd = P_CON_DEFAULT_ERRCD_SQLERROR
	Case SQL_DATA_NONE
        apintDefault_ErrCd = P_CON_DEFAULT_ERRCD_SQLERROR
	Case Else
		'SQL_SUCCESS
        apstrReqHatchuSoteibi = CStr(xTempTable(0,0))
		afGetM_Control = True
	End Select
	Set xParameterList = Nothing
	
End Function



'************************************************************************
'*  関数名      : asSetHatchuSoteibiForDisplay
'*  機能概要    : 表示用の発注想定日　（yyyy年mm月dd日（曜日） 形式に）
'*  引数        : 
'*  備考        : 
'*  更新履歴    : Rev 14. 5.14 新規作成 by安田
'************************************************************************
Sub asSetHatchuSoteibiForDisplay()
    Dim xHatchuSoteibi_Year     '発注想定日(年)
    Dim xHatchuSoteibi_Month    '発注想定日(月)
    Dim xHatchuSoteibi_Day      '発注想定日(日)
    Dim xHatchuSoteibi_WeekDay  '発注想定日(曜日)

    '発注想定日を年月日に分割
    Call csConvertDateToYMD(apstrReqHatchuSoteibi,xHatchuSoteibi_Year,xHatchuSoteibi_Month,xHatchuSoteibi_Day)
    '発注想定日(曜日)
    xHatchuSoteibi_WeekDay = WeekdayName(WeekDay(apstrReqHatchuSoteibi), True)
    '発注想定日(表示用)
    apHatchuSoteibiForDisplay = xHatchuSoteibi_Year & "年" & xHatchuSoteibi_Month & "月" & xHatchuSoteibi_Day & "日(" & WeekdayName(WeekDay(apstrReqHatchuSoteibi), True) & ")"

End Sub

'************************************************************************
'*  関数名      : afGetHyojijunMeisho
'*  機能概要    : 表示順名称、表示順SQL取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 14. 5.14 新規作成 by安田
'************************************************************************
Function afGetHyojijunMeisho()
    Dim xSql
	Dim xParameterList
	Dim xTempCnt
    Dim xReturnValue

    afGetHyojijunMeisho = False

	Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "      MNT.表示順CD "
    xSql = xSql & "    , MNT.表示順名称  "
    xSql = xSql & "    , MNT.表示順SQL  "
    xSql = xSql & "FROM "
    xSql = xSql & "    MNT_発注入力表示順 AS MNT  "
    xSql = xSql & "WHERE "
    xSql = xSql & "    MNT.企業CD In(0, ?) "

	Call xParameterList.AddNumeric(Session("wk_ComCd"), 8, 0)   '企業CD…Number(8,0)

	xReturnValue = cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, aparrHyojijun, "afGetHyojijunMeisho(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Set xParameterList = Nothing
	Select Case xReturnValue
	Case SQL_NG
        apintDefault_ErrCd = P_CON_DEFAULT_ERRCD_SQLERROR
        Exit Function
	Case SQL_DATA_NONE
        '発注入力表示順マスタが登録されていません。
        apintDefault_ErrCd = P_CON_DEFAULT_ERRCD_HYOJIJUN_SELECT_NODATA
        Exit Function
	Case SQL_SUCCESS
		apintHyojiJun       = aparrHyojijun(0,0)
		apHyojijunSql	    = aparrHyojijun(2,0)  '表示順SQL
        afGetHyojijunMeisho = True
	End Select

End Function


'************************************************************************
'*  関数名      : afGetNouhinbiLabel
'*  機能概要    : 発注条件部「納品日」置換ﾗﾍﾞﾙの取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 14. 5.14 新規作成 by安田
'************************************************************************
Function afGetNouhinbiLabel()
   	Dim xSql
	Dim xParameterList
	Dim xNouhinDayCnt
	Dim xNouhinDayTbl()
	afGetNouhinbiLabel = false
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " 置換ﾗﾍﾞﾙ"
	xSql = xSql & " FROM MNT_特別ﾗﾍﾞﾙ置換"
	xSql = xSql & " WHERE 企業区分 = ?"
	xSql = xSql & " AND   企業CD   = ?"
	Call xParameterList.AddNumeric(apstrComType, 1, 0)				'利用者区分:Numeric(1, 0)
	Call xParameterList.AddNumeric(Session("wk_ComCd"), 8, 0)       '企業CD…Number(8,0)
	xSql = xSql & " AND   元ﾗﾍﾞﾙ = '納品日'"

	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xNouhinDayCnt, xNouhinDayTbl, "afGetNouhinbiLabel(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)

	Case SQL_NG
		Set xParameterList = Nothing
		apintDefault_ErrCd = P_CON_DEFAULT_ERRCD_SQLERROR
        Exit Function
	Case SQL_DATA_NONE
		Set xParameterList = Nothing
		apNouhinDateLbl = "納品日"
	Case Else
		Set xParameterList = Nothing
		apNouhinDateLbl = xNouhinDayTbl(0, 0)
	End Select
	
	afGetNouhinbiLabel = true
End Function

'************************************************************************
'*  関数名      : afGetCurrentTime
'*  機能概要    : 現在時刻を取得
'*  引数        : ByRef rCurrentTime：現在時刻(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 14. 5.14 新規作成 by安田
'************************************************************************
Function afGetCurrentTime(ByRef rCurrentTime)
    Dim xSql

    afGetCurrentTime = False

    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "      CONVERT(VARCHAR,GETDATE(),111) + ' ' + CONVERT(VARCHAR, GETDATE(), 108) AS 現在時刻 "

    Select Case cfGetSearchData_Param(xSql, Nothing, rCurrentTime, "afGetCurrentTime(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG,SQL_DATA_NONE
        apintDefault_ErrCd = P_CON_DEFAULT_ERRCD_SQLERROR
    Case SQL_SUCCESS
        afGetCurrentTime = True
    End Select

End Function




Function afGetSaidaiKensu()
'************************************************************************
'*  関数名      : afGetSaidaiKensu
'*  機能概要    : 明細表示項目取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14. 5.14 新規作成 by安田
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempList()
	
	afGetSaidaiKensu = False
	Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "      TOP 1 発注入力表示件数 "
    xSql = xSql & "FROM "
    xSql = xSql & "    M_発注表示件数  "
    xSql = xSql & "WHERE "
    xSql = xSql & "    企業CD IN (0, ?) "
    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '企業CD
    xSql = xSql & "ORDER BY "
    xSql = xSql & "    企業CD DESC "

	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempList, "afGetSaidaiKensu(meisai_vbs.asp)",apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
        apintDefault_ErrCd = P_CON_DEFAULT_ERRCD_SQLERROR
	Case SQL_DATA_NONE
        apMaxDisplayCount = Clng(10000)
		afGetSaidaiKensu = True
	Case Else
		'SQL_SUCCESS
		apMaxDisplayCount = Clng(xTempList(0,0))
		afGetSaidaiKensu = True
	End Select
	Set xParameterList = Nothing
	
End Function



'************************************************************************
'*  関数名      : afSetRequestValue
'*  機能概要    : 引き継ぎ値を変数にセットする
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 14. 5.14 新規作成 by安田
'************************************************************************
Function afSetRequestValue()
    '◆ﾊﾟﾀｰﾝ1：店舗ログイン時 
    '◆ﾊﾟﾀｰﾝ2：本部ログイン時
    Dim xH_HatchuHohoKanri()

    afSetRequestValue = False

    If apstrwkComType = CON_TENPO Then
        '◆ﾊﾟﾀｰﾝ1：店舗ログイン時 かつ メニューから直接起動時
        apintReqTenpoCd                             = CInt(Session("Wk_BrcCd"))         '店舗コード
        apintTenpoCD                                = CInt(Session("Wk_BrcCd"))         '店舗コード
        apstrReqWorkCreateDateTime_THF100           = ""                                 '発注状況一覧ﾜｰｸ作成日時→一覧から遷移しないから空白(※仕入先Selectで必要)
        Call afHyouji_Tenpo(apintTenpoIndex)

	Else
		apintReqTenpoCd = 0
		apintTenpoCD = cfGetTenpoCd_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrReqHatchuSoteibi, aplngLogonKigyoCd, 1, apblnConst_DebugMode)	'店舗コード
        apintTenpoIndex = 0
        apstrReqWorkCreateDateTime_THF100           = ""                                 '発注状況一覧ﾜｰｸ作成日時→一覧から遷移しないから空白(※仕入先Selectで必要)
    End If


    afSetRequestValue = True
End Function


Sub afHyouji_Tenpo(ByRef vintTenpoIndex)
'************************************************************************
'*  関数名      : function afHyouji_TenpovintTenpoIndex()
'*  機能概要    : 店舗Index取得
'*  引数        : vintTenpoIndex:店舗Index(OUT)
'*  戻り値      : True:成功 False:失敗
'*  備考        :
'*  更新履歴    : Rev 14. 5. 14 新規作成 by 安田
'************************************************************************	

	Dim xParameterList
	Dim xListCnt
	Dim xSql
	Dim xintResult
	Dim xTenpoListTbl()

	Set xParameterList = New ParameterList

    xSql = ""
    xSql = "SELECT"
	xSql = xSql & " WK_店舗.表示順"
	xSql = xSql & " FROM [M_店舗]"
	xSql = xSql & " INNER JOIN "
	xSql = xSql & "("
	xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrReqHatchuSoteibi, aplngLogonKigyoCd, "0", xParameterList)
	xSql = xSql & ") AS WK_店舗"
	xSql = xSql & "  ON WK_店舗.企業CD = ? "
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	'企業CD…Numeric(8, 0)
	xSql = xSql & " AND WK_店舗.店舗CD = ? "
	Call xParameterList.AddNumeric(aplngLogonTempoCd, 4, 0)	'店舗CD…Numeric(8, 0)

	'SQL実行
	xintResult = cfMkArraySearchData_Param(xSql, xParameterList, xListCnt, xTenpoListTbl, "afHyouji_Tenpo(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
		
	Select Case xintResult
		Case SQL_NG
			Set xParameterList = Nothing
			apintDefault_ErrCd = P_CON_DEFAULT_ERRCD_SQLERROR
			Exit Sub
		Case  SQL_DATA_NONE,SQL_DATA_DEL
			'データ無し処理
			Set xParameterList = Nothing
			apintDefault_ErrCd = P_CON_DEFAULT_ERRCD_TENPO_SELECT_NODATA
			Exit Sub
	End Select
	
	vintTenpoIndex = xTenpoListTbl(0, 0)
	Set xParameterList = Nothing
End Sub

'************************************************************************
'*  関数名      : afGet_FcKubun
'*  機能概要    : FC区分を取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*              : Rev 14. 9.9  新規作成 by 末永
'*              : Rev 15.4.10  FC店舗ログイン時に大分類が正しく表示されない不具合対応 by tamura
'************************************************************************
Function afGet_FcKubun()
    Dim xSql
	Dim xParameterList
    Dim xReturnValue

    afGet_FcKubun = False
	Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & " SELECT "
    xSql = xSql & " 真FC区分 "
    xSql = xSql & " FROM "
    xSql = xSql & " M_店舗 WITH (NOLOCK) "
    xSql = xSql & " WHERE 企業CD = ? "
    xSql = xSql & " AND 店舗CD = ? "
	Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '企業CD:Numeric(8, 0)
	Call xParameterList.AddNumeric(Session("Wk_BrcCd"), 4, 0)	'店舗CD:Numeric(4, 0)
	xReturnValue = cfGetSearchData_Param(xSql, xParameterList, apintTenpoFcKubun, "afGet_FcKubun(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Set xParameterList = Nothing
	Select Case xReturnValue
	Case SQL_NG,SQL_DATA_NONE
        apintDefault_ErrCd = P_CON_AJAX_RESULT_ERROR
        Exit Function
	Case SQL_SUCCESS
    	afGet_FcKubun = True
	End Select

End Function

%>

