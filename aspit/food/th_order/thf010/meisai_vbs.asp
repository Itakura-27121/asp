<!-- meisai_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'■変数宣言	
	'発注基本セレクトボックスの作成
	Dim aparrOrderBaseList()		'発注基本リスト配列
	Dim aparrOrderBaseListCnt		'発注基本リスト配列件数
	Dim apstrOederBaseList

	'表示順セレクトボックスの作成
	Dim aparrHyojiJunList()			'表示順リスト配列
	Dim aparrHyojiJunListCnt		'表示順リスト配列件数
	
	'コマンドボタン表示/非表示ﾌﾗｸﾞ
	Dim aparrItiranCmd				'発注状況一覧コマンドボタン表示/非表示
	Dim aparrInputCmd				'発注入力コマンドボタン表示/非表示
	Dim aparrWeekInputCmd			'週間発注入力コマンドボタン表示/非表示
	
	'表示データの判定
	Dim aparrOrderKanriList()		'発注方法管理ファイルデータ
	Dim aparrOrderKanriListCnt		'発注方法管理ファイル
	
	'発注想定日初期値
	Dim apstrSysDate				'発注想定日
	
	Dim apstrJokenFlag
	Dim apstrJokenFlag2
	
	'前画面からの引継変数
	Dim apBumonCheck

Sub asInitialize_Meisai()
'************************************************************************
'*  関数名      : Sub asInitialize_Meisai()
'*  機能概要    : 明細検索・表示画面の初期処理
'*  引数        : 
'*  備考        :
'*  更新履歴    : Rev 13.11.13 新規作成 by安田
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
    Dim xTempTenpoCD

    Call csCollectOperationLog("初期表示")
	'--------------------------------------------------
	'【thf010】前画面からの引継値を取得
	'--------------------------------------------------
	'部門チェックフラグ
	apBumonCheck	= Trim(Request("hidBumonCheck"))
	

	'--------------------------------------------------
	'【thf010】セレクトボックス・検索レイヤー用
	'--------------------------------------------------
	'決算日＆月度ﾌﾗｸﾞを取得
	If Not(afGetKessanDayGatsudoFlg(apintKessanDay, apintGatsudoFlg)) Then
		apintDefault_ErrCd = 1
		Exit Sub
	End If
	
	'月度開始日を取得
	Call csGetGetudo(cfSetDatetime, apintKessanDay, apintGatsudoFlg, apstrGatsudo)
	Call csGetGetudoDate(apstrGatsudo, apintKessanDay, apintGatsudoFlg, apstrKitenDay, apstrEndDay)
	
	'表示店舗一覧のマスタテーブルをチェック
	If Not cfCheckSelectBoxMaster_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 2
		Exit Sub
	End If
		
	'店舗リストの存在チェック
	If Not cfIsExistTenpoList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 2
		Exit Sub
	End If

	'科目リストの存在チェック
	If Not cfIsExistKamokuList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, _
		G_CON_KAMOKU_SELECT_SUMMARY_KUBUN_NOT_SUM, G_CON_KAMOKU_SELECT_COST_KUBUN_ALL, G_CON_KAMOKU_SELECT_DISPLAY_GYOMU_KUBUN_ALL_GYOMU, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 3
		Exit Sub
	End If
	
		
	'発注基本マスタの取得
	If Not asInitialize_HatyuKihonCheck() Then
		Exit Sub
	End If
	
	'発注分類の存在チェック
    If apstrwkComType = CON_TENPO Then
        xTempTenpoCD = aplngLogonTempoCd
    Else
        xTempTenpoCD = ""
    End If
      If Not cfIsExistHacchuBunruiHacchuList_Param(xTempTenpoCD, "","","",0, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 6
		Exit Sub
	End If
	
	'発注想定日の設定
	asInitialize_HatyuDay()

End Sub
%>

<%
Function asInitialize_HatyuKihonCheck()
'************************************************************************
'*  関数名      : Sub asInitialize_HatyuKihonCheck()
'*  機能概要    : 発注基本マスタの取得
'*  引数        : 
'*  備考        :
'*  更新履歴    : Rev 13.11.13 新規作成 by安田
'*              : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xIdx
	Dim xPara
    Dim xResultCode
    	
	asInitialize_HatyuKihonCheck = False
	
	Set xParameterList = New ParameterList
	
	'SQL文
	xSql = ""
	xSql = xSql & " SELECT "
	xSql = xSql & " 		 発注分類表示内容_選択なし "
	xSql = xSql & " 		,発注分類表示内容_未登録 "
	xSql = xSql & "			,発注分類表示内容_全食材 "
	xSql = xSql & "			,発注分類表示制御使用ﾌﾗｸﾞ_部門 "
	xSql = xSql & "			,複数部門発注機能 "
	xSql = xSql & "			,店舗設定許可 "
	xSql = xSql & "			,週間発注での切替曜日 "
	xSql = xSql & "			,週間発注での基点曜日 "
	xSql = xSql & "			,明細自動表示 "
	xSql = xSql & "			,前週実績表示 "
	xSql = xSql & "			,表示検索項目_発注分類 "
	xSql = xSql & "			,表示検索項目_仕入先 "
	xSql = xSql & "			,表示検索項目_配送ﾊﾟﾀｰﾝ "
	xSql = xSql & "			,表示検索項目_食材大分類 "
	xSql = xSql & "			,表示検索項目_食材中分類 "
	xSql = xSql & "			,表示検索項目_食材ｺｰﾄﾞ "
	xSql = xSql & "			,表示検索項目_食材名称 "
	xSql = xSql & "			,科目指定 "
	xSql = xSql & " FROM "
	xSql = xSql & "			M_発注ｺﾝﾄﾛｰﾙ "
	xSql = xSql & " WHERE "
	xSql = xSql & "			企業CD = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)

	'SQL実行

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, aparrOrderBaseListCnt, aparrOrderBaseList, "asInitialize_HatyuKihonCheck(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
		apintDefault_ErrCd = 4
		Set xParameterList = Nothing
		Exit Function
    Case Else
        'SQL_NG
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
		Set xParameterList = Nothing
		Exit Function
    End Select

	'SQL_SUCCESS
	Set xParameterList = Nothing
	for xIdx = 0 to  P_CON_KANRI_SEARCH_SYOKUZAI_NAME
		If xIdx = 0 Then
			xPara = aparrOrderBaseList(xIdx,0)
		Else
			xPara = xPara & "," & aparrOrderBaseList(xIdx,0) 
		End If
	next
	apstrOederBaseList = xPara
	
	asInitialize_HatyuKihonCheck = True
	
End Function
%>

<%
Sub asInitialize_HatyuDay()
'************************************************************************
'*  関数名      : Sub asInitialize_HatyuDay()
'*  機能概要    : 発注想定日の設定
'*  引数        : 
'*  備考        :
'*  更新履歴    : Rev 13.11.13 新規作成 by安田
'*              : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xarrHatyuDayListCnt
	Dim xarrHatyuDayList()
	Dim xstrSysTime
    Dim xResultCode
    	
	'ｼｽﾃﾑ日付取得
    apstrSysDate = left(cfSetDatetime(),10)
    xstrSysTime  = Mid(cfSetDatetime(),12,5)
	
	Set xParameterList = New ParameterList
	
	'SQL文
	xSql = ""
	xSql = "SELECT "
	xSql = xSql & " [発注日切替時間]"
	xSql = xSql & " FROM [M_ｺﾝﾄﾛｰﾙ]"
	xSql = xSql & " WHERE ID = 1 "

	'SQL実行
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xarrHatyuDayListCnt, xarrHatyuDayList, "asInitialize_HatyuDay(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
	    If xstrSysTime < xarrHatyuDayList(0,0) Then
		    //発注想定日をシステム日付-1日する
		    apstrSysDate = Datepart("yyyy",Dateadd("d",-1,apstrSysDate)) & "/" & right("0" & Datepart("m",Dateadd("d",-1,apstrSysDate)),2)& "/" & right("0" & Datepart("d",Dateadd("d",-1,apstrSysDate)),2)
	    End If
    Case SQL_DATA_NONE
		apintDefault_ErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
		Set xParameterList = Nothing
		Exit Sub
    Case Else
        'SQL_NG
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
		Set xParameterList = Nothing
		Exit Sub
    End Select

	Set xParameterList = Nothing
	
	'表示順セレクトボックスの作成
	asInitialize_HyojiJun()
	
End Sub
%>

<%
Sub asInitialize_HyojiJun()
'************************************************************************
'*  関数名      : Sub asInitialize_HyojiJun()
'*  機能概要    : 表示順セレクトボックスの作成
'*  引数        : 
'*  備考        :
'*  更新履歴    : Rev 13.11.13 新規作成 by安田
'*              : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
    Dim xResultCode
	
	Set xParameterList = New ParameterList
	
	'SQL文
	xSql = ""
	xSql = xSql & "SELECT "
	xSql = xSql & " 	  表示順CD "
	xSql = xSql & " 	 ,表示順名称 "
	xSql = xSql & " FROM  MNT_発注入力表示順 "
	xSql = xSql & " WHERE 企業CD = ? "
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
	xSql = xSql & "    OR 企業CD = 0 "
	xSql = xSql & "	ORDER BY 企業CD DESC,表示順CD "
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, aparrHyojiJunListCnt, aparrHyojiJunList, "asInitialize_HyojiJun(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
		apintDefault_ErrCd = 5
		Set xParameterList = Nothing
		Exit Sub
    Case Else
        'SQL_NG
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
		Set xParameterList = Nothing
		Exit Sub
    End Select

	'SQL_SUCCESS
	Set xParameterList = Nothing
	'コマンドボタン表示可否の設定
	asInitialize_Command()
End Sub
%>

<%
Sub asInitialize_Command()
'************************************************************************
'*  関数名      : Sub asInitialize_Command()
'*  機能概要    : コマンドボタン表示可否の設定
'*  引数        : 
'*  備考        : 
'*  更新履歴    : Rev 13.11.13 新規作成 by安田
'*              : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 18.5.21  No.18_027 【ウオクニ】小分け可否設定、発注入力画面のPHP対応(s-845、s-857) by 鈴木
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xarrList()
	Dim xaparrListCnt
    Dim xResultCode
	
	'▼▼▼▼▼発注状況一覧▼▼▼▼▼
	Set xParameterList = New ParameterList
	xSql = "" 
	xSql = xSql & " SELECT "
	xSql = xSql & " 		表示ﾌﾗｸﾞ "
	xSql = xSql & "  FROM "
	xSql = xSql & " 		M_未使用PGﾒﾆｭｰ "
	xSql = xSql & "  WHERE "
	xSql = xSql & " 		企業CD = ? "
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
	xSql = xSql & "  AND	ﾕｰｻﾞID = ? "
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)
    If Right(SESSION("PROCID"), 1) = "p" Then
        xSql = xSql & "  AND	LinkURL = '../th_order/thf10p/default.asp'"
    Else
	    xSql = xSql & "  AND	LinkURL = '../th_order/thf100/default.asp'"
    End If

	'SQL実行
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xaparrListCnt, xarrList, "asInitialize_Command(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		If CLng(xarrList(0,0)) = 0 Then
			'表示ﾌﾗｸﾞ = 0 → 非表示
				aparrItiranCmd = False
		Else
			'表示ﾌﾗｸﾞ = 1 → 表示
			aparrItiranCmd = True
		End If		
    Case SQL_DATA_NONE
		'データなし → 表示
		aparrItiranCmd = True
    Case Else
        'SQL_NG
		apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
		Set xParameterList = Nothing
		Exit Sub
    End Select

	
	'▼▼▼▼▼▼発注入力▼▼▼▼▼▼
	xParameterList.Clear()
	
	xSql = "" 
	xSql = xSql & " SELECT "
	xSql = xSql & " 		表示ﾌﾗｸﾞ "
	xSql = xSql & "  FROM "
	xSql = xSql & " 		M_未使用PGﾒﾆｭｰ "
	xSql = xSql & "  WHERE "
	xSql = xSql & " 		企業CD = ? "
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
	xSql = xSql & "  AND	ﾕｰｻﾞID = ? "
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)
    If Right(SESSION("PROCID"), 1) = "p" Then
        xSql = xSql & "  AND	LinkURL = '" & LOAD_MAPPATH_2 & "/food/hacchu/thf020'"
    Else
	    xSql = xSql & "  AND	LinkURL = '../th_order/thf020/default.asp'"
    End If

	'SQL実行
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xaparrListCnt, xarrList, "asInitialize_Command(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		If CLng(xarrList(0,0)) = 0 Then
			'表示ﾌﾗｸﾞ = 0 → 非表示
			aparrInputCmd = False
		Else
			'表示ﾌﾗｸﾞ = 1 → 表示
			aparrInputCmd = True
		End If	

    Case SQL_DATA_NONE
		'データなし → 表示
		aparrInputCmd = True
    Case Else
        'SQL_NG
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
		Set xParameterList = Nothing
		Exit Sub
    End Select

	
	'▼▼▼▼▼週間発注入力▼▼▼▼▼
	xParameterList.Clear()
	
    If Right(SESSION("PROCID"), 1) = "p" Then
        '現時点で発注条件設定はPHP発注入力とASP週間発注入力に同時対応不可
        aparrWeekInputCmd = False
    Else
	    xSql = "" 
	    xSql = xSql & " SELECT "
	    xSql = xSql & " 		表示ﾌﾗｸﾞ "
	    xSql = xSql & "  FROM "
	    xSql = xSql & " 		M_未使用PGﾒﾆｭｰ "
	    xSql = xSql & "  WHERE "
	    xSql = xSql & " 		企業CD = ? "
		    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
	    xSql = xSql & "  AND	ﾕｰｻﾞID = ? "
		    Call xParameterList.AddVarchar(apstrLogonUserId, 8)
	    xSql = xSql & "  AND	LinkURL = '../th_order/thf110/default.asp'"

	    'SQL実行
        xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xaparrListCnt, xarrList, "asInitialize_Command(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
        Select Case xResultCode
        Case SQL_SUCCESS
		    'SQL_SUCCESS
		    If CLng(xarrList(0,0)) = 0 Then
			    '表示ﾌﾗｸﾞ = 0 → 非表示
			    aparrWeekInputCmd = False
		    Else
			    '表示ﾌﾗｸﾞ = 1 → 表示
			    aparrWeekInputCmd = True
		    End If	
        Case SQL_DATA_NONE
		    'データなし → 表示
		    aparrWeekInputCmd = True
        Case Else
            'SQL_NG
		    apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
		    Set xParameterList = Nothing
		    Exit Sub
        End Select
    End If
	
	Set xParameterList = Nothing

End Sub
%>
