<!-- meisai_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'■変数宣言
	Dim apdateTaishoKikan		    '対象期間
	Dim apblnIsError				'エラー区分
	
	Dim aparrHaiso_Pattern()		'配送ﾊﾟﾀｰﾝリスト配列
	Dim apintHaiso_PatternCnt	    '配送ﾊﾟﾀｰﾝリスト配列件数
	Dim apstrHaiso_PatternCdJoin    '配送ﾊﾟﾀｰﾝCD結合文字列(引継用)
	Dim apstrHaiso_PatternNmJoin    '配送ﾊﾟﾀｰﾝ名称結合文字列(引継用)
	
	Dim aparrHaisoBumonIdx()		'配送部門表示順配列
	Dim apintHaisoBumonIdxCnt	    '配送部門表示順配列件数

	Dim apstrSysDate                'システム日付(YYYY/MM/DD)

Sub asInitialize_Meisai()
'************************************************************************
'*  関数名      : Function asInitialize_Meisai()
'*  機能概要    : 明細検索・表示画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 14.05.09 新規作成 by 内田
'************************************************************************
	
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
    Dim xIdx

	'--------------------------------------------------
	'変数初期化処理
	'--------------------------------------------------
	apdateTaishoKikan		    = cfSetDatetime()
	apblnIsError				= False
	
	'--------------------------------------------------
	'セレクトボックス・検索レイヤー用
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
	
	'--------------------------------------------------
	'ログイン店舗が本部or配送センターかのチェックを行う。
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
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "asInitialize_Meisai(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintDefault_ErrCd = 99
		Set xParameterList = Nothing
		Exit Sub
	Case SQL_DATA_NONE
		Call csOutputSqlLogError_Param("asInitialize_Meisai(meisai_vbs.asp):SQL_DATA_NONE", xSql, xParameterList)
		apintDefault_ErrCd = 4
		Set xParameterList = Nothing
		Exit Sub
	Case Else
		'SQL_SUCCESS
	End Select

    xParameterList.Clear()

    '配送基本設定済みチェックを行う(M_配送部門用配送基本2014に登録がない先の場合はエラーとする)
	'SQL文
	xSql = ""
	xSql = xSql & "SELECT TOP 1 * "
	xSql = xSql & " FROM [M_配送部門用配送基本2014]"
	xSql = xSql & " WHERE [企業CD] = ? "
'	xSql = xSql & "   AND [配送部門CD] = ? "
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD:Numeric(8, 0)
'	Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)			'店舗CD:Numeric(4, 0)

	'SQL実行
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "asInitialize_Meisai(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintDefault_ErrCd = 99
		Set xParameterList = Nothing
		Exit Sub
	Case SQL_DATA_NONE
		Call csOutputSqlLogError_Param("asInitialize_Meisai(meisai_vbs.asp):SQL_DATA_NONE", xSql, xParameterList)
		apintDefault_ErrCd = 6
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

	'店舗リストの存在チェック
	If Not cfIsExistChikuList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, G_CON_TENPO_KBN_ALL, apstrKitenDay, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 5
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
	xSql = xSql & "   AND [配送部門CD] = 0 "
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD:Numeric(8, 0)
	xSql = xSql & "UNION "
	xSql = xSql & "SELECT "
	xSql = xSql & "      0 AS 配送部門CD "
	xSql = xSql & "     ,0 "
	xSql = xSql & "     ,'基本配送' "
	xSql = xSql & "UNION "
	xSql = xSql & "SELECT "
	xSql = xSql & "      99999 AS 配送部門CD "
	xSql = xSql & "     ,99999 "
	xSql = xSql & "     ,'全配送' "
	xSql = xSql & "UNION "
	xSql = xSql & "SELECT "
	xSql = xSql & "      -999 AS 配送部門CD "
	xSql = xSql & "     ,-999 "
	xSql = xSql & "     ,'選択無し' "
    xSql = xSql & " ORDER BY [配送部門CD],[配送ﾊﾟﾀｰﾝCD]"
    
	'SQL実行
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, apintHaiso_PatternCnt, aparrHaiso_Pattern, "asInitialize_Meisai(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintDefault_ErrCd = 99
		Set xParameterList = Nothing
		Exit Sub
	Case Else
		'SQL_SUCCESS
		For xIdx = 0 To UBound(aparrHaiso_Pattern, 2)
		    If xIdx = 0 Then
		        apstrHaiso_PatternCdJoin = aparrHaiso_Pattern(1, xIdx)
		        apstrHaiso_PatternNmJoin = aparrHaiso_Pattern(2, xIdx)
		    Else
		        apstrHaiso_PatternCdJoin = apstrHaiso_PatternCdJoin & "," & aparrHaiso_Pattern(1, xIdx)
		        apstrHaiso_PatternNmJoin = apstrHaiso_PatternNmJoin & "," & aparrHaiso_Pattern(2, xIdx)
		    End If
		Next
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
	    Select Case cfMkArraySearchData_Param(xSql, xParameterList, apintHaisoBumonIdxCnt, aparrHaisoBumonIdx, "asInitialize_Meisai(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	    Case SQL_NG
		    apintDefault_ErrCd = 99
		    Set xParameterList = Nothing
		    Exit Sub
	    Case Else
		    'SQL_SUCCESS
		    xLoginHaisoBumonIdx = aparrHaisoBumonIdx(2, 0)
	    End Select
    End If
	
End Sub
%>
