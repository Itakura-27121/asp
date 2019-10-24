<!-- default_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default_vbs.asp
'*  機能概要    : このプログラムの全画面共通VBScript
'*  備考        : 
'*  更新履歴    : Rev 15.2.19 新規作成 by末永
'*              : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
    
    '■変数宣言
    'エラーコード
    Dim apintDefault_ErrCd
    apintDefault_ErrCd = 0
    '　⇒マスタ不備やDB接続不可等、処理を継続できないようなエラーの場合に利用
    '　　（登録処理エラー等の場合は各画面にて）
    
    '処理モード
    Dim apintDefault_ShoriMode
    '　⇒実行処理、画面表示の制御に利用
    
    
    '■変数宣言(セレクト・レイヤ向け)
    ' ⇒企業ログイン時の共通セレクトボックスで使用する変数
    ' ⇒不要な場合は削除してください
    Dim apstrKitenDay               '基点日
    Dim apstrGatsudo                '月度
    Dim apstrEndDay                 '月度終了日

    Dim apstrZaikoKanriKikanFrom	'在庫管理期間From
    Dim apstrZaikoKanriKikanTo		'在庫管理期間To
    
    
    
Sub asInitialize_Default()
'************************************************************************
'*  関数名      : Sub asInitialize_Default()
'*  機能概要    : 画面表示制御
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.2.19 新規作成 by末永
'************************************************************************
    
    
    '--------------------------------------------------
    ' セッション処理
    '--------------------------------------------------
    'セッションの値設定
    Call cfSessionSet
    'セッションチェック
    If Not cfValidateSessionConnection() Then
        Response.End()
    End If
    '現在ユーザがこの画面を使用可能でなければエラー画面に遷移する
    Call csCheckUseFunction(SESSION("PROCID"))
    
    '--------------------------------------------------
    ' デバッグモード向け共通処理呼出
    '--------------------------------------------------
    Call csCollectDebugInformation(apblnConst_DebugMode, apDebugInformation)
    
    
    '--------------------------------------------------
    ' 処理モード設定
    '--------------------------------------------------
    apintDefault_ShoriMode    = P_CON_SHORI_MODE_NYUSHUKKO

    '前画面からの引継値が存在する場合は取得
    If Trim(CStr(Request("hidShoriMode"))) <> "" Then
        apintDefault_ShoriMode = CInt(Trim(CStr(Request("hidShoriMode"))))
    End If
    

    
    '--------------------------------------------------
    ' 画面表示前処理実行
    '--------------------------------------------------
    'DB接続
    If cfConnectDatabase Then
        '表示タイトル設定
        Select Case apintDefault_ShoriMode
            Case P_CON_SHORI_MODE_ZAIKOKAITEN
                apstrTitle = "在庫照会（在庫回転期間）"
                P_CON_SUB_TITLE_NO = 0
            Case P_CON_SHORI_MODE_LOSSRATE
                apstrTitle = "在庫照会（ロス率）"
                P_CON_SUB_TITLE_NO = 1
            Case P_CON_SHORI_MODE_NYUSHUKKO
                apstrTitle = "在庫照会（入出庫一覧）"
                P_CON_SUB_TITLE_NO = 2
        End Select
		
		apstrSubTitle = cfGetSubTitle(P_CON_SUB_TITLE_ID, P_CON_SUB_TITLE_NO, apstrLogName, apblnConst_DebugMode)


		'--------------------------------------------------
		'共通変数初期化処理
		'--------------------------------------------------
		
		apintMeisaiGyoKbn			= csLoadCookie("rdoMeisaiGyoKbn",P_CON_KBN_MEISAI_GYO_TENPOBUMON)
		apintMeisaiValueKbn			= csLoadCookie("rdoMeisaiValueKbn",P_CON_KBN_MEISAI_VALUE_MONEY)
		apstrShokuzaiCodeFrom      = ""
		apstrShokuzaiCodeTo        = ""
		apstrShokuzaiCode          = ""
		apintShokuzaiCodeMethod    = G_CON_SHITEI_METHOD_VALUE
		apstrShokuzaiName          = ""

		apintKijunTenpo				= ""
		apintKijunBumon				= ""
		apdateKijun					= cfFormatDateYMD(Now)

		apdateTargetDateFrom        = ""
		apdateTargetDateTo          = cfFormatDateYMD(DateAdd("d", -1, Now))
		apintDisplayCount           = P_CON_MAX_COUNT_DEFAULT
		apblnIsError                = False

		If apstrWkComType = CON_TENPO Then
			'店舗ログイン時は店舗CDのIdxを取得
			If Not afGetTenpoIdx(apintLogonTenpoCd) Then
				apintDefault_ErrCd = 99
				Call asCreateHtml_Default()
				Exit Sub
			End If
		End If

		'決算日＆月度ﾌﾗｸﾞを取得
		If Not(afGetKessanDayGatsudoFlg(apintKessanDay, apintGatsudoFlg, aplngLogonKigyoCd)) Then
			Call asCreateHtml_Default()
			Exit Sub
		End If
	    
		'月度開始日を取得
		Call csGetGetudo(cfSetDatetime, apintKessanDay, apintGatsudoFlg, apstrGatsudo)
		Call csGetGetudoDate(apstrGatsudo, apintKessanDay, apintGatsudoFlg, apstrKitenDay, apstrEndDay)
	    		
	    '在庫管理期間の取得
        If Not afGetZaikoKikan(apstrZaikoKanriKikanFrom, apstrZaikoKanriKikanTo) Then
			Call asCreateHtml_Default()
			Exit Sub
        End If
        
		'表示店舗一覧のマスタテーブルをチェック
		If Not cfCheckSelectBoxMaster_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apblnConst_DebugMode) Then
			apintDefault_ErrCd = 2
			Call asCreateHtml_Default()
			Exit Sub
		End If
	    
		'ログインユーザが本機能を利用可能かチェック
	    
	    '在庫ｺﾝﾄﾛｰﾙﾏｽﾀの存在チェック
		If Not afExistZaikoControlMaster(aplngLogonKigyoCd) Then 
			Call asCreateHtml_Default()
			Exit Sub
		End If	    
		'棚卸実施区分を取得
		If Not afGetZaikoControlMaster(aplngLogonKigyoCd) Then 
			Call asCreateHtml_Default()
			Exit Sub
		End If

	    
		'対象期間From日,To日の取得(在庫回転期間用)
		Call csGetGetudo(DateAdd("d",-1,cfSetDatetime), apintKessanDay, apintGatsudoFlg, apstrGatsudo_PreviousDay)
		Call csGetGetudoDate(apstrGatsudo_PreviousDay, apintKessanDay, apintGatsudoFlg, apdateTargetDateFrom, "") 

        '処理モードによって行う処理を制御
        Select Case apintDefault_ShoriMode
            Case P_CON_SHORI_MODE_ZAIKOKAITEN
                '明細検索・表示画面の表示前処理を実行
                Call csCollectOperationLog("初期表示(在庫回転期間)")
                asInitialize_Meisai()
			Case P_CON_SHORI_MODE_LOSSRATE
				Call csCollectOperationLog("初期表示(ロス率)")
                asInitialize_LossRate()
			Case P_CON_SHORI_MODE_NYUSHUKKO
                Call csCollectOperationLog("初期表示(入出庫一覧)")
				asInitialize_NyuShukko()
            '※処理モードが増えた場合はCase句を増やしてください
            '※処理モードが減った場合はCase句を減らしてください
            '※処理モードが１つでも、Select判定は残してください
        End Select
		
        'DB接続解除
        Call cfCloseDatabase
        
    Else
        'DB接続エラー
        apintDefault_ErrCd = 99
    End If
    
    '--------------------------------------------------
    ' HTML生成処理実行
    '--------------------------------------------------
    Call asCreateHtml_Default()
    
End Sub


Function afGetKessanDayGatsudoFlg(ByRef rintKessanDay, ByRef rintGatsudoFlg, ByVal vlngKigyoCd)
'************************************************************************
'*  関数名      : Function afGetKessanDayGatsudoFlg
'*  機能概要    : 決算日と月度ﾌﾗｸﾞを取得
'*  引数        : ByRef rintKessanDay  : 決算日(OUT)
'*              : ByRef rintGatsudoFlg : 月度ﾌﾗｸﾞ(OUT)
'*				: ByVal vlngKigyoCd
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.2.19 新規作成 by末永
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
    xSql = "SELECT"
    xSql = xSql & " [M_企業].[決算日]"
    xSql = xSql & ",[M_企業].[月度ﾌﾗｸﾞ]"
    xSql = xSql & " FROM [M_企業]"
    xSql = xSql & " WHERE [M_企業].[企業CD] = ?"
    Call xParameterList.AddNumeric(vlngKigyoCd, 8, 0)         '企業CD:Numeric(8, 0)

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetKessanDayGatsudoFlg(search_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        rintKessanDay     = CInt(xTempTbl(0,0))
        rintGatsudoFlg    = CInt(xTempTbl(1,0))
        afGetKessanDayGatsudoFlg = True
    Case SQL_DATA_NONE
        Call csOutputSqlLogError_Param("afGetKessanDayGatsudoFlg(default_vbs.asp):SQL_DATA_NONE", xSql, xParameterList)
        apintDefault_ErrCd = 1
    Case Else
        'SQL_NG
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
    End Select

    Set xParameterList = Nothing
    
End Function



Function afGetMessage(ByVal vErrorCode)
'************************************************************************
'*  関数名      : Function afGetMessage
'*  機能概要    : エラーメッセージを取得
'*  引数        : ByVal vErrorCode : エラーコード(IN)
'*  戻り値      : エラーメッセージ
'*  備考        :
'*  更新履歴    : Rev 15.2.19 新規作成 by末永
'************************************************************************
    Dim xMessage
    
    Select Case vErrorCode
    Case 0
        xMessage = ""
    Case 1
        xMessage = Replace(MSG_INF005, "{0}", "企業")
    Case 2
        xMessage = Replace(MSG_INF005, "{0}", "店舗")
    Case 3
        xMessage = Replace(MSG_INF005, "{0}", "業態")
    Case 4
        xMessage = Replace(MSG_INF005, "{0}", "企業仕入先")
    Case 5
        xMessage = Replace(MSG_INF005, "{0}", "地区")
	Case 6
	    xMessage = MSG_INF030
	Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
		xMessage = MSG_ERR001
	Case G_CON_RESULT_CODE_NG
		xMessage = MSG_ERR057
	Case Else
		xMessage = MSG_ERR001
    End Select
    
    afGetMessage = xMessage
    
End Function

Function afGetZaikoKikan(ByRef rFrom, ByRef rTo)
'************************************************************************
'*	関数名			: Function afGetZaikoKikan
'*	機能概要		: 在庫管理期間取得処理
'*	引数			: ByRef rFrom		:在庫管理期間From
'*					: ByRef rTo			:在庫管理期間To
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 14.10.22  新規作成 by 末永
'*                  : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
    Dim xResultCode
	Dim xstrZaikoShimeYM
	Dim xstrNextZaikoShimeDay
	afGetZaikoKikan = False

	If Not(afGetKessanDayGatsudoFlg(apintKessanDay, apintGatsudoFlg, aplngLogonKigyoCd)) Then
		Exit Function
	End If

	Set xParameterList = New ParameterList
	
	xSql = "SELECT "
	xSql = xSql & " LEFT(CONVERT(varchar, DATEADD(month, 1, [締年月] + '/01'), 111), 10)"
	xSql = xSql & " FROM [M_在庫ｺﾝﾄﾛｰﾙ] WITH (NOLOCK)"	
	xSql = xSql & " WHERE EXISTS "
    xSql = xSql & "(SELECT * FROM "
    xSql = xSql & "("
    xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, "0", "0", xParameterList)
    xSql = xSql & ") AS WK_店舗"
    xSql = xSql & " WHERE WK_店舗.企業CD = [M_在庫ｺﾝﾄﾛｰﾙ].[企業CD]"
    xSql = xSql & ")"  
    xSql = xSql & " AND IsNull([締年月], '') <> ''"
    'SQL実行
    xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, xstrZaikoShimeYM, "afGetZaikoKikan(default_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        '次回在庫締日取得・在庫管理対象期間、開始日取得
        Call csGetGetudoDate(xstrZaikoShimeYM, apintKessanDay, apintGatsudoFlg, rFrom, xstrNextZaikoShimeDay)

        '在庫管理対象期間、終了日取得
        Call csGetGetudoDate(Format(dateadd("m", 1, xstrNextZaikoShimeDay),"yyyy/mm/dd"), apintKessanDay, apintGatsudoFlg, xstrNextZaikoShimeDay, rTo)		

    Case SQL_DATA_NONE
        apintDefault_ErrCd = 6
		Set xParameterList = Nothing
		afGetZaikoKikan = False	
		Exit Function
    Case Else
        'SQL_NG
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
		Set xParameterList = Nothing
		afGetZaikoKikan = False
		Exit Function
    End Select

	Set xParameterList = Nothing
	
	afGetZaikoKikan = True
	
End Function

Function afGetTenpoIdx(ByVal vTenpoCd)
'************************************************************************
'*	関数名			: Function afGetTenpoIdx
'*	機能概要		: 店舗表示順取得処理
'*	引数			: ByRef vTenpoCd		:店舗CD
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 14.10.22  新規作成 by 末永
'*                  : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************

	Dim xSql
	Dim xTemp
	Dim xParameterList
    Dim xResultCode	
	afGetTenpoIdx = False
	
	Set xParameterList = New ParameterList
	xSql = ""
	xSql = xSql & "SELECT [表示順] FROM"
    xSql = xSql & "("
    xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, "", aplngLogonKigyoCd, "0", xParameterList)
    xSql = xSql & ") AS WK_店舗"
	xSql = xSql & " WHERE WK_店舗.店舗CD = ?"
	Call xParameterList.AddNumeric(vTenpoCd, 4, 0)		'店舗CD…Numeric(4, 0)

    xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, xTemp, "afGetTenpoIdx(default_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        apintLogonTenpoCdIdx = CLng(xTemp)
    Case SQL_DATA_NONE
		Set xParameterList = Nothing
		Exit Function
    Case Else
        'SQL_NG
		Set xParameterList = Nothing
		Exit Function
    End Select

	afGetTenpoIdx = True

End Function

%>
