<!-- kensaku_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : kensaku_vbs.asp
'*  機能概要    : 検索画面のVBScript
'*  備考        : 
'*  更新履歴    : Rev 16.2.4 新規作成 by 力久
'************************************************************************

Sub asInitialize_Kensaku()
'************************************************************************
'*  関数名      : Function asInitialize_Kensaku()
'*  機能概要    : 検索画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 16.2.4 新規作成 by 力久
'************************************************************************
    
    Call csCollectOperationLog("初期表示")
    Call csWriteDebugLog("asInitialize_Kensaku(kensaku_vbs.asp)", "検索画面")
    
    '--------------------------------------------------
    '変数初期化処理
    '--------------------------------------------------
    apstrTantoushaCodeFrom      = ""
    apstrTantoushaCodeTo        = ""
    apstrTantoushaCode          = ""
    aplngTantoushaCodeMethod    = G_CON_SHITEI_METHOD_VALUE
    apstrTantoushaName          = ""
    aplngDisplayCount           = P_CON_MAX_COUNT_DEFAULT
    apblnIsError                = False

    
    '--------------------------------------------------
    'セレクトボックス・検索レイヤー用
    '--------------------------------------------------

    '売上初期日付を取得
    If Not(afGetKigyoUriageShokiDate(apUriageShokiDate)) Then
        aplngErrorCode = P_CON_RESULT_CODE_KIGYO_SYUSEI_MASTER_NONE
        Exit Sub
    End If
    
    apdateUpdateDateFrom        = cfFormatDateYMD(Now - apUriageShokiDate)
    apdateUpdateDateTo          = cfFormatDateYMD(Now - apUriageShokiDate)

    '決算日＆月度ﾌﾗｸﾞを取得
    If Not(afGetKessanDayGatsudoFlg(0, aplngKessanDay, aplngGatsudoFlg, aplngKessanMonth)) Then
        Exit Sub
    End If
    
    '月度開始日を取得
    Call csGetGetudo(cfSetDatetime, aplngKessanDay, aplngGatsudoFlg, apstrGatsudo)
    Call csGetGetudoDate(apstrGatsudo, aplngKessanDay, aplngGatsudoFlg, apstrKitenDay, apstrEndDay)
    
    '表示店舗一覧のマスタテーブルをチェック
    If Not cfCheckSelectBoxMaster_Param(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, agblnDebugMode) Then
        aplngErrorCode = P_CON_RESULT_CODE_TENPO_MASTER_NONE
        Exit Sub
    End If
    
    '企業リストの存在チェック
    If Not cfIsExistKigyoList_Param(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, apstrKitenDay, agblnDebugMode) Then
        aplngErrorCode = P_CON_RESULT_CODE_KIGYO_MASTER_NONE
        Exit sub
    End If
    '店舗リストの存在チェック
    If Not cfIsExistTenpoList_Param(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, G_CON_TENPO_KBN_TENPO, apstrKitenDay, agblnDebugMode) Then
        aplngErrorCode = P_CON_RESULT_CODE_TENPO_MASTER_NONE
        Exit Sub
    End If

    Call asGetSearchJouken()

End Sub

Sub asGetSearchJouken()
'************************************************************************
'*  関数名      : Sub asGetSearchJouken() 
'*  機能概要    : 検索条件設定(画面遷移時)
'*  引数        : 無し
'*  備考        :
'*  更新履歴　  : Rev 16.2.4 新規作成  by 力久
'************************************************************************
Dim xBackFlg
Dim xBackURL
Dim xKessanMonth
Dim xKessanNextMonth

	'遷移回数取得
	Call cfMoveCount(apstrCookieCount, apstrDispCount)
	
	'戻りフラグ取得
	if request("hidBackflg") <> "" then
	    xBackFlg = request("hidBackflg")
	else
	    xBackFlg = 0
	end if
	
	'戻り先URL初期化
	xBackURL = ""

	'遷移回数が1回以上(遷移している場合)は、検索用Cookieから設定値を取得する
	If request("hidDispCount") <> "" Then
		'cookieより値取得
		Call cfGetCookieDdown(xBackFlg,apstrCookieCount,apstrDispCount,apArrSearchJouken)
		
		xBackURL = apArrSearchJouken("hidSeniMot")		  '遷移元URL設定
		'検索実行ﾌﾗｸﾞ
		apintKensakuFlg = apArrSearchJouken("nextSearchExecuteFlg")

            '検索日付を取得
        If apArrSearchJouken("rdoDateJyoken") = P_CON_DATE_TYPE_NENDO Then
            apPageMoveDateToMonth = Right("00" & aplngKessanMonth, 2)
            If apPageMoveDateToMonth = "12" Then
                apPageMoveDateFrom = "01"
            Else
                apPageMoveDateFrom = Right("00" & CStr(CLng(apPageMoveDateToMonth) + 1), 2)
            End If
            apPageMoveDateToYear = CStr(CLng(apArrSearchJouken("selToYear")) + 1)
        End If
        '検索条件の取得
        apstrDateType = apArrSearchJouken("rdoDateJyoken")
        apstrDateKikan = apArrSearchJouken("rdoDateKikan")
        apPageMoveTenpoDispNo = apArrSearchJouken("TenpoCd")
        apchkKbn_Before_Kaikei = "0"
        apchkKbn_After_Kaikei = "0"
        apchkKbn_Handy_Menu = "0"
        apchkKbn_POS_Menu = "0"
        If apArrSearchJouken("chkTaishouTorikeshi") = P_CON_TORIKESHI_ALL Then
            apchkKbn_Before_Kaikei = "1"
            apchkKbn_After_Kaikei = "1"
            apchkKbn_Handy_Menu = "1"
            apchkKbn_POS_Menu = "1"
        Else
            Select Case apArrSearchJouken("chkTaishouTorikeshi")
            Case P_CON_TORIKESHI_HANDY
                apchkKbn_Handy_Menu = "1"
            Case P_CON_TORIKESHI_POS
                apchkKbn_POS_Menu = "1"
            Case P_CON_TORIKESHI_BEFORE_KAIKEI
                apchkKbn_Before_Kaikei = "1"
            Case P_CON_TORIKESHI_AFTER_KAIKEI
                apchkKbn_After_Kaikei = "1"
            End Select 
        End If 

        If Not afGetTenpoDispNo(apstrTenpoDispNo) Then
            Exit Sub
        End If

	End If
    
	'戻り遷移先URL設定
	Call csSetBackURL("",xBackFlg,xBackURL,apstrBackURL,apstrSeniMotoURL)

End Sub

Function afGetKigyoUriageShokiDate(ByRef rValue)
'************************************************************************
'*	関数名			: Function afGetKigyoUriageShokiDate
'*	機能概要		: 企業の売上初期日付を取得
'*	引数			: 無し
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: Rev 16.2.4 新規作成 by 力久
'************************************************************************
	Dim xSql
    Dim xDBResult
    Dim xParameterList

	afGetKigyoUriageShokiDate = False

	'SQL文
    Set xParameterList = New ParameterList
	xSql = "SELECT"
    If apstrWkComType = CON_TENPO Then
        xSql = xSql & " 店舗売上初期日付"
    Else
	    xSql = xSql & " 売上初期日付"
    End If
	xSql = xSql & " FROM M_企業修正"
	xSql = xSql & " WHERE 企業CD = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0) '企業CD
	                                                                    
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afGetKigyoUriageShokiDate(kensaku_vbs.asp)")

    Select Case xDBResult.Code
    Case SQL_SUCCESS
        rValue = cfTryCLng(xDBResult.FirstData, 0)
    Case SQL_DATA_NONE
        aplngErrorCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Call csOutputSqlLogError_Param("afGetKigyoUriageShokiDate(kensaku_vbs.asp):SQL_DATA_NONE", xSql, xParameterList)
        Set xParameterList = Nothing
		Exit Function
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngErrorCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngErrorCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
		Exit Function
    End Select
	
    Set xParameterList = Nothing
	afGetKigyoUriageShokiDate = True
	
End Function

Function afGetTenpoDispNo(ByRef rValue)
'************************************************************************
'*	関数名			: Function afGetTenpoDispNo
'*	機能概要		: 店舗名リストの取得処理
'*	引数			: ByVal vstrTenpoIndex    :店舗INDEX(IN)
'*					: ByVal vstrHeitenKitenDay:閉店起点日(yyyy/MM/dd)(IN)
'*					: ByRef rListTbl：リストデータ(OUT)
'*					: ByRef rListCnt：検索結果レコード数(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: Rev 16.2.4 新規作成 by 力久
'************************************************************************
	Dim xSql
    Dim xDBResult
    Dim xParameterList

	afGetTenpoDispNo = False

	'SQL文
    Set xParameterList = New ParameterList
	xSql = "SELECT"
	xSql = xSql & " TMP_店舗.表示順"
	xSql = xSql & " FROM ("
	xSql = xSql & cfGetSelectedTenpoSubQuery_Param(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, G_CON_TENPO_KBN_TENPO, apstrKitenDay, 0, "0", xParameterList)
	xSql = xSql & ") AS TMP_店舗"
	If (aplngFcMode = 0 And (apstrWkComType = CON_TENPO)) Then
		xSql = xSql & " WHERE TMP_店舗.店舗CD = ?"
        Call xParameterList.AddNumeric(aplngLogonTenpoCd, 4, 0)
	Else
        xSql = xSql & " WHERE TMP_店舗.企業CD = ?"
        Call xParameterList.AddNumeric(apArrSearchJouken("MeisaiselKigyo"), 8, 0)
        xSql = xSql & " AND TMP_店舗.店舗CD = ?"
        Call xParameterList.AddNumeric(apArrSearchJouken("MeisaiselTenpo"), 4, 0)
	End If
	xSql = xSql & " ORDER BY"
	xSql = xSql & " TMP_店舗.表示順"

    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afGetTenpoDispNo(kensaku_vbs.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        rValue = cfTryCLng(xDBResult.FirstData, 0)
    Case SQL_DATA_NONE
        aplngErrorCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Call csOutputSqlLogError_Param("afGetKigyoUriageShokiDate(kensaku_vbs.asp):SQL_DATA_NONE", xSql, xParameterList)
        Set xParameterList = Nothing
		Exit Function
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngErrorCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngErrorCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
		Exit Function
    End Select
	
    Set xParameterList = Nothing
	afGetTenpoDispNo = True
	
End Function



%>