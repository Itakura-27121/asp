<!-- kensaku_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************************
'*  ファイル名  : kensaku_vbs.asp
'*  機能概要    : 検索画面のVBScript
'*  備考        : 
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************

Sub asInitialize_Kensaku()
'************************************************************************************
'*  関数名      : Function asInitialize_Kensaku()
'*  機能概要    : 検索画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************
    Dim xlngNendo           '年度
    Dim xstrSysDate         'システム日付
    Dim xResultCode

    Call csCollectOperationLog("初期表示")
    Call csWriteDebugLog("asInitialize_Kensaku(kensaku_vbs.asp)", "検索画面")
    
    '--------------------------------------------------
    '変数初期化処理
    '--------------------------------------------------
    aplngDisplayCount             = P_CON_MAX_COUNT_DEFAULT                                  
    aplngShiteiTani               = P_CON_DAY
    aplngShiteiHani               = P_CON_HANI
    aplngShuturyokuPattern        = P_CON_JIKANTAI_BETU
    aplngShuturyokuJun            = P_CON_CODE_JUN
    aplngShuturyokuKbn            = P_CON_CHIKU
    aplngShuturyokuNaiyou         = P_CON_MEISAI
    aplngShuturyokuTaniKyakusuu   = P_CON_KYAKUSUU_TANI_1
    aplngShuturyokuTaniKingaku    = P_CON_KINGAKU_TANI_1000
    apstrWorkCreateDate_LimitDate = cfSetDatetime()
    
    '--------------------------------------------------
    'マスタから起点日取得
    '--------------------------------------------------
    '表示店舗一覧のマスタテーブルをチェック
    If Not cfCheckSelectBoxMaster_Param(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, agblnDebugMode) Then
        aplngErrorCode = P_CON_RESULT_CODE_TENPO_MASTER_NONE
        Exit Sub
    End If
    
    '企業修正マスタの売上初期日付、店舗売上初期日付を取得
	If Not afGetKigyoShuuseiMst() Then
		Exit Sub
	End If

    '決算日、月度ﾌﾗｸﾞ、決算月、年度ﾌﾗｸﾞを取得
    If Not(afGetKessanDayGatsudoFlg(cfIIf(aplngFcMode = G_CON_FC_MODE_NORMAL, aplngLogonKigyoCd, 0), aplngKessanDay, aplngGatsudoFlg, aplngKessanMonth, aplngNendoFlg)) Then
        aplngErrorCode = P_CON_RESULT_CODE_KIGYO_MASTER_NONE
        Exit Sub
    End If
 
	'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
	xstrSysDate=left(cfSetDatetime(),10)

	'初期表示日付を算出
	If Not isNull(apKigyoShuuseiMstDBResult.RecordTbl(0,0)) And apKigyoShuuseiMstDBResult.RecordTbl(0,0) <> "" Then
		apstrDefDate = DateAdd("d",-1*CLng(apKigyoShuuseiMstDBResult.RecordTbl(0,0)),xstrSysDate)
	Else
		apstrDefDate = xstrSysDate
	End If

    '月度開始日を取得
    Call csGetGetudo(apstrDefDate, aplngKessanDay, aplngGatsudoFlg, apstrGatsudo)
    Call csGetGetudoDate(apstrGatsudo, aplngKessanDay, aplngGatsudoFlg, apstrKitenDay, apstrEndDay)

    '年度を取得
    xlngNendo = cfGetNendo(Left(apstrDefDate,7), aplngKessanMonth, aplngNendoFlg)
        
    '--------------------------------------------------
    'セレクトボックス・検索レイヤー用
    '--------------------------------------------------
    '企業リストの存在チェック
    If Not cfIsExistKigyoList_Param(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, apstrKitenDay, agblnDebugMode) Then
        aplngErrorCode = P_CON_RESULT_CODE_KIGYO_MASTER_NONE
        Exit sub
    End If
    '店舗リストの存在チェック
    If Not cfIsExistTenpoList_Param(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, apstrKitenDay, agblnDebugMode) Then
        aplngErrorCode = P_CON_RESULT_CODE_TENPO_MASTER_NONE
        Exit Sub
    End If
    '業態リストの存在チェック
	If Not cfIsExsistGyotaiList(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, 0, apstrKitenDay, False) Then
		aplngErrorCode = P_CON_RESULT_CODE_GYOTAI_MASTER_NONE
		Exit Sub
	End If
    '地区リストの存在チェック
	If Not cfIsExsistChikuList(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, 0, apstrKitenDay, False) Then
		aplngErrorCode = P_CON_RESULT_CODE_CHIKU_MASTER_NONE
		Exit Sub
	End If
    '時間帯リストの存在チェック
	If Not cfIsExsistTimezoneList(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, 0, apstrKitenDay, False) Then
		aplngErrorCode = P_CON_RESULT_CODE_JIKANTAI_MASTER_NONE
		Exit Sub
	End If
    '売上基本ﾏｽﾀﾃﾞｰﾀの取得(時間ｾﾚｸﾄﾎﾞｯｸｽ)
	If Not afGetUriageMst(aplngLogonKigyoCd) Then
		Exit Sub
	End If
    '客層ﾏｽﾀﾃﾞｰﾀの取得(客層ｾﾚｸﾄﾎﾞｯｸｽ)
	If Not afGetKyakusouMst(P_CON_KIGYO_EVERY) Then
        aplngErrorCode = aplngResultCode
		Exit Sub
	End If
    'ワークに参照期間を登録
	xResultCode = cfInitializeReferLimitDateWorkTable("A_月別時間別客層2017F,A_日別時間別客層2017F",apstrWorkCreateDate_LimitDate,aplngFcMode,aplngTenpoKbn,apstrKitenDay,"")
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            aplngErrorCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngErrorCode = G_CON_RESULT_CODE_NG
        End If
        Exit Sub
    End Select
    'ワークに登録した参照年度・参照月度を取得
	xResultCode = cfGetReferLimitDate_ByWorkTable("A_月別時間別客層2017F",cfIIf(aplngFcMode = G_CON_FC_MODE_NORMAL or aplngFcMode = G_CON_FC_MODE_SVR,aplngLogonKigyoCd,""),apstrWorkCreateDate_LimitDate,apReferLimitNendoGatsudo)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            aplngErrorCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngErrorCode = G_CON_RESULT_CODE_NG
        End If
        Exit Sub
    End Select
    'ワークに登録した参照日を取得
	xResultCode = cfGetReferLimitDate_ByWorkTable("A_日別時間別客層2017F",cfIIf(aplngFcMode = G_CON_FC_MODE_NORMAL or aplngFcMode = G_CON_FC_MODE_SVR,aplngLogonKigyoCd,""),apstrWorkCreateDate_LimitDate,apReferLimitDate)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            aplngErrorCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngErrorCode = G_CON_RESULT_CODE_NG
        End If
        Exit Sub
    End Select

	'対象期間日付初期値設定
    If apReferLimitNendoGatsudo.LimitNendo = "" Then
        apstrFromNenY    = xlngNendo
        apstrToNenY      = xlngNendo
        apstrMinFromYear = xlngNendo-URIAGE_YEARRANGE_PREV
    Else
        If xlngNendo < CLng(apReferLimitNendoGatsudo.LimitNendo) Then
            apstrFromNenY    = CLng(apReferLimitNendoGatsudo.LimitNendo)
            apstrToNenY      = CLng(apReferLimitNendoGatsudo.LimitNendo)
        Else
            apstrFromNenY    = xlngNendo
            apstrToNenY      = xlngNendo
        End If
        apstrMinFromYear = CLng(apReferLimitNendoGatsudo.LimitNendo)
    End If

    apstrFromGetuY   = Left(apstrGatsudo, 4)
    apstrFromGetuM   = CLng(Right(apstrGatsudo, 2))
    apstrToGetuY     = Left(apstrGatsudo, 4)
    apstrToGetuM     = CLng(Right(apstrGatsudo, 2))
    apstrFromYear    = Left(apstrDefDate, 4)
    apstrFromMonth   = CLng(Mid(apstrDefDate, 6, 2))
    apstrFromDay     = CLng(Right(apstrDefDate, 2))
    apstrToYear      = Left(apstrDefDate, 4)
    apstrToMonth     = CLng(Mid(apstrDefDate, 6, 2))
    apstrToDay       = CLng(Right(apstrDefDate, 2))
    apstrMaxFromYear = CLng(Left(apstrDefDate, 4))

    '「現在の年度 < 参照期間の年度」の場合、年セレクトのリストを『現在の年度』～『参照期間の年度』で表示する
    If apstrMaxFromYear < apstrMinFromYear Then
        apstrFromNenY    = apstrMaxFromYear
        apstrToNenY      = apstrMaxFromYear
        apstrMaxFromYear = apstrMinFromYear
        apstrMinFromYear = CLng(Left(apstrDefDate, 4))
    End If

End Sub

Function afGetKigyoShuuseiMst()
'************************************************************************************
'*  関数名      : Function afGetKigyoShuuseiMst
'*  機能概要    : 企業修正マスタのデータを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx

    afGetKigyoShuuseiMst = False

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & " SELECT"
    If apblnIsTenpo Then
        xSql = xSql & " 店舗売上初期日付"
    Else
        xSql = xSql & " 売上初期日付"
    End If
    xSql = xSql & " FROM M_企業修正"
    xSql = xSql & " WHERE 企業CD = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     '企業CD, numeric(8, 0)

    Set apKigyoShuuseiMstDBResult = cfSelectArrayData(xSql, xParameterList, "afGetKigyoShuuseiMst(kensaku_vbs.asp)")
    Select Case apKigyoShuuseiMstDBResult.Code
    Case SQL_SUCCESS
        afGetKigyoShuuseiMst = True
    Case Else
        'SQL_NG
        If apKigyoShuuseiMstDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing

End Function
%>
