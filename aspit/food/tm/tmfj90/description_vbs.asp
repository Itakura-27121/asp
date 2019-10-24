<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : description_vbs.asp
'*  機能概要    : 検索画面のVBScript
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************

Sub asInitialize_Description()
'************************************************************************
'*  関数名      : Function asInitialize_Description()
'*  機能概要    : 検索画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
    
    '--------------------------------------------------
    '変数初期化処理
    '--------------------------------------------------
    apstrPrototypeCodeFrom      = ""
    apstrPrototypeCodeTo        = ""
    apstrPrototypeCode          = ""
    apintPrototypeCodeMethod    = G_CON_SHITEI_METHOD_VALUE
    apstrPrototypeName          = ""
    aplngPrototypeAmount        = 0
    apdateUpdateDateFrom        = cfFormatDateYMD(Now)
    apdateUpdateDateTo          = cfFormatDateYMD(Now)
    apdateRangeDateFrom         = cfFormatDateYMD(Now)
    apintRangeDateDays          = cfGetDaysInMonth(Now) 'システム日の月末日付'
    apintDisplayCount           = P_CON_MAX_COUNT_DEFAULT
    apblnIsError                = False
    
    '明細グループ詳細のチェックボックス用ﾌﾗｸﾞ
    apintDefaultKigyoKyotsu  = cfTryCInt(Trim(CStr(Request("chkKigyoKyotsu"))), cfNullToDefault(CStr(Request.Cookies("tmfj90GyousyaSyokuzaiCd")), 1 ))
    apintDefaultGyotaiKyotsu = cfTryCInt(Trim(CStr(Request("chkGyotaiKyotsu"))), cfNullToDefault(CStr(Request.Cookies("tmfj90GyousyaSyokuzaiCd")), 1 ))
    apintDefaultTenpoKobetsu = cfTryCInt(Trim(CStr(Request("chkTenpoKobetsu"))), cfNullToDefault(CStr(Request.Cookies("tmfj90GyousyaSyokuzaiCd")), 1 ))
    '--------------------------------------------------
    'セレクトボックス・検索レイヤー用
    '--------------------------------------------------
    '決算日＆月度ﾌﾗｸﾞを取得
    If Not(afGetKessanDayGatsudoFlg(apintKessanDay, apintGatsudoFlg)) Then
        apintErrorCode = 101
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
    If Not cfIsExistKigyoList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
        apintDefault_ErrCd = 101
        Exit sub
    End If
    '店舗リストの存在チェック
    If Not cfIsExistTenpoList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
        apintDefault_ErrCd = 102
        Exit Sub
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
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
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
    
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetKessanDayGatsudoFlg(description_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
    Case SQL_DATA_NONE
        Call csOutputSqlLogError_Param("afGetKessanDayGatsudoFlg(description_vbs.asp):SQL_DATA_NONE", xSql, xParameterList)
    Case Else
        'SQL_SUCCESS
        rintKessanDay     = CInt(xTempTbl(0,0))
        rintGatsudoFlg    = CInt(xTempTbl(1,0))
        afGetKessanDayGatsudoFlg = True
    End Select
    Set xParameterList = Nothing
    
End Function
%>
