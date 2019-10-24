<!-- kensaku_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : kensaku_vbs.asp
'*  機能概要    : 検索画面のVBScript
'*  備考        : 
'*  更新履歴    : Rev 16.4.6   No.16_013 本部発注入力 新受発注対応 新規作成 by 吉村
'************************************************************************

Sub asInitialize_Kensaku()
'************************************************************************
'*  関数名      : Function asInitialize_Kensaku()
'*  機能概要    : 検索画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 16.4.6   No.16_013 本部発注入力 新受発注対応 新規作成 by 吉村
'************************************************************************
    Dim xObjVbsOrder
    
    Call csCollectOperationLog("初期表示")
    Call csWriteDebugLog("asInitialize_Kensaku(kensaku_vbs.asp)", "検索画面")
    
    '--------------------------------------------------
    '変数初期化処理
    '--------------------------------------------------
    aplngKamoku             = 0
    apstrShiiresakiHaisou   = "0"
    aplngHaisouPattern      = 0
    apstrKigyoShokuzai      = ""
    aplngDisplayCount       = P_CON_MAX_COUNT_DEFAULT
    aplngSortOrder          = P_CON_SORT_ORDER_TENPO_CD
    apstrGyotai             = ""
    apstrChiku              = ""
    apstrTenpo              = ""
    apstrBumonCdFrom        = ""
    apstrBumonCdTo          = ""
    apstrBumonCd            = ""
    aplngBumonCdShiteiMethod= G_CON_SHITEI_METHOD_VALUE
    apstrBumonName          = ""
    apblnOnlyNoBumon        = False
    apblnWithoutNoOrderbook = True
    
    'アクションログ出力
    Call csPutUserActionLog(P_CON_PROCID, "")
    Call csPutUserActionLog(P_CON_PROCID, "□本部発注入力画面表示")
    Call csPutUserActionLog(P_CON_PROCID, "  [企業CD]        ：" & aplngLogonKigyoCd)
    
    '--------------------------------------------------
    'マスタ情報の取得
    '--------------------------------------------------
    '発注想定日の取得（M_ｺﾝﾄﾛｰﾙ）
    Set xObjVbsOrder = New vbs_order_cpt
    Call xObjVbsOrder.SetRequiredItem(P_CON_PROCID, agblnDebugMode)
    apstrKitenDay = xObjVbsOrder.cfGetHatchuSoteibi()
    Set xObjVbsOrder = Nothing
    If apstrKitenDay = "" Then
        aplngErrorCode = G_CON_RESULT_CODE_NG
        Exit Sub
    End If
    apstrReqHatchuSoteibi = apstrKitenDay
    
    '納品日初期値＝発注想定日+1日
    apdateNouhinDate = cfFormatDateYMD(DateAdd("d", 1, apstrReqHatchuSoteibi))
    
    '科目指定可否の取得（M_発注ｺﾝﾄﾛｰﾙ）
    If Not afGetEditablKamoku(apblnEditablKamoku) Then
        Exit Sub
    End If
    
    '納品日ラベルの取得（MNT_特別ﾗﾍﾞﾙ置換）
    If Not afGetNouhinDateLabel(apstrNouhinDateLabel) Then
        Exit Sub
    End If
    
    
    '--------------------------------------------------
    'セレクトボックス・検索レイヤー用
    '--------------------------------------------------
    '表示店舗一覧のマスタテーブルをチェック
    If Not cfCheckSelectBoxMaster_Param(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, agblnDebugMode) Then
        aplngErrorCode = P_CON_RESULT_CODE_TENPO_MASTER_NONE
        Exit Sub
    End If
    
    '店舗リストの存在チェック
    If Not cfIsExistTenpoList_Param(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, apstrKitenDay, agblnDebugMode) Then
        aplngErrorCode = P_CON_RESULT_CODE_TENPO_MASTER_NONE
        Exit Sub
    End If
    
    '仕入先リストの存在チェック
    If Not cfIsExistShiiresaki_thf020_TenpoShitei_List_Param(G_CON_SHIIRESAKI_THF020_SEARCH_DATA_TYPE_ALL, "", 0, apstrKitenDay, agblnDebugMode) Then
        aplngErrorCode = P_CON_RESULT_CODE_SHIIRESAKI_MASTER_NONE
        Exit Sub
    End If
    
    '大分類リストの存在チェック
    If Not cfIsExistShokuzaiDaiBunruiList_Param(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, apstrKitenDay, agblnDebugMode) Then
        aplngErrorCode = P_CON_RESULT_CODE_DAIBUNRUI_MASTER_NONE
        Exit Sub
    End If
    
    '業態リストの存在チェック
    If Not cfIsExistGyotaiList_Param(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, apstrKitenDay, agblnDebugMode) Then
        aplngErrorCode = P_CON_RESULT_CODE_GYOTAI_MASTER_NONE
        Exit Sub
    End If
    
    '地区リストの存在チェック
    If Not cfIsExistChikuList_Param(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, apstrKitenDay, agblnDebugMode) Then
        aplngErrorCode = P_CON_RESULT_CODE_CHIKU_MASTER_NONE
        Exit Sub
    End If
    
    '部門リストの存在チェック
    apblnExistsBumon = cfIsExistBumonList_Param(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, apstrKitenDay, agblnDebugMode)
    
    '--------------------------------------------------
    '現在時刻の取得（DBサーバの時刻）
    '--------------------------------------------------
    If Not afGetServerDateTime(apstrServerDateTime) Then
        Exit Sub
    End If

End Sub

Function afGetEditablKamoku(ByRef rblnEditablKamoku)
'************************************************************************
'*  関数名      : Function afGetEditablKamoku
'*  機能概要    : 科目指定可否の取得
'*  引数        : ByRef rblnEditablKamoku : 科目指定可否(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 16.4.6   No.16_013 本部発注入力 新受発注対応 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetEditablKamoku = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [科目指定]"
    xSql = xSql & " FROM [M_発注ｺﾝﾄﾛｰﾙ] WITH(NOLOCK)"
    xSql = xSql & " WHERE [企業CD] = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)   '企業CD, numeric(8,0)
    
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afGetEditablKamoku(kensaku_vbs.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        rblnEditablKamoku = (cfTryCLng(xDBResult.FirstData, 0) = 1)
        afGetEditablKamoku = True
    Case SQL_DATA_NONE
        Call csWriteErrorLog("afGetEditablKamoku(kensaku_vbs.asp)", "DATA_NONE")
        aplngErrorCode = P_CON_RESULT_CODE_HACCCHU_CONTROL_MASTER_NONE
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngErrorCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngErrorCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function

Function afGetNouhinDateLabel(ByRef rstrNouhinDateLabel)
'************************************************************************
'*  関数名      : Function afGetNouhinDateLabel
'*  機能概要    : 納品日ラベルの取得
'*  引数        : ByRef rstrNouhinDateLabel : 納品日ラベル(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 16.4.6   No.16_013 本部発注入力 新受発注対応 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetNouhinDateLabel = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [置換ﾗﾍﾞﾙ]"
    xSql = xSql & " FROM [MNT_特別ﾗﾍﾞﾙ置換] WITH(NOLOCK)"
    xSql = xSql & " WHERE [企業区分] = 3"
    xSql = xSql & " AND [企業CD] = ?"
    xSql = xSql & " AND [元ﾗﾍﾞﾙ] = '納品日'"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)   '企業CD, numeric(8,0)
    
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afGetNouhinDateLabel(kensaku_vbs.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        rstrNouhinDateLabel = cfNullToDefault(xDBResult.FirstData, "納品日")
        afGetNouhinDateLabel = True
    Case SQL_DATA_NONE
        rstrNouhinDateLabel = "納品日"
        afGetNouhinDateLabel = True
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngErrorCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngErrorCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function

Function afGetServerDateTime(ByRef rstrServerDateTime)
'************************************************************************
'*  関数名      : Function afGetServerDateTime
'*  機能概要    : 現在時刻の取得（DBサーバの時刻）
'*  引数        : ByRef rstrServerDateTime : 現在時刻(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 16.4.6   No.16_013 本部発注入力 新受発注対応 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetServerDateTime = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = "SELECT Replace(CONVERT(VARCHAR, GETDATE(), 120),'-','/') AS 現在時刻"
    
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afGetServerDateTime(kensaku_vbs.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        rstrServerDateTime = CStr(xDBResult.FirstData)
        afGetServerDateTime = True
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngErrorCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngErrorCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function
%>
