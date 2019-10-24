<!-- kensaku_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : kensaku_vbs.asp
'*  機能概要    : 検索画面のVBScript
'*  備考        : 
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************

Sub asInitialize_Kensaku()
'************************************************************************
'*  関数名      : Function asInitialize_Kensaku()
'*  機能概要    : 検索画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
    
    Dim xKigyoCd

    Call csCollectOperationLog("初期表示")
    Call csWriteDebugLog("asInitialize_Kensaku(kensaku_vbs.asp)", "検索画面")
    
    '--------------------------------------------------
    '変数初期化処理
    '--------------------------------------------------
    aplngFcOwnerKigyoCd         = 0
    aplngFcTenpoConfig          = 0
    apblnKigyoSelectDispFlg     = False
    apstrSystemDate             = cfFormatDateYMD(Now)
    aplngDisplayCount           = csLoadCookie("lngDisplayCount",P_CON_MAX_COUNT_DEFAULT)
    aplngSortKbn                = csLoadCookie("rdoSortKbn",P_CON_SORT_TENPO_BUSHO_STAFF)
    apblnIsError                = False
    
    
    '--------------------------------------------------
    'セレクトボックス・検索レイヤー用
    '--------------------------------------------------

    
    '表示店舗一覧のマスタテーブルをチェック
    If Not cfCheckSelectBoxMaster_Param(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, agblnDebugMode) Then
        aplngErrorCode = 102
        Exit Sub
    End If
    
    '企業リストの存在チェック
    If aplngFcMode = G_CON_FC_MODE_SEE Then
        If Not cfIsExistKigyoList_Param(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, apstrKitenDay, agblnDebugMode) Then
            aplngErrorCode = 101
            Exit sub
        End If
    End If
    '店舗リストの存在チェック
    If Not afIsExistTenpoList_Param(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, apstrKitenDay, agblnDebugMode) Then
        aplngErrorCode = 102
        Exit Sub
    End If
    '部署リストの存在チェック
    If Not cfIsExistBushoList_Param(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, apstrKitenDay, agblnDebugMode) Then
        aplngErrorCode = 104
        Exit Sub
    End If

    '全ての店舗で部署管理単位が企業単位で管理か否かを求める
    If Not cfIsOnlyKigyoBusho(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, apstrKitenDay, agblnDebugMode, apblnOnlyKigyoBusho) Then
        aplngErrorCode = MSG_ERR001
        Call cfCloseDatabase
        Exit Sub
    End If

    If apblnIsTenpo Then
        If Not afGetSelTenpoIndex(aplngFcMode, aplngLogonKigyoCd, aplngLogonTenpoCd, apstrLogonUserId, aplngLogonKigyoCd) Then
            Exit Sub
        End If
    End If

    '--------------------------------------------------
    '各種マスタ情報を取得
    '--------------------------------------------------
    
    If aplngFcMode = G_CON_FC_MODE_NORMAL Then
        'FCオーナー企業CD,FC店舗設定を取得(通常機能のみ)
        If apblnIsTenpo Then
            If Not afGetFcOwnerKigyoCd() Then
                Exit Sub
            End If
        Else
            If Not afGetFcOwnerKigyoCdList() Then
                Exit Sub
            End If
        End If
    Else
        'FC店舗設定を取得(ｼﾞｰ機能のみ)
        If Not afGetFcTenpoConfig(aplngLogonKigyoCd, aplngErrorCode) Then
            Exit Sub
        End If
        If aplngFcTenpoConfig = 0 Then
            apblnKintaiLinkageFlg = True
        Else
            apblnKintaiLinkageFlg = False
        End If
        apblnKigyoSelectDispFlg = True
    End If

    If aplngFcTenpoConfig = 0 Then
        If aplngFcMode = G_CON_FC_MODE_NORMAL Then
            xKigyoCd = aplngLogonKigyoCd 'ﾛｸﾞｵﾝ企業CD, numeric(8, 0)
        Else
            xKigyoCd = aplngLogonKigyoCd '選択企業CD, numeric(8, 0)
        End If
    Else
        If aplngFcMode = G_CON_FC_MODE_NORMAL Then
            xKigyoCd = aplngFcOwnerKigyoCd 'FCｵｰﾅｰ企業CD, numeric(8, 0)
        Else
            xKigyoCd = aplngLogonKigyoCd '企業CD, numeric(8, 0)
        End If
    End If


    '勤怠基本マスタ情報を取得
    If Not afGetKintaiKihonMasterInfo(xKigyoCd, aplngErrorCode) Then
        Exit Sub
    End If


    
End Sub

Function afGetFcOwnerKigyoCd()
'************************************************************************
'*  関数名      : Function afGetFcOwnerKigyoCd()
'*  機能概要    : FCオーナー企業CDを取得(店舗機能時のみ使用)
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    Dim xTemp

    afGetFcOwnerKigyoCd = False

    Set xParameterList = New ParameterList
    
    xSql = ""
    xSql = xSql & " SELECT FCｵｰﾅｰ企業CD"
    xSql = xSql & " FROM M_店舗"
    xSql = xSql & " WHERE 企業CD = ?"
    xSql = xSql & " AND 店舗CD = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngLogonTenpoCd, 4, 0)     '店舗CD, numeric(4, 0)

    xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, xTemp, "afGetFcOwnerKigyoCd(kensaku_vbs.asp)", agstrLogName, agblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        aplngFcOwnerKigyoCd = CLng(xTemp)
        If aplngFcOwnerKigyoCd <> 0 Then
            xParameterList.Clear()

            xSql = ""
            xSql = xSql & " SELECT FC店舗設定"
            xSql = xSql & " FROM M_企業修正"
            xSql = xSql & " WHERE 企業CD = ?"
            Call xParameterList.AddNumeric(aplngFcOwnerKigyoCd, 8, 0)     'FCｵｰﾅｰ企業CD, numeric(8, 0)

            xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, xTemp, "afGetFcOwnerKigyoCd(kensaku_vbs.asp)", agstrLogName, agblnDebugMode)
            Select Case xResultCode
            Case SQL_SUCCESS
                aplngFcTenpoConfig = CLng(xTemp)
            Case SQL_DATA_NONE
                aplngErrorCode = G_CON_RESULT_CODE_NG
            Case Else
                'SQL_NG
                aplngErrorCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
                Set xParameterList = Nothing
                Exit Function
            End Select
        End If
    Case SQL_DATA_NONE
        aplngErrorCode = G_CON_RESULT_CODE_NG
    Case Else
        'SQL_NG
        aplngErrorCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing


    afGetFcOwnerKigyoCd = True
End Function

Function afGetFcOwnerKigyoCdList()
'************************************************************************
'*  関数名      : Function afGetFcOwnerKigyoCdList()
'*  機能概要    : FCオーナー企業CDリストを取得(本部機能時のみ使用)
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTempCnt
    Dim xTempTbl()
    Dim xResultCode
    Dim xIdx

    afGetFcOwnerKigyoCdList = False

    Set xParameterList = New ParameterList
    
    'FCｵｰﾅｰ企業の中にFC店舗設定=1の企業が存在するか確認
    xSql = ""
    xSql = xSql & " SELECT M_企業修正.企業CD"
    xSql = xSql & " ,M_企業修正.FC店舗設定"
    xSql = xSql & " FROM M_企業修正"
    xSql = xSql & " LEFT JOIN M_店舗"
    xSql = xSql & " ON M_企業修正.企業CD = M_店舗.FCｵｰﾅｰ企業CD"
    xSql = xSql & " LEFT JOIN MT_店舗選択表示"
    xSql = xSql & " ON M_店舗.企業CD = MT_店舗選択表示.ﾛｸﾞｵﾝ企業CD"
    xSql = xSql & " AND M_店舗.店舗CD = MT_店舗選択表示.表示店舗CD"
    xSql = xSql & " WHERE M_店舗.企業CD = ?"
    xSql = xSql & " AND MT_店舗選択表示.表示切替日 >= ?"
    xSql = xSql & " AND M_店舗.FCｵｰﾅｰ企業CD <> 0"
    xSql = xSql & " ORDER BY M_企業修正.FC店舗設定 DESC"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     '企業CD, numeric(8, 0)
    Call xParameterList.AddVarchar(apstrSystemDate, 10)     '表示切替日, varchar(10)


    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetFcOwnerKigyoCdList(kensaku_vbs.asp)", agstrLogName, agblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        apblnKigyoSelectDispFlg = True
        If CLng(xTempTbl(1, 0)) = 1 Then
            aplngKigyoSelectKbn = P_CON_KBN_KIGYO_SELECT_CHOKUEI
            apblnKintaiLinkageFlg = True
        Else
            aplngKigyoSelectKbn = P_CON_KBN_KIGYO_SELECT_ALL
            apblnKintaiLinkageFlg = False  
        End If
    Case SQL_DATA_NONE
     
    Case Else
        'SQL_NG
        aplngErrorCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)

        Set xParameterList = Nothing
        Exit Function
    End Select
    
    Set xParameterList = Nothing

    afGetFcOwnerKigyoCdList = True
End Function







%>
