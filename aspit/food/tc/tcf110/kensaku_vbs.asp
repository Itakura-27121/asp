<!-- kensaku_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : kensaku_vbs.asp
'*  機能概要    : 検索画面のVBScript
'*  備考        : 
'*  更新履歴    : Rev 17.2.6 新規作成 by 力久
'************************************************************************

Sub asInitialize_Kensaku()
'************************************************************************
'*  関数名      : Function asInitialize_Kensaku()
'*  機能概要    : 検索画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 17.2.6 新規作成 by 力久
'************************************************************************
    
    Call csCollectOperationLog("初期表示")
    Call csWriteDebugLog("asInitialize_Kensaku(kensaku_vbs.asp)", "検索画面")
    
    '--------------------------------------------------
    '変数初期化処理
    '--------------------------------------------------
    aplngDisplayCount               = P_CON_MAX_COUNT_DEFAULT
    apstrMenuNewReserveDate         = ""
    
    '調理工程表情報（POST情報）
    apstrChouriKouteihyoId          = apRequestDataMap.GetStrNullToDefault("kouteihyoid", "")                           '調理工程表ID
    aplngChouriKouteiKubun          = apRequestDataMap.GetLng("lngChouriKouteiKubun", P_CON_CHOURI_KOUTEI_KUBUN_ERROR)  '調理工程表区分
    aplngGyotaiCode                 = apRequestDataMap.GetLng("gyotaicode", 0)                                          '業態CD
    apstrGyotaiName                 = apRequestDataMap.GetStrNullToDefault("gyotainame", "")                            '業態名称
    aplngNewOldKubun                = apRequestDataMap.GetLng("newoldkubun", P_CON_NEW_OLD_KUBUN_ERROR)                 '新旧区分
    apstrMenuCd                     = apRequestDataMap.GetStrNullToDefault("menucode", "")                              'ﾒﾆｭｰCD
    apstrDisplayOpenDateTime        = cfSetDatetime()                                                                   '画面表示時間

    'POST値チェック
    If Not afCheckPostValue() Then
        aplngErrorCode = P_CON_RESULT_CODE_NG_GET_POST_VALUE
        Exit Sub
    End If
    
    'ﾒﾆｭｰ or 半製品情報を取得
    If Not afGetMenuOrHanseihinInfo(aplngLogonKigyoCd) Then
        Exit Sub
    End If

    '公開ステータスを取得
    If Not afGetExposeStatus(aplngLogonKigyoCd, apstrChouriKouteihyoId, aplngExposeStatus, aplngUpdateExposeStatus) Then
        Exit Sub
    End If

End Sub

Function afCheckPostValue()
'************************************************************************
'*  関数名      : Function afCheckPostValue()
'*  機能概要    : POST値チェック
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 17.2.6 新規作成 by 力久
'************************************************************************

    afCheckPostValue = False

    '調理工程表ID
    If apstrChouriKouteihyoId = "" Then
        Call csWriteErrorLog("afCheckPostValue(kensaku_vbs.asp)", Replace(MSG_ERR025, "{0}", "調理工程表ID"))
        Exit Function
    End If

    '調理工程区分
    If aplngChouriKouteiKubun = P_CON_CHOURI_KOUTEI_KUBUN_GYOTAI Then

        '※調理工程区分が半製品の場合、業態CDと業態名称はデフォルト値
        '業態CD
        If aplngGyotaiCode = 0 Then
            Call csWriteErrorLog("afCheckPostValue(kensaku_vbs.asp)", Replace(MSG_ERR025, "{0}", "業態CD"))
            Exit Function
        End If

        '業態名称
        If apstrGyotaiName = "" Then
            Call csWriteErrorLog("afCheckPostValue(kensaku_vbs.asp)", Replace(MSG_ERR025, "{0}", "業態名称"))
            Exit Function
        End If

    ElseIf aplngChouriKouteiKubun <> P_CON_CHOURI_KOUTEI_KUBUN_HANSEIHIN Then
        Call csWriteErrorLog("afCheckPostValue(kensaku_vbs.asp)", Replace(MSG_ERR025, "{0}", "調理工程区分"))
        Exit Function
    End If

    '新旧区分
    If aplngNewOldKubun <> P_CON_NEW_OLD_KUBUN_OLD And aplngNewOldKubun <> P_CON_NEW_OLD_KUBUN_NEW Then
        Call csWriteErrorLog("afCheckPostValue(kensaku_vbs.asp)", Replace(MSG_ERR025, "{0}", "新旧区分"))
        Exit Function
    End If

    'ﾒﾆｭｰCD
    If apstrMenuCd = "" Then
        Call csWriteErrorLog("afCheckPostValue(kensaku_vbs.asp)", Replace(MSG_ERR025, "{0}", "ﾒﾆｭｰCD"))
        Exit Function
    End If
    
    afCheckPostValue = True

End Function

Function afGetMenuOrHanseihinInfo(ByVal vKigyoCode)
'************************************************************************
'*  関数名      : Function afGetMenuOrHanseihinInfo
'*  機能概要    : メニュー or 半製品情報を取得
'*  引数        : ByVal vKigyoCode    : 企業CD(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.2.6 新規作成 by 力久
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult

    afGetMenuOrHanseihinInfo = False

    Set xParameterList = New ParameterList

    'SQL文
    xSql = ""
    xSql = xSql & "SELECT "
    If aplngChouriKouteiKubun = P_CON_CHOURI_KOUTEI_KUBUN_GYOTAI Then
        '業態
        If aplngNewOldKubun = P_CON_NEW_OLD_KUBUN_OLD Then
            xSql = xSql & "  ﾒﾆｭｰ名称 "
            xSql = xSql & "  , 予約日 "
        Else
            xSql = xSql & "  新ﾒﾆｭｰ名称 "
            xSql = xSql & "  , 新予約日 "
        End If
        xSql = xSql & "FROM M_ﾒﾆｭｰ WITH(NOLOCK) "
        xSql = xSql & "WHERE "
        xSql = xSql & "  M_ﾒﾆｭｰ.企業CD = ? "
        xSql = xSql & "  AND M_ﾒﾆｭｰ.業態CD = ? "
        xSql = xSql & "  AND M_ﾒﾆｭｰ.ﾒﾆｭｰCD = ? "
        Call xParameterList.AddNumeric(vKigyoCode, 8, 0)        '企業CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(aplngGyotaiCode, 4, 0)   '業態CD:Numeric(4, 0)
        Call xParameterList.AddVarchar(apstrMenuCd, 20)         'ﾒﾆｭｰCD:Varchar(20)

    Else
        '半製品
        xSql = xSql & "  企業食材名称 "
        If aplngNewOldKubun = P_CON_NEW_OLD_KUBUN_OLD Then
            xSql = xSql & "  , 半製品取扱開始日 "
        Else
            xSql = xSql & "  , 新半製品開始日 "
        End If
        xSql = xSql & "FROM M_企業食材 WITH(NOLOCK) "
        xSql = xSql & "WHERE "
        xSql = xSql & "  M_企業食材.企業CD = ? "
        xSql = xSql & "  AND M_企業食材.企業食材CD = ? "
        Call xParameterList.AddNumeric(vKigyoCode, 8, 0)    '企業CD:Numeric(8, 0)
        Call xParameterList.AddVarchar(apstrMenuCd, 20)      'ﾒﾆｭｰCD:Varchar(20)
        
    End If

    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afGetMenuOrHanseihinInfo(default_vbsfunction.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        apstrMenuName = xDBResult.RecordTbl(0, 0)
        apstrMenuStartDate = xDBResult.RecordTbl(1, 0)
        '新旧区分:新の場合、新予約日取得
        If aplngNewOldKubun = P_CON_NEW_OLD_KUBUN_NEW Then
            apstrMenuNewReserveDate = apstrMenuStartDate
        End If

    Case SQL_DATA_NONE
        If aplngChouriKouteiKubun = P_CON_CHOURI_KOUTEI_KUBUN_HANSEIHIN tHEN
            aplngErrorCode = P_CON_RESULT_CODE_NG_DELETE_HANSEIHIN_INFO
        Else
            aplngErrorCode = P_CON_RESULT_CODE_NG_DELETE_MENU_INFO
        End If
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

    afGetMenuOrHanseihinInfo = True

End Function

Function afGetExposeStatus(ByVal vKigyoCode, ByVal vChouriKouteihyoId, ByRef rExposeStatus, ByRef rUpdateExposeStatus)
'************************************************************************
'*  関数名      : Function afGetExposeStatus
'*  機能概要    : 公開ステータスを取得
'*  引数        : ByVal vKigyoCode            : 企業CD(IN)
'*              : ByVal vChouriKouteihyoId    : 調理工程表ID(IN)
'*              : ByRef rExposeStatus         : 公開ステータス(OUT)
'*              : ByRef rUpdateExposeStatus   : 更新用公開ステータス(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.2.6 新規作成 by 力久
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xNotExposeFlg

    Set xParameterList = New ParameterList

    afGetExposeStatus = False

    'SQL文
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "  C_調理工程表.公開ステータス "
    xSql = xSql & "  , CASE "
    xSql = xSql & "    WHEN 非公開情報.調理工程表ID Is Null "
    xSql = xSql & "    THEN 0 "
    xSql = xSql & "    ELSE 1 "
    xSql = xSql & "    END 非公開有無 "
    xSql = xSql & "FROM C_調理工程表 WITH(NOLOCK) "
    xSql = xSql & "  LEFT JOIN (SELECT DISTINCT C_調理工程表非公開店舗.調理工程表ID "
    xSql = xSql & "    FROM M_店舗詳細 WITH (NOLOCK) "
    xSql = xSql & "      INNER JOIN C_調理工程表非公開店舗 "
    xSql = xSql & "        ON C_調理工程表非公開店舗.店舗CD = M_店舗詳細.店舗CD "

    xSql = xSql & "     WHERE M_店舗詳細.企業CD = ? "
    xSql = xSql & "       AND M_店舗詳細.ASPITﾃﾞｰﾀ終了日付 >= ? "
    Call xParameterList.AddNumeric(vKigyoCode, 8, 0)        '企業CD:Numeric(8, 0)
    Call xParameterList.AddVarchar(cfFormatDateYMD(Now), 10)  'システム日付:Varchar(10, 0)

    xSql = xSql & "    ) 非公開情報 "
    xSql = xSql & "    ON C_調理工程表.調理工程表ID = 非公開情報.調理工程表ID "
    xSql = xSql & "WHERE "
    xSql = xSql & "  C_調理工程表.調理工程表ID = ? "
    Call xParameterList.AddNumeric(vChouriKouteihyoId, 32, 0)   '調理工程表ID:Numeric(32, 0)


    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afGetExposeStatus(default_vbsfunction.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        rUpdateExposeStatus = xDBResult.RecordTbl(0, 0)
        xNotExposeFlg       = xDBResult.RecordTbl(1, 0)
        Select Case CLng(rUpdateExposeStatus)
        Case 0  '未公開
            rExposeStatus = P_CON_EXPOSE_STATUS_NOT_EXPOSE
        Case 1  '公開中
            If xNotExposeFlg = 0 Then '非公開データ存在有無
                rExposeStatus = P_CON_EXPOSE_STATUS_NOW_EXPOSE
            Else
                rExposeStatus = P_CON_EXPOSE_STATUS_NOT_EXPOSE_A_PART
            End If
        Case 2  '公開中（最新未公開データ有）
            If xNotExposeFlg = 0 Then '非公開データ存在有無
                rExposeStatus = P_CON_EXPOSE_STATUS_NOW_EXPOSE_EXIST_NEW_DATA
            Else
                rExposeStatus = P_CON_EXPOSE_STATUS_NOT_EXPOSE_A_PART_EXIST_NEW_DATA
            End If
        Case 3  '公開停止（最新未公開データ有）
            rExposeStatus = P_CON_EXPOSE_STATUS_STOP_EXPOSE_EXIST_NEW_DATA
        Case 4  '公開停止
            rExposeStatus = P_CON_EXPOSE_STATUS_STOP_EXPOSE
        End Select
    Case SQL_DATA_NONE
        aplngErrorCode = P_CON_RESULT_CODE_NG_DELETE_CHOURI_KOUTEIHYO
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

    afGetExposeStatus = True

End Function

%>
