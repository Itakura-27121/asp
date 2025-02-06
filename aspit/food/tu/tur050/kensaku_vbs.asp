<!-- kensaku_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : kensaku_vbs.asp
'*  機能概要    : 検索画面のVBScript
'*  備考        : 
'*  更新履歴    : Rev 16.8.31 新規作成 by 佐藤
'*              : Rev 19.8.2   No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'*              : Rev 24.2.19  V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263）帳合先の企業店舗存在チェックを追加 by 廣瀬
'*              : Rev 25.2.3   V2A9-1010 仕入先営業所毎の消費税計算対応（s-1303） by 吉田
'************************************************************************

Sub asInitialize_Kensaku()
'************************************************************************
'*  関数名      : Function asInitialize_Kensaku()
'*  機能概要    : 検索画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 16.8.31 新規作成 by 佐藤
'*              : Rev 19.8.2   No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'*              : Rev 24.2.19  V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263）帳合先の企業店舗存在チェックを追加 by 廣瀬
'*              : Rev 25.2.3   V2A9-1010 仕入先営業所毎の消費税計算対応（s-1303） by 吉田
'************************************************************************
    
    Call csCollectOperationLog("初期表示")
    Call csWriteDebugLog("asInitialize_Kensaku(kensaku_vbs.asp)", "検索画面")
    
    '--------------------------------------------------
    '変数初期化処理
    '--------------------------------------------------

    aplngDisplayCount           = P_CON_MAX_COUNT_DEFAULT
    apblnIsKaikakezumi          = False
    apdateDateFrom              = cfFormatDateYMD(Now)
    apdateDateTo                = cfFormatDateYMD(Now)
    apdateGetsudoDate           = cfFormatDateYMD(dateadd("m",-1,Now))


    aplngTaishoDateMethod       = P_CON_TAISHO_GETSUDO
    aplngKaiPageTani            = P_CON_PAGE_TANI_KIGYO
    aplngGokeiSum               = P_CON_GOKEI_SUM_KIGYO
    aplngMeisaiDetail           = P_CON_MEISAI_DETAIL_DENPYOSUM
    aplngKingakuDisp            = P_CON_KINGAKU_DISP_HONBU
    apblnIsTenpoShokei          = P_CON_CHECK_ON
    apblnIsBumonShokei          = P_CON_CHECK_ON
    apblnIsEigyousyoShokei       = P_CON_CHECK_ON
    apblnIsKamokuShokei         = P_CON_CHECK_OFF
    apblnIsDenpyoShokei         = P_CON_CHECK_ON
    aplngTaxRateCalculateKubun  = P_CON_TAX_RATE_CALCULATE_KUBUN_ALL

    
    '--------------------------------------------------
    'セレクトボックス・検索レイヤー用
    '--------------------------------------------------
    '起点日を取得
    If Not(cfGetKitenDay_Shiiresaki(aplngLogonShiiresakiCd, cfSetDatetime, apstrKitenDay, agblnDebugMode)) Then
        aplngErrorCode = P_CON_RESULT_CODE_JUCHU_KIHON_MASTER_NONE
        Exit Sub
    End If
    
    If apblnIsChoai Then
        '帳合に入る企業店舗の存在チェック
        If Not cfIsExistTenpo_tur050_List_Choai(aplngLogonShiiresakiCd, aplngTenpoKbn, apstrKitenDay, agblnDebugMode) Then
            aplngErrorCode = P_CON_RESULT_CODE_KIGYO_MASTER_NONE
            Exit sub
        End If
    Else
       '企業リストの存在チェック
        If Not cfIsExistKigyoList_Shiiresaki(aplngMstReferType, apblnFlagMaintenanceOnly, aplngLogonShiiresakiCd, aplngTenpoKbn, apstrKitenDay, agblnDebugMode) Then
            aplngErrorCode = P_CON_RESULT_CODE_KIGYO_MASTER_NONE
            Exit sub
        End If
        '店舗リストの存在チェック
        If Not cfIsExistTenpo_tur050_List_Shiiresaki(aplngMstReferType, apblnFlagMaintenanceOnly, aplngLogonShiiresakiCd, aplngTenpoKbn, apstrKitenDay, agblnDebugMode) Then
            aplngErrorCode = P_CON_RESULT_CODE_TENPO_MASTER_NONE
            Exit Sub
        End If
    End If

    '表示金額区分の表示チェック
    If Not afIsExistDataKingakuDispTenpo() Then
        Exit Sub
    End If
    

End Sub

Function afIsExistDataKingakuDispTenpo()
'************************************************************************
'*  関数名      : Function afIsExistDataKingakuDispTenpo
'*  機能概要    : 表示金額区分の表示チェック
'*  引数        : 無し
'*  戻り値      : DBResultオブジェクト
'*  備考        :
'*  更新履歴    : Rev 16.8.31 新規作成 by 佐藤
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
        
    afIsExistDataKingakuDispTenpo = False
    aplngKingakuDispFlg = P_CON_KINGAKU_NODISP

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT M_店舗.店舗CD "
    xSql = xSql & "FROM  M_店舗 WITH(NOLOCK) "

    xSql = xSql & "INNER JOIN M_企業仕入先 WITH(NOLOCK) "
    xSql = xSql & "ON    M_店舗.企業CD = M_企業仕入先.企業CD "

    xSql = xSql & "INNER JOIN M_店舗仕入先選択 WITH(NOLOCK) "
    xSql = xSql & "ON    M_店舗.店舗CD = M_店舗仕入先選択.店舗CD "
    xSql = xSql & "AND   M_店舗.企業CD = M_店舗仕入先選択.企業CD "
    xSql = xSql & "AND   M_企業仕入先.仕入先CD = M_店舗仕入先選択.仕入先CD "

    xSql = xSql & "WHERE M_店舗.FC区分 = 1 "
    xSql = xSql & "AND   M_企業仕入先.仕入先CD = ? "
    xSql = xSql & "AND   M_企業仕入先.店舗仕入単価設定区分 <> 1 "
    
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)   '仕入先CD:Numeric(8, 0)
    
    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afIsExistDataKingakuDispTenpo(kensaku_vbs.asp")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        aplngKingakuDispFlg = P_CON_KINGAKU_DISP
    Case SQL_DATA_NONE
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
    
    afIsExistDataKingakuDispTenpo = True

End Function


%>
