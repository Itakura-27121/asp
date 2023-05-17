<!-- kensaku_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : kensaku_vbs.asp
'*  機能概要    : 検索画面のVBScript
'*  備考        : 
'*  更新履歴    : Rev 16.5.20 新規作成 by 力久
'*			    : Rev 23.5.11 V2A9-488トーホー様買掛システム（1次フェーズ）（s-1190） by 中間
'************************************************************************

Sub asInitialize_Kensaku()
'************************************************************************
'*  関数名      : Function asInitialize_Kensaku()
'*  機能概要    : 検索画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 16.5.20 新規作成 by 力久
'*			    : Rev 23.5.11 V2A9-488トーホー様買掛システム（1次フェーズ）（s-1190） by 中間
'************************************************************************
    
    Call csCollectOperationLog("初期表示")
    Call csWriteDebugLog("asInitialize_Kensaku(kensaku_vbs.asp)", "検索画面")
        
    '--------------------------------------------------
    '変数初期化処理
    '--------------------------------------------------
    aplngDisplayCount           = P_CON_MAX_COUNT_DEFAULT
    apblnIsError                = False
    
    apstrHachuNouhinNoFrom      = ""
    apstrHachuNouhinNo          = ""
    aplngHachuNouhinNoMethod    = G_CON_SHITEI_METHOD_VALUE
    apstrBikouFrom              = ""
    aplngBikouMethod            = G_CON_NAME_SHITEI_METHOD_FUZZY_SEARCH

    aplngShiireDayShitei        = P_CON_DATE_SHITEI_SINGLE
    apdateShiireDayDateFrom     = cfFormatDateYMD(Now)
    apdateShiireDayDateTo       = cfFormatDateYMD(Now)
    aplngNouhinDayShitei        = P_CON_DATE_SHITEI_SINGLE
    apdateNouhinDayDateFrom     = cfFormatDateYMD(Now)
    apdateNouhinDayDateTo       = cfFormatDateYMD(Now)
    aplngHikaeOutput            = P_CON_HIKAE_OUTPUT_ON

    If apstrWkComType = CON_SIIRE Then '仕入先ログイン    

        '起点日を取得
        If Not(cfGetKitenDay_Shiiresaki(aplngLogonShiiresakiCd, cfSetDatetime, apstrKitenDay, agblnDebugMode)) Then
            aplngErrorCode = P_CON_RESULT_CODE_JUCHU_KIHON_MASTER_NONE
            Exit Sub
        End If
    
        '企業リストの存在チェック
        If Not afIsExistKigyoList_Shiiresaki(aplngMstReferType, apblnFlagMaintenanceOnly, aplngLogonShiiresakiCd, aplngTenpoKbn, apstrKitenDay, agblnDebugMode) Then
            aplngErrorCode = P_CON_RESULT_CODE_KIGYO_MASTER_NONE
            Exit sub
        End If

        'ｿﾌﾒﾘ対応企業リストの存在チェック
        If Not afIsExistSoftMeritKigyo() Then
            aplngErrorCode = P_CON_RESULT_CODE_TARGET_KIGYO_NONE
            Exit sub
        End If

        '店舗リストの存在チェック
        If Not cfIsExistTenpoList_Shiiresaki(aplngMstReferType, apblnFlagMaintenanceOnly, aplngLogonShiiresakiCd, aplngTenpoKbn, apstrKitenDay, agblnDebugMode) Then
            aplngErrorCode = P_CON_RESULT_CODE_TENPO_MASTER_NONE
            Exit Sub
        End If
    
        '営業所無しユーザ全営業所操作フラグの取得
        If Not selectExistAllEigyoshoControlFlg() Then
            aplngErrorCode = 99
            Exit Sub
        End If

    Else '企業、店舗ログイン
    
        '表示店舗一覧のマスタテーブルをチェック
        If Not cfCheckSelectBoxMaster_Param(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, agblnDebugMode) Then
            aplngErrorCode = P_CON_RESULT_CODE_TENPO_MASTER_NONE
            Exit Sub
        End If
    
        '決算日＆月度ﾌﾗｸﾞを取得
        If Not(afGetKessanDayGatsudoFlg(cfIIf(aplngFcMode = G_CON_FC_MODE_NORMAL, aplngLogonKigyoCd, 0), aplngKessanDay, aplngGatsudoFlg)) Then
            aplngErrorCode = P_CON_RESULT_CODE_KIGYO_MASTER_NONE
            Exit Sub
        End If
    
        '月度開始日を取得
        Call csGetGetudo(cfSetDatetime, aplngKessanDay, aplngGatsudoFlg, apstrGatsudo)
        Call csGetGetudoDate(apstrGatsudo, aplngKessanDay, aplngGatsudoFlg, apstrKitenDay, apstrEndDay)

        '店舗リストの存在チェック
        If Not cfIsExistTenpoList_Param(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, apstrKitenDay, agblnDebugMode) Then
            aplngErrorCode = P_CON_RESULT_CODE_TENPO_MASTER_NONE
            Exit Sub
        End If
        '仕入先の存在チェック
        If Not cfIsExistShiiresakiList_Param_2(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, G_CON_TENPO_KBN_ALL, apstrKitenDay, P_CON_ONLY_KIGYO, agblnDebugMode) Then
            aplngErrorCode = P_CON_RESULT_CODE_SHIIRESAKI_NONE
            Exit Sub
        End If
        'ｿﾌﾒﾘ対象企業チェック
        If Not afIsSoftMeritKigyo() Then
            aplngErrorCode = P_CON_RESULT_CODE_TARGET_NONE
            Exit Sub
        End If																														


    End If
End Sub
%>
