<!-- kensaku_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : kensaku_vbs.asp
'*  機能概要    : 検索画面のVBScript
'*  備考        : 
'*  更新履歴    : Rev 16.4.22 新規作成 by 力久
'*              : Rev 17.11.21 No.17_022 食材ステータスの確認機能（s-698） by 力久
'************************************************************************

Sub asInitialize_Kensaku()
'************************************************************************
'*  関数名      : Function asInitialize_Kensaku()
'*  機能概要    : 検索画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 16.4.22 新規作成 by 力久
'*              : Rev 17.11.21 No.17_022 食材ステータスの確認機能（s-698） by 力久
'************************************************************************
    
    Call csCollectOperationLog("初期表示")
    Call csWriteDebugLog("asInitialize_Kensaku(kensaku_vbs.asp)", "検索画面")
    
    '--------------------------------------------------
    '変数初期化処理
    '--------------------------------------------------
    aplngDisplayCount           = P_CON_MAX_COUNT_DEFAULT
    apblnIsError                = False

    aplngEntryType              = P_CON_ENTRY_TYPE_ALL
    aplngIraiDayShitei          = P_CON_DATE_SHITEI_NOTHING
    aplngKaitouKigenShitei      = P_CON_DATE_SHITEI_MULTIPLE
    apdateIraiDayDateFrom       = cfFormatDateYMD(DateAdd("D", +1, DateAdd("M",-1,Now)))
    apdateIraiDayDateTo         = cfFormatDateYMD(Now)
    aplngTargetShitei           = P_CON_TARGET_SHORI_NOT_COMPLETE
    If apblnIsShiire Then
        apdateKaitouKigenDateFrom   = cfFormatDateYMD(Now)
        apdateKaitouKigenDateTo     = cfFormatDateYMD(DateAdd("D", -1, DateAdd("M",+1,Now)))
    Else
        apdateKaitouKigenDateFrom   = Left(cfFormatDateYMD(Now), 8) & "01"                      '月初
        apdateKaitouKigenDateTo     = Left(cfFormatDateYMD(Now), 8) &  cfGetDaysInMonth(Now)    '月末
    End If
    aplngKigyoShokuzaiCodeMethod    = G_CON_SHITEI_METHOD_VALUE
    apstrKigyoShokuzaiCodeFrom      = ""
    apstrKigyoShokuzaiCodeTo        = ""
    apstrKigyoShokuzaiCode          = ""
    apstrKigyoShokuzaiName          = ""
    
    '--------------------------------------------------
    'セレクトボックス・検索レイヤー用
    '--------------------------------------------------
    
    If apstrWkComType = CON_SIIRE Then '仕入先ログイン   
        '起点日を取得
        If Not(cfGetKitenDay_Shiiresaki(aplngLogonShiiresakiCd, cfSetDatetime, apstrKitenDay, agblnDebugMode)) Then
            aplngErrorCode = P_CON_RESULT_CODE_JUCHU_KIHON_MASTER_NONE
            Exit Sub
        End If
    
        '企業リストの存在チェック
        If Not cfIsExistKigyoList_Shiiresaki(aplngMstReferType, apblnFlagMaintenanceOnly, aplngLogonShiiresakiCd, aplngTenpoKbn, apstrKitenDay, agblnDebugMode) Then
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

    Else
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

        'ｿﾌﾒﾘ対象企業チェック
        If Not afIsSoftMeritKigyo() Then
            aplngErrorCode = P_CON_RESULT_CODE_TARGET_NONE
            Exit Sub
        End If
    
        '月度開始日を取得
        Call csGetGetudo(cfSetDatetime, aplngKessanDay, aplngGatsudoFlg, apstrGatsudo)
        Call csGetGetudoDate(apstrGatsudo, aplngKessanDay, aplngGatsudoFlg, apstrKitenDay, apstrEndDay)

        '仕入先の存在チェック
        If Not cfIsExistShiiresakiList_Param_3(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, G_CON_TENPO_KBN_ALL, apstrKitenDay, aplngShiiresakiListWhere, P_CON_NOT_REFER_TORIHIKI, agblnDebugMode) Then
            aplngErrorCode = P_CON_RESULT_CODE_SHIIRESAKI_NONE
            Exit Sub
        End If


    End If
    
End Sub
%>
