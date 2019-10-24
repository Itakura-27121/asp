<!-- kensaku_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : kensaku_vbs.asp
'*  機能概要    : 検索画面のVBScript
'*  備考        : 
'*  更新履歴    : Rev 17.1.30 新規作成 by力久
'************************************************************************

Sub asInitialize_Kensaku()
'************************************************************************
'*  関数名      : Function asInitialize_Kensaku()
'*  機能概要    : 検索画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 17.1.30 新規作成 by力久
'************************************************************************
    
    Call csCollectOperationLog("初期表示")
    Call csWriteDebugLog("asInitialize_Kensaku(kensaku_vbs.asp)", "検索画面")
    
    '--------------------------------------------------
    '変数初期化処理
    '--------------------------------------------------
    apNouhinDay                     = cfFormatDateYMD(Now)
    apblnDisplayBeforeHacchuJime    = False
    
    
    '--------------------------------------------------
    'マスタから起点日取得
    '--------------------------------------------------
    If Not apstrWkComType = CON_SIIRE Then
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
        '仕入先リストの存在チェック
        If Not cfIsExistShiiresakiList_Param_3(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, apstrKitenDay, 0, 0, agblnDebugMode) Then
            aplngErrorCode = P_CON_RESULT_CODE_KIGYO_SHIIRESAKI_MASTER_NONE
            Exit Sub
        End If
    
    Else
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
        '店舗リストの存在チェック
        If Not cfIsExistTenpoList_Shiiresaki(aplngMstReferType, apblnFlagMaintenanceOnly, aplngLogonShiiresakiCd, aplngTenpoKbn, apstrKitenDay, agblnDebugMode) Then
            aplngErrorCode = P_CON_RESULT_CODE_TENPO_MASTER_NONE
            Exit Sub
        End If
    End If

End Sub
%>
