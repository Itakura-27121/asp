<!-- kensaku_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : kensaku_vbs.asp
'*  機能概要    : 検索画面のVBScript
'*  備考        : 
'*  更新履歴    : Rev 17.2.6 No.16_059 レシピPJ(調理工程表) 新規作成 by 森川
'*              : Rev 24.8.7 V2A9-1064 半製品生産入力、調理工程表からメニューレシピ設定への遷移画面の表示方法統一対応 (s-1337) by 白水
'************************************************************************

Sub asInitialize_Kensaku()
'************************************************************************
'*  関数名      : Function asInitialize_Kensaku()
'*  機能概要    : 検索画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 17.2.6 No.16_059 レシピPJ(調理工程表) 新規作成 by 森川
'*              : Rev 24.8.7 V2A9-1064 半製品生産入力、調理工程表からメニューレシピ設定への遷移画面の表示方法統一対応 (s-1337) by 白水
'************************************************************************
    
    Call csCollectOperationLog("初期表示")
    Call csWriteDebugLog("asInitialize_Kensaku(kensaku_vbs.asp)", "検索画面")
    
    '--------------------------------------------------
    '変数初期化処理
    '--------------------------------------------------
    apblnIsHaisouBumon                  = False
    aplngDisplayCount                   = P_CON_MAX_COUNT_DEFAULT
    aplngKouteihyoSearchTarget          = P_CON_KOUTEIHYO_SEARCH_TARGET_ALL
    aplngNotCreated_TemporarySaveKubun  = P_CON_TEMPORARY_SAVE_KUBUN_INCLUDE_TEMP
    aplngChouriKouteiKubun              = cfIIf(apblnIsTenpo,P_CON_CHOURI_KBN_TENPO, P_CON_CHOURI_KBN_GYOTAI)
    aplngMenuCodeShiteiMethod           = G_CON_SHITEI_METHOD_VALUE
    aplngHanseihinCodeShiteiMethod      = G_CON_SHITEI_METHOD_VALUE
    apdateKijunDate                     = cfFormatDateYMD(Now)
    aplngShokuzaiCodeShiteiMethod       = G_CON_SHITEI_METHOD_VALUE
    aplngResultCode                     = G_CON_RESULT_CODE_SUCCESSFUL
    aplngZeihyojiKubun                  = G_CON_TAX_HYOJI_KUBUN_EXCLUDE 
    
    '--------------------------------------------------
    'マスタから起点日取得
    '--------------------------------------------------
    '表示店舗一覧のマスタテーブルをチェック
    If Not cfCheckSelectBoxMaster_Param(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, agblnDebugMode) Then
        aplngResultCode = P_CON_RESULT_CODE_TENPO_MASTER_NONE
        Exit Sub
    End If
    
    '決算日＆月度ﾌﾗｸﾞを取得
    If Not(afGetKessanDayGatsudoFlg(cfIIf(aplngFcMode = G_CON_FC_MODE_NORMAL, aplngLogonKigyoCd, 0), aplngKessanDay, aplngGatsudoFlg)) Then
        aplngResultCode = P_CON_RESULT_CODE_KIGYO_MASTER_NONE
        Exit Sub
    End If
    
    '月度開始日を取得
    Call csGetGetudo(cfSetDatetime, aplngKessanDay, aplngGatsudoFlg, apstrGatsudo)
    Call csGetGetudoDate(apstrGatsudo, aplngKessanDay, aplngGatsudoFlg, apstrKitenDay, apstrEndDay)
    
    '--------------------------------------------------
    'ログイン店舗が配送部門かチェック（店舗ログイン時のみ）
    '--------------------------------------------------
    If apblnIsTenpo Then
        If Not afCheckLoginTenpoKubun() Then
            aplngResultCode = P_CON_RESULT_CODE_TENPO_MASTER_NONE
        End If
    End If
    
    '--------------------------------------------------
    'セレクトボックス・検索レイヤー用（本部ログイン時のみ）
    '--------------------------------------------------
    If Not apblnIsTenpo Then
        '業態リストの存在チェック
        If Not cfIsExistGyotaiList_Param(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, apstrKitenDay, agblnDebugMode) Then
            aplngResultCode = P_CON_RESULT_CODE_GYOTAI_MASTER_NONE
            Exit Sub
        End If
        '店舗リストの存在チェック
        If Not cfIsExistTenpoList_Param(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, apstrKitenDay, agblnDebugMode) Then
            aplngResultCode = P_CON_RESULT_CODE_TENPO_MASTER_NONE
            Exit Sub
        End If
    
        'ログイン企業のレイアウトリストを取得
        Set apLayoutListDBResult = afSelectLayoutList()
        Select Case apLayoutListDBResult.Code
        Case SQL_SUCCESS
        Case SQL_DATA_NONE
            aplngResultCode = P_CON_RESULT_CODE_KOTEIHYO_NONE
            Exit Sub
        Case Else
            'SQL_NG
            If apLayoutListDBResult.IsSystemRetryPossible() Then
                aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
            Else
                aplngResultCode = G_CON_RESULT_CODE_NG
            End If
            Exit Sub
        End Select
    End If
    
End Sub
%>
