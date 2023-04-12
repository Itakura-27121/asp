<!-- kensaku_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : kensaku_vbs.asp
'*  機能概要    : 検索画面のVBScript
'*  備考        : 
'*  更新履歴    : Rev 16.8.25 新規作成 by 吉村み
'*              : Rev 23.4.11  No.453 納品明細書の保持期間の延長対応 by 吉田
'************************************************************************

Sub asInitialize_Kensaku()
'************************************************************************
'*  関数名      : Function asInitialize_Kensaku()
'*  機能概要    : 検索画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 16.8.25 新規作成 by 吉村み
'*              : Rev 19.7.18  No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'*              : Rev 23.4.11  No.453 納品明細書の保持期間の延長対応 by 吉田
'************************************************************************
    
    Call csCollectOperationLog("初期表示")
    Call csWriteDebugLog("asInitialize_Kensaku(kensaku_vbs.asp)", "検索画面")
    
    '--------------------------------------------------
    '変数初期化処理
    '--------------------------------------------------
    apstrDenpyoBangouFrom      = ""
    apstrDenpyoBangouTo        = ""
    apstrDenpyoBangou          = ""
    aplngCodeMethod            = G_CON_SHITEI_METHOD_VALUE
    apdateSeisanShiireFrom     = cfFormatDateYMD(Now)
    apdateSeisanShiireTo       = cfFormatDateYMD(Now)
    aplngDisplayCount          = P_CON_MAX_COUNT_DEFAULT
    apblnIsError               = False
    
    
    '--------------------------------------------------
    'マスタから起点日取得
    '--------------------------------------------------
    '[M_ｺﾝﾄﾛｰﾙ]から情報取得
    If Not afSelectMControl() Then
        aplngErrorCode = G_CON_RESULT_CODE_NG
        Exit Sub
    End If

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
    If Not cfIsExistShiiresakiList_Param(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, apstrKitenDay, agblnDebugMode) Then
        aplngErrorCode = P_CON_RESULT_CODE_SHIIRESAKI_MASTER_NONE
        Exit Sub
    End If   

    'TODO:2023/04/11 以下16行追加（このコメントは削除します）【処理内容：参照日付をここで取得。詳細設計書シート6.処理仕様におけるCTRL00(3)の処理】
    '参照日を取得
    Dim xResultCode
    Dim xReferLimitDate
    xResultCode = cfGetReferLimitDateByKey_ForKigyoUser("SAMPLE", xReferLimitDate)
    Select Case xResultCode
    Case SQL_SUCCESS
        Call csWriteDebugLog("tsr140_asInitialize_Kensaku", "参照下限期間表示用テキスト＝" & xReferLimitDate.LimitDateText)
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = P_CON_RESULT_CODE_SANSHOUKIKAN_GAI
        End If
        Exit Sub
    End Select

End Sub
%>
