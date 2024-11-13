<!-- kensaku_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : kensaku_vbs.asp
'*  機能概要    : 検索画面のVBScript
'*  備考        : 
'*  更新履歴    : Rev 16.8.25 新規作成 by 吉村み
'*              : Rev 23.4.12  V2A9-453 納品明細書の保持期間の延長対応（s-1207） by 吉田
'************************************************************************

Sub asInitialize_Kensaku()
'************************************************************************
'*  関数名      : Function asInitialize_Kensaku()
'*  機能概要    : 検索画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 16.8.25 新規作成 by 吉村み
'*              : Rev 19.7.18  No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'*              : Rev 23.4.12  V2A9-453 納品明細書の保持期間の延長対応（s-1207） by 吉田
'*              : Rev 24.10.31  V2A9-868 納品明細書の改正電子帳簿保存法対応（s-1257） by 山下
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
    apstrShiireKingakuFrom     = ""
    apstrShiireKingakuTo       = ""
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
    'マスタから画面制御用項目取得
    '--------------------------------------------------
    '[M_企業修正].[電子帳簿利用区分_納品明細書]を取得
    If Not afSelectKigyoRevision(aplngLogonKigyoCd) Then
        aplngErrorCode = P_CON_RESULT_CODE_KIGYO_REVISION
        Exit Sub
    End If
    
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
    '参照日を取得
    If Trim(Session("ComType")) <> CON_ASPIT Then
        '管理者以外ログインの場合
        If Not afGetLimitDate() Then
            aplngErrorCode = MSG_ERR057
            Exit Sub
        End If
    End If

End Sub
%>
