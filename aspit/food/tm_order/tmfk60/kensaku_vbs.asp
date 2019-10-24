<!-- kensaku_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : kensaku_vbs.asp
'*  機能概要    : 検索画面のVBScript
'*  備考        : 
'*  更新履歴    : Rev 16.8.24 新規作成 by 力久
'************************************************************************

Sub asInitialize_Kensaku()
'************************************************************************
'*  関数名      : Function asInitialize_Kensaku()
'*  機能概要    : 検索画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 16.8.24 新規作成 by 力久
'************************************************************************
    Call csCollectOperationLog("初期表示")
    Call csWriteDebugLog("asInitialize_Kensaku(kensaku_vbs.asp)", "検索画面")
    
    '--------------------------------------------------
    '変数初期化処理
    '--------------------------------------------------
    apstrGroupCodeFrom      = ""
    apstrGroupCodeTo        = ""
    apstrGroupCode          = ""
    aplngGroupCodeMethod    = G_CON_SHITEI_METHOD_VALUE
    apstrGroupName          = ""
    aplngDisplayCount           = P_CON_MAX_COUNT_DEFAULT
    apblnIsError                = False
    aplngDisplayTarget      = P_CON_DISPLAY_TARGET_ALL
    
    
    '--------------------------------------------------
    'マスタから起点日取得
    '--------------------------------------------------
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

    '店舗リストの存在チェック
    If Not cfIsExistTenpoList_Param(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, apstrKitenDay, agblnDebugMode) Then
        aplngErrorCode = P_CON_RESULT_CODE_TENPO_MASTER_NONE
        Exit Sub
    End If
    
    '仕入先の存在チェック
    If Not afIsExistShiiresaki_TenpoShitei_List_Param("0", apstrKitenDay, agblnDebugMode) Then
        Exit Sub
    End If

	'店舗表示順を取得 
    If Not apblnIsTenpo Then
        If Not afGetTenpoIdx(aplngLogonTenpoCd, apTenpoIdx) Then
            Exit Sub
        End If
    Else
        apTenpoIdx = 0
    End If
    
End Sub
%>
