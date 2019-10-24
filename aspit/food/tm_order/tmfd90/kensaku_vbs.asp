<!-- kensaku_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : kensaku_vbs.asp
'*  機能概要    : 検索画面のVBScript
'*  備考        : 
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************

Sub asInitialize_Kensaku()
'************************************************************************
'*  関数名      : Function asInitialize_Kensaku()
'*  機能概要    : 検索画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
    
    Call csCollectOperationLog("初期表示")
    Call csWriteDebugLog("asInitialize_Kensaku(kensaku_vbs.asp)", "検索画面")
    
    '--------------------------------------------------
    '変数初期化処理
    '--------------------------------------------------
    aplngDisplayCount           = P_CON_MAX_COUNT_DEFAULT
    apstrKigyoCodeFrom          = ""
    apstrKigyoCodeTo            = ""
    aplngKigyoCodeShiteiMethod  = G_CON_SHITEI_METHOD_VALUE
    apstrKigyoName              = ""
    aplngKigyoNameShiteiMethod  = G_CON_NAME_SHITEI_METHOD_FUZZY_SEARCH
    aplngSettingMethod          = P_CON_SETTING_ALLSETTING
    apblnPrecedence             = false

    aplngResultCode         = G_CON_RESULT_CODE_SUCCESSFUL
    
    
    '--------------------------------------------------
    'セレクトボックス・検索レイヤー用
    '--------------------------------------------------
    '起点日を取得
    If Not(cfGetKitenDay_Shiiresaki(aplngLogonShiiresakiCd, cfSetDatetime, apstrKitenDay, agblnDebugMode)) Then
        aplngResultCode = P_CON_RESULT_CODE_JUCHU_KIHON_MASTER_NONE
        Exit Sub
    End If
    
    '企業リストの存在チェック
    If Not cfIsExistKigyoList_Shiiresaki(aplngMstReferType, apblnFlagMaintenanceOnly, aplngLogonShiiresakiCd, aplngTenpoKbn, apstrKitenDay, agblnDebugMode) Then
        aplngResultCode = P_CON_RESULT_CODE_KIGYO_MASTER_NONE
        Exit sub
    End If

    
End Sub
%>
