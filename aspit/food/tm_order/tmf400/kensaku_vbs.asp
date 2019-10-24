<!-- kensaku_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : kensaku_vbs.asp
'*  機能概要    : 検索画面のVBScript
'*  備考        : 
'*  更新履歴    : Rev 15.7.3   新規作成 by 安田
'*              : Rev 16.3.17  基点日の取得処理を省略 by 森川
'*              : Rev 16.5.9   センターフィー設定の項目追加と全企業オープン（No.15_086 仕入データアップロード） by 高木
'************************************************************************

Sub asInitialize_Kensaku()
'************************************************************************
'*  関数名      : Function asInitialize_Kensaku()
'*  機能概要    : 検索画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 15.7.3   新規作成 by 安田
'*              : Rev 15.11.10 No.15_055 伝票制御の区分追加 by 末永
'*              : Rev 16.3.17  基点日の取得処理を省略 by 森川
'*              : Rev 16.5.9   センターフィー設定の項目追加と全企業オープン（No.15_086 仕入データアップロード） by 高木
'************************************************************************
    
    Call csCollectOperationLog("初期表示")
    '--------------------------------------------------
    '変数初期化処理
    '--------------------------------------------------
    apintDisplayCount              = P_CON_MAX_COUNT_DEFAULT
    apintShiiresakiCodeMethod      = G_CON_SHITEI_METHOD_VALUE
    apintJishaShiiresakiCodeMethod = G_CON_SHITEI_METHOD_VALUE
    apintShiiresakiNameMethod      = G_CON_NAME_SHITEI_METHOD_FUZZY_SEARCH
    apintSettingMethod             = P_CON_SETTING_ALLSETTING
    apintHyojijunMethod            = P_CON_HYOJIJUN_SHIIRESAKI
    apblnPrecedence                = True
    apblnCenterFeeKigyo            = False
    
    '--------------------------------------------------
    'セレクトボックス・検索レイヤー用
    '--------------------------------------------------
    '※Rev 16.3.17 セレクト・レイヤは使用しない画面のため基点日の取得処理を省略
    '基点日には空をセットし、存在チェック時に閉店判断は行わない

    apstrKitenDay = ""
    
    '表示店舗一覧のマスタテーブルをチェック
    If Not cfCheckSelectBoxMaster_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apblnConst_DebugMode) Then
        apintErrorCode = 102
        Exit Sub
    End If
    
    '企業リストの存在チェック
    If Not cfIsExistKigyoList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
        apintErrorCode = 101
        Exit sub
    End If
    '店舗リストの存在チェック
    If Not cfIsExistTenpoList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
        apintErrorCode = 102
        Exit Sub
    End If

    '銀行マスタ(M_銀行,M_銀行支店)の存在チェック
    If Not afIsExistGinko() Then
        Exit Sub
    End If

End Sub
%>
