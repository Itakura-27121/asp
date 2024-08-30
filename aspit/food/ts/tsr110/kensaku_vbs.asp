<!-- kensaku_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : kensaku_vbs.asp
'*  機能概要    : 検索画面のVBScript
'*  備考        : 
'*  更新履歴    : Rev 16.2.22 新規作成 by 藤本
'*                Rev 24.8.27 V2A9-991 食材別推移表のCSV出力対応 by 高柳
'************************************************************************

Sub asInitialize_Kensaku()
'************************************************************************
'*  関数名      : Function asInitialize_Kensaku()
'*  機能概要    : 検索画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 16.2.22 新規作成 by 藤本
'*                Rev 24.8.27 V2A9-991 食材別推移表のCSV出力対応 by 高柳
'************************************************************************
    
    Call csCollectOperationLog("初期表示")
    Call csWriteDebugLog("asInitialize_Kensaku(kensaku_vbs.asp)", "検索画面")
    
    '--------------------------------------------------
    '変数初期化処理
    '--------------------------------------------------
    aplngSyutsuryokuTanni       = P_CON_SYUTSURYOKU_CHIKUBETSU
    aplngMeisaiTanni            = P_CON_MEISAI_TENPO
    aplngChikuKei               = P_CON_CHIKUKEI_ARI
    aplngSougoukei              = P_CON_SOUGOUKEI_ARI
    apblnJisseki_Kingaku        = True
    apblnJisseki_Suryo          = True
    apblnJisseki_HeikinTanka    = True
    apstrShokuzaiCodeFrom       = ""
    apstrShokuzaiCodeTo         = ""
    apstrShokuzaiCode           = ""
    aplngShokuzaiCodeMethod     = G_CON_SHITEI_METHOD_VALUE
    apstrShokuzaiName           = ""
    aplngKouseihi               = P_CON_KOUSEIHI_TENPO_TANNI
    aplngHyojijun               = P_CON_HYOJIJUN_SHOKUZAI_CODE
    apblnHyojiTanka_Honbu       = True
    apblnHyojiTanka_Tenpo       = True
    apblnHyojiTanka_Flag        = False
    apdateShiireDateFrom        = cfFormatDateYMD(DateAdd("m",-11,Now))
    apdateShiireDateTo          = cfFormatDateYMD(Now)
    aplngDisplayCount           = P_CON_MAX_COUNT_DEFAULT
    apblnIsBumonExist          = False
    apblnIsSvrExist            = True
    
    
    '--------------------------------------------------
    'セレクトボックス・検索レイヤー用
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
    
    '今のif文はDB接続できてるか確認するために仮でおいてるから変えなきゃダメ true falseもつかう？
    If Not (afGetHyoujiTanka()) Then
        aplngErrorCode = P_CON_RESULT_CODE_KIGYO_MASTER_NONE
        Exit Sub
    End If

    '企業リストの存在チェック
    If Not cfIsExistKigyoList_Param(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, apstrKitenDay, agblnDebugMode) Then
        aplngErrorCode = P_CON_RESULT_CODE_KIGYO_MASTER_NONE
        Exit sub
    End If
    '仕入先リストの存在チェック
    If Not cfIsExistShiiresakiList_Param_2(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, apstrKitenDay, cfIIf(apblnIsTenpo,2,1) , agblnDebugMode) Then
        aplngErrorCode = P_CON_RESULT_CODE_SHIIRESAKI_MASTER_NONE
        Exit sub
    End If
    '店舗リストの存在チェック
    If Not cfIsExistTenpoList_Param(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, apstrKitenDay, agblnDebugMode) Then
        aplngErrorCode = P_CON_RESULT_CODE_TENPO_MASTER_NONE
        Exit Sub
    End If
    '食材大分類の存在チェックを行う
    If Not cfIsExistShokuzaiDaibunruiList_Param(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, apstrKitenDay, agblnDebugMode) Then
        aplngErrorCode = P_CON_RESULT_CODE_DAIBUNRUI_MASTER_NONE
        Exit sub
    End If

    '部門の存在チェックを行う(結果を変数に保持)
    apblnIsBumonExist = cfIsExistBumonList_Param(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, apstrKitenDay, agblnDebugMode)
    
End Sub
%>
