<!-- kensaku_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : kensaku_vbs.asp
'*  機能概要    : 検索画面のVBScript
'*  備考        : 
'*  更新履歴    : Rev 16.9.2 新規作成 by 藤本
'*              : Rev 23.5.09 V2A9-488トーホー様買掛システム（1次フェーズ）（s-1190） by 中間
'************************************************************************

Sub asInitialize_Kensaku()
'************************************************************************
'*  関数名      : Function asInitialize_Kensaku()
'*  機能概要    : 検索画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 16.9.2 新規作成 by 藤本
'*              : Rev 23.5.09 V2A9-488トーホー様買掛システム（1次フェーズ）（s-1190） by 中間
'************************************************************************
    
    Call csCollectOperationLog("初期表示")
    Call csWriteDebugLog("asInitialize_Kensaku(kensaku_vbs.asp)", "検索画面")
    
    '--------------------------------------------------
    '変数初期化処理
    '--------------------------------------------------
    '納品予定日はシステム日付+1(翌日)を設定
    apdateNouhinYoteiDateFrom   = cfFormatDateYMD(DateAdd("d", 1, Now))

    aplngDispJoken              = P_CON_DISP_JOKEN_TENPO
    aplngOutputKubun            = P_CON_OUTPUT_KUBUN_KIGYO
    aplngDispTanni              = P_CON_DISP_TANNI_HACCHU
    aplngSabunOutput            = P_CON_SABUN_OUTPUT_ALL
    
    aplngGyoshaShokuzaiCodeMethod = G_CON_SHITEI_METHOD_VALUE
    apstrGyoshaShokuzaiCodeFrom      = ""
    apstrGyoshaShokuzaiCodeTo        = ""
    apstrGyoshaShokuzaiCode          = ""
    apstrGyoshaShokuzaiName          = ""
    
    aplngKaiPageHaisouPattern = P_CON_KAI_PAGE_HAISOU_PATTERN_OFF
    
    
    '--------------------------------------------------
    'セレクトボックス・検索レイヤー用
    '--------------------------------------------------
    '起点日を取得
    If Not(cfGetKitenDay_Shiiresaki(aplngLogonShiiresakiCd, cfSetDatetime, apstrKitenDay, agblnDebugMode)) Then
        aplngErrorCode = P_CON_RESULT_CODE_JUCHU_KIHON_MASTER_NONE
        Exit Sub
    End If

    '営業所無しユーザ全営業所操作フラグの取得
	If Not selectExistAllEigyoshoControlFlg() Then
	    aplngErrorCode = G_CON_RESULT_CODE_NG
	    Exit Sub
	End If

    '企業リストの存在チェック
    If Not cfIsExistKigyoList_Shiiresaki(aplngMstReferType, apblnFlagMaintenanceOnly, aplngLogonShiiresakiCd, aplngTenpoKbn, apstrKitenDay, agblnDebugMode) Then
        aplngErrorCode = P_CON_RESULT_CODE_KIGYO_MASTER_NONE
        Exit sub
    End If

    'MNT_特別ﾗﾍﾞﾙ置換より"納品予定日"の置換ラベル取得処理
    If Not afGetNohinDateLabelText(aplbltextNohinYoteiDate) Then
        aplngErrorCode = G_CON_RESULT_CODE_NG
        Exit Sub
    End If
    
End Sub



%>
