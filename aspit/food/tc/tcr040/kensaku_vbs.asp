<!-- kensaku_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : kensaku_vbs.asp
'*  機能概要    : 検索画面のVBScript
'*  備考        : 
'*  更新履歴    : Rev 16.1.25  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 末永
'************************************************************************

Sub asInitialize_Kensaku()
'************************************************************************
'*  関数名      : Function asInitialize_Kensaku()
'*  機能概要    : 検索画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 16.1.25  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 末永
'************************************************************************
    
    Call csCollectOperationLog("初期表示")
    Call csWriteDebugLog("asInitialize_Kensaku(kensaku_vbs.asp)", "検索画面")
    
    '--------------------------------------------------
    '変数初期化処理
    '--------------------------------------------------
    apstrMenuCodeFrom           = ""
    apstrMenuCodeTo             = ""
    apstrMenuCode               = ""
    aplngMenuCodeMethod         = G_CON_SHITEI_METHOD_VALUE
    apstrMenuName               = ""
    aplngKikanKbn               = csLoadCookie("rdoKikanKubun",P_CON_KBN_KIKAN_HIDUKE)
    aplngShiteiKbn              = csLoadCookie("rdoShiteiKubun",P_CON_KBN_SHITEI_RANGE)
    aplngOutputKbn              = csLoadCookie("rdoOutputKubun",P_CON_KBN_OUTPUT_TENPO_MEISAI)
    aplngHyojiKbn               = csLoadCookie("rdoHyojiJun",P_CON_KBN_SORT_KIJI)
    aplngSortKbn                = csLoadCookie("rdoSortJun",P_CON_KBN_SORT_ASC)
    apdateRangeDateFrom         = cfFormatDateYMD(Now)
    apdateRangeDateTo           = cfFormatDateYMD(Now)
    aplngRangeDateDays          = cfGetDaysInMonth(Now) 'システム日の月末日付'
    apblnIsError                = False
    
    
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
        aplngErrorCode = 101
        Exit Sub
    End If
    
    '月度開始日を取得
    Call csGetGetudo(cfSetDatetime, aplngKessanDay, aplngGatsudoFlg, apstrGatsudo)
    Call csGetGetudoDate(apstrGatsudo, aplngKessanDay, aplngGatsudoFlg, apstrKitenDay, apstrEndDay)
    
    
    '店舗リストの存在チェック
    If Not cfIsExistTenpoList_Param(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, apstrKitenDay, agblnDebugMode) Then
        aplngErrorCode = P_CON_RESULT_CODE_TENPO_MASTER_NONE
        Exit Sub
    End If
    '地区リストの存在チェック
    If Not cfIsExistChikuList_Param(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, apstrKitenDay, agblnDebugMode) Then
        aplngErrorCode = P_CON_RESULT_CODE_CHIKU_MASTER_NONE
        Exit Sub
    End If
    '業態リストの存在チェック
    If Not cfIsExistGyotaiList_Param(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, apstrKitenDay, agblnDebugMode) Then
        aplngErrorCode = P_CON_RESULT_CODE_GYOTAI_MASTER_NONE
        Exit Sub
    End If

    
End Sub
%>
