<!-- kensaku_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : kensaku_vbs.asp
'*  機能概要    : 検索画面のVBScript
'*  備考        : 
'*  更新履歴    : Rev 15.2.27 新規作成 by 田中
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 16.3.14  No.15_085 棚卸記入表項目追加 By 力久
'*              : Rev 16.6.7  No.16_007 ホンダ開発 By 力久
'************************************************************************

Sub asInitialize_Kensaku()
'************************************************************************
'*  関数名      : Function asInitialize_Kensaku()
'*  機能概要    : 検索画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 15.2.27 新規作成 by 田中
'*              : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 16.3.14  No.15_085 棚卸記入表項目追加 By 力久
'*              : Rev 16.6.7  No.16_007 ホンダ開発 By 力久
'************************************************************************
    Dim xstrStartDay                    '対象開始日wk
    Dim xstrKitenDay                    '基点日wk(締年月の月度終了日の算出)
    
    '--------------------------------------------------
    '変数初期化処理
    '--------------------------------------------------
    apintBumonListExistFlg              = 1
    apintHyojijun                       = P_CON_HYOJIJUN_HACCHUBUNRUI
    apintShuturyokuTanni                = P_CON_SHUTURYOKU_TANNI_TENPO_HACCHU
    apstrdateKijunDate                  = cfFormatDateYMD(Now)
    aplngOutputConf                     = P_CON_OUTPUT_CONF_ENTRY_A
    apintVarCode                        = P_CON_OUTPUT_VARCODE_TENPO
    apintHanseihinKubun                 = P_CON_HANSEIHIN_KUBUN_ALL
    aplngShowHanseihinKubun             = (cfNullToDefault(Request.Cookies("lngShowHanseihinKubun"), "0") = "1")
    apintIncludeKeihiKamokuShokuzai     = P_CON_INCLUDE_KEIHI_KAMOKU_SHOKUZAI_INCLUDE
    aplngShowKeihiKamokuShokuzai        = (cfNullToDefault(Request.Cookies("lngShowKeihiKamokuShokuzai"), "0") = "1")
    apblnShowOnlyZaikoPositive          = (cfNullToDefault(Request.Cookies("blnShowOnlyZaikoPositive"), "1") = "1")
    apblnFilterNoUseShokuzai            = (cfNullToDefault(Request.Cookies("blnFilterNoUseShokuzai"), "0") = "1")
    apintMonthOfNoUseForFilter          = cfTryCLng(Request.Cookies("intMonthOfNoUseForFilter"), 1)
    aplngKigyoCd                        = 0
    apintTenpoCd                        = 0
    apintBumonCd                        = 0
    aplngHacchuBunruiCd                 = 0
    aplngKigyoCdSvr                     = 0

    Call csCollectOperationLog("初期表示")

    '--------------------------------------------------
    'セレクトボックス・検索レイヤー用
    '--------------------------------------------------
    '--------------------------------------------------
	'M_在庫ｺﾝﾄﾛｰﾙのデータ取得
    '--------------------------------------------------
	If Not afGetZaikoControlM(apintTanaorosiJisiKubun, apintBunruiTanaorosiKubun, apintTanaorosiRironUseKubun, apstrShimeYm, apintRironZaikoDispKubun, aplngTankaTaniUseKubun, aplngBikouDispFlg) Then
		Exit Sub
	End If
	
    Select Case apintTanaorosiJisiKubun
    Case 1 '部門単位
        apintBumonFlagNoSelect = 1
        apintBumonEnableNoConfig = 0
    Case 2 '店舗単位
        apintBumonFlagNoSelect = 1
        apintBumonEnableNoConfig = 1
    End Select
	
    '--------------------------------------------------
    'M_発注ｺﾝﾄﾛｰﾙのデータ取得(発注分類表示制御使用ﾌﾗｸﾞ_部門：発注分類リスト制御)
    '--------------------------------------------------
    If Not(afGetHacchuBunruiBindBumonKubun(aplngLogonKigyoCd, apintHacchuBunruiBindBumonKubun)) Then
        Exit Sub
    End If
	
    '--------------------------------------------------
    'M_企業情報(決算日＆月度ﾌﾗｸﾞ)を取得
    '--------------------------------------------------
    If Not(afGetKessanDayGatsudoFlg(apintKessanDay, apintGatsudoFlg)) Then
        Exit Sub
    End If
    
    '--------------------------------------------------
    '対象月度、基点日を取得
    '--------------------------------------------------
    Call csGetGetudo(cfSetDatetime, apintKessanDay, apintGatsudoFlg, apstrGatsudo)
    Call csGetGetudoDate(apstrGatsudo, apintKessanDay, apintGatsudoFlg, apstrKitenDay, apstrEndDay)

    '--------------------------------------------------
    '締年月の月度終了日の算出
    '--------------------------------------------------
    Call csGetGetudoDate(apstrShimeYm, apintKessanDay, apintGatsudoFlg, xstrKitenDay, apstrBumonListEndDay)
    
    '--------------------------------------------------
    '表示店舗一覧のマスタテーブルをチェック
    '--------------------------------------------------
    If Not cfCheckSelectBoxMaster_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apblnConst_DebugMode) Then
        apintErrorCode = 102
        Exit Sub
    End If
    
    '--------------------------------------------------
    '企業リストの存在チェック
    '--------------------------------------------------
    If apintFcMode = G_CON_FC_MODE_SEE Then
        If Not cfIsExistKigyoList_Param_2(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, 1, apblnConst_DebugMode) Then
            apintErrorCode = 101
            Exit sub
        End If
    End If
    
    '--------------------------------------------------
    '店舗リストの存在チェック
    '--------------------------------------------------
    If Not cfIsExistTenpoList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
        apintErrorCode = 102
        Exit Sub
    End If
    
    '--------------------------------------------------
    '部門リストの存在チェック
    '--------------------------------------------------
    If Not cfIsExistBumonList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
        apintBumonListExistFlg = 0
    End If
    
    '--------------------------------------------------
    '大分類リストの存在チェック
    '--------------------------------------------------
    If Not cfIsExistShokuzaiDaiBunruiList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
        apintErrorCode = 103
        Exit Sub
    End If
    
    '--------------------------------------------------
    '出力対象期間FROMを取得
    '--------------------------------------------------
    Call csGetGetudoDate(apstrShimeYm, apintKessanDay, apintGatsudoFlg, apstrStartDay, apstrEndDay)
    '対象From
    apstrTaisyoFrom = DateAdd("d", 1, apstrEndDay)
    apstrTaisyoFrom = Datepart("yyyy",apstrTaisyoFrom) & "/" & right("0" & Datepart("m",apstrTaisyoFrom),2) & "/" & right("0" & apstrTaisyoFrom, 2)
    
    '--------------------------------------------------
    '出力対象期間TOを取得
    '--------------------------------------------------
    xstrStartDay = DateAdd("m", 2, apstrEndDay)
    Call csGetGetudoDate(xstrStartDay, apintKessanDay, apintGatsudoFlg, apstrStartDay, apstrEndDay)
    '対象To
    apstrTaisyoTo = apstrEndDay

End Sub


%>
