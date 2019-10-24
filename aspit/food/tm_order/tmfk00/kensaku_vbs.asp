<!-- kensaku_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : kensaku_vbs.asp
'*  機能概要    : 検索画面のVBScript
'*  備考        : 
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'************************************************************************



Sub asInitialize_Kensaku()
'************************************************************************
'*  関数名      : Function asInitialize_Kensaku()
'*  機能概要    : 検索画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'************************************************************************
    
    Call csCollectOperationLog("初期表示")
    Call csWriteDebugLog("asInitialize_Kensaku(kensaku_vbs.asp)", "検索画面")
    
    '--------------------------------------------------
    '変数初期化処理
    '--------------------------------------------------
    aplngDisplayCount           = P_CON_MAX_COUNT_DEFAULT
    apblnIsError                = False
    
    '--------------------------------------------------
    'Request値の取得
    '--------------------------------------------------
    Call asGetRequestArgs()

    '--------------------------------------------------
    '起点日の取得
    '--------------------------------------------------
    If Not(afGetKitenDay()) Then
    	Exit Sub
    End If

    '--------------------------------------------------
    '各リストの取得
    '--------------------------------------------------
    If Not(afIsExistsEachLists()) Then
        Exit Sub
    End If

    If apstrWkComType = CON_HONBU Then
        If Not(afCheckMasterContents()) Then
            Exit Sub
        End If
    Else
        If Not(afCheckMasterContents_Siire()) Then
            Exit Sub
        End If

    End If

    
End Sub
%>

<%
Sub asGetRequestArgs()
'************************************************************************
'*  関数名      : asGetRequestArgs()
'*  機能概要    : リクエストパラメタの取得
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'************************************************************************
    aplngSearchFlag_ShokuzaiForce = 0
    aplngRequest_GyotaiOptionCount = 0
    If Request.QueryString.Count <> 0 Then
        aplngRequest_StartMode              = cfRequestToCLng("hidStartMode", P_CON_START_MODE_NORMAL)
        aplngRequest_KensakuKijunKubun      = cfIIf(Request.QueryString.Count <> 0, Request.QueryString("hidKensakuKijunKubun"), P_CON_DISPLAY_NOSELECT)
        aplngRequest_KigyoCd                = cfRequestToCLng("hidKigyoCd", 0)
        apstrRequest_KigyoShokuzaiCd        = cfRequestToCStr("hidKigyoShokuzaiCd")
        aplngRequest_GyotaiCd               = cfIIf(Request.QueryString("hidGyotaiCd").Count <> 0, Request.QueryString("hidGyotaiCd"), 0)
        aplngRequest_TenpoCd                = cfIIf(Request.QueryString("hidTenpoCd").Count <> 0, Request.QueryString("hidTenpoCd"), "0")
        aplngRequest_SearchTenpoSiiresakiCd = cfRequestToCStr("hidSearchTenpoSiiresakiCd")
        aplngRequest_OrderByKubun           = cfRequestToCLng("hidOrderByKubun", -1)
        aplngRequest_SearchExecuteFlg       = cfRequestToCLng("hidSearchExecuteFlg", 0)
        apstrRequest_PopupMotoMotoId        = cfRequestToCStr("hidPopupMotoMotoId")
    Else
        aplngRequest_StartMode              = cfRequestToCLng("hidStartMode", P_CON_START_MODE_NORMAL)
        aplngRequest_KensakuKijunKubun      = cfRequestToCLng("hidKensakuKijunKubun", P_CON_DISPLAY_NOSELECT)
        aplngRequest_KigyoCd                = cfRequestToCLng("hidKigyoCd", 0)
        apstrRequest_KigyoShokuzaiCd        = cfRequestToCStr("hidKigyoShokuzaiCd")
        aplngRequest_GyotaiCd               = cfRequestToCLng("hidGyotaiCd", 0)
        aplngRequest_TenpoCd                = cfRequestToCStr("hidTenpoCd")
        aplngRequest_SearchTenpoSiiresakiCd = cfRequestToCStr("hidTenpoCd")
        aplngRequest_OrderByKubun           = cfRequestToCLng("hidOrderByKubun", -1)
        aplngRequest_GyotaiOptionCount      = cfRequestToCLng("hidGyotaiOptionCount", 0)
        aplngRequest_SearchExecuteFlg       = cfRequestToCLng("hidSearchExecuteFlg", 0)
        apstrRequest_PopupMotoMotoId        = cfRequestToCStr("hidPopupMotoMotoId")
        If aplngRequest_KensakuKijunKubun = P_CON_DISPLAY_SHOKUZAI_BASE And aplngRequest_SearchExecuteFlg = 1 Then
            aplngSearchFlag_ShokuzaiForce = 1
        End If
    End If

    '食材名の先行取得（食材タブでの値引継ぎでの画面起動時、食材CDだけもらって食材名称が無いため取得する）
    apstrShokuzaiName = ""
    If apstrRequest_KigyoShokuzaiCd <> "" And aplngRequest_KigyoCd <> 0 And cLng(aplngRequest_KensakuKijunKubun) = P_CON_DISPLAY_SHOKUZAI_BASE Then
        apstrShokuzaiName = afGetShokuzaiName(aplngRequest_KigyoCd, apstrRequest_KigyoShokuzaiCd)
        If apstrShokuzaiName = "" Then
            '食材名が取れない場合は、その食材CDは扱えないものとして食材CDクリア
            apstrRequest_KigyoShokuzaiCd = ""
        End If
    End If

    Call csOutputLogDebug("asGetRequestArgs(kensakuLoad_html.asp)", "aplngRequest_StartMode              = " & aplngRequest_StartMode             , agblnDebugMode)
    Call csOutputLogDebug("asGetRequestArgs(kensakuLoad_html.asp)", "aplngRequest_KensakuKijunKubun      = " & aplngRequest_KensakuKijunKubun     , agblnDebugMode)
    Call csOutputLogDebug("asGetRequestArgs(kensakuLoad_html.asp)", "aplngRequest_KigyoCd                = " & aplngRequest_KigyoCd               , agblnDebugMode)
    Call csOutputLogDebug("asGetRequestArgs(kensakuLoad_html.asp)", "apstrRequest_KigyoShokuzaiCd        = " & apstrRequest_KigyoShokuzaiCd       , agblnDebugMode)
    Call csOutputLogDebug("asGetRequestArgs(kensakuLoad_html.asp)", "aplngRequest_GyotaiCd               = " & aplngRequest_GyotaiCd              , agblnDebugMode)
    Call csOutputLogDebug("asGetRequestArgs(kensakuLoad_html.asp)", "aplngRequest_TenpoCd                = " & aplngRequest_TenpoCd               , agblnDebugMode)
    Call csOutputLogDebug("asGetRequestArgs(kensakuLoad_html.asp)", "aplngRequest_SearchTenpoSiiresakiCd = " & aplngRequest_SearchTenpoSiiresakiCd, agblnDebugMode)
    Call csOutputLogDebug("asGetRequestArgs(kensakuLoad_html.asp)", "aplngRequest_OrderByKubun           = " & aplngRequest_OrderByKubun          , agblnDebugMode)
    Call csOutputLogDebug("asGetRequestArgs(kensakuLoad_html.asp)", "aplngRequest_SearchExecuteFlg       = " & aplngRequest_SearchExecuteFlg      , agblnDebugMode)
    Call csOutputLogDebug("asGetRequestArgs(kensakuLoad_html.asp)", "aplngSearchFlag_ShokuzaiForce       = " & aplngSearchFlag_ShokuzaiForce      , agblnDebugMode)
    Call csOutputLogDebug("asGetRequestArgs(kensakuLoad_html.asp)", "apstrRequest_PopupMotoMotoId        = " & apstrRequest_PopupMotoMotoId       , agblnDebugMode)

End Sub
%>

<%
Function afGetKitenDay()
'************************************************************************
'*  関数名      : afGetKitenDay()
'*  機能概要    : 起点日の取得
'*  引数        : 無し
'*  戻り値      : true:正常、false：エラー
'*  備考        : 
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'************************************************************************

    Call csOutputLogDebug("afGetKitenDay(kensakuLoad_html.asp)", "apstrWkComType（2：仕入先、3：本部　左記以外は使用不可） = " & apstrWkComType, agblnDebugMode)
    
    afGetKitenDay = false
    apstrKijunDay = cfSetDatetime
    Select Case apstrWkComType
    Case CON_HONBU
        '--------------------------------------------------
        'セレクトボックス・検索レイヤー用
        '--------------------------------------------------
        '決算日＆月度ﾌﾗｸﾞを取得
        If Not(afGetKessanDayGatsudoFlg(0, aplngKessanDay, aplngGatsudoFlg)) Then
            aplngErrorCode = 101
            Exit Function
        End If
    
        '月度開始日を取得
        Call csGetGetudo(cfSetDatetime, aplngKessanDay, aplngGatsudoFlg, apstrGatsudo)
        Call csGetGetudoDate(apstrGatsudo, aplngKessanDay, aplngGatsudoFlg, apstrKitenDay, apstrEndDay)

    Case CON_SIIRE

        Call cfGetKitenDay_Shiiresaki(aplngRequest_SearchTenpoSiiresakiCd, cfSetDatetime, apstrKitenDay, agblnDebugMode)

    Case Else
        Call csOutputLogDebug("afGetKitenDay(kensakuLoad_html.asp)", "本部、仕入先ではない。", agblnDebugMode)
        aplngErrorCode = 201
        Exit Function
    End Select

    Call csOutputLogDebug("afGetKitenDay(kensakuLoad_html.asp)", "取得結果起点日 = " & apstrKitenDay, agblnDebugMode)

    afGetKitenDay = true

End Function
%>

<%
Function afIsExistsEachLists()
'************************************************************************
'*  関数名      : afIsExistsEachLists()
'*  機能概要    : 各リストの存在チェック
'*  引数        : 無し
'*  戻り値      : true:正常、false：エラー
'*  備考        : 
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'************************************************************************

    afIsExistsEachLists = false

    Select Case apstrWkComType
    Case CON_HONBU
        '表示店舗一覧
        If Not(cfCheckSelectBoxMaster_Param(G_CON_FC_MODE_NORMAL, aplngLogonKigyoCd, apstrLogonUserId, agblnDebugMode)) Then
            aplngErrorCode = 102
            Exit Function
        End If
        '業態リスト
        If Not(cfIsExistGyotaiList_Param(G_CON_FC_MODE_NORMAL, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, apstrKitenDay, agblnDebugMode)) Then
            aplngErrorCode = 103
            Exit Function
        End If
        '店舗リスト
        If Not(cfIsExistTenpoList_Param(G_CON_FC_MODE_NORMAL, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, apstrKitenDay, agblnDebugMode)) Then
            aplngErrorCode = 102
            Exit Function
        End If
        '地区リスト
        If Not(cfIsExistChikuList_Param(G_CON_FC_MODE_NORMAL, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, apstrKitenDay, agblnDebugMode)) Then
            aplngErrorCode = 104
            Exit Function
        End If
        '大分類リスト
        If Not(cfIsExistShokuzaiDaiBunruiList_Param(G_CON_FC_MODE_NORMAL, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, apstrKitenDay, agblnDebugMode)) Then
            aplngErrorCode = 105
            Exit Function
        End If
        '中分類リスト
        apblnIsExistsChuBunrui = true
        If Not(cfIsExistShokuzaiChuBunruiList_Param(G_CON_FC_MODE_NORMAL, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, apstrKitenDay, agblnDebugMode)) Then
            Call csOutputLogDebug("afIsExistsEachLists(kensakuLoad_html.asp)", "中分類リスト取得対象なし", agblnDebugMode)
            apblnIsExistsChuBunrui = false
        End If
        '仕入先リスト
        If Not(cfIsExistShiiresakiList_Param_2(G_CON_FC_MODE_NORMAL, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, apstrKitenDay, P_CON_SEARCHMODE_ONLY_KIGYO, agblnDebugMode)) Then
            aplngErrorCode = 107
            Exit Function
        End If

    Case CON_SIIRE
        '企業リスト
        If Not cfIsExistKigyoList_Shiiresaki(G_CON_MASTER_REFER_TYPE_KIGYO_SHIIRESAKI, false, aplngLogonKigyoCd, aplngTenpoKbn, apstrKitenDay, agblnDebugMode) Then
            aplngErrorCode = 101
            Exit Function
        End If
        '業態リスト
        If Not(cfIsExistGyotaiList_Shiiresaki(G_CON_MASTER_REFER_TYPE_KIGYO_SHIIRESAKI, false, aplngLogonKigyoCd, aplngTenpoKbn, apstrKitenDay, agblnDebugMode)) Then
            aplngErrorCode = 103
            Exit Function
        End If
        '店舗リスト
        If Not(cfIsExistTenpoList_Shiiresaki(G_CON_MASTER_REFER_TYPE_KIGYO_SHIIRESAKI, false, aplngLogonKigyoCd, aplngTenpoKbn, apstrKitenDay, agblnDebugMode)) Then
            aplngErrorCode = 102
            Exit Function
        End If
        '大分類リスト
        If Not(cfIsExistShokuzaiDaiBunruiList_Shiiresaki(G_CON_MASTER_REFER_TYPE_KIGYO_SHIIRESAKI, false, aplngLogonKigyoCd, aplngTenpoKbn, apstrKitenDay, agblnDebugMode)) Then
            aplngErrorCode = 105
            Exit Function
        End If
        '中分類リスト
        apblnIsExistsChuBunrui = true
        If Not(cfIsExistShokuzaiChuBunruiList_Shiiresaki(G_CON_MASTER_REFER_TYPE_KIGYO_SHIIRESAKI, false, aplngLogonKigyoCd, aplngTenpoKbn, apstrKitenDay, agblnDebugMode)) Then
            Call csOutputLogDebug("afIsExistsEachLists(kensakuLoad_html.asp)", "中分類リスト取得対象なし", agblnDebugMode)
            apblnIsExistsChuBunrui = false
        End If

    End Select

    afIsExistsEachLists = true

End Function
%>


<%
Function afCheckMasterContents()
'************************************************************************
'*  関数名      : afCheckMasterContents()
'*  機能概要    : 各マスタ内容の確認
'*  引数        : 無し
'*  戻り値      : true:正常、false：エラー
'*  備考        : 
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'************************************************************************

    afCheckMasterContents = false

    '在庫基本マスタ
	Select Case afExistZaikoKihonMaster()
	Case SQL_NG
		aplngErrorCode = 9999
		Exit Function
	Case SQL_DATA_NONE
		apblnEnabledZaiko = False
	Case SQL_SUCCESS
		apblnEnabledZaiko = True
	End Select

    'M_企業修正
    If Not afGetSiyoShokuzaiKubun(aplngLogonKigyoCd) Then
        aplngErrorCode = 101
        Exit Function
    End If

    afCheckMasterContents = true

End Function
%>

<%
Function afCheckMasterContents_Siire()
'************************************************************************
'*  関数名      : afIsExistsOtherMaster()
'*  機能概要    : 各マスタ内容の確認（仕入先版）
'*  引数        : 無し
'*  戻り値      : true:正常、false：エラー
'*  備考        : 
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'************************************************************************
    afCheckMasterContents_Siire = False
    'M_店舗仕入先選択
	Select Case afExistTenpoShiiresakiSentaku()
	Case SQL_NG
		aplngErrorCode = 9999
		Exit Function
	Case SQL_DATA_NONE
		aplngErrorCode = 108
        Exit Function
	Case SQL_SUCCESS
		'正常（処理続行）
	End Select
    afCheckMasterContents_Siire = True

End Function
%>

<%
Function afExistZaikoKihonMaster()
'************************************************************************
'*  関数名      : Function afExistZaikoKihonMaster
'*  機能概要    : 在庫基本マスタ存在チェック
'*  引数        : 無し
'*  戻り値      : SQL_NG        異常終了
'*              : SQL_DATA_NONE データ無し
'*              : SQL_SUCCESS   データあり
'*  備考        : TMFG40より流用
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "SELECT * FROM [M_在庫ｺﾝﾄﾛｰﾙ] WITH (NOLOCK)"
	xSql = xSql & " WHERE [企業CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)

    Dim xWorkMeisaiDBResult
    Set xWorkMeisaiDBResult = cfSelectArrayData(xSql, xParameterList, "afExistZaikoKihonMaster(kensaku_vbs.asp)")
    afExistZaikoKihonMaster = xWorkMeisaiDBResult.Code
    Set xParameterList = Nothing
	
End Function
 %>

<%
Function afExistTenpoShiiresakiSentaku()
'************************************************************************
'*  関数名      : Function afExistTenpoShiiresakiSentaku
'*  機能概要    : 店舗仕入先選択マスタ存在チェック
'*  引数        : 無し
'*  戻り値      : SQL_NG        異常終了
'*              : SQL_DATA_NONE データ無し
'*              : SQL_SUCCESS   データあり
'*  備考        : 
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "SELECT TOP 1 * FROM [M_店舗仕入先選択] WITH (NOLOCK) "
	xSql = xSql & " WHERE [仕入先CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)

    Dim xWorkMeisaiDBResult
    Set xWorkMeisaiDBResult = cfSelectArrayData(xSql, xParameterList, "afExistTenpoShiiresakiSentaku(kensaku_vbs.asp)")
    afExistTenpoShiiresakiSentaku = xWorkMeisaiDBResult.Code
    Set xParameterList = Nothing
	
End Function
 %>