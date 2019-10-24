<!-- kensaku_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : kensaku_vbs.asp
'*  機能概要    : 検索画面のVBScript
'*  備考        : 
'*  更新履歴    : Rev 16.2.8 新規作成 by 八太
'*              : Rev 18.10.16 No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
'************************************************************************

Sub asInitialize_Kensaku()
'************************************************************************
'*  関数名      : Function asInitialize_Kensaku()
'*  機能概要    : 検索画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 16.2.8 新規作成 by 八太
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

    '--------------------------------------------------
    'マスタ登録内容の取得
    '--------------------------------------------------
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
'*  更新履歴    : Rev 16.2.8 新規作成 by　八太
'*              : Rev 17.5.25 No.17_007 レシピマスタのダウンロード（s-687）by チュン
'*              : Rev 18.10.16 No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
'************************************************************************
    aplngRequest_StartMode              = cfRequestToCLng("hidStartMode", P_CON_START_MODE_NORMAL)
    aplngRequest_KensakuKijunKubun      = cfIIf(Request.QueryString("hidKensakuKijunKubun").Count <> 0, Request.QueryString("hidKensakuKijunKubun"), P_CON_DISPLAY_SHOKUZAI_BASE)
    aplngRequest_KigyoCd                = cfRequestToCLng("hidKigyoCd", 0)
    apstrRequest_KigyoShokuzaiCd        = cfRequestToCStr("hidKigyoShokuzaiCd")
    apstrRequest_ShiiresakiCd           = cfRequestToCLng("hidShiiresakiCd", 0)
    apstrRequest_GyoshaShokuzaiCd       = cfRequestToCStr("hidGyoshaShokuzaiCd")

    aplngRequest_MenuSiyoFlg            = cfRequestToCLng("hidMenuSiyoFlg", P_CON_REQUEST_NOEXIST)  
    If cLng(aplngRequest_MenuSiyoFlg) = P_CON_REQUEST_GYOTAI_BASE Then
        aplngRequest_KensakuKijunKubun = P_CON_DISPLAY_GYOTAI_BASE
    Elseif cLng(aplngRequest_MenuSiyoFlg) = P_CON_REQUEST_TENPO_BASE Then
        aplngRequest_KensakuKijunKubun = P_CON_DISPLAY_TENPO_BASE
    End If     

    apstrRequest_SyokuzaiSearchCdFrom   = cfRequestToCStr("hidSyokuzaiSearchCdFrom")
    apstrRequest_SyokuzaiSearchCdTo     = cfRequestToCStr("hidSyokuzaiSearchCdTo")
    aplngRequest_ShiiresakiCd           = cfRequestToCStr("hidShiireCd")
    aplngRequest_DaiBunruiCd            = cfRequestToCStr("hidDaibunruiCd")
    aplngRequest_ChuBunruiCd            = cfRequestToCStr("hidChubunruiCd")
    apstrRequest_SyokuzaiSearchNm       = cfRequestToCStr("hidSyokuzaiSearchNm")
    aplngRequest_GyotaiCd               = cfIIf(Request.QueryString("hidGyotaiCd").Count <> 0, Request.QueryString("hidGyotaiCd"), 0)
    aplngRequest_TenpoCd                = cfIIf(Request.QueryString("hidTenpoCd").Count <> 0, Request.QueryString("hidTenpoCd"), 0)

    If cLng(aplngRequest_MenuSiyoFlg) = P_CON_REQUEST_GYOTAI_BASE Then
        aplngRequest_GyotaiCd = cfIIf(Request("hidGyotaiTenpoCd").Count <> 0, Request("hidGyotaiTenpoCd"), 0)
    Elseif cLng(aplngRequest_MenuSiyoFlg) = P_CON_REQUEST_TENPO_BASE Then
        aplngRequest_TenpoCd = cfIIf(Request("hidGyotaiTenpoCd").Count <> 0, Request("hidGyotaiTenpoCd"), 0)
    End If     

    aplngRequest_SearchTenpoSiiresakiCd = cfRequestToCStr("hidSearchTenpoSiiresakiCd")
    If aplngRequest_ShiiresakiCd <> "" Then
        aplngRequest_SearchTenpoSiiresakiCd = aplngRequest_ShiiresakiCd
    End if
    aplngRequest_OrderByKubun           = cfRequestToCLng("hidOrderByKubun", -1)
    apstrRequest_PopupMotoId            = cfRequestToCStr("hidPopupMotoId")
    aplngRequest_SearchExecuteFlg       = cfRequestToCLng("hidSearchExecuteFlg", -1)
    
    Call csOutputLogDebug("asGetRequestArgs(kensakuLoad_html.asp)", "aplngRequest_StartMode              = " & aplngRequest_StartMode             , agblnDebugMode)
    Call csOutputLogDebug("asGetRequestArgs(kensakuLoad_html.asp)", "aplngRequest_KensakuKijunKubun      = " & aplngRequest_KensakuKijunKubun     , agblnDebugMode)
    Call csOutputLogDebug("asGetRequestArgs(kensakuLoad_html.asp)", "aplngRequest_KigyoCd                = " & aplngRequest_KigyoCd               , agblnDebugMode)
    Call csOutputLogDebug("asGetRequestArgs(kensakuLoad_html.asp)", "apstrRequest_KigyoShokuzaiCd        = " & apstrRequest_KigyoShokuzaiCd       , agblnDebugMode)
    Call csOutputLogDebug("asGetRequestArgs(kensakuLoad_html.asp)", "aplngRequest_GyotaiCd               = " & aplngRequest_GyotaiCd              , agblnDebugMode)
    Call csOutputLogDebug("asGetRequestArgs(kensakuLoad_html.asp)", "aplngRequest_TenpoCd                = " & aplngRequest_TenpoCd               , agblnDebugMode)
    Call csOutputLogDebug("asGetRequestArgs(kensakuLoad_html.asp)", "aplngRequest_SearchTenpoSiiresakiCd = " & aplngRequest_SearchTenpoSiiresakiCd, agblnDebugMode)
    Call csOutputLogDebug("asGetRequestArgs(kensakuLoad_html.asp)", "aplngRequest_OrderByKubun           = " & aplngRequest_OrderByKubun          , agblnDebugMode)
    Call csOutputLogDebug("asGetRequestArgs(kensakuLoad_html.asp)", "apstrRequest_PopupMotoId            = " & apstrRequest_PopupMotoId           , agblnDebugMode)


    '食材名の先行取得（食材タブでの値引継ぎでの画面起動時、食材CDだけもらって食材名称が無いため取得する）
    apstrShokuzaiName = ""
    If apstrRequest_KigyoShokuzaiCd <> "" And aplngRequest_KigyoCd <> 0 And cLng(aplngRequest_KensakuKijunKubun) = P_CON_DISPLAY_SHOKUZAI_BASE Then
        apstrShokuzaiName = afGetShokuzaiName(aplngRequest_KigyoCd, apstrRequest_KigyoShokuzaiCd)
        If apstrShokuzaiName = "" Then
            'M_企業食材から食材名が取れない場合
            if apstrRequest_PopupMotoId = "tmf210" then 
                'tmf210から来ている場合は、M_業者企業食材から取得する
                apstrShokuzaiName = afGetGyoshaShokuzaiName(aplngRequest_KigyoCd, apstrRequest_KigyoShokuzaiCd)
            end if
        End If
        If apstrShokuzaiName = "" Then
            '食材名称が取得できない場合、その食材CDは扱えないものとして食材CDクリア
            apstrRequest_KigyoShokuzaiCd = ""
        End If
    End If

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
'*  更新履歴    : Rev 16.2.8 新規作成 by　八太
'************************************************************************

    Call csOutputLogDebug("afGetKitenDay(kensakuLoad_vbs.asp)", "apstrWkComType（2：仕入先、3：本部　左記以外は使用不可） = " & apstrWkComType, agblnDebugMode)
    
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
        If Not(cfIsExistShiiresakiList_Param_2(G_CON_FC_MODE_NORMAL, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, apstrKitenDay, P_CON_FLAG_REFINE_ONLY_KIGYO, agblnDebugMode)) Then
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
		apintDefault_ErrCd = 9999
		Exit Function
	Case SQL_DATA_NONE
		apblnEnabledZaiko = False
	Case SQL_SUCCESS
		apblnEnabledZaiko = True
	End Select

    '企業修正マスタ（食材選択設定区分の取得）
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
	xSql = xSql & "SELECT * FROM [M_在庫ｺﾝﾄﾛｰﾙ]"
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

Function afGetGyoshaShokuzaiName(byVal vlngKigyoCd, byVal vstrKigyoShokuzaiCd)
'************************************************************************
'*  関数名      : afGetGyoshaShokuzaiName
'*  機能概要    : 仕入先の使用食材設定区分の取得
'*  引数        : vlngKigyoCd         ：対象企業CD
'*              : vstrKigyoShokuzaiCd ：対象企業食材CD
'*  戻り値      : 正常時：食材名、異常時：""
'*  備考        :
'*              : Rev 18.10.16 No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 村井
'************************************************************************
    If vstrKigyoShokuzaiCd = "" Then
    	Exit Function
    End If

	Dim xSql
	Dim xParameterList
	Dim xDBResult
	
	afGetGyoshaShokuzaiName = ""
	
	Set xParameterList = New ParameterList

	'SQL文
	xSql = ""
	xSql = xSql & "SELECT "
	xSql = xSql & "    [企業食材名称] "
	xSql = xSql & "FROM [M_業者企業食材] WITH (NOLOCK)  "
	xSql = xSql & "WHERE [企業CD] = ? "
    Call xParameterList.AddNumeric(vlngKigyoCd, 8, 0)			'企業CD, numeric(8, 0)
    xSql = xSql & "  AND [企業食材CD] = ? "
    Call xParameterList.AddVarchar(vstrKigyoShokuzaiCd, 13)		'企業食材CD, varchar(13)

    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afGetGyoshaShokuzaiName(kensaku_vbs.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afGetGyoshaShokuzaiName = xDBResult.RecordTbl(0, 0)
    Case SQL_DATA_NONE
        '処理無し（空文字を返す）
    Case Else
        'SQL_NG
        '初期起動時に使う処理のため、エラーはaplngErrorCodeにセット
        aplngErrorCode = 9999
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing

End Function
 %>