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
	    aplngErrorCode = P_CON_RESULT_CODE_KIGYO_MASTER_NONE
	    Exit Sub
	End If

    '企業リストの存在チェック
    If Not cfIsExistKigyoList_Shiiresaki(aplngMstReferType, apblnFlagMaintenanceOnly, aplngLogonShiiresakiCd, aplngTenpoKbn, apstrKitenDay, agblnDebugMode) Then
        aplngErrorCode = P_CON_RESULT_CODE_KIGYO_MASTER_NONE
        Exit sub
    End If

    '配送ルートグループリストの取得
    If Not cfGetHaisouRouteGroupList(aparrHaisouRouteGroupDBResult) Then
        aplngErrorCode = G_CON_RESULT_CODE_NG
        Exit sub
    End If

    '配送ルートリストの取得
    If Not cfGetHaisouRouteList(aparrHaisouRouteDBResult) Then
        aplngErrorCode = G_CON_RESULT_CODE_NG
        Exit sub
    End If

    '仕分ｸﾞﾙｰﾌﾟリストの取得
    If Not cfGetShiwakeGroupList(aparrShiwakeGroupDBResult) Then
        aplngErrorCode = G_CON_RESULT_CODE_NG
        Exit sub
    End If

    'MNT_特別ﾗﾍﾞﾙ置換より"納品予定日"の置換ラベル取得処理
    If Not afGetNohinDateLabelText(aplbltextNohinYoteiDate) Then
        aplngErrorCode = G_CON_RESULT_CODE_NG
        Exit Sub
    End If
    
End Sub

Function cfGetHaisouRouteGroupList(ByRef varrHaisouRouteGroupDBResult)
'************************************************************************
'*  関数名      : Function cfGetHaisouRouteList()
'*  機能概要    : 配送ルートグループリスト取得処理
'*  引数        : varrHaisouRouteGroupDBResult : 配送ルートグループリスト DBResult
'*  戻り値      : True:成功  False:失敗
'*  備考        :
'*  更新履歴    : Rev 16.9.2 新規作成 by 藤本
'************************************************************************
    Dim xSql
    Dim xParameterList
    
    cfGetHaisouRouteGroupList = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "    [仕入先CD] "
    xSql = xSql & "  , [営業所CD] "
    xSql = xSql & "  , [配送ﾙｰﾄｸﾞﾙｰﾌﾟCD] "
    xSql = xSql & "  , [配送ﾙｰﾄｸﾞﾙｰﾌﾟ名称] "
    xSql = xSql & "FROM [M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ] "
    xSql = xSql & "WHERE [仕入先CD] = ? "
    xSql = xSql & "  AND [営業所CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)   '仕入先CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(aplngLogonEigyoshoCd, 4, 0)     '営業所CD:Numeric(4, 0)
    xSql = xSql & "ORDER BY "
    xSql = xSql & "    [仕入先CD] "
    xSql = xSql & "  , [営業所CD] "
    xSql = xSql & "  , [配送ﾙｰﾄｸﾞﾙｰﾌﾟCD] "

    Set varrHaisouRouteGroupDBResult = cfSelectArrayData(xSql, xParameterList, "cfGetHaisouRouteGroupList(kensaku_vbs.asp)")
    Select Case varrHaisouRouteGroupDBResult.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        cfGetHaisouRouteGroupList = False
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing

    cfGetHaisouRouteGroupList = True
End Function


Function cfGetHaisouRouteList(ByRef varrHaisouRouteDBResult)
'************************************************************************
'*  関数名      : Function cfGetHaisouRouteList()
'*  機能概要    : 配送ルートリスト取得処理
'*  引数        : vlngHaisouRouteCnt : 配送ルートリスト件数
'*              : varrHaisouRouteDBResult : 配送ルートリスト DBResult
'*  戻り値      : True:成功  False:失敗
'*  備考        :
'*  更新履歴    : Rev 16.9.2 新規作成 by 藤本
'************************************************************************
    Dim xSql
    Dim xParameterList
    
    cfGetHaisouRouteList = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "    [仕入先CD] "
    xSql = xSql & "  , [営業所CD] "
    xSql = xSql & "  , [配送ﾙｰﾄCD] "
    xSql = xSql & "  , [配送ﾙｰﾄ名称] "
    xSql = xSql & "FROM [M_配送ﾙｰﾄ] "
    xSql = xSql & "WHERE [仕入先CD] = ? "
    xSql = xSql & "  AND [営業所CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)   '仕入先CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(aplngLogonEigyoshoCd, 4, 0)     '営業所CD:Numeric(4, 0)
    xSql = xSql & "  AND EXISTS ( "
    xSql = xSql & "    SELECT * "
    xSql = xSql & "    FROM M_配送ﾙｰﾄ設定 "
    xSql = xSql & "    WHERE 仕入先CD  = M_配送ﾙｰﾄ.仕入先CD "
    xSql = xSql & "      AND 営業所CD  = M_配送ﾙｰﾄ.営業所CD "
    xSql = xSql & "      AND 配送ﾙｰﾄCD = M_配送ﾙｰﾄ.配送ﾙｰﾄCD "
    xSql = xSql & "  ) "
    xSql = xSql & "ORDER BY "
    xSql = xSql & "    [仕入先CD] "
    xSql = xSql & "  , [営業所CD] "
    xSql = xSql & "  , [配送ﾙｰﾄCD] "

    Set varrHaisouRouteDBResult = cfSelectArrayData(xSql, xParameterList, "cfGetHaisouRouteList(kensaku_vbs.asp)")
    Select Case varrHaisouRouteDBResult.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        cfGetHaisouRouteList = False
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing

    cfGetHaisouRouteList = True
End Function

Function cfGetShiwakeGroupList(ByRef varrShiwakeGroupDBResult)
'************************************************************************
'*  関数名      : Function cfGetHaisouRouteList()
'*  機能概要    : 仕分グループリスト取得処理
'*  引数        : vlngHaisouRouteCnt : 配送ルートリスト件数
'*              : varrShiwakeGroupDBResult : 仕分けグループリスト DBResult
'*  戻り値      : True:成功  False:失敗
'*  備考        :
'*  更新履歴    : Rev 16.9.2 新規作成 by 藤本
'************************************************************************
    Dim xSql
    Dim xParameterList
    
    cfGetShiwakeGroupList = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "    [仕入先CD] "
    xSql = xSql & "  , [営業所CD] "
    xSql = xSql & "  , [仕分ｸﾞﾙｰﾌﾟCD] "
    xSql = xSql & "  , [仕分ｸﾞﾙｰﾌﾟ名称] "
    xSql = xSql & "FROM [M_仕分ｸﾞﾙｰﾌﾟ] "
    xSql = xSql & "WHERE [仕入先CD] = ? "
    'ログイン営業所CDまたは全営業所用(=9999)の仕分グループを対象とする
    xSql = xSql & "  AND ([営業所CD] = ? OR 営業所CD = 9999 )"
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)   '仕入先CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(aplngLogonEigyoshoCd, 4, 0)     '営業所CD:Numeric(4, 0)
    xSql = xSql & "ORDER BY "
    xSql = xSql & "    [仕入先CD] "
    xSql = xSql & "  , [営業所CD] "
    xSql = xSql & "  , [仕分ｸﾞﾙｰﾌﾟCD] "

    Set varrShiwakeGroupDBResult = cfSelectArrayData(xSql, xParameterList, "cfGetHaisouRouteList(kensaku_vbs.asp)")
    Select Case varrShiwakeGroupDBResult.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        cfGetShiwakeGroupList = False
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing

    cfGetShiwakeGroupList = True
End Function

%>
