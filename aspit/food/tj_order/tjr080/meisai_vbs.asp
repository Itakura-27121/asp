<!-- meisai_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'■変数宣言
	'セレクトボックス要素用配列
	Dim aparrMeisai_KigyoList()		'企業リスト配列
	Dim apintMeisai_KigyoListCnt	'企業リスト配列件数
	

Sub asInitialize_Meisai()
'************************************************************************
'*  関数名      : Function asInitialize_Meisai()
'*  機能概要    : 明細検索・表示画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 14.2.17 新規作成 by森川
'*              : Rev 17.4.3  No.16_074 取引設定マスタの改修および仕入先モジュールへの標準表示(s-554) by 力久
'*  　　　　    : Rev 19.4.23 No.19_007  イートアンド新受発注対応 by 松尾み
'*              : Rev 19.7.10  No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'*              : Rev 19.9.11  No.19_024  納品明細書の検索項目追加2(s-1003) by 藤本
'*              : Rev 23.4.28 V2A9-488トーホー様買掛システム（1次フェーズ）（s-1190） by 中間
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	
	
	
	'--------------------------------------------------
	'【TJR080】前画面からの引継値を取得
	'--------------------------------------------------
	'検索条件・クッキー値取得
	apintMaxCount                = cfTryCInt(Trim(CStr(Request("sel_MaxCount"))), cfNullToDefault(Trim(CStr(Request.Cookies("DefaultMaxCount"))), 15))
	apintOutputForm              = cfTryCInt(Trim(CStr(Request("rdoOutputForm"))), cfNullToDefault(Trim(CStr(Request.Cookies("DefaultOutputForm"))), P_CON_OUTPUT_FORM_MEISAI_SINGLE))
    apintDenpyoFilter            = cfTryCInt(Trim(CStr(Request("rdoDenpyoFilter"))), cfNullToDefault(Trim(CStr(Request.Cookies("DefaultDenpyoFilter"))), P_CON_DENPYO_FILTER_ALL))
	apintOutputKubun             = cfTryCInt(Trim(CStr(Request("rdoOutputKubun"))), cfNullToDefault(Trim(CStr(Request.Cookies("DefaultOutputKubun"))), P_CON_OUTPUT_KUBUN_FIXED))
	apintOutputOrder		     = cfTryCInt(Trim(CStr(Request("rdoOutputOrder"))), cfNullToDefault(Trim(CStr(Request.Cookies("DefaultOutputOrder"))), P_CON_OUTPUT_ORDER_DENPYO))
	apintDispKamokuSum           = cfTryCInt(Trim(CStr(Request("chkDisp_KamokuSum"))), cfNullToDefault(Trim(CStr(Request.Cookies("DefaultDisp_KamokuSum"))), 0))
	apintDispAllSum              = cfTryCInt(Trim(CStr(Request("chkDisp_AllSum"))), cfNullToDefault(Trim(CStr(Request.Cookies("DefaultDisp_AllSum"))), 0))
	apintOutputNohinMain         = cfTryCInt(Trim(CStr(Request("chkOutput_NohinMain"))), cfNullToDefault(Trim(CStr(Request.Cookies("DefaultOutput_NohinMain"))), 1))
	apintOutputNohinSub          = cfTryCInt(Trim(CStr(Request("chkOutput_NohinSub"))), cfNullToDefault(Trim(CStr(Request.Cookies("DefaultOutput_NohinSub"))), 1))
	apintOutputInfoGyosha        = cfTryCInt(Trim(CStr(Request("chkOutputInfo_Gyosha"))), cfNullToDefault(Trim(CStr(Request.Cookies("DefaultOutputInfo_Gyosha"))), 0))
	apintDenpyoPublishKubun      = cfTryCInt(Trim(CStr(Request("rdoDenpyoPublish"))), cfNullToDefault(Trim(CStr(Request.Cookies("DefaultDenpyoPublish"))), P_CON_DENPYO_PUBLISH_NOTYET))
	apintOutputHaisouPattern     = cfTryCInt(Trim(CStr(Request("chkOutput_HaisouPattern"))), cfNullToDefault(Trim(CStr(Request.Cookies("DefaultOutput_HaisouPattern"))), 0))
	apintKaiPageHaisouPattern    = cfTryCInt(Trim(CStr(Request("chkKaiPage_HaisouPattern"))), cfNullToDefault(Trim(CStr(Request.Cookies("DefaultKaiPage_HaisouPattern"))), 0))
    aplngDispOrder               = P_CON_ORDER_KIGYO_TENPO_BUMON_DENPYO
	
	
	'--------------------------------------------------
	'【TJR080】セレクトボックス・検索レイヤー用
	'--------------------------------------------------
	
    '[M_ｺﾝﾄﾛｰﾙ]の取得
    If Not afSelectMControl() Then
        apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
        Exit sub
    End If

    '営業所無しユーザ全営業所操作フラグの取得
    If Not selectExistAllEigyoshoControlFlg() Then
        apintDefault_ErrCd = 99
        Exit Sub
    End If

	'起点日を取得
	If Not(cfGetKitenDay_Shiiresaki(aplngLogonShiiresakiCd, cfSetDatetime(), apstrKitenDay, apblnConst_DebugMode)) Then
	    apintDefault_ErrCd = P_CON_ERROR_CODE_JUCHUKIHON_NONE
	    Exit Sub
	End If
	
	'企業リストの存在チェック
	If Not cfIsExistKigyoList_Shiiresaki(apintMstReferType, apblnFlagMaintenanceOnly, aplngLogonShiiresakiCd, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
	    apintDefault_ErrCd = P_CON_ERROR_CODE_KIGYO_NONE
	    Exit sub
	End If
	
	'店舗リストの存在チェック
	If Not cfIsExistTenpoList_Shiiresaki(apintMstReferType, apblnFlagMaintenanceOnly, aplngLogonShiiresakiCd, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
	    apintDefault_ErrCd = P_CON_ERROR_CODE_TENPO_NONE
	    Exit Sub
	End If
	
	'科目リストの存在チェック
	If Not cfIsExistKamokuList_Shiiresaki(apintMstReferType, apblnFlagMaintenanceOnly, aplngLogonShiiresakiCd, apintTenpoKbn, apstrKitenDay, _
									G_CON_S_KAMOKU_SELECT_SUMMARY_KUBUN_ALL, _
									G_CON_S_KAMOKU_SELECT_COST_KUBUN_ALL, _
									"" , _
									apblnConst_DebugMode) Then
	    apintDefault_ErrCd = P_CON_ERROR_CODE_KAMOKU_NONE
	    Exit Sub    
	End If

    '配送ルートグループ・配送ルートリスト存在チェック
    Dim xEigyoshoCd
    if apEigyoshoResultFlg Then
        xEigyoshoCd = "9999"
    Else
        xEigyoshoCd = apintLogonEigyoshoCd
    End if

    If cfIsExistHaisouRouteGroupList_Shiiresaki(aplngLogonShiiresakiCd, xEigyoshoCd, apblnConst_DebugMode) and cfIsExistHaisouRouteList_Shiiresaki(aplngLogonShiiresakiCd, xEigyoshoCd, "TJR080", apblnConst_DebugMode) Then
        apHaisoRouteFlg = True
    End If

    Call csChgSecondListValue
	
	'--------------------------------------------------
	'【TJR080】売上日の置換データの取得
	'--------------------------------------------------
	
	If Not afGetSpecialLbl(P_CON_LABEL_TYPE_URIAGEBI, apstrUriagebi) Then
	    apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
	    Exit Sub
	End If

	
	
End Sub

Function afGetHaisouRouteGroupList(ByRef rarrHaisouRouteGroupDBResult)
'************************************************************************
'*  関数名      : Function afGetHaisouRouteGroupList()
'*  機能概要    : 配送ルートグループリスト取得処理
'*  引数        : rarrHaisouRouteGroupDBResult : 配送ルートグループリスト DBResult
'*  戻り値      : True:成功  False:失敗
'*  備考        :
'*  更新履歴    : Rev 19.4.23 No.19_007  イートアンド新受発注対応 by 松尾み
'************************************************************************
     Dim xSql
    Dim xParameterList
    
    afGetHaisouRouteGroupList = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & " SELECT "
    xSql = xSql & "     [配送ﾙｰﾄｸﾞﾙｰﾌﾟCD] "
    xSql = xSql & "     ,[配送ﾙｰﾄｸﾞﾙｰﾌﾟ名称] "
    xSql = xSql & " FROM [M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ] WITH(NOLOCK)"
    xSql = xSql & " WHERE [仕入先CD] = ? "
    xSql = xSql & "   AND [営業所CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)   '仕入先CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(apintLogonEigyoshoCd, 4, 0)     '営業所CD:Numeric(4, 0)
    xSql = xSql & " ORDER BY "
    xSql = xSql & "     [配送ﾙｰﾄｸﾞﾙｰﾌﾟCD] "

    Set rarrHaisouRouteGroupDBResult = cfSelectArrayData(xSql, xParameterList, "afGetHaisouRouteGroupList(meisai_vbs.asp)")
    Select Case rarrHaisouRouteGroupDBResult.Code
    Case SQL_NG
        afGetHaisouRouteGroupList = False
        Set xParameterList = Nothing
        Exit Function
    Case Else 'SQL_SUCCESS・SQL_DATA_NONE
        '配送ルートグループコンボボックス連動JavaScriptの準備
		Call csMoveArray(rarrHaisouRouteGroupDBResult.RecordTbl, cgintFirst)
    End Select
    Set xParameterList = Nothing

    afGetHaisouRouteGroupList = True
End Function


Function afGetHaisouRouteList(ByRef rarrHaisouRouteDBResult)
'************************************************************************
'*  関数名      : Function afGetHaisouRouteList()
'*  機能概要    : 配送ルートリスト取得処理
'*  引数        : rarrHaisouRouteDBResult : 配送ルートリスト DBResult
'*  戻り値      : True:成功  False:失敗
'*  備考        :
'*  更新履歴    : Rev 19.4.23 No.19_007  イートアンド新受発注対応 by 松尾み
'************************************************************************
    Dim xSql
    Dim xParameterList
    
    afGetHaisouRouteList = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & " SELECT "
    xSql = xSql & "     [M_配送ﾙｰﾄ設定].[配送ﾙｰﾄｸﾞﾙｰﾌﾟCD] "
    xSql = xSql & "   , [M_配送ﾙｰﾄ設定].[配送ﾙｰﾄCD] "
    xSql = xSql & "   , [M_配送ﾙｰﾄ].[配送ﾙｰﾄ名称] "
    xSql = xSql & " FROM [M_配送ﾙｰﾄ設定]WITH(NOLOCK) "
    xSql = xSql & " INNER JOIN [M_配送ﾙｰﾄ]WITH(NOLOCK) "
    xSql = xSql & "    ON [M_配送ﾙｰﾄ設定].[仕入先CD] = [M_配送ﾙｰﾄ].[仕入先CD]  "
    xSql = xSql & "   AND [M_配送ﾙｰﾄ設定].[営業所CD] = [M_配送ﾙｰﾄ].[営業所CD]"
    xSql = xSql & "   AND [M_配送ﾙｰﾄ設定].[配送ﾙｰﾄCD] = [M_配送ﾙｰﾄ].[配送ﾙｰﾄCD]"
    xSql = xSql & " INNER JOIN [M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ] WITH(NOLOCK)"
    xSql = xSql & "    ON [M_配送ﾙｰﾄ設定].[配送ﾙｰﾄｸﾞﾙｰﾌﾟCD] = [M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ].[配送ﾙｰﾄｸﾞﾙｰﾌﾟCD]"
    xSql = xSql & "   AND [M_配送ﾙｰﾄ設定].[営業所CD] = [M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ].[営業所CD]"
    xSql = xSql & "   AND [M_配送ﾙｰﾄ設定].[仕入先CD] = [M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ].[仕入先CD]"
    xSql = xSql & " WHERE [M_配送ﾙｰﾄ設定].[仕入先CD] = ? "
    xSql = xSql & "   AND [M_配送ﾙｰﾄ設定].[営業所CD] = ? "
    xSql = xSql & "   AND [M_配送ﾙｰﾄ設定].[配送ﾙｰﾄｸﾞﾙｰﾌﾟCD] <> 0 "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)   '仕入先CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(apintLogonEigyoshoCd, 4, 0)     '営業所CD:Numeric(4, 0)
    xSql = xSql & " UNION "
    xSql = xSql & " SELECT "
    xSql = xSql & "     [M_配送ﾙｰﾄ設定].[配送ﾙｰﾄｸﾞﾙｰﾌﾟCD] "
    xSql = xSql & "   , 99999 AS 配送ﾙｰﾄCD "
    xSql = xSql & "   , '配送ルート未設定店舗' AS 配送ﾙｰﾄ名称 "
    xSql = xSql & " FROM ( "
    xSql = xSql & "     [M_配送ﾙｰﾄ設定] WITH(NOLOCK)"
    xSql = xSql & "     INNER JOIN [M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ] WITH(NOLOCK)"
    xSql = xSql & "        ON [M_配送ﾙｰﾄ設定].[配送ﾙｰﾄｸﾞﾙｰﾌﾟCD] = [M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ].[配送ﾙｰﾄｸﾞﾙｰﾌﾟCD]"
    xSql = xSql & "       AND [M_配送ﾙｰﾄ設定].[営業所CD] = [M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ].[営業所CD]"
    xSql = xSql & "       AND [M_配送ﾙｰﾄ設定].[仕入先CD] = [M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ].[仕入先CD]"
    xSql = xSql & "     )"
    xSql = xSql & " INNER JOIN [M_配送ﾙｰﾄ] WITH(NOLOCK)  "
    xSql = xSql & "    ON [M_配送ﾙｰﾄ設定].[配送ﾙｰﾄCD] = [M_配送ﾙｰﾄ].[配送ﾙｰﾄCD] "
    xSql = xSql & "   AND [M_配送ﾙｰﾄ設定].[営業所CD] = [M_配送ﾙｰﾄ].[営業所CD]"
    xSql = xSql & "   AND [M_配送ﾙｰﾄ設定].[仕入先CD] = [M_配送ﾙｰﾄ].[仕入先CD]"
    xSql = xSql & " GROUP BY  "
    xSql = xSql & "   [M_配送ﾙｰﾄ設定].[仕入先CD]"
    xSql = xSql & "   , [M_配送ﾙｰﾄ設定].[営業所CD]"
    xSql = xSql & "   , [M_配送ﾙｰﾄ設定].[配送ﾙｰﾄｸﾞﾙｰﾌﾟCD]"
    xSql = xSql & " HAVING "
    xSql = xSql & "   [M_配送ﾙｰﾄ設定].[仕入先CD] = ?"
    xSql = xSql & "   AND [M_配送ﾙｰﾄ設定].[営業所CD] = ?"
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)   '仕入先CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(apintLogonEigyoshoCd, 4, 0)     '営業所CD:Numeric(4, 0)
    xSql = xSql & " ORDER BY  "
    xSql = xSql & "   [M_配送ﾙｰﾄ設定].[配送ﾙｰﾄｸﾞﾙｰﾌﾟCD]"
    xSql = xSql & "   , [M_配送ﾙｰﾄ設定].[配送ﾙｰﾄCD]"

    Set rarrHaisouRouteDBResult = cfSelectArrayData(xSql, xParameterList, "afGetHaisouRouteList(kensaku_vbs.asp)")
    Select Case rarrHaisouRouteDBResult.Code
    Case SQL_NG
        afGetHaisouRouteList = False
        Set xParameterList = Nothing
        Exit Function
    Case Else 'SQL_SUCCESS・SQL_DATA_NONE
        '配送ルートグループコンボボックス連動JavaScriptの準備
		cgstrSecondValueNm	= "agValRoute"	'子リストボックスVALUE JAVA格納配列名
		cgstrSecondTextNm   = "agTxtRoute"	'子リストボックスTEXT JAVA格納配列名
		cgstrSecondCountNm	= "agCntRoute"	'子リスト親毎カウント JAVA格納配列名
		Call csMoveArray(rarrHaisouRouteDBResult.RecordTbl, cgintSecond)
		Call csMakeSecondArray(rarrHaisouRouteDBResult.Code, aparrHaisouRouteGroupDBResult.RecordCnt, 0, 0, 1, 2)
    End Select
    Set xParameterList = Nothing

    afGetHaisouRouteList = True
End Function

Function afSelectMControl()
'************************************************************************
'*  関数名      : Function afSelectMControl()
'*  機能概要    : [M_ｺﾝﾄﾛｰﾙ]取得処理
'*  引数        : 
'*  備考        :
'*  更新履歴    : Rev 19.7.10  No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'************************************************************************
	Dim xSql
    Dim xDBResult
	
	afSelectMControl = False
	
	xSql = ""
    xSql = xSql & " SELECT 軽減税率開始日 "
    xSql = xSql & " FROM M_ｺﾝﾄﾛｰﾙ WITH(NOLOCK) "
    xSql = xSql & " WHERE ID = 1 "

    Set xDBResult = cfSelectFirstData(xSql, Nothing, "afSelectMControl(meisai_vbs.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        apstrReducedTaxStartDate = xDBResult.FirstData
    Case Else
        'SQL_NG & SQL_DATA_NONE
        Exit Function
    End Select

    afSelectMControl = True

End Function

%>
