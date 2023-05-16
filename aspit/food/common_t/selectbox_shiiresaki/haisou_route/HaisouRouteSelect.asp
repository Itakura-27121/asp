<!-- HaisouRouteSelect.asp -->

<%
'************************************************************************
'*  ファイル名  : HaisouRouteSelect.asp
'*  機能概要    : 配送ルートセレクト(仕入先ログイン用)共通処理
'*  備考        : 
'*  更新履歴    : Rev 23.4.26  V2A9-488 トーホー様買掛システム（1次フェーズ）（s-1190） by 吉村
'************************************************************************


Function cfIsExistHaisouRouteList_Shiiresaki(ByVal vlngLogonShiiresakiCd, _
                                             ByVal vintLogonEigyoshoCd, _
                                             ByVal vstrDataType, _
                                             ByVal vblnLogFlg)
'************************************************************************
'*  関数名      : Function cfIsExistHaisouRouteList_Shiiresaki
'*  機能概要    : 配送ルートリストデータの存在チェック
'*  引数        : ByVal vlngLogonShiiresakiCd   : ログオン仕入先CD(IN)
'*              : ByVal vintLogonEigyoshoCd     : ログオン営業所CDまたは9999:全ての営業所(IN)
'*              : ByVal vstrDataType            : "TJR080"(デフォルト) or "TJR350"(IN)
'*              : ByVal vblnLogFlg              : デバッグログ出力フラグ(True時のみデバッグログ出力)(IN)
'*  戻り値      : True:存在する False:存在しない
'*  備考        : 
'*  更新履歴    : Rev 23.4.26  V2A9-488 トーホー様買掛システム（1次フェーズ）（s-1190） by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    
    cfIsExistHaisouRouteList_Shiiresaki = False
    
    Set xParameterList = New ParameterList
    Select Case CStr(vstrDataType)
    Case "TJR350"
        xSql = ""
        xSql = xSql & "SELECT"
        xSql = xSql & " TOP 1 *"
        xSql = xSql & " FROM [M_配送ﾙｰﾄ] WITH(NOLOCK)"
        xSql = xSql & " WHERE [仕入先CD] = ?"
        Call xParameterList.AddNumeric(vlngLogonShiiresakiCd, 8, 0)     '仕入先CD:Numeric(8, 0)
        If CStr(vintLogonEigyoshoCd) <> G_CON_S_ALL_EIGYOSHO Then
            xSql = xSql & " AND [営業所CD] = ?"
            Call xParameterList.AddNumeric(vintLogonEigyoshoCd, 4, 0)   '営業所CD:Numeric(4, 0)
        End If
        xSql = xSql & " AND EXISTS "
        xSql = xSql & "(SELECT * FROM [M_配送ﾙｰﾄ設定] "
        xSql = xSql & " WHERE [M_配送ﾙｰﾄ設定].[仕入先CD]  = [M_配送ﾙｰﾄ].[仕入先CD]"
        xSql = xSql & " AND [M_配送ﾙｰﾄ設定].[営業所CD]  = [M_配送ﾙｰﾄ].[営業所CD]"
        xSql = xSql & " AND [M_配送ﾙｰﾄ設定].[配送ﾙｰﾄCD] = [M_配送ﾙｰﾄ].[配送ﾙｰﾄCD]"
        xSql = xSql & ")"
    Case Else '"TJR080"
        xSql = ""
        xSql = xSql & "SELECT"
        xSql = xSql & " TOP 1 *"
        xSql = xSql & " FROM ("
        xSql = xSql & "SELECT"
        xSql = xSql & " [M_配送ﾙｰﾄ].[配送ﾙｰﾄCD]"
        xSql = xSql & ",[M_配送ﾙｰﾄ].[配送ﾙｰﾄ名称]"
        xSql = xSql & " FROM [M_配送ﾙｰﾄ] WITH(NOLOCK)"
        xSql = xSql & " INNER JOIN [M_配送ﾙｰﾄ設定] WITH(NOLOCK) "
        xSql = xSql & "    ON [M_配送ﾙｰﾄ設定].[仕入先CD] = [M_配送ﾙｰﾄ].[仕入先CD]  "
        xSql = xSql & "   AND [M_配送ﾙｰﾄ設定].[営業所CD] = [M_配送ﾙｰﾄ].[営業所CD]"
        xSql = xSql & "   AND [M_配送ﾙｰﾄ設定].[配送ﾙｰﾄCD] = [M_配送ﾙｰﾄ].[配送ﾙｰﾄCD]"
        xSql = xSql & " INNER JOIN [M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ] WITH(NOLOCK)"
        xSql = xSql & "    ON [M_配送ﾙｰﾄ設定].[配送ﾙｰﾄｸﾞﾙｰﾌﾟCD] = [M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ].[配送ﾙｰﾄｸﾞﾙｰﾌﾟCD]"
        xSql = xSql & "   AND [M_配送ﾙｰﾄ設定].[営業所CD] = [M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ].[営業所CD]"
        xSql = xSql & "   AND [M_配送ﾙｰﾄ設定].[仕入先CD] = [M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ].[仕入先CD]"
        xSql = xSql & " WHERE [M_配送ﾙｰﾄ].[仕入先CD] = ?"
        Call xParameterList.AddNumeric(vlngLogonShiiresakiCd, 8, 0)     '仕入先CD:Numeric(8, 0)
        If CStr(vintLogonEigyoshoCd) <> G_CON_S_ALL_EIGYOSHO Then
            xSql = xSql & " AND [M_配送ﾙｰﾄ].[営業所CD] = ?"
            Call xParameterList.AddNumeric(vintLogonEigyoshoCd, 4, 0)   '営業所CD:Numeric(4, 0)
        End If
        xSql = xSql & " "
        xSql = xSql & "UNION"
        xSql = xSql & " "
        xSql = xSql & "SELECT"
        xSql = xSql & " 99999 AS 配送ﾙｰﾄCD "
        xSql = xSql & ",'配送ルート未設定店舗' AS 配送ﾙｰﾄ名称"
        xSql = xSql & " WHERE EXISTS "
        xSql = xSql & "(SELECT * FROM [M_配送ﾙｰﾄ] WITH(NOLOCK)"
        xSql = xSql & " INNER JOIN [M_配送ﾙｰﾄ設定] WITH(NOLOCK) "
        xSql = xSql & "    ON [M_配送ﾙｰﾄ設定].[仕入先CD] = [M_配送ﾙｰﾄ].[仕入先CD]  "
        xSql = xSql & "   AND [M_配送ﾙｰﾄ設定].[営業所CD] = [M_配送ﾙｰﾄ].[営業所CD]"
        xSql = xSql & "   AND [M_配送ﾙｰﾄ設定].[配送ﾙｰﾄCD] = [M_配送ﾙｰﾄ].[配送ﾙｰﾄCD]"
        xSql = xSql & " INNER JOIN [M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ] WITH(NOLOCK)"
        xSql = xSql & "    ON [M_配送ﾙｰﾄ設定].[配送ﾙｰﾄｸﾞﾙｰﾌﾟCD] = [M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ].[配送ﾙｰﾄｸﾞﾙｰﾌﾟCD]"
        xSql = xSql & "   AND [M_配送ﾙｰﾄ設定].[営業所CD] = [M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ].[営業所CD]"
        xSql = xSql & "   AND [M_配送ﾙｰﾄ設定].[仕入先CD] = [M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ].[仕入先CD]"
        xSql = xSql & " WHERE [M_配送ﾙｰﾄ設定].[仕入先CD] = ?"
        Call xParameterList.AddNumeric(vlngLogonShiiresakiCd, 8, 0)     '仕入先CD:Numeric(8, 0)
        If CStr(vintLogonEigyoshoCd) <> G_CON_S_ALL_EIGYOSHO Then
            xSql = xSql & " AND [M_配送ﾙｰﾄ設定].[営業所CD] = ?"
            Call xParameterList.AddNumeric(vintLogonEigyoshoCd, 4, 0)   '営業所CD:Numeric(4, 0)
        End If
        xSql = xSql & ")"
        xSql = xSql & ") AS TMP"
    End Select
    
    'SQL実行
    If cfIsExistData_Param(xSql, xParameterList, "cfIsExistHaisouRouteList_Shiiresaki(HaisouRouteSelect.asp)", "selectbox_param", vblnLogFlg) = SQL_SUCCESS Then
        cfIsExistHaisouRouteList_Shiiresaki = True
    End If
    Set xParameterList = Nothing
    
End Function
%>
