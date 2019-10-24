<!-- HacchuBunrui_tg_Select.asp -->
<%
'************************************************************************
'*  モジュール名    : HacchuBunrui_tg_Select.asp
'*  機能概要        : 発注分類セレクト(tg用)共通処理
'*  備考            : 
'*  更新履歴        : Rev 15.1.30   新規作成 by 吉村
'************************************************************************


Function cfIsExistHacchuBunrui_tg_List_Param(ByVal vintMode, ByVal vlngLogonKigyoCd, ByVal vstrLogonUserId, ByVal vintTenpoKubun, ByVal vstrKitenDay, ByVal vblnLogFlg)
'************************************************************************
'*  関数名      : Function cfIsExistHacchuBunrui_tg_List_Param
'*  機能概要    : 発注分類リストデータ(tg用)の存在チェック
'*  引数        : ByVal vintMode               : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR(IN)
'*              : ByVal vlngLogonKigyoCd       : ログオン企業CD(IN)
'*              : ByVal vstrLogonUserId        : ログオンユーザID(IN)
'*              : ByVal vintTenpoKubun         : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て(IN)
'*              : ByVal vstrKitenDay           : 基点日(IN)
'*              : ByVal vblnLogFlg             : デバッグログ出力フラグ(True時のみデバッグログ出力)(IN)
'*  戻り値      : True:存在する False:存在しない
'*  備考        : 
'*  更新履歴    : Rev 15.1.30   新規作成 by 吉村
'*              : Rev 18.5.17   WHERE句の[使用区分]の条件判断対応(No.18_026  理論在庫確認機能開発の件(s-849)) by 藤本
'***********************************************************************
    cfIsExistHacchuBunrui_tg_List_Param = cfIsExistHacchuBunrui_tg_List_Param2(vintMode, vlngLogonKigyoCd, vstrLogonUserId, vintTenpoKubun, vstrKitenDay, vblnLogFlg, "")    
End Function

Function cfIsExistHacchuBunrui_tg_List_Param2(ByVal vintMode, ByVal vlngLogonKigyoCd, ByVal vstrLogonUserId, ByVal vintTenpoKubun, ByVal vstrKitenDay, ByVal vblnLogFlg, ByVal vstrProcId)
'************************************************************************
'*  関数名      : Function cfIsExistHacchuBunrui_tg_List_Param
'*  機能概要    : 発注分類リストデータ(tgr520用)の存在チェック
'*  引数        : ByVal vintMode               : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR(IN)
'*              : ByVal vlngLogonKigyoCd       : ログオン企業CD(IN)
'*              : ByVal vstrLogonUserId        : ログオンユーザID(IN)
'*              : ByVal vintTenpoKubun         : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て(IN)
'*              : ByVal vstrKitenDay           : 基点日(IN)
'*              : ByVal vblnLogFlg             : デバッグログ出力フラグ(True時のみデバッグログ出力)(IN)
'*              : ByVal vstrProcId             : プログラムID
'*  戻り値      : True:存在する False:存在しない
'*  備考        : 
'*  更新履歴    : Rev 15.1.30   新規作成 by 吉村
'*              : Rev 18.5.17   WHERE句の[使用区分]の条件判断対応(No.18_026  理論在庫確認機能開発の件(s-849)) by 藤本
'************************************************************************
    Dim xSql
    Dim xParameterList
    
    cfIsExistHacchuBunrui_tg_List_Param2 = False
    
    Set xParameterList = New ParameterList
    xSql = cfGetHacchuBunrui_tg_ListQuery_Param2(vintMode, vlngLogonKigyoCd, vstrLogonUserId, vintTenpoKubun, vstrKitenDay, 0, "0", "0", "", "", 0, 0, "0", "9999", "", vstrProcId, xParameterList)
    'SQL実行
    If cfIsExistData_Param(xSql, xParameterList, "cfIsExistHacchuBunrui_tg_List_Param2(HacchuBunrui_tg_Select.asp)", "selectbox_param", vblnLogFlg) = SQL_SUCCESS Then
        cfIsExistHacchuBunrui_tg_List_Param2 = True
    End If
    Set xParameterList = Nothing
    
End Function

Function cfGetHacchuBunrui_tg_ListQuery_Param(ByVal vintMode, ByVal vlngLogonKigyoCd, ByVal vstrLogonUserId, ByVal vintTenpoKubun, ByVal vstrKitenDay, _
                                              ByVal vlngSelKigyoCd, ByVal vstrSelTenpo, ByVal vstrSelBumon, ByVal vstrUseDateFrom, ByVal vstrUseDateTo, _
                                              ByVal vintEnableNotIncluded, ByVal vintEnableIncludedAny, ByVal vstrCodeFrom, ByVal vstrCodeTo, ByVal vstrName, ByRef rParameterList)
'************************************************************************
'*  関数名      : Function cfGetHacchuBunrui_tg_ListQuery_Param
'*  機能概要    : 発注分類セレクト・検索レイヤ(tg用)でのSQL取得処理
'*  引数        : ByVal vintMode              : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR(IN)
'*              : ByVal vlngLogonKigyoCd      : ログオン企業CD(IN)
'*              : ByVal vstrLogonUserId       : ログオンユーザID(IN)
'*              : ByVal vintTenpoKubun        : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て(IN)
'*              : ByVal vstrKitenDay          : 基点日(IN)
'*              : ByVal vlngSelKigyoCd        : 選択企業CD(IN)
'*              : ByVal vstrSelTenpo          : 選択店舗表示順(カンマ区切り)(IN)
'*              : ByVal vstrSelBumon          : 選択部門CD(カンマ区切り)(IN)
'*              : ByVal vstrUseDateFrom       : 使用期間(From)(IN)
'*              : ByVal vstrUseDateTo         : 使用期間(To)(IN)
'*              : ByVal vintEnableNotIncluded : 1:"いずれの発注分類にも含まれない食材"を追加する、0:追加しない(IN)
'*              : ByVal vintEnableIncludedAny : 1:"いずれかの発注分類に含まれる食材"を追加する、0:追加しない(IN)
'*              : ByVal vstrCodeFrom          : 検索条件 - コード(From)(IN)
'*              : ByVal vstrCodeTo            : 検索条件 - コード(To)(IN)
'*              : ByVal vstrName              : 検索条件 - 名称(IN)
'*              : ByRef rParameterList        : ParameterListオブジェクト(IN/OUT)
'*  戻り値      : SQL
'*  備考        : 部門セレクト・検索レイヤでのSQL共通化
'*  更新履歴    : Rev 15.1.30   新規作成 by 吉村
'*              : Rev 18.5.17   WHERE句の[使用区分]の条件判断対応(No.18_026  理論在庫確認機能開発の件(s-849)) by 藤本
'************************************************************************

    cfGetHacchuBunrui_tg_ListQuery_Param = cfGetHacchuBunrui_tg_ListQuery_Param2(vintMode, vlngLogonKigyoCd, vstrLogonUserId, vintTenpoKubun, vstrKitenDay, _
                                              vlngSelKigyoCd, vstrSelTenpo, vstrSelBumon, vstrUseDateFrom, vstrUseDateTo, _
                                              vintEnableNotIncluded, vintEnableIncludedAny, vstrCodeFrom, vstrCodeTo, vstrName, "", rParameterList)

End Function


Function cfGetHacchuBunrui_tg_ListQuery_Param2(ByVal vintMode, ByVal vlngLogonKigyoCd, ByVal vstrLogonUserId, ByVal vintTenpoKubun, ByVal vstrKitenDay, _
                                              ByVal vlngSelKigyoCd, ByVal vstrSelTenpo, ByVal vstrSelBumon, ByVal vstrUseDateFrom, ByVal vstrUseDateTo, _
                                              ByVal vintEnableNotIncluded, ByVal vintEnableIncludedAny, ByVal vstrCodeFrom, ByVal vstrCodeTo, ByVal vstrName, ByVal vstrProcId, ByRef rParameterList)
'************************************************************************
'*  関数名      : Function cfGetHacchuBunrui_tg_ListQuery_Param2
'*  機能概要    : 発注分類セレクト・検索レイヤ(tg用)でのSQL取得処理
'*  引数        : ByVal vintMode              : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR(IN)
'*              : ByVal vlngLogonKigyoCd      : ログオン企業CD(IN)
'*              : ByVal vstrLogonUserId       : ログオンユーザID(IN)
'*              : ByVal vintTenpoKubun        : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て(IN)
'*              : ByVal vstrKitenDay          : 基点日(IN)
'*              : ByVal vlngSelKigyoCd        : 選択企業CD(IN)
'*              : ByVal vstrSelTenpo          : 選択店舗表示順(カンマ区切り)(IN)
'*              : ByVal vstrSelBumon          : 選択部門CD(カンマ区切り)(IN)
'*              : ByVal vstrUseDateFrom       : 使用期間(From)(IN)
'*              : ByVal vstrUseDateTo         : 使用期間(To)(IN)
'*              : ByVal vintEnableNotIncluded : 1:"いずれの発注分類にも含まれない食材"を追加する、0:追加しない(IN)
'*              : ByVal vintEnableIncludedAny : 1:"いずれかの発注分類に含まれる食材"を追加する、0:追加しない(IN)
'*              : ByVal vstrCodeFrom          : 検索条件 - コード(From)(IN)
'*              : ByVal vstrCodeTo            : 検索条件 - コード(To)(IN)
'*              : ByVal vstrName              : 検索条件 - 名称(IN)
'*              : ByVal vstrProcId            : プログラムID
'*              : ByRef rParameterList        : ParameterListオブジェクト(IN/OUT)
'*  戻り値      : SQL
'*  備考        : 部門セレクト・検索レイヤでのSQL共通化
'*  更新履歴    : Rev 15.1.30   新規作成 by 藤本
'************************************************************************

    Dim xSql
    Dim xIsSpecified
    Dim xArray
    Dim xIdx
    
    If InStr("," & Trim(CStr(vstrSelBumon)) & ",", ",0,") = 0 And InStr("," & Trim(CStr(vstrSelBumon)) & ",", ",-1,") = 0 Then
        xIsSpecified = True
    Else
        xIsSpecified = False
    End If
    
    xSql = ""
    xSql = xSql & "SELECT DISTINCT"
    xSql = xSql & " [発注分類CD] AS コード"
    xSql = xSql & ",[発注分類名称] AS 名称"
    xSql = xSql & ",[発注分類CD] AS SELECT_VALUE"
    If xIsSpecified Then
        xSql = xSql & ",CASE WHEN 部門選択.規定値ﾌﾗｸﾞ = 1"
        xSql = xSql & " THEN 1"
        xSql = xSql & " ELSE 0"
        xSql = xSql & " END AS DEFAULT_VALUE"
    Else
        xSql = xSql & ",0 AS DEFAULT_VALUE"
    End If
    xSql = xSql & " FROM [M_発注分類] WITH(NOLOCK)"
    If xIsSpecified Then
        xArray = Split(vstrSelBumon, ",")
        xSql = xSql & " INNER JOIN "
        xSql = xSql & "(SELECT"
        xSql = xSql & " [発注分類CD] AS 部門選択発注分類CD"
        xSql = xSql & ",MAX([規定値ﾌﾗｸﾞ]) AS 規定値ﾌﾗｸﾞ"
        xSql = xSql & " FROM [M_部門発注分類選択] WITH(NOLOCK)"
        If CInt(vintMode) = 0 And (Trim(Session("wk_ComType")) = CON_TENPO) Then
            xSql = xSql & " WHERE [企業CD] = ?"
            xSql = xSql & " AND [店舗CD] = ?"
            Call rParameterList.AddNumeric(Trim(Session("wk_ComCd")), 8, 0) '企業CD…Numeric(8, 0)
            Call rParameterList.AddNumeric(Trim(Session("wk_BrcCd")), 4, 0) '店舗CD…Numeric(4, 0)
        Else
            xSql = xSql & " WHERE EXISTS "
            xSql = xSql & "(SELECT * FROM ("
            xSql = xSql & cfGetSelectedTenpoSubQuery_Param(vintMode, vlngLogonKigyoCd, vstrLogonUserId, vintTenpoKubun, vstrKitenDay, vlngSelKigyoCd, vstrSelTenpo, rParameterList)
            xSql = xSql & ") AS WK_店舗"
            xSql = xSql & " WHERE WK_店舗.企業CD = [M_部門発注分類選択].[企業CD]"
            xSql = xSql & " AND WK_店舗.店舗CD = [M_部門発注分類選択].[店舗CD]"
            xSql = xSql & ")"
        End If
        xSql = xSql & " AND [部門CD] IN ("
        For xIdx = 0 To UBound(xArray)
            If xIdx = 0 Then
                xSql = xSql & "?"
            Else
                xSql = xSql & ", ?"
            End If
            Call rParameterList.AddNumeric(xArray(xIdx), 4, 0)      '部門CD…Numeric(4, 0)
        Next
        xSql = xSql & ")"
        xSql = xSql & " AND [業店判断ﾌﾗｸﾞ] = 1"
        xSql = xSql & " GROUP BY [発注分類CD]"
        xSql = xSql & ") AS 部門選択"
        xSql = xSql & " ON 部門選択.部門選択発注分類CD = [M_発注分類].[発注分類CD]"
    End If
    If CInt(vintMode) = 0 And (Trim(Session("wk_ComType")) = CON_TENPO) Then
        xSql = xSql & " WHERE [企業CD] = ?"
        xSql = xSql & " AND [店舗CD] = ?"
        Call rParameterList.AddNumeric(Trim(Session("wk_ComCd")), 8, 0) '企業CD…Numeric(8, 0)
        Call rParameterList.AddNumeric(Trim(Session("wk_BrcCd")), 4, 0) '店舗CD…Numeric(4, 0)
    Else
        xSql = xSql & " WHERE EXISTS "
        xSql = xSql & "(SELECT * FROM ("
        xSql = xSql & cfGetSelectedTenpoSubQuery_Param(vintMode, vlngLogonKigyoCd, vstrLogonUserId, vintTenpoKubun, vstrKitenDay, vlngSelKigyoCd, vstrSelTenpo, rParameterList)
        xSql = xSql & ") AS WK_店舗"
        xSql = xSql & " WHERE WK_店舗.企業CD = [M_発注分類].[企業CD]"
        xSql = xSql & " AND WK_店舗.店舗CD = [M_発注分類].[店舗CD]"
        xSql = xSql & ")"
    End If
    xSql = xSql & " AND [発注分類CD] BETWEEN ? AND ?"
    Call rParameterList.AddNumeric(vstrCodeFrom, 4, 0)  '発注分類CD…Numeric(4, 0)
    Call rParameterList.AddNumeric(vstrCodeTo, 4, 0)    '発注分類CD…Numeric(4, 0)
    If vstrName <> "" Then
        xSql = xSql & " AND [発注分類名称] LIKE ?"
        Call rParameterList.AddVarchar("%" & vstrName & "%", 22)    '発注分類名称…Varchar(20)
    End If
    'TGR520(理論在庫確認画面)の場合は「発注のみ」の発注分類も含めすべての使用区分の発注分類を表示する
    If vstrProcId <> "tgr520" Then
        xSql = xSql & " AND [使用区分] IN (0, 2)"
    End If
    If vstrUseDateTo <> "" Then
        xSql = xSql & " AND [使用開始日] <= ?"
        Call rParameterList.AddVarchar(vstrUseDateTo, 10)   '使用開始日…Varchar(10)
    End If
    If vstrUseDateFrom <> "" Then
        xSql = xSql & " AND [使用終了日] >= ?"
        Call rParameterList.AddVarchar(vstrUseDateFrom, 10)   '使用終了日…Varchar(10)
    End If
    If vstrProcId <> "tgr520" Then
        xSql = xSql & " "
        xSql = xSql & "UNION ALL"
        xSql = xSql & " "
        xSql = xSql & "SELECT DISTINCT"
        xSql = xSql & " [発注分類CD] AS コード"
        xSql = xSql & ",'(業態)' + [発注分類名称] AS 名称"
        xSql = xSql & ",[発注分類CD] + 10000 AS SELECT_VALUE"
        If xIsSpecified Then
            xSql = xSql & ",CASE WHEN 部門選択.規定値ﾌﾗｸﾞ = 1"
            xSql = xSql & " THEN 1"
            xSql = xSql & " ELSE 0"
            xSql = xSql & " END AS DEFAULT_VALUE"
        Else
            xSql = xSql & ",0 AS DEFAULT_VALUE"
        End If
        xSql = xSql & " FROM [M_業態発注分類] WITH(NOLOCK)"
        If xIsSpecified Then
            xArray = Split(vstrSelBumon, ",")
            xSql = xSql & " INNER JOIN "
            xSql = xSql & "(SELECT"
            xSql = xSql & " [発注分類CD] AS 部門選択発注分類CD"
            xSql = xSql & ",MAX([規定値ﾌﾗｸﾞ]) AS 規定値ﾌﾗｸﾞ"
            xSql = xSql & " FROM [M_部門発注分類選択] WITH(NOLOCK)"
            If CInt(vintMode) = 0 And (Trim(Session("wk_ComType")) = CON_TENPO) Then
                xSql = xSql & " WHERE [企業CD] = ?"
                xSql = xSql & " AND [店舗CD] = ?"
                Call rParameterList.AddNumeric(Trim(Session("wk_ComCd")), 8, 0) '企業CD…Numeric(8, 0)
                Call rParameterList.AddNumeric(Trim(Session("wk_BrcCd")), 4, 0) '店舗CD…Numeric(4, 0)
            Else
                xSql = xSql & " WHERE EXISTS "
                xSql = xSql & "(SELECT * FROM ("
                xSql = xSql & cfGetSelectedTenpoSubQuery_Param(vintMode, vlngLogonKigyoCd, vstrLogonUserId, vintTenpoKubun, vstrKitenDay, vlngSelKigyoCd, vstrSelTenpo, rParameterList)
                xSql = xSql & ") AS WK_店舗"
                xSql = xSql & " WHERE WK_店舗.企業CD = [M_部門発注分類選択].[企業CD]"
                xSql = xSql & " AND WK_店舗.店舗CD = [M_部門発注分類選択].[店舗CD]"
                xSql = xSql & ")"
            End If
            xSql = xSql & " AND [部門CD] IN ("
            For xIdx = 0 To UBound(xArray)
                If xIdx = 0 Then
                    xSql = xSql & "?"
                Else
                    xSql = xSql & ", ?"
                End If
                Call rParameterList.AddNumeric(xArray(xIdx), 4, 0)      '部門CD…Numeric(4, 0)
            Next
            xSql = xSql & ")"
            xSql = xSql & " AND [業店判断ﾌﾗｸﾞ] = 0"
            xSql = xSql & " GROUP BY [発注分類CD]"
            xSql = xSql & ") AS 部門選択"
            xSql = xSql & " ON 部門選択.部門選択発注分類CD = [M_業態発注分類].[発注分類CD]"
        End If
        If CInt(vintMode) = 0 And (Trim(Session("wk_ComType")) = CON_TENPO) Then
            xSql = xSql & " WHERE [企業CD] = ?"
            xSql = xSql & " AND [業態CD] = (SELECT [業態CD] FROM [M_店舗] WITH(NOLOCK) WHERE [企業CD] = ? AND [店舗CD] = ?)"
            Call rParameterList.AddNumeric(Trim(Session("wk_ComCd")), 8, 0) '企業CD…Numeric(8, 0)
            Call rParameterList.AddNumeric(Trim(Session("wk_ComCd")), 8, 0) '企業CD…Numeric(8, 0)
            Call rParameterList.AddNumeric(Trim(Session("wk_BrcCd")), 4, 0) '店舗CD…Numeric(4, 0)
        Else
            xSql = xSql & " WHERE EXISTS "
            xSql = xSql & "(SELECT * FROM ("
            xSql = xSql & cfGetSelectedTenpoSubQuery_Param(vintMode, vlngLogonKigyoCd, vstrLogonUserId, vintTenpoKubun, vstrKitenDay, vlngSelKigyoCd, vstrSelTenpo, rParameterList)
            xSql = xSql & ") AS WK_店舗"
            xSql = xSql & " INNER JOIN [M_店舗] WITH(NOLOCK)"
            xSql = xSql & " ON [M_店舗].[企業CD] = WK_店舗.企業CD"
            xSql = xSql & " AND [M_店舗].[店舗CD] = WK_店舗.店舗CD"
            xSql = xSql & " WHERE [M_店舗].[企業CD] = [M_業態発注分類].[企業CD]"
            xSql = xSql & " AND [M_店舗].[業態CD] = [M_業態発注分類].[業態CD]"
            xSql = xSql & ")"
        End If
        xSql = xSql & " AND [発注分類CD] BETWEEN ? AND ?"
        Call rParameterList.AddNumeric(vstrCodeFrom, 4, 0)  '発注分類CD…Numeric(4, 0)
        Call rParameterList.AddNumeric(vstrCodeTo, 4, 0)    '発注分類CD…Numeric(4, 0)
        If vstrName <> "" Then
            xSql = xSql & " AND [発注分類名称] LIKE ?"
            Call rParameterList.AddVarchar("%" & vstrName & "%", 22)    '発注分類名称…Varchar(20)
        End If
        xSql = xSql & " AND [使用区分] IN (0, 2)"
        If vstrUseDateTo <> "" Then
            xSql = xSql & " AND [使用開始日] <= ?"
            Call rParameterList.AddVarchar(vstrUseDateTo, 10)   '使用開始日…Varchar(10)
        End If
        If vstrUseDateFrom <> "" Then
            xSql = xSql & " AND [使用終了日] >= ?"
            Call rParameterList.AddVarchar(vstrUseDateFrom, 10)   '使用終了日…Varchar(10)
        End If
    End If

    If vintEnableNotIncluded = 1 Then
        xSql = xSql & " "
        xSql = xSql & "UNION ALL"
        xSql = xSql & " "
        xSql = xSql & "SELECT"
        xSql = xSql & " 888888888 AS コード"
        xSql = xSql & ",'いずれの発注分類にも含まれない食材' AS 名称"
        xSql = xSql & ",888888888 AS SELECT_VALUE"
        xSql = xSql & ",0 AS DEFAULT_VALUE"
    End If
    If vintEnableIncludedAny = 1 Then
        xSql = xSql & " "
        xSql = xSql & "UNION ALL"
        xSql = xSql & " "
        xSql = xSql & "SELECT"
        xSql = xSql & " 999999999 AS コード"
        xSql = xSql & ",'いずれかの発注分類に含まれる食材' AS 名称"
        xSql = xSql & ",999999999 AS SELECT_VALUE"
        xSql = xSql & ",0 AS DEFAULT_VALUE"
    End If
    xSql = xSql & " ORDER BY"
    xSql = xSql & " SELECT_VALUE"
    xSql = xSql & ",名称"
    
    cfGetHacchuBunrui_tg_ListQuery_Param2 = xSql
    
End Function
%>
