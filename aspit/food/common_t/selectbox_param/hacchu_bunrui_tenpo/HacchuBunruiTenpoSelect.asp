<!-- HacchuBunruiTenpoSelect.asp -->

<%
'************************************************************************
'*  モジュール名    : HacchuBunruiTenpoSelect.asp
'*  機能概要        : 店舗発注分類セレクト共通処理
'*  備考            : 
'*  更新履歴        : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'*                  : Rev 15.2.10  SQLの共通化 by 吉村
'************************************************************************


Function cfIsExistHacchuBunruiTenpoList_Param(ByVal vintMode, ByVal vlngLogonKigyoCd, ByVal vstrLogonUserId, ByVal vintTenpoKubun, ByVal vstrKitenDay, ByVal vblnLogFlg)
'************************************************************************
'*  関数名      : Function cfIsExistHacchuBunruiTenpoList_Param
'*  機能概要    : 店舗発注分類リストデータの存在チェック
'*  引数        : ByVal vintMode               : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR(IN)
'*              : ByVal vlngLogonKigyoCd       : ログオン企業CD(IN)
'*              : ByVal vstrLogonUserId        : ログオンユーザID(IN)
'*              : ByVal vintTenpoKubun         : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て(IN)
'*              : ByVal vstrKitenDay           : 基点日(IN)
'*              : ByVal vblnLogFlg             : デバッグログ出力フラグ(True時のみデバッグログ出力)(IN)
'*  戻り値      : True:存在する False:存在しない
'*  備考        : 
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'*              : Rev 15.2.10  SQLの共通化 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    
    cfIsExistHacchuBunruiTenpoList_Param = False
    
    Set xParameterList = New ParameterList
    xSql = cfGetHacchuBunruiTenpoListQuery_Param(vintMode, vlngLogonKigyoCd, vstrLogonUserId, vintTenpoKubun, vstrKitenDay, 0, "0", _
                                                 False, G_CON_HACCHU_BUNRUI_TENPO_SELECT_VALUE_TYPE_CODE, "0", "9999", "", xParameterList)
    'SQL実行
    If cfIsExistData_Param(xSql, xParameterList, "cfIsExistHacchuBunruiTenpoList_Param(HacchuBunruiTenpoSelect.asp)", "selectbox_param", vblnLogFlg) = SQL_SUCCESS Then
        cfIsExistHacchuBunruiTenpoList_Param = True
    End If
    Set xParameterList = Nothing
    
End Function

Function cfGetHacchuBunruiTenpoListQuery_Param(ByVal vintMode, ByVal vlngLogonKigyoCd, ByVal vstrLogonUserId, ByVal vintTenpoKubun, ByVal vstrKitenDay, ByVal vlngSelKigyoCd, ByVal vstrSelTenpo, _
                                               ByVal vblnFlagMaintenanceOnly, ByVal vintValueType, ByVal vstrCodeFrom, ByVal vstrCodeTo, ByVal vstrName, ByRef rParameterList)
'************************************************************************
'*  関数名      : Function cfGetHacchuBunruiTenpoListQuery_Param
'*  機能概要    : 店舗発注分類セレクト・検索レイヤでのSQL取得処理（★内部機能★）
'*  引数        : ByVal vintMode                : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR(IN)
'*              : ByVal vlngLogonKigyoCd        : ログオン企業CD(IN)
'*              : ByVal vstrLogonUserId         : ログオンユーザID(IN)
'*              : ByVal vintTenpoKubun          : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て(IN)
'*              : ByVal vstrKitenDay            : 基点日(IN)
'*              : ByVal vlngSelKigyoCd          : 選択企業CD(IN)
'*              : ByVal vstrSelTenpo            : 選択店舗表示順(カンマ区切り)(IN)
'*              : ByVal vblnFlagMaintenanceOnly : メンテナンス企業限定フラグ(IN)
'*              : ByVal vintValueType           : 値の持ち方(IN)
'*              : ByVal vstrCodeFrom            : 検索条件 - コード(From)(IN)
'*              : ByVal vstrCodeTo              : 検索条件 - コード(To)(IN)
'*              : ByVal vstrName                : 検索条件 - 名称(IN)
'*              : ByRef rParameterList          : ParameterListオブジェクト(IN/OUT)
'*  戻り値      : SQL
'*  備考        : 部門セレクト・検索レイヤでのSQL共通化
'*              : ★重要★
'*              : この関数は店舗発注分類セレクト・検索レイヤ共通部品内専用であり、
'*              : 他の共通部品・各画面で使用してはならない。
'*  更新履歴    : Rev 15.2.10  SQLの共通化 by 吉村
'************************************************************************
    Dim xSql
    
    If vintValueType <> G_CON_HACCHU_BUNRUI_TENPO_SELECT_VALUE_TYPE_GYOTAI_TENPO_CODE Then
        '通常時
        xSql = "SELECT DISTINCT"
        xSql = xSql & " [発注分類CD]"
        xSql = xSql & ",[発注分類名称]"
        Select Case vintValueType
        Case G_CON_HACCHU_BUNRUI_TENPO_SELECT_VALUE_TYPE_CODE
            xSql = xSql & ",[発注分類CD] AS SELECT_VALUE"
        Case G_CON_HACCHU_BUNRUI_TENPO_SELECT_VALUE_TYPE_NAME
            xSql = xSql & ",RIGHT('0000' + CONVERT(VARCHAR, [発注分類CD]), 4) + [発注分類名称] AS SELECT_VALUE"
        End Select
        xSql = xSql & " FROM [M_発注分類] WITH(NOLOCK)"
        If (CInt(vintMode) = 0 And (Trim(Session("wk_ComType")) = CON_TENPO)) Then
            '店舗ユーザ
            xSql = xSql & " WHERE [企業CD] = ?"
            xSql = xSql & " AND [店舗CD] = ?"
            Call rParameterList.AddNumeric(Trim(Session("wk_ComCd")), 8, 0) '企業CD…Numeric(8, 0)
            Call rParameterList.AddNumeric(Trim(Session("wk_BrcCd")), 4, 0) '店舗CD…Numeric(4, 0)
            If vblnFlagMaintenanceOnly Then
                xSql = xSql & " AND EXISTS "
                xSql = xSql & "(SELECT * FROM [M_発注分類制御_店舗] WITH(NOLOCK)"
                xSql = xSql & " WHERE [M_発注分類制御_店舗].[企業CD] = [M_発注分類].[企業CD]"
                xSql = xSql & " AND [M_発注分類制御_店舗].[店舗CD] = [M_発注分類].[店舗CD]"
                xSql = xSql & " AND [M_発注分類制御_店舗].[発注分類CD] = [M_発注分類].[発注分類CD]"
                xSql = xSql & ")"
            End If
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
            Call rParameterList.AddVarchar("%" & vstrName & "%", 20)    '発注分類名称…Varchar(20)
        End If
        xSql = xSql & " ORDER BY"
        xSql = xSql & " [発注分類CD]"
        xSql = xSql & ",[発注分類名称]"
    Else
        'vintValueType = G_CON_HACCHU_BUNRUI_TENPO_SELECT_VALUE_TYPE_GYOTAI_TENPO_CODE
        '業態店舗CDもMIX
        xSql = "SELECT"
        xSql = xSql & " [発注分類CD]"
        xSql = xSql & ",[発注分類名称]"
        xSql = xSql & ",'0000' + RIGHT('0000' + CONVERT(VARCHAR, [店舗CD]), 4) + RIGHT('0000' + CONVERT(VARCHAR, [発注分類CD]), 4) AS SELECT_VALUE"
        xSql = xSql & " FROM [M_発注分類] WITH(NOLOCK)"
        If (CInt(vintMode) = 0 And (Trim(Session("wk_ComType")) = CON_TENPO)) Then
            '店舗ユーザ
            xSql = xSql & " WHERE [企業CD] = ?"
            xSql = xSql & " AND [店舗CD] = ?"
            Call rParameterList.AddNumeric(Trim(Session("wk_ComCd")), 8, 0) '企業CD…Numeric(8, 0)
            Call rParameterList.AddNumeric(Trim(Session("wk_BrcCd")), 4, 0) '店舗CD…Numeric(4, 0)
            If vblnFlagMaintenanceOnly Then
                xSql = xSql & " AND EXISTS "
                xSql = xSql & "(SELECT * FROM [M_発注分類制御_店舗] WITH(NOLOCK)"
                xSql = xSql & " WHERE [M_発注分類制御_店舗].[企業CD] = [M_発注分類].[企業CD]"
                xSql = xSql & " AND [M_発注分類制御_店舗].[店舗CD] = [M_発注分類].[店舗CD]"
                xSql = xSql & " AND [M_発注分類制御_店舗].[発注分類CD] = [M_発注分類].[発注分類CD]"
                xSql = xSql & ")"
            End If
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
            Call rParameterList.AddVarchar("%" & vstrName & "%", 20)    '発注分類名称…Varchar(20)
        End If
        xSql = xSql & " "
        xSql = xSql & "UNION ALL"
        xSql = xSql & " "
        xSql = xSql & "SELECT"
        xSql = xSql & " [発注分類CD]"
        xSql = xSql & ",'(業態)' + [発注分類名称]"
        xSql = xSql & ",RIGHT('0000' + CONVERT(VARCHAR, [業態CD]), 4) + '0000' + RIGHT('0000' + CONVERT(VARCHAR, [発注分類CD]), 4) AS SELECT_VALUE"
        xSql = xSql & " FROM [M_業態発注分類] WITH(NOLOCK)"
        xSql = xSql & " WHERE EXISTS "
        xSql = xSql & "(SELECT * FROM [M_店舗] WITH(NOLOCK)"
        xSql = xSql & " WHERE [M_店舗].[企業CD] = [M_業態発注分類].[企業CD]"
        xSql = xSql & " AND [M_店舗].[業態CD] = [M_業態発注分類].[業態CD]"
        If (CInt(vintMode) = 0 And (Trim(Session("wk_ComType")) = CON_TENPO)) Then
            '店舗ユーザ
            xSql = xSql & " AND [M_店舗].[企業CD] = ?"
            xSql = xSql & " AND [M_店舗].[店舗CD] = ?"
            Call rParameterList.AddNumeric(Trim(Session("wk_ComCd")), 8, 0) '企業CD…Numeric(8, 0)
            Call rParameterList.AddNumeric(Trim(Session("wk_BrcCd")), 4, 0) '店舗CD…Numeric(4, 0)
        Else
            xSql = xSql & " AND EXISTS "
            xSql = xSql & "(SELECT * FROM ("
            xSql = xSql & cfGetSelectedTenpoSubQuery_Param(vintMode, vlngLogonKigyoCd, vstrLogonUserId, vintTenpoKubun, vstrKitenDay, vlngSelKigyoCd, vstrSelTenpo, rParameterList)
            xSql = xSql & ") AS WK_店舗"
            xSql = xSql & " WHERE WK_店舗.企業CD = [M_店舗].[企業CD]"
            xSql = xSql & " AND WK_店舗.店舗CD = [M_店舗].[店舗CD]"
            xSql = xSql & ")"
        End If
        xSql = xSql & ")"
        xSql = xSql & " AND [発注分類CD] BETWEEN ? AND ?"
        Call rParameterList.AddNumeric(vstrCodeFrom, 4, 0)  '発注分類CD…Numeric(4, 0)
        Call rParameterList.AddNumeric(vstrCodeTo, 4, 0)    '発注分類CD…Numeric(4, 0)
        If vstrName <> "" Then
            xSql = xSql & " AND [発注分類名称] LIKE ?"
            Call rParameterList.AddVarchar("%" & vstrName & "%", 20)    '発注分類名称…Varchar(20)
        End If
        xSql = xSql & " ORDER BY"
        xSql = xSql & " SELECT_VALUE"
    End If
    
    cfGetHacchuBunruiTenpoListQuery_Param = xSql
    
End Function
%>
