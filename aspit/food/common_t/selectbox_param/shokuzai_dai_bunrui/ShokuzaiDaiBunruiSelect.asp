<!-- ShokuzaiDaiBunruiSelect.asp -->

<%
'************************************************************************
'*  モジュール名    : ShokuzaiDaiBunruiSelect.asp
'*  機能概要        : 食材大分類セレクト共通処理
'*  備考            : 
'*  更新履歴        : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'*                  : Rev 15.4.14  SQLの共通化 by 吉村
'************************************************************************


Function cfIsExistShokuzaiDaiBunruiList_Param(ByVal vintMode, ByVal vlngLogonKigyoCd, ByVal vstrLogonUserId, ByVal vintTenpoKubun, ByVal vstrKitenDay, ByVal vblnLogFlg)
'************************************************************************
'*  関数名      : Function cfIsExistShokuzaiDaiBunruiList_Param
'*  機能概要    : 食材大分類リストデータの存在チェック
'*  引数        : ByVal vintMode               : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR(IN)
'*              : ByVal vlngLogonKigyoCd       : ログオン企業CD(IN)
'*              : ByVal vstrLogonUserId        : ログオンユーザID(IN)
'*              : ByVal vintTenpoKubun         : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て(IN)
'*              : ByVal vstrKitenDay           : 基点日(IN)
'*              : ByVal vblnLogFlg             : デバッグログ出力フラグ(True時のみデバッグログ出力)(IN)
'*  戻り値      : True:存在する False:存在しない
'*  備考        : 
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'*              : Rev 15.4.14  SQLの共通化 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    
    cfIsExistShokuzaiDaiBunruiList_Param = False
    
    Set xParameterList = New ParameterList
    xSql = cfGetShokuzaiDaiBunruiListQuery_Param(vintMode, vlngLogonKigyoCd, vstrLogonUserId, vintTenpoKubun, vstrKitenDay, 0, "0", _
                                                 G_CON_SHOKUZAI_DAI_BUNRUI_SELECT_VALUE_TYPE_CODE, "0", "9999", "", xParameterList)
    'SQL実行
    If cfIsExistData_Param(xSql, xParameterList, "cfIsExistShokuzaiDaiBunruiList_Param(ShokuzaiDaiBunruiSelect.asp)", "selectbox_param", vblnLogFlg) = SQL_SUCCESS Then
        cfIsExistShokuzaiDaiBunruiList_Param = True
    End If
    Set xParameterList = Nothing
    
End Function


Function cfGetShokuzaiDaiBunruiListQuery_Param(ByVal vintMode, ByVal vlngLogonKigyoCd, ByVal vstrLogonUserId, ByVal vintTenpoKubun, ByVal vstrKitenDay, ByVal vlngSelKigyoCd, ByVal vstrSelTenpo, _
                                               ByVal vintValueType, ByVal vstrCodeFrom, ByVal vstrCodeTo, ByVal vstrName, ByRef rParameterList)
'************************************************************************
'*  関数名      : Function cfGetShokuzaiDaiBunruiListQuery_Param
'*  機能概要    : 食材大分類セレクト・検索レイヤでのSQL取得処理（★内部機能★）
'*  引数        : ByVal vintMode            : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR(IN)
'*              : ByVal vlngLogonKigyoCd    : ログオン企業CD(IN)
'*              : ByVal vstrLogonUserId     : ログオンユーザID(IN)
'*              : ByVal vintTenpoKubun      : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て(IN)
'*              : ByVal vstrKitenDay        : 基点日(IN)
'*              : ByVal vlngSelKigyoCd      : 選択企業CD(IN)
'*              : ByVal vstrSelTenpo        : 選択店舗表示順(カンマ区切り)(IN)
'*              : ByVal vintValueType       : 値の持ち方(IN)
'*              : ByVal vstrCodeFrom        : 検索条件 - 部門CD From(IN)
'*              : ByVal vstrCodeTo          : 検索条件 - 部門CD To(IN)
'*              : ByVal vstrName            : 検索条件 - 部門名称(IN)
'*              : ByRef rParameterList      : ParameterListオブジェクト(IN/OUT)
'*  戻り値      : SQL
'*  備考        : 食材大分類セレクト・検索レイヤでのSQL共通化
'*              : ★重要★
'*              : この関数は食材大分類セレクト・検索レイヤ共通部品内専用であり、
'*              : 他の共通部品・各画面で使用してはならない。
'*  更新履歴    : Rev 15.4.14  SQLの共通化 by 吉村
'************************************************************************
    Dim xSql
    
    xSql = "SELECT DISTINCT"
    xSql = xSql & " [M_大分類].[大分類CD]"
    xSql = xSql & ",[M_大分類].[大分類名称]"
    Select Case vintValueType
    Case G_CON_SHOKUZAI_DAI_BUNRUI_SELECT_VALUE_TYPE_CODE
        xSql = xSql & ",[M_大分類].[大分類CD] AS SELECT_VALUE"
    Case G_CON_BUMON_SELECT_VALUE_TYPE_NAME
        xSql = xSql & ",RIGHT('00000000' + LTRIM(STR([M_大分類].[企業CD])),8) + RIGHT('0000' + LTRIM(STR([M_大分類].[大分類CD])),4) AS SELECT_VALUE"
    End Select
    xSql = xSql & ",WK_企業.表示順"
    xSql = xSql & " FROM [M_大分類] WITH(NOLOCK)"
    xSql = xSql & " INNER JOIN "
    xSql = xSql & "(SELECT"
    xSql = xSql & " 企業CD"
    xSql = xSql & ",MIN(表示順) AS 表示順"
    xSql = xSql & " FROM ("
    xSql = xSql & cfGetSelectedTenpoSubQuery_Param(vintMode, vlngLogonKigyoCd, vstrLogonUserId, vintTenpoKubun, vstrKitenDay, vlngSelKigyoCd, vstrSelTenpo, rParameterList)
    xSql = xSql & ") AS WK_店舗"
    xSql = xSql & " GROUP BY "
    xSql = xSql & " 企業CD"
    xSql = xSql & ") AS WK_企業"
    xSql = xSql & " ON WK_企業.企業CD = [M_大分類].[企業CD]"
    xSql = xSql & " WHERE [M_大分類].[大分類CD] BETWEEN ? AND ?"
    Call rParameterList.AddNumeric(vstrCodeFrom, 4, 0)  '大分類CD…Numeric(4, 0)
    Call rParameterList.AddNumeric(vstrCodeTo, 4, 0)    '大分類CD…Numeric(4, 0)
    If vstrName <> "" Then
        xSql = xSql & " AND [M_大分類].[大分類名称] LIKE ?"
        Call rParameterList.AddVarchar("%" & vstrName & "%", 32)    '大分類名称…Varchar(30)
    End If
    xSql = xSql & " ORDER BY"
    xSql = xSql & " WK_企業.表示順"
    xSql = xSql & ",[M_大分類].[大分類CD]"
    
    cfGetShokuzaiDaiBunruiListQuery_Param = xSql
    
End Function
%>
