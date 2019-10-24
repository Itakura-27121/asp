<!-- ShiiresakiHaisouPattern_thf040_Select.asp -->

<%
'************************************************************************
'*  モジュール名    : ShiiresakiHaisouPattern_thf040_Select.asp
'*  機能概要        : 仕入先配送パターンセレクト共通処理
'*  備考            : 
'*  更新履歴        : Rev 16.4.6   No.16_013 本部発注入力 新受発注対応 新規作成 by 吉村
'************************************************************************


Function cfIsExistShiiresakiHaisouPattern_thf040_List_Param(ByVal vintMode, ByVal vlngLogonKigyoCd, ByVal vstrLogonUserId, ByVal vintTenpoKubun, ByVal vstrKitenDay)
'************************************************************************
'*  関数名      : Function cfIsExistShiiresakiHaisouPattern_thf040_List_Param
'*  機能概要    : 仕入先配送パターンリストデータの存在チェック
'*  引数        : ByVal vintMode               : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR(IN)
'*              : ByVal vlngLogonKigyoCd       : ログオン企業CD(IN)
'*              : ByVal vstrLogonUserId        : ログオンユーザID(IN)
'*              : ByVal vintTenpoKubun         : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て(IN)
'*              : ByVal vstrKitenDay           : 基点日(IN)
'*  戻り値      : True:存在する False:存在しない
'*  備考        : 
'*  更新履歴    : Rev 16.4.6   No.16_013 本部発注入力 新受発注対応 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    
    cfIsExistShiiresakiHaisouPattern_thf040_List_Param = False
    
    Set xParameterList = New ParameterList
    xSql = cfGetShiiresakiHaisouPattern_thf040_ListQuery_Param(vintMode, vlngLogonKigyoCd, vstrLogonUserId, vintTenpoKubun, vstrKitenDay, _
                                                               "0", "0", "9999", "", xParameterList)
    'SQL実行
    Set xDBResult = cfIsExistData(xSql, xParameterList, "cfIsExistShiiresakiHaisouPattern_thf040_List_Param(ShiiresakiHaisouPattern_thf040__thf040_Select.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        cfIsExistShiiresakiHaisouPattern_thf040_List_Param = True
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
    End Select
    Set xParameterList = Nothing
    
End Function




Function cfGetShiiresakiHaisouPattern_thf040_ListQuery_Param(ByVal vintMode, ByVal vlngLogonKigyoCd, ByVal vstrLogonUserId, ByVal vintTenpoKubun, ByVal vstrKitenDay, _
                                                             ByVal vstrShiiresaki, ByVal vstrCodeFrom, ByVal vstrCodeTo, ByVal vstrName, ByRef rParameterList)
'************************************************************************
'*  関数名      : Function cfGetShiiresakiHaisouPattern_thf040_ListQuery_Param
'*  機能概要    : 仕入先配送パターンセレクトでのSQL取得処理（★内部機能★）
'*  引数        : ByVal vintMode                : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR(IN)
'*              : ByVal vlngLogonKigyoCd        : ログオン企業CD(IN)
'*              : ByVal vstrLogonUserId         : ログオンユーザID(IN)
'*              : ByVal vintTenpoKubun          : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て(IN)
'*              : ByVal vstrKitenDay            : 基点日(IN)
'*              : ByVal vstrShiiresaki          : 仕入先セレクトの選択値(IN)
'*              : ByVal vintValueType           : 値の持ち方(IN)
'*              : ByVal vstrCodeFrom            : 検索条件 - コード(From)(IN)
'*              : ByVal vstrCodeTo              : 検索条件 - コード(To)(IN)
'*              : ByVal vstrName                : 検索条件 - 名称(IN)
'*              : ByRef rParameterList          : ParameterListオブジェクト(IN/OUT)
'*  戻り値      : SQL
'*  備考        : セレクト・検索レイヤでのSQL共通化
'*              : ★重要★
'*              : この関数はセレクト・検索レイヤ共通部品内専用であり、
'*              : 他の共通部品・各画面で使用してはならない。
'*  更新履歴    : Rev 16.4.6   No.16_013 本部発注入力 新受発注対応 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xSelKubun
    Dim xSelValue
    
    xSelKubun = Left(vstrShiiresaki, 1)
    xSelValue = Mid(vstrShiiresaki, 2)
    
    xSql = ""
    xSql = xSql & "SELECT DISTINCT"
    xSql = xSql & " TMP.配送ﾊﾟﾀｰﾝCD"
    xSql = xSql & ",TMP.配送ﾊﾟﾀｰﾝ名称"
    xSql = xSql & " FROM ("
    If xSelKubun = "0" Or xSelKubun = "1" Then
        xSql = xSql & "SELECT"
        xSql = xSql & " [M_配送基本2014].[配送ﾊﾟﾀｰﾝCD]"
        xSql = xSql & ",ISNULL([M_仕入先配送ﾊﾟﾀｰﾝ].[配送ﾊﾟﾀｰﾝ名称], '基本配送') AS 配送ﾊﾟﾀｰﾝ名称"
        xSql = xSql & " FROM [M_配送基本2014] WITH(NOLOCK)"
        xSql = xSql & " LEFT JOIN [M_仕入先配送ﾊﾟﾀｰﾝ] WITH(NOLOCK)"
        xSql = xSql & " ON [M_仕入先配送ﾊﾟﾀｰﾝ].[企業CD] = [M_配送基本2014].[企業CD]"
        xSql = xSql & " AND [M_仕入先配送ﾊﾟﾀｰﾝ].[仕入先CD] = [M_配送基本2014].[仕入先CD]"
        xSql = xSql & " AND [M_仕入先配送ﾊﾟﾀｰﾝ].[配送ﾊﾟﾀｰﾝCD] = [M_配送基本2014].[配送ﾊﾟﾀｰﾝCD]"
        xSql = xSql & " WHERE EXISTS "
        xSql = xSql & "(SELECT * FROM [M_店舗仕入先選択] WITH(NOLOCK)"
        xSql = xSql & " WHERE [M_店舗仕入先選択].[企業CD] = [M_配送基本2014].[企業CD]"
        xSql = xSql & " AND [M_店舗仕入先選択].[仕入先CD] = [M_配送基本2014].[仕入先CD]"
        xSql = xSql & " AND EXISTS (SELECT * FROM ("
        xSql = xSql & cfGetSelectedTenpoSubQuery_Param(vintMode, vlngLogonKigyoCd, vstrLogonUserId, vintTenpoKubun, vstrKitenDay, "0", "0", rParameterList)
        xSql = xSql & ") AS WK_店舗"
        xSql = xSql & " WHERE WK_店舗.企業CD = [M_店舗仕入先選択].[企業CD]"
        xSql = xSql & " AND WK_店舗.店舗CD = [M_店舗仕入先選択].[店舗CD]"
        xSql = xSql & ")"
        If xSelValue <> "" Then
            xSql = xSql & " AND [M_店舗仕入先選択].[仕入先CD] = ?"
            Call rParameterList.AddNumeric(cfTryCLng(xSelValue,0), 8, 0)    '仕入先CD…Numeric(8, 0)
        End If
        xSql = xSql & " AND [M_店舗仕入先選択].[取引終了日] >= ?"
        Call rParameterList.AddVarchar(vstrKitenDay, 10)                    '取引終了日…Varchar(10)
        xSql = xSql & ")"
    End If
    If xSelKubun = "0" Then
        xSql = xSql & " UNION ALL "
    End If
    If xSelKubun = "0" Or xSelKubun = "2" Then
        xSql = xSql & "SELECT"
        xSql = xSql & " [M_配送部門用配送基本2014].[配送ﾊﾟﾀｰﾝCD]"
        xSql = xSql & ",ISNULL([M_配送ﾊﾟﾀｰﾝ].[配送ﾊﾟﾀｰﾝ名称], '基本配送') AS 配送ﾊﾟﾀｰﾝ名称"
        xSql = xSql & " FROM [M_配送部門用配送基本2014] WITH(NOLOCK)"
        xSql = xSql & " LEFT JOIN [M_配送ﾊﾟﾀｰﾝ] WITH(NOLOCK)"
        xSql = xSql & " ON [M_配送ﾊﾟﾀｰﾝ].[企業CD] = [M_配送部門用配送基本2014].[企業CD]"
        xSql = xSql & " AND [M_配送ﾊﾟﾀｰﾝ].[配送ﾊﾟﾀｰﾝCD] = [M_配送部門用配送基本2014].[配送ﾊﾟﾀｰﾝCD]"
        xSql = xSql & " WHERE EXISTS (SELECT * FROM ("
        xSql = xSql & cfGetSelectedTenpoSubQuery_Param(vintMode, vlngLogonKigyoCd, vstrLogonUserId, vintTenpoKubun, vstrKitenDay, "0", "0", rParameterList)
        xSql = xSql & ") AS WK_店舗"
        xSql = xSql & " WHERE WK_店舗.企業CD = [M_配送部門用配送基本2014].[企業CD]"
        xSql = xSql & ")"
        If xSelValue <> "" Then
            xSql = xSql & " AND [M_配送部門用配送基本2014].[配送部門CD] = ? "
            Call rParameterList.AddNumeric(cfTryCLng(xSelValue,0), 4, 0)    '配送部門CD…Numeric(4, 0)
        End If
    End If
    xSql = xSql & ") AS TMP"
    '検索条件 - コード
    xSql = xSql & " WHERE TMP.配送ﾊﾟﾀｰﾝCD BETWEEN ? AND ?"
    Call rParameterList.AddNumeric(vstrCodeFrom, 4, 0)  '配送ﾊﾟﾀｰﾝCD…Numeric(4, 0)
    Call rParameterList.AddNumeric(vstrCodeTo, 4, 0)    '配送ﾊﾟﾀｰﾝCD…Numeric(4, 0)
    '検索条件 - 名称
    If vstrName <> "" Then
        xSql = xSql & " AND TMP.配送ﾊﾟﾀｰﾝ名称 LIKE ?"
        Call rParameterList.AddVarchar("%" & vstrName & "%", 22)    '配送ﾊﾟﾀｰﾝ名称…Varchar(20)
    End If
    xSql = xSql & " ORDER BY"
    xSql = xSql & " TMP.配送ﾊﾟﾀｰﾝCD"
    
    cfGetShiiresakiHaisouPattern_thf040_ListQuery_Param = xSql
    
End Function
%>
