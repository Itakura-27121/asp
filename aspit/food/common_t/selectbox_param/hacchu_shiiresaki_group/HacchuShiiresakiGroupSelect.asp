<!-- HacchuShiiresakiGroupSelect.asp -->

<%
'************************************************************************
'*  モジュール名    : HacchuShiiresakiGroupSelect.asp
'*  機能概要        : 発注用仕入先グループセレクト共通処理
'*  備考            : 
'*  更新履歴        : Rev 16.9.8   No.16_028 スマホ一発発注　他 新規作成 by 吉村
'************************************************************************


Function cfIsExistHacchuShiiresakiGroupList_Param(ByVal vlngMode, ByVal vlngLogonKigyoCd, ByVal vstrLogonUserId, ByVal vlngTenpoKubun, ByVal vstrKitenDay, ByVal vblnLogFlg)
'************************************************************************
'*  関数名      : Function cfIsExistHacchuShiiresakiGroupList_Param
'*  機能概要    : 発注用仕入先グループリストデータの存在チェック
'*  引数        : ByVal vlngMode               : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR(IN)
'*              : ByVal vlngLogonKigyoCd       : ログオン企業CD(IN)
'*              : ByVal vstrLogonUserId        : ログオンユーザID(IN)
'*              : ByVal vlngTenpoKubun         : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て(IN)
'*              : ByVal vstrKitenDay           : 基点日(IN)
'*              : ByVal vblnLogFlg             : デバッグログ出力フラグ(True時のみデバッグログ出力)(IN)
'*  戻り値      : True:存在する False:存在しない
'*  備考        : 
'*  更新履歴    : Rev 16.9.8   No.16_028 スマホ一発発注　他 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    
    cfIsExistHacchuShiiresakiGroupList_Param = False
    
    Set xParameterList = New ParameterList
    xSql = cfGetHacchuShiiresakiGroupListQuery_Param(vlngMode, vlngLogonKigyoCd, vstrLogonUserId, vlngTenpoKubun, vstrKitenDay, _
                                                     0, "0", 0, 0, _
                                                     G_CON_HACCHU_SHIIRESAKI_GROUP_SELECT_VALUE_TYPE_CODE, "0", "9999", "", xParameterList)
    'SQL実行
    If cfIsExistData_Param(xSql, xParameterList, "cfIsExistHacchuShiiresakiGroupList_Param(HacchuShiiresakiGroupSelect.asp)", "selectbox_param", vblnLogFlg) = SQL_SUCCESS Then
        cfIsExistHacchuShiiresakiGroupList_Param = True
    End If
    Set xParameterList = Nothing
    
End Function


Function cfIsExistHacchuShiiresakiGroupList_Param_2(ByVal vlngMode, ByVal vlngLogonKigyoCd, ByVal vstrLogonUserId, ByVal vlngTenpoKubun, ByVal vstrKitenDay, ByVal vlngKigyoCd, ByVal vlngTenpoCd, ByVal vblnLogFlg)
'************************************************************************
'*  関数名      : Function cfIsExistHacchuShiiresakiGroupList_Param_2
'*  機能概要    : 発注用仕入先グループリストデータの存在チェック(指定企業CD,指定店舗CDあり版)
'*  引数        : ByVal vlngMode               : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR(IN)
'*              : ByVal vlngLogonKigyoCd       : ログオン企業CD(IN)
'*              : ByVal vstrLogonUserId        : ログオンユーザID(IN)
'*              : ByVal vlngTenpoKubun         : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て(IN)
'*              : ByVal vstrKitenDay           : 基点日(IN)
'*              : ByVal vlngKigyoCd            : 指定企業CD(IN)
'*              : ByVal vlngTenpoCd            : 指定店舗CD(IN)
'*              : ByVal vblnLogFlg             : デバッグログ出力フラグ(True時のみデバッグログ出力)(IN)
'*  戻り値      : True:存在する False:存在しない
'*  備考        : 
'*  更新履歴    : Rev 16.9.8   No.16_028 スマホ一発発注　他 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    
    cfIsExistHacchuShiiresakiGroupList_Param_2 = False
    
    Set xParameterList = New ParameterList
    xSql = cfGetHacchuShiiresakiGroupListQuery_Param(vlngMode, vlngLogonKigyoCd, vstrLogonUserId, vlngTenpoKubun, vstrKitenDay, _
                                                     0, "0", vlngKigyoCd, vlngTenpoCd, _
                                                     G_CON_HACCHU_SHIIRESAKI_GROUP_SELECT_VALUE_TYPE_CODE, "0", "9999", "", xParameterList)
    'SQL実行
    If cfIsExistData_Param(xSql, xParameterList, "cfIsExistHacchuShiiresakiGroupList_Param_2(HacchuShiiresakiGroupSelect.asp)", "selectbox_param", vblnLogFlg) = SQL_SUCCESS Then
        cfIsExistHacchuShiiresakiGroupList_Param_2 = True
    End If
    Set xParameterList = Nothing
    
End Function


Function cfGetHacchuShiiresakiGroupListQuery_Param(ByVal vlngMode, ByVal vlngLogonKigyoCd, ByVal vstrLogonUserId, ByVal vlngTenpoKubun, ByVal vstrKitenDay, _
                                                   ByVal vlngSelKigyoCd, ByVal vstrSelTenpo, ByVal vlngKigyoCd, ByVal vlngTenpoCd, _
                                                   ByVal vlngValueType, ByVal vstrCodeFrom, ByVal vstrCodeTo, ByVal vstrName, ByRef rParameterList)
'************************************************************************
'*  関数名      : Function cfGetTenpoListQuery_Param
'*  機能概要    : 発注用仕入先グループセレクト・検索レイヤでのSQL取得処理（★内部機能★）
'*  引数        : ByVal vlngMode                : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR(IN)
'*              : ByVal vlngLogonKigyoCd        : ログオン企業CD(IN)
'*              : ByVal vstrLogonUserId         : ログオンユーザID(IN)
'*              : ByVal vlngTenpoKubun          : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て(IN)
'*              : ByVal vstrKitenDay            : 基点日(IN)
'*              : ByVal vlngSelKigyoCd          : 選択企業CD(IN)
'*              : ByVal vstrSelTenpo            : 選択店舗INDEX(IN)
'*              : ByVal vlngKigyoCd             : 指定企業CD(IN)
'*              : ByVal vlngTenpoCd             : 指定店舗CD(IN)
'*              : ByVal vlngValueType           : 値の持ち方(IN)
'*              : ByVal vstrCodeFrom            : 検索条件 - コード(From)(IN)
'*              : ByVal vstrCodeTo              : 検索条件 - コード(To)(IN)
'*              : ByVal vstrName                : 検索条件 - 名称(IN)
'*              : ByRef rParameterList          : ParameterListオブジェクト(IN/OUT)
'*  戻り値      : SQL
'*  備考        : 発注用仕入先グループセレクト・検索レイヤでのSQL共通化
'*              : ★重要★
'*              : この関数は発注用仕入先グループセレクト・検索レイヤ共通部品内専用であり、
'*              : 他の共通部品・各画面で使用してはならない。
'*              : ★共通部品の内部のオプションが増えた場合、この関数の引数を増やすこと★
'*  更新履歴    : Rev 16.9.8   No.16_028 スマホ一発発注　他 新規作成 by 吉村
'************************************************************************
    Dim xSql
    
    xSql = ""
    xSql = xSql & "SELECT DISTINCT"
    xSql = xSql & " [M_発注用仕入先ｸﾞﾙｰﾌﾟ].[仕入先ｸﾞﾙｰﾌﾟCD]"
    xSql = xSql & ",[M_発注用仕入先ｸﾞﾙｰﾌﾟ].[仕入先ｸﾞﾙｰﾌﾟ名称]"
    xSql = xSql & " FROM [M_発注用仕入先ｸﾞﾙｰﾌﾟ] WITH(NOLOCK)"
    If CInt(vlngMode) = G_CON_FC_MODE_NORMAL And (Trim(Session("wk_ComType")) = CON_TENPO) Then
        xSql = xSql & " WHERE [M_発注用仕入先ｸﾞﾙｰﾌﾟ].[企業CD] = ?"
        xSql = xSql & " AND [M_発注用仕入先ｸﾞﾙｰﾌﾟ].[店舗CD] = ?"
        Call rParameterList.AddNumeric(Trim(Session("wk_ComCd")), 8, 0) '企業CD…Numeric(8, 0)
        Call rParameterList.AddNumeric(Trim(Session("wk_BrcCd")), 4, 0) '店舗CD…Numeric(4, 0)
    Else
        xSql = xSql & " WHERE EXISTS "
        xSql = xSql & "(SELECT * FROM ("
        xSql = xSql & cfGetSelectedTenpoSubQuery_Param(vlngMode, vlngLogonKigyoCd, vstrLogonUserId, vlngTenpoKubun, vstrKitenDay, vlngSelKigyoCd, vstrSelTenpo, rParameterList)
        xSql = xSql & ") AS WK_店舗"
        xSql = xSql & " WHERE WK_店舗.[企業CD] = [M_発注用仕入先ｸﾞﾙｰﾌﾟ].[企業CD]"
        xSql = xSql & " AND WK_店舗.[店舗CD] = [M_発注用仕入先ｸﾞﾙｰﾌﾟ].[店舗CD]"
        xSql = xSql & ")"
        If vlngKigyoCd > 0 Then
            xSql = xSql & " AND [M_発注用仕入先ｸﾞﾙｰﾌﾟ].[企業CD] = ?"
            Call rParameterList.AddNumeric(vlngKigyoCd, 8, 0)   '企業CD…Numeric(8, 0)
        End If
        If vlngTenpoCd > 0 Then
            xSql = xSql & " AND [M_発注用仕入先ｸﾞﾙｰﾌﾟ].[店舗CD] = ?"
            Call rParameterList.AddNumeric(vlngTenpoCd, 4, 0)   '店舗CD…Numeric(4, 0)
        End If
    End If
    '検索条件 - コード
    xSql = xSql & " AND [M_発注用仕入先ｸﾞﾙｰﾌﾟ].[仕入先ｸﾞﾙｰﾌﾟCD] BETWEEN ? AND ?"
    Call rParameterList.AddNumeric(vstrCodeFrom, 4, 0)  '仕入先ｸﾞﾙｰﾌﾟCD…Numeric(4, 0)
    Call rParameterList.AddNumeric(vstrCodeTo, 4, 0)    '仕入先ｸﾞﾙｰﾌﾟCD…Numeric(4, 0)
    '検索条件 - 名称
    If vstrName <> "" Then
        xSql = xSql & " AND [M_発注用仕入先ｸﾞﾙｰﾌﾟ].[仕入先ｸﾞﾙｰﾌﾟ名称] LIKE ?"
        Call rParameterList.AddVarchar("%" & vstrName & "%", 52)    '仕入先ｸﾞﾙｰﾌﾟ名称…Varchar(50)
    End If
    xSql = xSql & " ORDER BY"
    xSql = xSql & " [M_発注用仕入先ｸﾞﾙｰﾌﾟ].[仕入先ｸﾞﾙｰﾌﾟCD]"
    
    cfGetHacchuShiiresakiGroupListQuery_Param = xSql
    
End Function
%>
