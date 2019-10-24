<!-- KigyoSelect.asp -->

<%
'************************************************************************
'*  モジュール名    : KigyoSelect.asp
'*  機能概要        : 企業セレクト共通処理
'*  備考            : 
'*  更新履歴        : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'*                  : Rev 15.2.3   SQLの共通化 by 吉村
'*                  : Rev 15.2.20  「RequireZaikoControl」オプションの追加 by 吉村
'*                  : Rev 15.3.4   「RequireZaikoControl」オプションを廃止し、
'*                  :              「DataFilterKubun」オプションを追加 by 吉村
'************************************************************************


Function cfIsExistKigyoList_Param(ByVal vintMode, ByVal vlngLogonKigyoCd, ByVal vstrLogonUserId, ByVal vintTenpoKubun, ByVal vstrKitenDay, ByVal vblnLogFlg)
'************************************************************************
'*  関数名      : Function cfIsExistKigyoList_Param
'*  機能概要    : 企業リストデータの存在チェック
'*  引数        : ByVal vintMode               : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR(IN)
'*              : ByVal vlngLogonKigyoCd       : ログオン企業CD(IN)
'*              : ByVal vstrLogonUserId        : ログオンユーザID(IN)
'*              : ByVal vintTenpoKubun         : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て(IN)
'*              : ByVal vstrKitenDay           : 基点日(IN)
'*              : ByVal vblnLogFlg             : デバッグログ出力フラグ(True時のみデバッグログ出力)(IN)
'*  戻り値      : True:存在する False:存在しない
'*  備考        : 
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
    
    cfIsExistKigyoList_Param = cfIsExistKigyoList_Param_2(vintMode, _
                                                          vlngLogonKigyoCd, _
                                                          vstrLogonUserId, _
                                                          vintTenpoKubun, _
                                                          vstrKitenDay, _
                                                          0, _
                                                          vblnLogFlg)
    
End Function

Function cfIsExistKigyoList_Param_2(ByVal vintMode, ByVal vlngLogonKigyoCd, ByVal vstrLogonUserId, ByVal vintTenpoKubun, ByVal vstrKitenDay, ByVal vintDataFilterKubun, ByVal vblnLogFlg)
'************************************************************************
'*  関数名      : Function cfIsExistKigyoList_Param_2
'*  機能概要    : 企業リストデータの存在チェック
'*  引数        : ByVal vintMode                : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR(IN)
'*              : ByVal vlngLogonKigyoCd        : ログオン企業CD(IN)
'*              : ByVal vstrLogonUserId         : ログオンユーザID(IN)
'*              : ByVal vintTenpoKubun          : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て(IN)
'*              : ByVal vstrKitenDay            : 基点日(IN)
'*              : ByVal vintDataFilterKubun     : データ絞込区分（0:絞込なし、1:[M_在庫ｺﾝﾄﾛｰﾙ]の存在する企業のみに絞り込み、2:[M_在庫コントロール].[データ移行済フラグ]=1の企業のみに絞り込み）(IN)
'*              : ByVal vblnLogFlg              : デバッグログ出力フラグ(True時のみデバッグログ出力)(IN)
'*  戻り値      : True:存在する False:存在しない
'*  備考        : 
'*  更新履歴    : Rev 15.2.20  新規追加（「RequireZaikoControl」への対応） by 吉村
'*              : Rev 15.3.4   「RequireZaikoControl」オプションを廃止し、
'*              :              「DataFilterKubun」オプションを追加 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    
    cfIsExistKigyoList_Param_2 = False
    
    Set xParameterList = New ParameterList
    xSql = cfGetKigyoListQuery_Param(vintMode, vlngLogonKigyoCd, vstrLogonUserId, vintTenpoKubun, vstrKitenDay, vintDataFilterKubun, _
                                     G_CON_KIGYO_SELECT_VALUE_TYPE_CODE, "0", "99999999", "", xParameterList)
    'SQL実行
    If cfIsExistData_Param(xSql, xParameterList, "cfIsExistKigyoList_Param_2(KigyoSelect.asp)", "selectbox_param", vblnLogFlg) = SQL_SUCCESS Then
        cfIsExistKigyoList_Param_2 = True
    End If
    Set xParameterList = Nothing
    
End Function

Function cfGetKigyoListQuery_Param(ByVal vintMode, ByVal vlngLogonKigyoCd, ByVal vstrLogonUserId, ByVal vintTenpoKubun, ByVal vstrKitenDay, ByVal vintDataFilterKubun, _
                                   ByVal vintValueType, ByVal vstrCodeFrom, ByVal vstrCodeTo, ByVal vstrName, ByRef rParameterList)
'************************************************************************
'*  関数名      : Function cfGetKigyoListQuery_Param
'*  機能概要    : 企業セレクト・検索レイヤでのSQL取得処理（★内部機能★）
'*  引数        : ByVal vintMode                : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR(IN)
'*              : ByVal vlngLogonKigyoCd        : ログオン企業CD(IN)
'*              : ByVal vstrLogonUserId         : ログオンユーザID(IN)
'*              : ByVal vintTenpoKubun          : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て(IN)
'*              : ByVal vstrKitenDay            : 基点日(IN)
'*              : ByVal vintDataFilterKubun     : データ絞込区分（0:絞込なし、1:[M_在庫ｺﾝﾄﾛｰﾙ]の存在する企業のみに絞り込み、2:[M_在庫コントロール].[データ移行済フラグ]=1の企業のみに絞り込み）(IN)
'*              : ByVal vintValueType           : 値の持ち方(IN)
'*              : ByVal vstrCodeFrom            : 検索条件 - コード(From)(IN)
'*              : ByVal vstrCodeTo              : 検索条件 - コード(To)(IN)
'*              : ByVal vstrName                : 検索条件 - 名称(IN)
'*              : ByRef rParameterList          : ParameterListオブジェクト(IN/OUT)
'*  戻り値      : SQL
'*  備考        : 企業セレクト・検索レイヤでのSQL共通化
'*              : ★重要★
'*              : この関数は企業セレクト・検索レイヤ共通部品内専用であり、
'*              : 他の共通部品・各画面で使用してはならない。
'*  更新履歴    : Rev 15.2.3   SQLの共通化 by 吉村
'*              : Rev 15.2.20  引数追加して「RequireZaikoControl」オプションに対応 by 吉村
'*              : Rev 15.3.4   「RequireZaikoControl」オプションを廃止し、
'*              :              「DataFilterKubun」オプションを追加 by 吉村
'************************************************************************
    Dim xSql
    
    xSql = "SELECT"
    xSql = xSql & " [M_企業].[企業CD] AS コード"
    If vintMode = 2 Then
        xSql = xSql & ",CASE WHEN [M_企業].[企業CD] = ? THEN '自企業' ELSE [M_企業].[企業略称] END AS 名称"
        Call rParameterList.AddNumeric(vlngLogonKigyoCd, 8, 0)  '企業CD…Numeric(8, 0)
    Else
        xSql = xSql & ",[M_企業].[企業略称] AS 名称"
    End If
    Select Case vintValueType
    Case G_CON_KIGYO_SELECT_VALUE_TYPE_CODE
        xSql = xSql & ",[M_企業].[企業CD] AS SELECT_VALUE"
    End Select
    xSql = xSql & ",MIN(WK_店舗.表示順) AS 表示順"
    xSql = xSql & " FROM [M_企業]"
    xSql = xSql & " INNER JOIN "
    xSql = xSql & "("
    xSql = xSql & cfGetSelectedTenpoSubQuery_Param(vintMode, vlngLogonKigyoCd, vstrLogonUserId, vintTenpoKubun, vstrKitenDay, "0", "0", rParameterList)
    xSql = xSql & ") AS WK_店舗"
    xSql = xSql & " ON WK_店舗.企業CD = [M_企業].[企業CD]"
    xSql = xSql & "   LEFT JOIN [M_売上ﾃﾞｰﾀ取込管理]"
    xSql = xSql & "     ON [M_売上ﾃﾞｰﾀ取込管理].[企業CD] = [M_企業].[企業CD]"
    xSql = xSql & "     AND [M_売上ﾃﾞｰﾀ取込管理].[店舗CD] = WK_店舗.[店舗CD]"
    xSql = xSql & " WHERE"
    xSql = xSql & "   [M_企業].[企業CD] BETWEEN ? AND ?"
    Call rParameterList.AddNumeric(vstrCodeFrom, 8, 0)  '企業CD…Numeric(8, 0)
    Call rParameterList.AddNumeric(vstrCodeTo, 8, 0)    '企業CD…Numeric(8, 0)
    xSql = xSql & "   AND ("
    xSql = xSql & "     [M_売上ﾃﾞｰﾀ取込管理].[売上速報取込ﾌﾗｸﾞ] = 1"
    xSql = xSql & "     OR ("
    xSql = xSql & "       [M_売上ﾃﾞｰﾀ取込管理].[売上速報取込ﾌﾗｸﾞ] IS NULL"
    xSql = xSql & "       AND EXISTS ("
    xSql = xSql & "         SELECT"
    xSql = xSql & "           * "
    xSql = xSql & "         FROM"
    xSql = xSql & "           [M_売上ﾃﾞｰﾀ取込管理] AS 売上"
    xSql = xSql & "         WHERE"
    xSql = xSql & "           売上.[企業CD] = [M_企業].[企業CD]"
    xSql = xSql & "           AND 売上.[店舗CD] = 0"
    xSql = xSql & "           AND 売上.[売上速報取込ﾌﾗｸﾞ] = 1"
    xSql = xSql & "       )"
    xSql = xSql & "     )"
    xSql = xSql & "   )"
    If vstrName <> "" Then
        xSql = xSql & " AND ([M_企業].[企業名称] LIKE ? OR [M_企業].[企業略称] LIKE ?)"
        Call rParameterList.AddVarchar("%" & vstrName & "%", 32)    '企業名称…Varchar(50)
        Call rParameterList.AddVarchar("%" & vstrName & "%", 32)    '企業略称…Varchar(30)
    End If
    If vintDataFilterKubun = G_CON_KIGYO_DATA_FILTER_REQUIRE_ZAIKO_CONTROL Or vintDataFilterKubun = G_CON_KIGYO_DATA_FILTER_REQUIRE_ZAIKO_MIGRATION Then
        xSql = xSql & " AND EXISTS "
        xSql = xSql & "(SELECT * FROM [M_在庫ｺﾝﾄﾛｰﾙ]"
        xSql = xSql & " WHERE [M_在庫ｺﾝﾄﾛｰﾙ].[企業CD] = [M_企業].[企業CD]"
        If vintDataFilterKubun = G_CON_KIGYO_DATA_FILTER_REQUIRE_ZAIKO_MIGRATION Then
            xSql = xSql & " AND [M_在庫ｺﾝﾄﾛｰﾙ].[ﾃﾞｰﾀ移行済ﾌﾗｸﾞ] = 1"
        End If
        xSql = xSql & ")"
    End If
    xSql = xSql & " GROUP BY"
    xSql = xSql & " [M_企業].[企業CD]"
    xSql = xSql & ",[M_企業].[企業略称]"
    xSql = xSql & " ORDER BY"
    xSql = xSql & " 表示順"
    
    cfGetKigyoListQuery_Param = xSql
    
End Function
%>
