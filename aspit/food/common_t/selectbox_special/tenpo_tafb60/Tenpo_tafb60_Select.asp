<!-- TenpoSelect.asp -->

<%
'************************************************************************
'*  モジュール名    : TenpoSelect.asp
'*  機能概要        : 店舗セレクト共通処理
'*  備考            : 
'*  更新履歴        : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'*                  : Rev 15.3.12  企業セレクトの「DataFilterKubun」オプションに対応、SQLの共通化 by 吉村
'************************************************************************


Function cfIsExistTenpoList_Param(ByVal vintMode, ByVal vlngLogonKigyoCd, ByVal vstrLogonUserId, ByVal vintTenpoKubun, ByVal vstrKitenDay, ByVal vblnLogFlg)
'************************************************************************
'*  関数名      : Function cfIsExistTenpoList_Param
'*  機能概要    : 店舗リストデータの存在チェック
'*  引数        : ByVal vintMode               : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR(IN)
'*              : ByVal vlngLogonKigyoCd       : ログオン企業CD(IN)
'*              : ByVal vstrLogonUserId        : ログオンユーザID(IN)
'*              : ByVal vintTenpoKubun         : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て(IN)
'*              : ByVal vstrKitenDay           : 基点日(IN)
'*              : ByVal vblnLogFlg             : デバッグログ出力フラグ(True時のみデバッグログ出力)(IN)
'*  戻り値      : True:存在する False:存在しない
'*  備考        : 
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'*              : Rev 15.3.12  SQLの共通化 by 吉村
'************************************************************************
    
    cfIsExistTenpoList_Param = cfIsExistTenpoList_Param_2(vintMode, _
                                                          vlngLogonKigyoCd, _
                                                          vstrLogonUserId, _
                                                          vintTenpoKubun, _
                                                          vstrKitenDay, _
                                                          G_CON_TENPO_SELECT_FILTER_TANKA_KUBUN_ALL, _
                                                          0, _
                                                          G_CON_KIGYO_DATA_FILTER_NONE, _
                                                          vblnLogFlg)
    
End Function

Function cfIsExistTenpoList_Param_2(ByVal vintMode, ByVal vlngLogonKigyoCd, ByVal vstrLogonUserId, ByVal vintTenpoKubun, ByVal vstrKitenDay, _
                                    ByVal vintFilterTankaKubun, ByVal vintRequireHacchuBunrui, ByVal vintKigyoDataFilterKubun, ByVal vblnLogFlg)
'************************************************************************
'*  関数名      : Function cfIsExistTenpoList_Param_2
'*  機能概要    : 店舗リストデータの存在チェック
'*  引数        : ByVal vintMode                : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR(IN)
'*              : ByVal vlngLogonKigyoCd        : ログオン企業CD(IN)
'*              : ByVal vstrLogonUserId         : ログオンユーザID(IN)
'*              : ByVal vintTenpoKubun          : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て(IN)
'*              : ByVal vstrKitenDay            : 基点日(IN)
'*              : ByVal vintFilterTankaKubun    : 絞込用店舗単価適用区分(0:店舗単価適用しない店舗のみ 1:店舗単価適用する店舗のみ 9:全て)(IN)
'*              : ByVal vintRequireHacchuBunrui : 発注分類必須フラグ(0:なし 1:発注分類必須)(IN)
'*              : ByVal vintKigyoDataFilterKubun: 企業データ絞込区分（0:絞込なし、1:[M_在庫ｺﾝﾄﾛｰﾙ]の存在する企業のみに絞り込み、2:[M_在庫コントロール].[データ移行済フラグ]=1の企業のみに絞り込み）(IN)
'*              : ByVal vblnLogFlg              : デバッグログ出力フラグ(True時のみデバッグログ出力)(IN)
'*  戻り値      : True:存在する False:存在しない
'*  備考        : 
'*  更新履歴    : Rev 15.3.12  新規追加 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    
    cfIsExistTenpoList_Param_2 = False
    
    Set xParameterList = New ParameterList
    xSql = cfGetTenpoListQuery_Param(vintMode, vlngLogonKigyoCd, vstrLogonUserId, vintTenpoKubun, vstrKitenDay, _
                                     0, "0", "0", vintFilterTankaKubun, vintRequireHacchuBunrui, vintKigyoDataFilterKubun, _
                                     G_CON_TENPO_SELECT_VALUE_TYPE_INDEX, "0", "9999", "", xParameterList)
    'SQL実行
    If cfIsExistData_Param(xSql, xParameterList, "cfIsExistTenpoList_Param_2(TenpoSelect.asp)", "selectbox_param", vblnLogFlg) = SQL_SUCCESS Then
        cfIsExistTenpoList_Param_2 = True
    End If
    Set xParameterList = Nothing
    
End Function


Function cfGetTenpoListQuery_Param(ByVal vintMode, ByVal vlngLogonKigyoCd, ByVal vstrLogonUserId, ByVal vintTenpoKubun, ByVal vstrKitenDay, _
                                   ByVal vlngSelKigyoCd, ByVal vstrSelGyotaiCd, ByVal vstrBunsekiGroup, ByVal vintFilterTankaKubun, ByVal vintRequireHacchuBunrui, ByVal vintKigyoDataFilterKubun, _
                                   ByVal vintValueType, ByVal vstrCodeFrom, ByVal vstrCodeTo, ByVal vstrName, ByRef rParameterList)
'************************************************************************
'*  関数名      : Function cfGetTenpoListQuery_Param
'*  機能概要    : 店舗セレクト・検索レイヤでのSQL取得処理（★内部機能★）
'*  引数        : ByVal vintMode                : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR(IN)
'*              : ByVal vlngLogonKigyoCd        : ログオン企業CD(IN)
'*              : ByVal vstrLogonUserId         : ログオンユーザID(IN)
'*              : ByVal vintTenpoKubun          : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て(IN)
'*              : ByVal vstrKitenDay            : 基点日(IN)
'*              : ByVal vlngSelKigyoCd          : 選択企業CD(IN)
'*              : ByVal vstrSelGyotaiCd         : 選択業態CD(IN)
'*              : ByVal vstrBunsekiGroup        : 分析グループ(選択無し時"0")(IN)
'*              : ByVal vintFilterTankaKubun    : 絞込用店舗単価適用区分(0:店舗単価適用しない店舗のみ 1:店舗単価適用する店舗のみ 9:全て)(IN)
'*              : ByVal vintRequireHacchuBunrui : 発注分類必須フラグ(0:なし 1:発注分類必須)(IN)
'*              : ByVal vintKigyoDataFilterKubun: 企業データ絞込区分（0:絞込なし、1:[M_在庫ｺﾝﾄﾛｰﾙ]の存在する企業のみに絞り込み、2:[M_在庫コントロール].[データ移行済フラグ]=1の企業のみに絞り込み）(IN)
'*              : ByVal vintValueType           : 値の持ち方(IN)
'*              : ByVal vstrCodeFrom            : 検索条件 - コード(From)(IN)
'*              : ByVal vstrCodeTo              : 検索条件 - コード(To)(IN)
'*              : ByVal vstrName                : 検索条件 - 名称(IN)
'*              : ByRef rParameterList          : ParameterListオブジェクト(IN/OUT)
'*  戻り値      : SQL
'*  備考        : 店舗セレクト・検索レイヤでのSQL共通化
'*              : ★重要★
'*              : この関数は店舗セレクト・検索レイヤ共通部品内専用であり、
'*              : 他の共通部品・各画面で使用してはならない。
'*              : ★メモ★ 分析グループはオプションとしては現在使用されていない
'*  更新履歴    : Rev 15.3.12  SQLの共通化 by 吉村
'************************************************************************
    Dim xSql
    
    '【レビュー】
    '店舗CD=0のM_売上ﾃﾞｰﾀ取込管理のJOINを廃止してEXISTS句で書き換え
    '↓サンプル
    '(
    '    [M_売上ﾃﾞｰﾀ取込管理].[売上速報取込ﾌﾗｸﾞ] = 1
    'OR  ([M_売上ﾃﾞｰﾀ取込管理].[売上速報取込ﾌﾗｸﾞ] IS NULL
    '     AND EXISTS (SELECT *
    '                   FROM M_売上ﾃﾞｰﾀ取込管理 売上
    '                  WHERE 売上.[企業CD] = [M_店舗].[企業CD]
    '                    AND 売上.[店舗CD] = 0
    '                    AND 売上.[売上速報取込ﾌﾗｸﾞ] = 1)
    '                 )
    ')
    '検索レイヤーにも反映

    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [M_店舗].[店舗CD] AS コード"
    xSql = xSql & ",WK_店舗.店舗名称 AS 名称"
    Select Case vintValueType
    Case G_CON_TENPO_SELECT_VALUE_TYPE_INDEX
        xSql = xSql & ",WK_店舗.表示順 AS SELECT_VALUE"
    End Select
    xSql = xSql & " FROM [M_店舗]"
    xSql = xSql & " INNER JOIN "
    xSql = xSql & "("
    xSql = xSql & cfGetSelectedTenpoSubQuery_Param(vintMode, vlngLogonKigyoCd, vstrLogonUserId, vintTenpoKubun, vstrKitenDay, vlngSelKigyoCd, "0", rParameterList)
    xSql = xSql & ") AS WK_店舗"
    xSql = xSql & " ON WK_店舗.企業CD = [M_店舗].[企業CD]"
    xSql = xSql & " AND WK_店舗.店舗CD = [M_店舗].[店舗CD]"
    xSql = xSql & " LEFT JOIN "
    xSql = xSql & " [M_売上ﾃﾞｰﾀ取込管理]"
    xSql = xSql & " ON [M_売上ﾃﾞｰﾀ取込管理].[企業CD] = [M_店舗].[企業CD]"
    xSql = xSql & " AND [M_売上ﾃﾞｰﾀ取込管理].[店舗CD] = [M_店舗].[店舗CD]"
    '検索条件 - コード
    xSql = xSql & " WHERE [M_店舗].[店舗CD] BETWEEN ? AND ?"
    Call rParameterList.AddNumeric(vstrCodeFrom, 4, 0)  '店舗CD…Numeric(4, 0)
    Call rParameterList.AddNumeric(vstrCodeTo, 4, 0)    '店舗CD…Numeric(4, 0)
    xSql = xSql & " AND ("
    xSql = xSql & "      [M_売上ﾃﾞｰﾀ取込管理].[売上速報取込ﾌﾗｸﾞ] = 1"
    xSql = xSql & "      OR ([M_売上ﾃﾞｰﾀ取込管理].[売上速報取込ﾌﾗｸﾞ] IS NULL"
    xSql = xSql & "      AND EXISTS (SELECT *"
    xSql = xSql & "                  FROM [M_売上ﾃﾞｰﾀ取込管理] AS 売上"
    xSql = xSql & "                  WHERE 売上.[企業CD] = [M_店舗].[企業CD]"
    xSql = xSql & "                  AND 売上.[店舗CD] = 0"
    xSql = xSql & "                  AND 売上.[売上速報取込ﾌﾗｸﾞ] = 1)"
    xSql = xSql & "      )"
    xSql = xSql & " )"
    '検索条件 - 名称
    If vstrName <> "" Then
        xSql = xSql & " AND [M_店舗].[店舗名称] LIKE ?"
        Call rParameterList.AddVarchar("%" & vstrName & "%", 32)    '店舗名称…Varchar(30)
    End If
    '選択業態CD
    If vstrSelGyotaiCd <> "0" Then
        xSql = xSql & " AND [M_店舗].[業態CD] = ?"
        Call rParameterList.AddNumeric(vstrSelGyotaiCd, 4, 0) '業態CD…Numeric(4, 0)
    End If
    '分析グループ
    If vstrBunsekiGroup <> "0" Then
        xSql = xSql & " AND EXISTS "
        xSql = xSql & "(SELECT * FROM [MT_分析ｸﾞﾙｰﾌﾟ設定]"
        xSql = xSql & " WHERE [MT_分析ｸﾞﾙｰﾌﾟ設定].[企業CD] = [M_店舗].[企業CD]"
        xSql = xSql & " AND [MT_分析ｸﾞﾙｰﾌﾟ設定].[店舗CD] = [M_店舗].[店舗CD]"
        xSql = xSql & " AND EXISTS "
        xSql = xSql & "(SELECT * FROM [MT_分析ｸﾞﾙｰﾌﾟ]"
        xSql = xSql & " WHERE [MT_分析ｸﾞﾙｰﾌﾟ].[企業CD] = [MT_分析ｸﾞﾙｰﾌﾟ設定].[企業CD]"
        xSql = xSql & " AND [MT_分析ｸﾞﾙｰﾌﾟ].[分析ｸﾞﾙｰﾌﾟCD] = [MT_分析ｸﾞﾙｰﾌﾟ設定].[分析ｸﾞﾙｰﾌﾟCD]"
        xSql = xSql & ")"
        xSql = xSql & " AND [MT_分析ｸﾞﾙｰﾌﾟ設定].[企業CD] = ?"
        xSql = xSql & " AND [MT_分析ｸﾞﾙｰﾌﾟ設定].[分析ｸﾞﾙｰﾌﾟCD] = ?"
        xSql = xSql & ")"
        Call rParameterList.AddNumeric(Left(vstrBunsekiGroup, 8), 8, 0)     '企業CD…Numeric(8, 0)
        Call rParameterList.AddNumeric(Right(vstrBunsekiGroup, 4), 4, 0)    '分析ｸﾞﾙｰﾌﾟCD…Numeric(4, 0)
    End If
    '絞込用店舗単価適用区分
    Select Case vintFilterTankaKubun
    Case G_CON_TENPO_SELECT_FILTER_TANKA_KUBUN_ONLY_NONE  '店舗単価適用しない店舗のみ
        xSql = xSql & " AND [M_店舗].[FC区分] = 0"
    Case G_CON_TENPO_SELECT_FILTER_TANKA_KUBUN_ONLY_APPLY  '店舗単価適用する店舗のみ
        xSql = xSql & " AND [M_店舗].[FC区分] = 1"
    End Select
    '発注分類必須フラグ
    If vintRequireHacchuBunrui = 1 Then
        xSql = xSql & " AND EXISTS "
        xSql = xSql & "(SELECT * FROM [M_発注分類]"
        xSql = xSql & " WHERE [M_発注分類].[企業CD] = [M_店舗].[企業CD]"
        xSql = xSql & " AND [M_発注分類].[店舗CD] = [M_店舗].[店舗CD]"
        xSql = xSql & ")"
    End If
    '企業データ絞込区分
    If vintKigyoDataFilterKubun = G_CON_KIGYO_DATA_FILTER_REQUIRE_ZAIKO_CONTROL Or vintKigyoDataFilterKubun = G_CON_KIGYO_DATA_FILTER_REQUIRE_ZAIKO_MIGRATION Then
        xSql = xSql & " AND EXISTS "
        xSql = xSql & "(SELECT * FROM [M_在庫ｺﾝﾄﾛｰﾙ]"
        xSql = xSql & " WHERE [M_在庫ｺﾝﾄﾛｰﾙ].[企業CD] = [M_店舗].[企業CD]"
        If vintKigyoDataFilterKubun = G_CON_KIGYO_DATA_FILTER_REQUIRE_ZAIKO_MIGRATION Then
            xSql = xSql & " AND [M_在庫ｺﾝﾄﾛｰﾙ].[ﾃﾞｰﾀ移行済ﾌﾗｸﾞ] = 1"
        End If
        xSql = xSql & ")"
    End If
    xSql = xSql & " ORDER BY"
    xSql = xSql & " WK_店舗.表示順"
    
    cfGetTenpoListQuery_Param = xSql
    
End Function
%>
