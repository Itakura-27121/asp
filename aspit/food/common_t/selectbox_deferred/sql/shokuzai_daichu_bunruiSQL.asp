<%
'************************************************************************
'*  ファイル名  : shokuzai_daichu_bunruiSQL.asp
'*  機能概要    : 食材大中分類データ取得用のSQL取得処理ファイル
'*  備考        : セレクト・検索レイヤでのSQL共通化専用のため、他の共通部品・各画面で使用してはならない。
'*              : 関数のパラメータは今後変わる場合がある。
'*  更新履歴    : Rev 17.8.22  No.17_039 【タイムアウト・内部エラー改善】仕入実績DL 新規作成 by 吉村
'************************************************************************


'************************************************************************
'*  関数名      : Function cfGetListQuery_for_shokuzai_daichu_bunrui
'*  機能概要    : 食材大中分類データ取得用のSQL取得処理（★内部機能★）
'*  引数        : ByVal vlngFcMode              : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR(IN)
'*              : ByVal vlngTenpoKubun          : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て(IN)
'*              : ByVal vstrBaseDate            : 基点日(IN)
'*              : ByVal vlngKigyoCode           : 選択企業CD(IN)
'*              : ByVal vstrDaiCodeFrom         : 検索条件 - 大分類コード(From)(IN)
'*              : ByVal vstrDaiCodeTo           : 検索条件 - 大分類コード(To)(IN)
'*              : ByVal vstrChuCodeFrom         : 検索条件 - 中分類コード(From)(IN)
'*              : ByVal vstrChuCodeTo           : 検索条件 - 中分類コード(To)(IN)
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
Function cfGetListQuery_for_shokuzai_daichu_bunrui( _
        ByVal vlngFcMode, ByVal vlngTenpoKubun, ByVal vstrBaseDate, _
        ByVal vlngKigyoCode, _
        ByVal vstrDaiCodeFrom, ByVal vstrDaiCodeTo, ByVal vstrChuCodeFrom, ByVal vstrChuCodeTo, ByVal vstrName, _
        ByRef rParameterList)
    Dim xlngLogonKigyoCd    'ログオン企業CD
    Dim xlngLogonTenpoCd    'ログオン店舗CD
    Dim xstrLogonUserId     'ログオンユーザ
    Dim xstrWkComType       '利用者区分
    Dim xSql
    
    '--------------------------------------------------------
    ' セッション情報取得
    '--------------------------------------------------------
    xlngLogonKigyoCd    = cfTryCLng(Trim(Session("wk_ComCd")), 0)
    xlngLogonTenpoCd    = cfTryCLng(Trim(Session("wk_BrcCd")), 0)
    xstrLogonUserId     = Trim(Session("LogonId"))
    xstrWkComType       = Trim(Session("wk_ComType"))
    
    '--------------------------------------------------------
    ' ＳＱＬ構築
    '--------------------------------------------------------
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " 食材分類.[企業CD]"
    xSql = xSql & ",食材分類.[大分類CD]"
    xSql = xSql & ",食材分類.[中分類CD]"
    xSql = xSql & ",食材分類.食材分類名称"
    xSql = xSql & ",食材分類.大中分類名称"
    xSql = xSql & " FROM "
    xSql = xSql & "(SELECT"
    xSql = xSql & " [M_大分類].[企業CD]"
    xSql = xSql & ",[M_大分類].[大分類CD]"
    xSql = xSql & ",0 AS 中分類CD"
    xSql = xSql & ",[M_大分類].[大分類名称] AS 食材分類名称"
    xSql = xSql & ",[M_大分類].[大分類名称] AS 大中分類名称"
    xSql = xSql & " FROM [M_大分類] WITH(NOLOCK)"
    '検索条件 - 大分類コード
    xSql = xSql & " WHERE [M_大分類].[大分類CD] BETWEEN ? AND ?"
    Call rParameterList.AddNumeric(vstrDaiCodeFrom, 4, 0)  '大分類CD…Numeric(4, 0)
    Call rParameterList.AddNumeric(vstrDaiCodeTo, 4, 0)    '大分類CD…Numeric(4, 0)
    '検索条件 - 名称
    If vstrName <> "" Then
        xSql = xSql & " AND [M_大分類].[大分類名称] LIKE ?"
        Call rParameterList.AddVarchar("%" & vstrName & "%", 32)    '食材分類名称…Varchar(30)
    End If
    xSql = xSql & " UNION ALL"
    xSql = xSql & " SELECT"
    xSql = xSql & " [M_中分類].[企業CD]"
    xSql = xSql & ",[M_中分類].[大分類CD]"
    xSql = xSql & ",[M_中分類].[中分類CD]"
    xSql = xSql & ",[M_中分類].[中分類名称] AS 食材分類名称"
    xSql = xSql & ",[M_大分類].[大分類名称] + '　【' + [M_中分類].[中分類名称] + '】' AS 大中分類名称"
    xSql = xSql & " FROM [M_中分類] WITH(NOLOCK)"
    xSql = xSql & " INNER JOIN [M_大分類] WITH(NOLOCK)"
    xSql = xSql & " ON [M_大分類].企業CD = [M_中分類].企業CD"
    xSql = xSql & " AND [M_大分類].大分類CD = [M_中分類].大分類CD"
    '検索条件 - 大分類コード
    xSql = xSql & " WHERE [M_中分類].[大分類CD] BETWEEN ? AND ?"
    Call rParameterList.AddNumeric(vstrDaiCodeFrom, 4, 0)  '大分類CD…Numeric(4, 0)
    Call rParameterList.AddNumeric(vstrDaiCodeTo, 4, 0)    '大分類CD…Numeric(4, 0)
    '検索条件 - 中分類コード
    xSql = xSql & " AND [M_中分類].[中分類CD] BETWEEN ? AND ?"
    Call rParameterList.AddNumeric(vstrChuCodeFrom, 4, 0)  '中分類CD…Numeric(4, 0)
    Call rParameterList.AddNumeric(vstrChuCodeTo, 4, 0)    '中分類CD…Numeric(4, 0)
    '検索条件 - 名称
    If vstrName <> "" Then
        xSql = xSql & " AND [M_中分類].[中分類名称] LIKE ?"
        Call rParameterList.AddVarchar("%" & vstrName & "%", 32)    '食材分類名称…Varchar(30)
    End If
    xSql = xSql & ") AS 食材分類"
    Select Case xstrWkComType
    Case CON_ASPIT, CON_MAKERKBN
        '対応しない
        Err.Raise 9999, , "Wrong wk_ComType"
    Case CON_SIIRE
        '未実装
        Err.Raise 9999, , "Unimplemented"
    Case CON_HONBU, CON_TENPO, CON_SV
        '本部・店舗・SVR
        If vlngFcMode = G_CON_FC_MODE_NORMAL Then
            xSql = xSql & " WHERE 食材分類.[企業CD] = ?"
            Call rParameterList.AddNumeric(xlngLogonKigyoCd, 8, 0)  '企業CD…Numeric(8, 0)
        Else
            'FCジー・FCザー・SVRでは、表示対象企業の食材大中分類だけを抽出
            xSql = xSql & " WHERE EXISTS "
            xSql = xSql & "(SELECT * FROM ("
            xSql = xSql & cfGetSelectedTenpoSubQuery_Param(vlngFcMode, xlngLogonKigyoCd, xstrLogonUserId, vlngTenpoKubun, vstrBaseDate, vlngKigyoCode, "0", rParameterList)
            xSql = xSql & ") AS 抽出店舗"
            xSql = xSql & " WHERE 抽出店舗.企業CD = 食材分類.[企業CD]"
            xSql = xSql & ")"
        End If
    End Select
    xSql = xSql & " ORDER BY"
    If vlngFcMode = G_CON_FC_MODE_SER Or vlngFcMode = G_CON_FC_MODE_SVR Then
        '自企業が前（※cfGetSelectedTenpoSubQuery_Paramを参照するのは冗長なのでやらない）
        xSql = xSql & " CASE WHEN 食材分類.[企業CD] = ? THEN 0 ELSE 食材分類.[企業CD] END"
        Call rParameterList.AddNumeric(xlngLogonKigyoCd, 8, 0)      '企業CD…Numeric(8, 0)
    Else
        xSql = xSql & " 食材分類.[企業CD]"
    End If
    xSql = xSql & ",食材分類.[大分類CD]"
    xSql = xSql & ",食材分類.[中分類CD]"
    
    cfGetListQuery_for_shokuzai_daichu_bunrui = xSql
    
End Function
%>
