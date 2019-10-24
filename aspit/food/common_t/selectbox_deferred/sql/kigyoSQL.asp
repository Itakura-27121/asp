<%
'************************************************************************
'*  ファイル名  : kigyoSQL.asp
'*  機能概要    : 企業データ取得用のSQL取得処理ファイル
'*  備考        : ★重要★
'*              : セレクト・検索レイヤでのSQL共通化専用のため、他の共通部品・各画面で使用してはならない。
'*              : 関数のパラメータは今後変わる場合がある。
'*  更新履歴    : Rev 17.8.22  No.17_039 【タイムアウト・内部エラー改善】仕入実績DL 新規作成 by 吉村
'************************************************************************


'************************************************************************
'*  関数名      : Function cfGetListQuery_for_kigyo
'*  機能概要    : 企業データ取得用のSQL取得処理（★内部機能★）
'*  引数        : ByVal vlngFcMode              : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR(IN)
'*              : ByVal vlngTenpoKubun          : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て(IN)
'*              : ByVal vstrBaseDate            : 基点日(IN)
'*              : ByVal vlngDataFilterKubun     : データ絞込区分（0:絞込なし、1:[M_在庫ｺﾝﾄﾛｰﾙ]の存在する企業のみに絞り込み、2:[M_在庫コントロール].[データ移行済フラグ]=1の企業のみに絞り込み）(IN)
'*              : ByVal vstrCodeFrom            : 検索条件 - コード(From)(IN)
'*              : ByVal vstrCodeTo              : 検索条件 - コード(To)(IN)
'*              : ByVal vstrName                : 検索条件 - 名称(IN)
'*              : ByRef rParameterList          : ParameterListオブジェクト(IN/OUT)
'*  戻り値      : SQL
'*  備考        : 
'*  更新履歴    : Rev 15.3.12  SQLの共通化 by 吉村
'************************************************************************
Function cfGetListQuery_for_kigyo( _
        ByVal vlngFcMode, ByVal vlngTenpoKubun, ByVal vstrBaseDate, _
        ByVal vlngDataFilterKubun, _
        ByVal vstrCodeFrom, ByVal vstrCodeTo, ByVal vstrName, _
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
    xSql = xSql & " [M_企業].[企業CD]"
    If vlngFcMode = G_CON_FC_MODE_SER Then
        xSql = xSql & ",CASE WHEN [M_企業].[企業CD] = ? THEN '自企業' ELSE [M_企業].[企業略称] END AS 名称"
        Call rParameterList.AddNumeric(xlngLogonKigyoCd, 8, 0)  '企業CD…Numeric(8, 0)
    Else
        xSql = xSql & ",[M_企業].[企業略称]"
    End If
    xSql = xSql & " FROM [M_企業] WITH(NOLOCK)"
    Select Case xstrWkComType
    Case CON_ASPIT, CON_TENPO, CON_MAKERKBN
        '対応しない
        Err.Raise 9999, , "Wrong wk_ComType"
    Case CON_SIIRE
        '未実装
        Err.Raise 9999, , "Unimplemented"
    Case CON_HONBU, CON_SV
        '本部・SVR
        xSql = xSql & " INNER JOIN "
        xSql = xSql & "(SELECT 抽出店舗.[企業CD], MIN(抽出店舗.表示順) AS 表示順 FROM "
        xSql = xSql & "("
        xSql = xSql & cfGetSelectedTenpoSubQuery_Param(vlngFcMode, xlngLogonKigyoCd, xstrLogonUserId, vlngTenpoKubun, vstrBaseDate, 0, "0", rParameterList)
        xSql = xSql & ") AS 抽出店舗"
        xSql = xSql & " GROUP BY 抽出店舗.[企業CD]"
        xSql = xSql & ") AS 抽出企業"
        xSql = xSql & " ON 抽出企業.[企業CD] = [M_企業].[企業CD]"
    End Select
    '検索条件 - コード
    xSql = xSql & " AND [M_企業].[企業CD] BETWEEN ? AND ?"
    Call rParameterList.AddNumeric(vstrCodeFrom, 8, 0)  '企業CD…Numeric(4, 0)
    Call rParameterList.AddNumeric(vstrCodeTo, 8, 0)    '企業CD…Numeric(4, 0)
    '検索条件 - 名称
    If vstrName <> "" Then
        xSql = xSql & " AND ([M_企業].[企業名称] LIKE ? OR [M_企業].[企業略称] LIKE ?)"
        Call rParameterList.AddVarchar("%" & vstrName & "%", 32)    '企業名称…Varchar(50)
        Call rParameterList.AddVarchar("%" & vstrName & "%", 32)    '企業略称…Varchar(30)
    End If
    'データ絞込区分
    If vlngDataFilterKubun = G_CON_KIGYO_DATA_FILTER_REQUIRE_ZAIKO_CONTROL Or vlngDataFilterKubun = G_CON_KIGYO_DATA_FILTER_REQUIRE_ZAIKO_MIGRATION Then
        xSql = xSql & " AND EXISTS "
        xSql = xSql & "(SELECT * FROM [M_在庫ｺﾝﾄﾛｰﾙ] WITH(NOLOCK)"
        xSql = xSql & " WHERE [M_在庫ｺﾝﾄﾛｰﾙ].[企業CD] = [M_企業].[企業CD]"
        If vlngDataFilterKubun = G_CON_KIGYO_DATA_FILTER_REQUIRE_ZAIKO_MIGRATION Then
            xSql = xSql & " AND [M_在庫ｺﾝﾄﾛｰﾙ].[ﾃﾞｰﾀ移行済ﾌﾗｸﾞ] = 1"
        End If
        xSql = xSql & ")"
    End If
    xSql = xSql & " ORDER BY"
    xSql = xSql & " 抽出企業.表示順"
    
    cfGetListQuery_for_kigyo = xSql
    
End Function
%>
