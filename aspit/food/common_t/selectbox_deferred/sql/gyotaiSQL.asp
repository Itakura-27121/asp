<%
'************************************************************************
'*  ファイル名  : gyotaiSQL.asp
'*  機能概要    : 業態データ取得用のSQL取得処理ファイル
'*  備考        : ★重要★
'*              : セレクト・検索レイヤでのSQL共通化専用のため、他の共通部品・各画面で使用してはならない。
'*              : 関数のパラメータは今後変わる場合がある。
'*  更新履歴    : Rev 17.8.22  No.17_039 【タイムアウト・内部エラー改善】仕入実績DL 新規作成 by 吉村
'************************************************************************


'************************************************************************
'*  関数名      : Function cfGetListQuery_for_gyotai
'*  機能概要    : 業態データ取得用のSQL取得処理（★内部機能★）
'*  引数        : ByVal vlngFcMode              : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR(IN)
'*              : ByVal vlngTenpoKubun          : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て(IN)
'*              : ByVal vstrBaseDate            : 基点日(IN)
'*              : ByVal vlngKigyoCode           : 選択企業CD(IN)
'*              : ByVal vblnHacchuBunruiDefined : 発注分類定義済か否か(IN)
'*              : ByVal vstrCodeFrom            : 検索条件 - コード(From)(IN)
'*              : ByVal vstrCodeTo              : 検索条件 - コード(To)(IN)
'*              : ByVal vstrName                : 検索条件 - 名称(IN)
'*              : ByRef rParameterList          : ParameterListオブジェクト(IN/OUT)
'*  戻り値      : SQL
'*  備考        : 
'*  更新履歴    : Rev 15.3.12  SQLの共通化 by 吉村
'************************************************************************
Function cfGetListQuery_for_gyotai( _
        ByVal vlngFcMode, ByVal vlngTenpoKubun, ByVal vstrBaseDate, _
        ByVal vlngKigyoCode, ByVal vblnHacchuBunruiDefined, _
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
    xSql = xSql & " [M_業態].[企業CD]"
    xSql = xSql & ",[M_業態].[業態CD]"
    xSql = xSql & ",[M_業態].[業態名称]"
    xSql = xSql & " FROM [M_業態] WITH(NOLOCK)"
    Select Case xstrWkComType
    Case CON_ASPIT, CON_TENPO, CON_MAKERKBN
        '対応しない
        Err.Raise 9999, , "Wrong wk_ComType"
    Case CON_SIIRE
        '未実装
        Err.Raise 9999, , "Unimplemented"
    Case CON_HONBU, CON_SV
        '本部・SVR
        If vlngFcMode = G_CON_FC_MODE_NORMAL Then
            xSql = xSql & " WHERE [M_業態].[企業CD] = ?"
            Call rParameterList.AddNumeric(xlngLogonKigyoCd, 8, 0)  '企業CD…Numeric(8, 0)
        Else
            'FCジー・FCザー・SVRでは、表示対象店舗の業態だけを抽出
            xSql = xSql & " WHERE EXISTS "
            xSql = xSql & "(SELECT * FROM [M_店舗] WITH(NOLOCK)"
            xSql = xSql & " WHERE [M_店舗].[企業CD] = [M_業態].[企業CD]"
            xSql = xSql & " AND [M_店舗].[業態CD] = [M_業態].[業態CD]"
            xSql = xSql & " AND EXISTS "
            xSql = xSql & "(SELECT * FROM ("
            xSql = xSql & cfGetSelectedTenpoSubQuery_Param(vlngFcMode, xlngLogonKigyoCd, xstrLogonUserId, vlngTenpoKubun, vstrBaseDate, vlngKigyoCode, "0", rParameterList)
            xSql = xSql & ") AS 抽出店舗"
            xSql = xSql & " WHERE 抽出店舗.企業CD = [M_店舗].[企業CD]"
            xSql = xSql & " AND 抽出店舗.店舗CD = [M_店舗].[店舗CD]"
            xSql = xSql & ")"
            xSql = xSql & ")"
        End If
    End Select
    '検索条件 - コード
    xSql = xSql & " AND [M_業態].[業態CD] BETWEEN ? AND ?"
    Call rParameterList.AddNumeric(vstrCodeFrom, 4, 0)  '業態CD…Numeric(4, 0)
    Call rParameterList.AddNumeric(vstrCodeTo, 4, 0)    '業態CD…Numeric(4, 0)
    '検索条件 - 名称
    If vstrName <> "" Then
        xSql = xSql & " AND [M_業態].[業態名称] LIKE ?"
        Call rParameterList.AddVarchar("%" & vstrName & "%", 22)    '業態名称…Varchar(20)
    End If
    '発注分類定義済か否か
    If vblnHacchuBunruiDefined Then
        xSql = xSql & " AND EXISTS "
        xSql = xSql & "(SELECT * FROM [M_業態発注分類] WITH(NOLOCK)"
        xSql = xSql & " WHERE [M_業態発注分類].[企業CD] = [M_業態].[企業CD]"
        xSql = xSql & " AND [M_業態発注分類].[業態CD] = [M_業態].[業態CD]"
        xSql = xSql & ")"
    End If
    xSql = xSql & " ORDER BY"
    If vlngFcMode = G_CON_FC_MODE_SER Or vlngFcMode = G_CON_FC_MODE_SVR Then
        '自企業が前（※cfGetSelectedTenpoSubQuery_Paramを参照するのは冗長なのでやらない）
        xSql = xSql & " CASE WHEN [M_業態].[企業CD] = ? THEN 0 ELSE [M_業態].[企業CD] END"
        Call rParameterList.AddNumeric(xlngLogonKigyoCd, 8, 0)      '企業CD…Numeric(8, 0)
    Else
        xSql = xSql & " [M_業態].[企業CD]"
    End If
    xSql = xSql & ",[M_業態].[業態CD]"
    
    cfGetListQuery_for_gyotai = xSql
    
End Function
%>
