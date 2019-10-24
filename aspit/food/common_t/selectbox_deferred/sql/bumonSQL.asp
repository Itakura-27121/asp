<%
'************************************************************************
'*  ファイル名  : bumonSQL.asp
'*  機能概要    : 部門データ取得用のSQL取得処理ファイル
'*  備考        : ★重要★
'*              : セレクト・検索レイヤでのSQL共通化専用のため、他の共通部品・各画面で使用してはならない。
'*              : 関数のパラメータは今後変わる場合がある。
'*  更新履歴    : Rev 17.8.22  No.17_039 【タイムアウト・内部エラー改善】仕入実績DL 新規作成 by 吉村
'************************************************************************


'************************************************************************
'*  関数名      : Function cfGetListQuery_for_bumon
'*  機能概要    : 部門データ取得用のSQL取得処理（★内部機能★）
'*  引数        : ByVal vlngFcMode              : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR(IN)
'*              : ByVal vlngTenpoKubun          : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て(IN)
'*              : ByVal vstrBaseDate            : 基点日(IN)
'*              : ByVal vlngKigyoCode           : 選択企業CD(IN)
'*              : ByVal vstrTenpoIndex          : 選択店舗表示順(カンマ区切り)(IN)
'*              : ByVal vblnDistinct            : コード・名称による重複排除するか否か(IN)
'*              : ByVal vstrBumonBaseDate       : 部門基点日(IN)
'*              : ByVal vstrCodeFrom            : 検索条件 - コード(From)(IN)
'*              : ByVal vstrCodeTo              : 検索条件 - コード(To)(IN)
'*              : ByVal vstrName                : 検索条件 - 名称(IN)
'*              : ByRef rParameterList          : ParameterListオブジェクト(IN/OUT)
'*  戻り値      : SQL
'*  備考        : ★メモ★ 分析グループはオプションとしては現在使用されていない
'*  更新履歴    : Rev 15.3.12  SQLの共通化 by 吉村
'************************************************************************
Function cfGetListQuery_for_bumon( _
        ByVal vlngFcMode, ByVal vlngTenpoKubun, ByVal vstrBaseDate, _
        ByVal vlngKigyoCode, ByVal vstrTenpoIndex, ByVal vblnDistinct, ByVal vstrBumonBaseDate, _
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
    If vblnDistinct Then
        xSql = xSql & " DISTINCT"
        xSql = xSql & " [M_部門].[部門CD]"
        xSql = xSql & ",[M_部門].[部門名称]"
    Else
        xSql = xSql & " [M_部門].[企業CD]"
        xSql = xSql & ",[M_部門].[店舗CD]"
        xSql = xSql & ",[M_部門].[部門CD]"
        xSql = xSql & ",[M_部門].[部門名称]"
    End If
    xSql = xSql & " FROM [M_部門] WITH(NOLOCK)"
    Select Case xstrWkComType
    Case CON_ASPIT, CON_MAKERKBN
        '対応しない
        Err.Raise 9999, , "Wrong wk_ComType"
    Case CON_SIIRE
        '未実装
        Err.Raise 9999, , "Unimplemented"
    Case CON_HONBU, CON_TENPO, CON_SV
        '本部・店舗・SVR
        If vlngFcMode = G_CON_FC_MODE_NORMAL And xstrWkComType = CON_TENPO Then
            '店舗ログオン時はログオン店舗の部門だけを抽出
            xSql = xSql & " WHERE [M_部門].[企業CD] = ?"
            xSql = xSql & " AND [M_部門].[店舗CD] = ?"
            Call rParameterList.AddNumeric(xlngLogonKigyoCd, 8, 0)  '企業CD…Numeric(8, 0)
            Call rParameterList.AddNumeric(xlngLogonTenpoCd, 4, 0)  '店舗CD…Numeric(4, 0)
        Else
            '店舗ログオン以外では、表示対象店舗の部門だけを抽出
            xSql = xSql & " WHERE EXISTS "
            xSql = xSql & "(SELECT * FROM ("
            xSql = xSql & cfGetSelectedTenpoSubQuery_Param(vlngFcMode, xlngLogonKigyoCd, xstrLogonUserId, vlngTenpoKubun, vstrBaseDate, vlngKigyoCode, vstrTenpoIndex, rParameterList)
            xSql = xSql & ") AS 抽出店舗"
            xSql = xSql & " WHERE 抽出店舗.企業CD = [M_部門].[企業CD]"
            xSql = xSql & " AND 抽出店舗.店舗CD = [M_部門].[店舗CD]"
            xSql = xSql & ")"
        End If
    End Select
    '検索条件 - コード
    xSql = xSql & " AND [M_部門].[部門CD] BETWEEN ? AND ?"
    Call rParameterList.AddNumeric(vstrCodeFrom, 4, 0)  '部門CD…Numeric(4, 0)
    Call rParameterList.AddNumeric(vstrCodeTo, 4, 0)    '部門CD…Numeric(4, 0)
    '検索条件 - 名称
    If vstrName <> "" Then
        xSql = xSql & " AND [M_部門].[部門名称] LIKE ?"
        Call rParameterList.AddVarchar("%" & vstrName & "%", 52)    '部門名称…Varchar(50)
    End If
    '部門基点日
    xSql = xSql & " AND [M_部門].[終了日付] >= ?"
    Call rParameterList.AddVarchar(vstrBumonBaseDate, 10)   '終了日付…Varchar(10)
    xSql = xSql & " ORDER BY"
    If vblnDistinct Then
        xSql = xSql & " [M_部門].[部門CD]"
        xSql = xSql & ",[M_部門].[部門名称]"
    Else
        If vlngFcMode = G_CON_FC_MODE_SER Or vlngFcMode = G_CON_FC_MODE_SVR Then
            '自企業が前（※cfGetSelectedTenpoSubQuery_Paramを参照するのは冗長なのでやらない）
            xSql = xSql & " CASE WHEN [M_部門].[企業CD] = ? THEN 0 ELSE [M_部門].[企業CD] END"
            Call rParameterList.AddNumeric(xlngLogonKigyoCd, 8, 0)      '企業CD…Numeric(8, 0)
        Else
            xSql = xSql & " [M_部門].[企業CD]"
        End If
        xSql = xSql & ",[M_部門].[店舗CD]"
        xSql = xSql & ",[M_部門].[部門CD]"
    End If
    
    cfGetListQuery_for_bumon = xSql
    
End Function
%>
