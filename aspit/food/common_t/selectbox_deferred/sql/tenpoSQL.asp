<%
'************************************************************************
'*  ファイル名  : tenpoSQL.asp
'*  機能概要    : 店舗データ取得用のSQL取得処理ファイル
'*  備考        : ★重要★
'*              : セレクト・検索レイヤでのSQL共通化専用のため、他の共通部品・各画面で使用してはならない。
'*              : 関数のパラメータは今後変わる場合がある。
'*  更新履歴    : Rev 17.8.22  No.17_039 【タイムアウト・内部エラー改善】仕入実績DL 新規作成 by 吉村
'************************************************************************


'************************************************************************
'*  関数名      : Function cfGetListQuery_for_tenpo
'*  機能概要    : 店舗データ取得用のSQL取得処理（★内部機能★）
'*  引数        : ByVal vlngFcMode              : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR(IN)
'*              : ByVal vlngTenpoKubun          : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て(IN)
'*              : ByVal vstrBaseDate            : 基点日(IN)
'*              : ByVal vlngKigyoCode           : 選択企業CD(IN)
'*              : ByVal vstrChikuPkey           : 選択地区主キー(カンマ区切り)(IN)
'*              : ByVal vstrChikuCode           : 選択地区CD(カンマ区切り)(IN)
'*              : ByVal vstrGyotaiPkey          : 選択業態主キー(カンマ区切り)(IN)
'*              : ByVal vstrGyotaiCode          : 選択業態CD(カンマ区切り)(IN)
'*              : ByVal vstrBunsekiGroup        : 分析グループ(選択無し時"0")(IN)
'*              : ByVal vblnHacchuBunruiDefined : 発注分類定義済か否か(IN)
'*              : ByVal vlngFilterTankaKubun    : 絞込用店舗単価適用区分(0:店舗単価適用しない店舗のみ 1:店舗単価適用する店舗のみ 9:全て)(IN)
'*              : ByVal vlngKigyoDataFilterKubun: 企業データ絞込区分（0:絞込なし、1:[M_在庫ｺﾝﾄﾛｰﾙ]の存在する企業のみに絞り込み、2:[M_在庫コントロール].[データ移行済フラグ]=1の企業のみに絞り込み）(IN)
'*              : ByVal vstrCodeFrom            : 検索条件 - コード(From)(IN)
'*              : ByVal vstrCodeTo              : 検索条件 - コード(To)(IN)
'*              : ByVal vstrName                : 検索条件 - 名称(IN)
'*              : ByRef rParameterList          : ParameterListオブジェクト(IN/OUT)
'*  戻り値      : SQL
'*  備考        : ★メモ★ 分析グループはオプションとしては現在使用されていない
'*  更新履歴    : Rev 15.3.12  SQLの共通化 by 吉村
'************************************************************************
Function cfGetListQuery_for_tenpo( _
        ByVal vlngFcMode, ByVal vlngTenpoKubun, ByVal vstrBaseDate, _
        ByVal vlngKigyoCode, ByVal vstrChikuPkey, ByVal vstrChikuCode, ByVal vstrGyotaiPkey, ByVal vstrGyotaiCode, ByVal vstrBunsekiGroup, _
        ByVal vblnHacchuBunruiDefined, ByVal vlngFilterTankaKubun, ByVal vlngKigyoDataFilterKubun, _
        ByVal vstrCodeFrom, ByVal vstrCodeTo, ByVal vstrName, _
        ByRef rParameterList)
    Dim xlngLogonKigyoCd    'ログオン企業CD
    Dim xlngLogonTenpoCd    'ログオン店舗CD
    Dim xstrLogonUserId     'ログオンユーザ
    Dim xstrWkComType       '利用者区分
    Dim xSql
    Dim xArray
    Dim xTemp
    Dim xIdx
    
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
    xSql = xSql & " [M_店舗].[企業CD]"
    xSql = xSql & ",[M_店舗].[店舗CD]"
    xSql = xSql & ",抽出店舗.店舗名称"
    xSql = xSql & ",抽出店舗.表示順"
    xSql = xSql & " FROM [M_店舗] WITH(NOLOCK)"
    Select Case xstrWkComType
    Case CON_ASPIT, CON_TENPO, CON_MAKERKBN
        '対応しない
        Err.Raise 9999, , "Wrong wk_ComType"
    Case CON_SIIRE
        '未実装
        Err.Raise 9999, , "Unimplemented"
        'メモ
        'xSql = xSql & " INNER JOIN "
        'xSql = xSql & "("
        'xSql = xSql & cfGetSelectedTenpoSubQuery_ShiiresakiE(vlngMstReferType, vblnFlagMaintenanceOnly, xlngLogonKigyoCd, xlngLogonTenpoCd, vlngTenpoKubun, vstrBaseDate, vstrKigyoCode, "0", rParameterList)
        'xSql = xSql & ") AS 抽出店舗"
        'xSql = xSql & " ON 抽出店舗.企業CD = [M_店舗].[企業CD]"
        'xSql = xSql & " AND 抽出店舗.店舗CD = [M_店舗].[店舗CD]"
    Case CON_HONBU, CON_SV
        '本部・SVR
        xSql = xSql & " INNER JOIN "
        xSql = xSql & "("
        xSql = xSql & cfGetSelectedTenpoSubQuery_Param(vlngFcMode, xlngLogonKigyoCd, xstrLogonUserId, vlngTenpoKubun, vstrBaseDate, vlngKigyoCode, "0", rParameterList)
        xSql = xSql & ") AS 抽出店舗"
        xSql = xSql & " ON 抽出店舗.[企業CD] = [M_店舗].[企業CD]"
        xSql = xSql & " AND 抽出店舗.[店舗CD] = [M_店舗].[店舗CD]"
    End Select
    '検索条件 - コード
    xSql = xSql & " WHERE [M_店舗].[店舗CD] BETWEEN ? AND ?"
    Call rParameterList.AddNumeric(vstrCodeFrom, 4, 0)  '店舗CD…Numeric(4, 0)
    Call rParameterList.AddNumeric(vstrCodeTo, 4, 0)    '店舗CD…Numeric(4, 0)
    '検索条件 - 名称
    If vstrName <> "" Then
        xSql = xSql & " AND [M_店舗].[店舗名称] LIKE ?"
        Call rParameterList.AddVarchar("%" & vstrName & "%", 52)    '店舗名称…Varchar(50)
    End If
    '選択地区主キー
    If vstrChikuPkey <> "" And InStr("," & vstrChikuPkey & ",", ",0,") = 0 Then
        xArray = Split(vstrChikuPkey, ",")
        xSql = xSql & " AND ("
        For xIdx = 0 To UBound(xArray)
            If xIdx = 0 Then
                xSql = xSql & "([M_店舗].[企業CD] = ? AND [M_店舗].[地区CD] = ?)"
            Else
                xSql = xSql & " OR ([M_店舗].[企業CD] = ? AND [M_店舗].[地区CD] = ?)"
            End If
            xTemp = Trim(xArray(xIdx))
            Call rParameterList.AddNumeric(Left(xTemp, 8), 8, 0)    '企業CD…Numeric(4, 0)
            Call rParameterList.AddNumeric(Right(xTemp, 4), 4, 0)   '地区CD…Numeric(4, 0)
        Next
        xSql = xSql & ")"
    End If
    '選択地区CD
    If vstrChikuCode <> "" And InStr("," & vstrChikuCode & ",", ",0,") = 0 Then
        xArray = Split(vstrChikuCode, ",")
        xSql = xSql & " AND [M_店舗].[地区CD] IN ("
        For xIdx = 0 To UBound(xArray)
            If xIdx = 0 Then
                xSql = xSql & "?"
            Else
                xSql = xSql & ", ?"
            End If
            Call rParameterList.AddNumeric(Trim(xArray(xIdx)), 4, 0)    '地区CD…Numeric(4, 0)
        Next
        xSql = xSql & ")"
    End If
    '選択業態主キー
    If vstrGyotaiPkey <> "" And InStr("," & vstrGyotaiPkey & ",", ",0,") = 0 Then
        xArray = Split(vstrGyotaiPkey, ",")
        xSql = xSql & " AND ("
        For xIdx = 0 To UBound(xArray)
            If xIdx = 0 Then
                xSql = xSql & "([M_店舗].[企業CD] = ? AND [M_店舗].[業態CD] = ?)"
            Else
                xSql = xSql & " OR ([M_店舗].[企業CD] = ? AND [M_店舗].[業態CD] = ?)"
            End If
            xTemp = Trim(xArray(xIdx))
            Call rParameterList.AddNumeric(Left(xTemp, 8), 8, 0)    '企業CD…Numeric(4, 0)
            Call rParameterList.AddNumeric(Right(xTemp, 4), 4, 0)   '業態CD…Numeric(4, 0)
        Next
        xSql = xSql & ")"
    End If
    '選択業態CD
    If vstrGyotaiCode <> "" And InStr("," & vstrGyotaiCode & ",", ",0,") = 0 Then
        xArray = Split(vstrGyotaiCode, ",")
        xSql = xSql & " AND [M_店舗].[業態CD] IN ("
        For xIdx = 0 To UBound(xArray)
            If xIdx = 0 Then
                xSql = xSql & "?"
            Else
                xSql = xSql & ", ?"
            End If
            Call rParameterList.AddNumeric(Trim(xArray(xIdx)), 4, 0)    '業態CD…Numeric(4, 0)
        Next
        xSql = xSql & ")"
    End If
    '分析グループ
    If vstrBunsekiGroup <> "" And vstrBunsekiGroup <> "0" Then
        xSql = xSql & " AND EXISTS "
        xSql = xSql & "(SELECT * FROM [MT_分析ｸﾞﾙｰﾌﾟ設定] WITH(NOLOCK)"
        xSql = xSql & " WHERE [MT_分析ｸﾞﾙｰﾌﾟ設定].[企業CD] = [M_店舗].[企業CD]"
        xSql = xSql & " AND [MT_分析ｸﾞﾙｰﾌﾟ設定].[店舗CD] = [M_店舗].[店舗CD]"
        xSql = xSql & " AND EXISTS "
        xSql = xSql & "(SELECT * FROM [MT_分析ｸﾞﾙｰﾌﾟ] WITH(NOLOCK)"
        xSql = xSql & " WHERE [MT_分析ｸﾞﾙｰﾌﾟ].[企業CD] = [MT_分析ｸﾞﾙｰﾌﾟ設定].[企業CD]"
        xSql = xSql & " AND [MT_分析ｸﾞﾙｰﾌﾟ].[分析ｸﾞﾙｰﾌﾟCD] = [MT_分析ｸﾞﾙｰﾌﾟ設定].[分析ｸﾞﾙｰﾌﾟCD]"
        xSql = xSql & ")"
        xSql = xSql & " AND [MT_分析ｸﾞﾙｰﾌﾟ設定].[企業CD] = ?"
        xSql = xSql & " AND [MT_分析ｸﾞﾙｰﾌﾟ設定].[分析ｸﾞﾙｰﾌﾟCD] = ?"
        xSql = xSql & ")"
        Call rParameterList.AddNumeric(Left(vstrBunsekiGroup, 8), 8, 0)     '企業CD…Numeric(8, 0)
        Call rParameterList.AddNumeric(Right(vstrBunsekiGroup, 4), 4, 0)    '分析ｸﾞﾙｰﾌﾟCD…Numeric(4, 0)
    End If
    '発注分類定義済か否か
    If vblnHacchuBunruiDefined Then
        xSql = xSql & " AND EXISTS "
        xSql = xSql & "(SELECT * FROM [M_発注分類] WITH(NOLOCK)"
        xSql = xSql & " WHERE [M_発注分類].[企業CD] = [M_店舗].[企業CD]"
        xSql = xSql & " AND [M_発注分類].[店舗CD] = [M_店舗].[店舗CD]"
        xSql = xSql & ")"
    End If
    '絞込用店舗単価適用区分
    Select Case vlngFilterTankaKubun
    Case G_CON_TENPO_SELECT_FILTER_TANKA_KUBUN_ONLY_NONE  '店舗単価適用しない店舗のみ
        xSql = xSql & " AND [M_店舗].[FC区分] = 0"
    Case G_CON_TENPO_SELECT_FILTER_TANKA_KUBUN_ONLY_APPLY  '店舗単価適用する店舗のみ
        xSql = xSql & " AND [M_店舗].[FC区分] = 1"
    End Select
    '企業データ絞込区分
    If vlngKigyoDataFilterKubun = G_CON_KIGYO_DATA_FILTER_REQUIRE_ZAIKO_CONTROL Or vlngKigyoDataFilterKubun = G_CON_KIGYO_DATA_FILTER_REQUIRE_ZAIKO_MIGRATION Then
        xSql = xSql & " AND EXISTS "
        xSql = xSql & "(SELECT * FROM [M_在庫ｺﾝﾄﾛｰﾙ] WITH(NOLOCK)"
        xSql = xSql & " WHERE [M_在庫ｺﾝﾄﾛｰﾙ].[企業CD] = [M_店舗].[企業CD]"
        If vlngKigyoDataFilterKubun = G_CON_KIGYO_DATA_FILTER_REQUIRE_ZAIKO_MIGRATION Then
            xSql = xSql & " AND [M_在庫ｺﾝﾄﾛｰﾙ].[ﾃﾞｰﾀ移行済ﾌﾗｸﾞ] = 1"
        End If
        xSql = xSql & ")"
    End If
    xSql = xSql & " ORDER BY"
    xSql = xSql & " 抽出店舗.表示順"
    
    cfGetListQuery_for_tenpo = xSql
    
End Function
%>
