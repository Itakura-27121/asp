<%
'************************************************************************
'*  ファイル名  : kamokuSQL.asp
'*  機能概要    : 科目データ取得用のSQL取得処理ファイル
'*  備考        : セレクト・検索レイヤでのSQL共通化専用のため、他の共通部品・各画面で使用してはならない。
'*              : 関数のパラメータは今後変わる場合がある。
'*  更新履歴    : Rev 17.8.22  No.17_039 【タイムアウト・内部エラー改善】仕入実績DL 新規作成 by 吉村
'************************************************************************


'************************************************************************
'*  関数名      : Function cfGetListQuery_for_kamoku
'*  機能概要    : 科目データ取得用のSQL取得処理（★内部機能★）
'*  引数        : ByVal vlngFcMode              : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR(IN)
'*              : ByVal vlngTenpoKubun          : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て(IN)
'*              : ByVal vstrBaseDate            : 基点日(IN)
'*              : ByVal vlngKigyoCode           : 選択企業CD(IN)
'*              : ByVal vstrSummaryKubun        : 集計区分（0:集計科目以外、1:集計科目 ※カンマ区切りで複数指定可・空文字は絞込無し）(IN)
'*              : ByVal vstrCostKubun           : 経費区分（0:仕入、1:経費科目、2:原価科目 ※カンマ区切りで複数指定可・空文字は絞込無し）(IN)
'*              : ByVal vstrGyomuKubun          : 表示業務区分（0:全てで使用、1:発注・仕入・在庫管理のみで使用 ※カンマ区切りで複数指定可・空文字は絞込無し）(IN)
'*              : ByVal vstrCodeFrom            : 検索条件 - コード(From)(IN)
'*              : ByVal vstrCodeTo              : 検索条件 - コード(To)(IN)
'*              : ByVal vstrName                : 検索条件 - 名称(IN)
'*              : ByRef rParameterList          : ParameterListオブジェクト(IN/OUT)
'*  戻り値      : SQL
'*  備考        : 
'*  更新履歴    : Rev 15.3.12  SQLの共通化 by 吉村
'************************************************************************
Function cfGetListQuery_for_kamoku( _
        ByVal vlngFcMode, ByVal vlngTenpoKubun, ByVal vstrBaseDate, _
        ByVal vlngKigyoCode, _
        ByVal vstrSummaryKubun, ByVal vstrCostKubun, ByVal vstrGyomuKubun, _
        ByVal vstrCodeFrom, ByVal vstrCodeTo, ByVal vstrName, _
        ByRef rParameterList)
    Dim xlngLogonKigyoCd    'ログオン企業CD
    Dim xlngLogonTenpoCd    'ログオン店舗CD
    Dim xstrLogonUserId     'ログオンユーザ
    Dim xstrWkComType       '利用者区分
    Dim xSql
    Dim xArray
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
    xSql = xSql & " [M_科目].[企業CD]"
    xSql = xSql & ",[M_科目].[科目CD]"
    xSql = xSql & ",[M_科目].[科目名称]"
    xSql = xSql & " FROM [M_科目] WITH(NOLOCK)"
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
            xSql = xSql & " WHERE [M_科目].[企業CD] = ?"
            Call rParameterList.AddNumeric(xlngLogonKigyoCd, 8, 0)  '企業CD…Numeric(8, 0)
        Else
            'FCジー・FCザー・SVRでは、表示対象企業の科目だけを抽出
            xSql = xSql & " WHERE EXISTS "
            xSql = xSql & "(SELECT * FROM ("
            xSql = xSql & cfGetSelectedTenpoSubQuery_Param(vlngFcMode, xlngLogonKigyoCd, xstrLogonUserId, vlngTenpoKubun, vstrBaseDate, vlngKigyoCode, "0", rParameterList)
            xSql = xSql & ") AS 抽出店舗"
            xSql = xSql & " WHERE 抽出店舗.企業CD = [M_科目].[企業CD]"
            xSql = xSql & ")"
        End If
    End Select
    '検索条件 - コード
    xSql = xSql & " AND [M_科目].[科目CD] BETWEEN ? AND ?"
    Call rParameterList.AddNumeric(vstrCodeFrom, 4, 0)  '科目CD…Numeric(4, 0)
    Call rParameterList.AddNumeric(vstrCodeTo, 4, 0)    '科目CD…Numeric(4, 0)
    '検索条件 - 名称
    If vstrName <> "" Then
        xSql = xSql & " AND [M_科目].[科目名称] LIKE ?"
        Call rParameterList.AddVarchar("%" & vstrName & "%", 22)    '科目名称…Varchar(20)
    End If
    '集計区分
    If vstrSummaryKubun <> "" Then
        xArray = Split(vstrSummaryKubun, ",")
        xSql = xSql & " AND [M_科目].[集計区分] IN ("
        For xIdx = 0 To UBound(xArray)
            If xIdx = 0 Then
                xSql = xSql & "?"
            Else
                xSql = xSql & ", ?"
            End If
            Call rParameterList.AddNumeric(Trim(xArray(xIdx)), 1, 0)    '集計区分…Numeric(1, 0)
        Next
        xSql = xSql & ")"
    End If
    '経費区分
    If vstrCostKubun <> "" Then
        xArray = Split(vstrCostKubun, ",")
        xSql = xSql & " AND [M_科目].[経費区分] IN ("
        For xIdx = 0 To UBound(xArray)
            If xIdx = 0 Then
                xSql = xSql & "?"
            Else
                xSql = xSql & ", ?"
            End If
            Call rParameterList.AddNumeric(Trim(xArray(xIdx)), 1, 0)    '経費区分…Numeric(1, 0)
        Next
        xSql = xSql & ")"
    End If
    '表示業務区分
    If vstrGyomuKubun <> "" Then
        xArray = Split(vstrGyomuKubun, ",")
        xSql = xSql & " AND [M_科目].[表示業務区分] IN ("
        For xIdx = 0 To UBound(xArray)
            If xIdx = 0 Then
                xSql = xSql & "?"
            Else
                xSql = xSql & ", ?"
            End If
            Call rParameterList.AddNumeric(Trim(xArray(xIdx)), 1, 0)    '表示業務区分…Numeric(1, 0)
        Next
        xSql = xSql & ")"
    End If
    xSql = xSql & " ORDER BY"
    If vlngFcMode = G_CON_FC_MODE_SER Or vlngFcMode = G_CON_FC_MODE_SVR Then
        '自企業が前（※cfGetSelectedTenpoSubQuery_Paramを参照するのは冗長なのでやらない）
        xSql = xSql & " CASE WHEN [M_科目].[企業CD] = ? THEN 0 ELSE [M_科目].[企業CD] END"
        Call rParameterList.AddNumeric(xlngLogonKigyoCd, 8, 0)      '企業CD…Numeric(8, 0)
    Else
        xSql = xSql & " [M_科目].[企業CD]"
    End If
    xSql = xSql & ",[M_科目].[科目CD]"
    
    cfGetListQuery_for_kamoku = xSql
    
End Function
%>
