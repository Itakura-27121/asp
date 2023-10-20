<%
'************************************************************************
'*  ファイル名  : shiiresakiSQL.asp
'*  機能概要    : 仕入先および、仕入先＋配送店舗(未実装)データ取得用のSQL取得処理ファイル
'*  備考        : セレクト・検索レイヤでのSQL共通化専用のため、他の共通部品・各画面で使用してはならない。
'*              : 関数のパラメータは今後変わる場合がある。
'*  更新履歴    : Rev 17.8.22  No.17_039 【タイムアウト・内部エラー改善】仕入実績DL 新規作成 by 吉村
'*              : Rev 23.10.3  V2A9-509 未取引企業名の非表示対応について(s-1222)  by 鷺山
'************************************************************************


'************************************************************************
'*  関数名      : Function cfGetListQuery_for_shiiresaki
'*  機能概要    : 仕入先データ取得用のSQL取得処理（★内部機能★）
'*  引数        : ByVal vlngFcMode              : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR(IN)
'*              : ByVal vlngTenpoKubun          : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て(IN)
'*              : ByVal vstrBaseDate            : 基点日(IN)
'*              : ByVal vlngKigyoCode           : 選択企業CD(IN)
'*              : ByVal vstrTenpoIndex          : 選択店舗表示順(カンマ区切り)(IN)
'*              : ByVal vblnFilterOnlyKigyo     : 店舗に依らず企業のみで絞り込むか否か(IN)
'*              : ByVal vblnExcludeAutoKenpin   : 自動検品区分＝１を除外するか否か(IN)
'*              : ByVal vlngReferTorihikiSettei : 取引設定参照区分(0:参照無し、1:[M_取引設定].[企業営業所設定区分] = 1で絞り込み)(IN)
'*              : ByVal vstrCodeFrom            : 検索条件 - コード(From)(IN)
'*              : ByVal vstrCodeTo              : 検索条件 - コード(To)(IN)
'*              : ByVal vstrName                : 検索条件 - 名称(IN)
'*              : ByRef rParameterList          : ParameterListオブジェクト(IN/OUT)
'*  戻り値      : SQL
'*  備考        : この部品は事実上tsf170専用のため、_param版と異なり未取引表示フラグを追加しない
'*  更新履歴    : Rev 15.3.12  SQLの共通化 by 吉村
'*              : Rev 23.10.3  V2A9-509 未取引企業名の非表示対応について(s-1222)  by 鷺山
'************************************************************************
Function cfGetListQuery_for_shiiresaki( _
        ByVal vlngFcMode, ByVal vlngTenpoKubun, ByVal vstrBaseDate, _
        ByVal vlngKigyoCode, ByVal vstrTenpoIndex, _
        ByVal vblnFilterOnlyKigyo, ByVal vblnExcludeAutoKenpin, ByVal vlngReferTorihikiSettei, _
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
    xSql = xSql & " [M_企業仕入先].[仕入先CD]"
    xSql = xSql & ",[M_企業仕入先].[仕入先略称]"
    xSql = xSql & " FROM [M_企業仕入先] WITH(NOLOCK)"
    xSql = xSql & " WHERE EXISTS "
    xSql = xSql & "(SELECT * FROM ("
    xSql = xSql & "SELECT"
    xSql = xSql & " [M_企業仕入先].[仕入先CD]"
    xSql = xSql & ",MIN([M_企業仕入先].[企業CD]) AS 企業CD"
    xSql = xSql & " FROM [M_企業仕入先] WITH(NOLOCK)"
    Select Case xstrWkComType
    Case CON_ASPIT, CON_MAKERKBN, CON_SIIRE
        '対応しない
        Err.Raise 9999, , "Wrong wk_ComType"
    Case CON_HONBU, CON_TENPO, CON_SV
        '本部・店舗・SVR
        If vblnFilterOnlyKigyo Then
            '企業のみで絞り込み
            If vlngFcMode = G_CON_FC_MODE_NORMAL Then
                xSql = xSql & " WHERE [M_企業仕入先].[企業CD] = ?"
                Call rParameterList.AddNumeric(xlngLogonKigyoCd, 8, 0)  '企業CD…Numeric(8, 0)
                xSql = xSql & " AND EXISTS "
		        xSql = xSql & "(SELECT * FROM [M_店舗仕入先選択]"
		        xSql = xSql & " WHERE [M_店舗仕入先選択].[企業CD] = [M_企業仕入先].[企業CD]"
		        xSql = xSql & " AND [M_店舗仕入先選択].[仕入先CD] = [M_企業仕入先].[仕入先CD]"
                xSql = xSql & " AND [M_店舗仕入先選択].[取引終了日] >= ?"
                Call rParameterList.AddVarchar(vstrBaseDate,10)	'基点日
                xSql = xSql & ")"
            Else
                'FCジー・FCザー・SVRでは、表示対象企業の仕入先だけを抽出
                xSql = xSql & " WHERE EXISTS "
                xSql = xSql & "(SELECT * FROM ("
                xSql = xSql & cfGetSelectedTenpoSubQuery_Param(vlngFcMode, xlngLogonKigyoCd, xstrLogonUserId, vlngTenpoKubun, vstrBaseDate, vlngKigyoCode, vstrTenpoIndex, rParameterList)
                xSql = xSql & ") AS 抽出店舗"
                xSql = xSql & " WHERE 抽出店舗.企業CD = [M_企業仕入先].[企業CD]"
                xSql = xSql & ")"
            End If
        Else
            '企業と店舗のみで絞り込み
            xSql = xSql & " WHERE EXISTS "
            xSql = xSql & "(SELECT * FROM [M_店舗仕入先選択] WITH(NOLOCK)"
            xSql = xSql & " WHERE [M_店舗仕入先選択].[企業CD] = [M_企業仕入先].[企業CD]"
            xSql = xSql & " AND [M_店舗仕入先選択].[仕入先CD] = [M_企業仕入先].[仕入先CD]"
            If vlngFcMode = G_CON_FC_MODE_NORMAL And xstrWkComType = CON_TENPO Then
                '店舗ログオン時はログオン店舗の仕入先だけを抽出
                xSql = xSql & " AND [M_店舗仕入先選択].[企業CD] = ?"
                xSql = xSql & " AND [M_店舗仕入先選択].[店舗CD] = ?"
                Call rParameterList.AddNumeric(xlngLogonKigyoCd, 8, 0)  '企業CD…Numeric(8, 0)
                Call rParameterList.AddNumeric(xlngLogonTenpoCd, 4, 0)  '店舗CD…Numeric(4, 0)
            Else
                '店舗ログオン以外では、表示対象店舗の仕入先だけを抽出
                xSql = xSql & " AND EXISTS "
                xSql = xSql & "(SELECT * FROM ("
                xSql = xSql & cfGetSelectedTenpoSubQuery_Param(vlngFcMode, xlngLogonKigyoCd, xstrLogonUserId, vlngTenpoKubun, vstrBaseDate, vlngKigyoCode, vstrTenpoIndex, rParameterList)
                xSql = xSql & ") AS 抽出店舗"
                xSql = xSql & " WHERE 抽出店舗.企業CD = [M_店舗仕入先選択].[企業CD]"
                xSql = xSql & " AND 抽出店舗.店舗CD = [M_店舗仕入先選択].[店舗CD]"
                xSql = xSql & ")"
            End If
            If vblnExcludeAutoKenpin Then
                '自動検品区分＝１を除外（自動検品が有効な仕入先は仕入伝票を作らせないため）
                xSql = xSql & " AND [M_店舗仕入先選択].[自動検品区分] <> 1"
            End If
            xSql = xSql & " AND [M_店舗仕入先選択].[取引終了日] >= ?"
            Call rParameterList.AddVarchar(vstrBaseDate,10)	'基点日
            xSql = xSql & ")"
        End If
    End Select
    '検索条件 - コード
    xSql = xSql & " AND [M_企業仕入先].[仕入先CD] BETWEEN ? AND ?"
    Call rParameterList.AddNumeric(vstrCodeFrom, 8, 0)  '仕入先CD…Numeric(8, 0)
    Call rParameterList.AddNumeric(vstrCodeTo, 8, 0)    '仕入先CD…Numeric(8, 0)
    '検索条件 - 名称
    If vstrName <> "" Then
        xSql = xSql & " AND [M_企業仕入先].[仕入先略称] LIKE ?"
        Call rParameterList.AddVarchar("%" & vstrName & "%", 32)    '仕入先略称…Varchar(32)
    End If
    '取引設定参照区分
    If vlngReferTorihikiSettei = 1 Then
        xSql = xSql & " AND (EXISTS "
        xSql = xSql & "(SELECT * FROM [M_取引設定] WITH(NOLOCK)"
        xSql = xSql & " WHERE [M_取引設定].[企業CD] = [M_企業仕入先].[企業CD]"
        xSql = xSql & " AND [M_取引設定].[仕入先CD] = [M_企業仕入先].[仕入先CD]"
        xSql = xSql & " AND [M_取引設定].[企業営業所設定区分] = 1"
        xSql = xSql & ")"
        xSql = xSql & " OR NOT EXISTS "
        xSql = xSql & "(SELECT * FROM [M_取引設定] WITH(NOLOCK)"
        xSql = xSql & " WHERE [M_取引設定].[企業CD] = [M_企業仕入先].[企業CD]"
        xSql = xSql & " AND [M_取引設定].[仕入先CD] = [M_企業仕入先].[仕入先CD]"
        xSql = xSql & ")"
        xSql = xSql & ")"
    End If
    xSql = xSql & " GROUP BY"
    xSql = xSql & " [M_企業仕入先].[仕入先CD]"
    xSql = xSql & ") AS TMP"
    xSql = xSql & " WHERE TMP.[企業CD] = [M_企業仕入先].[企業CD]"
    xSql = xSql & " AND TMP.[仕入先CD] = [M_企業仕入先].[仕入先CD]"
    xSql = xSql & ")"
    xSql = xSql & " ORDER BY"
    xSql = xSql & " [M_企業仕入先].[仕入先CD]"
    
    cfGetListQuery_for_shiiresaki = xSql
    
End Function
%>
