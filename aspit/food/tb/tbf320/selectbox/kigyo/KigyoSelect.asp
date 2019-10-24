<!-- KigyoSelect.asp -->

<%
'************************************************************************
'*  モジュール名    : KigyoSelect.asp
'*  機能概要        : 企業セレクト共通処理
'*  備考            : 
'*  更新履歴        : Rev 15.11.16 新規作成 by 末永
'************************************************************************

Function afGetKigyoListQuery_Param(ByVal vintMode, ByVal vlngLogonKigyoCd, ByVal vstrLogonUserId, ByVal vintTenpoKubun, ByVal vstrKitenDay, _
                                   ByVal vintValueType, ByRef rParameterList)
'************************************************************************
'*  関数名      : Function afGetKigyoListQuery_Param
'*  機能概要    : FCオーナー企業セレクト・検索レイヤでのSQL取得処理（★内部機能★）
'*  引数        : ByVal vintMode                : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR(IN)
'*              : ByVal vlngLogonKigyoCd        : ログオン企業CD(IN)
'*              : ByVal vstrLogonUserId         : ログオンユーザID(IN)
'*              : ByVal vintTenpoKubun          : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て(IN)
'*              : ByVal vstrKitenDay            : 基点日(IN)
'*              : ByVal vintValueType           : 値の持ち方(IN)
'*              : ByRef rParameterList          : ParameterListオブジェクト(IN/OUT)
'*  戻り値      : SQL
'*  備考        : 企業セレクト・検索レイヤでのSQL共通化
'*              : ★重要★
'*              : この関数は企業セレクト・検索レイヤ共通部品内専用であり、
'*              : 他の共通部品・各画面で使用してはならない。
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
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
    xSql = xSql & ",MIN(MT_店舗選択表示.表示順) AS 表示順"
    xSql = xSql & " FROM [M_企業]"
    xSql = xSql & " LEFT JOIN [M_店舗]"
    xSql = xSql & " ON [M_企業].[企業CD] = [M_店舗].[FCｵｰﾅｰ企業CD]"
    xSql = xSql & " LEFT JOIN MT_店舗選択表示"
    xSql = xSql & " ON [M_店舗].[企業CD] = [MT_店舗選択表示].[ﾛｸﾞｵﾝ企業CD]"
    xSql = xSql & " AND [M_店舗].[店舗CD] = [MT_店舗選択表示].[表示店舗CD]"
    xSql = xSql & " WHERE [M_店舗].[企業CD] = ?"
    xSql = xSql & " AND [MT_店舗選択表示].[表示切替日] >= ?"
    Call rParameterList.AddNumeric(vlngLogonKigyoCd, 8, 0)     '企業CD, numeric(8, 0)
    Call rParameterList.AddVarchar(vstrKitenDay, 10)     '表示切替日, varchar(10)
    xSql = xSql & " AND [M_店舗].[FCｵｰﾅｰ企業CD] <> 0"
    xSql = xSql & " GROUP BY"
    xSql = xSql & " [M_企業].[企業CD]"
    xSql = xSql & ",[M_企業].[企業略称]"
    xSql = xSql & " ORDER BY"
    xSql = xSql & " 表示順"
    
    afGetKigyoListQuery_Param = xSql
    
End Function
%>
