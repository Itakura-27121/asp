<!-- HacchuBunruiGyotaiSelect.asp -->

<%
'************************************************************************
'*  モジュール名    : HacchuBunruiGyotaiSelect.asp
'*  機能概要        : 業態発注分類セレクト共通処理
'*  備考            : 
'*  更新履歴        : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'*                  : Rev 15.2.10  SQLの共通化 by 吉村
'************************************************************************


Function cfIsExistHacchuBunruiGyotaiList_Param(ByVal vintMode, ByVal vlngLogonKigyoCd, ByVal vstrLogonUserId, ByVal vintTenpoKubun, ByVal vstrKitenDay, ByVal vblnLogFlg)
'************************************************************************
'*  関数名      : Function cfIsExistHacchuBunruiGyotaiList_Param
'*  機能概要    : 業態発注分類リストデータの存在チェック
'*  引数        : ByVal vintMode               : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR(IN)
'*              : ByVal vlngLogonKigyoCd       : ログオン企業CD(IN)
'*              : ByVal vstrLogonUserId        : ログオンユーザID(IN)
'*              : ByVal vintTenpoKubun         : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て(IN)
'*              : ByVal vstrKitenDay           : 基点日(IN)
'*              : ByVal vblnLogonGyotai        : ログオン店舗の業態で絞り込む場合True(IN)
'*              : ByVal vblnLogFlg             : デバッグログ出力フラグ(True時のみデバッグログ出力)(IN)
'*  戻り値      : True:存在する False:存在しない
'*  備考        : 
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'*              : Rev 15.2.10  SQLの共通化 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    
    cfIsExistHacchuBunruiGyotaiList_Param = False
    
    Set xParameterList = New ParameterList
    xSql = cfGetHacchuBunruiGyotaiListQuery_Param(vintMode, vlngLogonKigyoCd, vstrLogonUserId, vintTenpoKubun, vstrKitenDay, 0, "0", _
                                                  G_CON_HACCHU_BUNRUI_GYOTAI_SELECT_VALUE_TYPE_CODE, "0", "9999", "", xParameterList)
    'SQL実行
    If cfIsExistData_Param(xSql, xParameterList, "cfIsExistHacchuBunruiGyotaiList_Param(HacchuBunruiGyotaiSelect.asp)", "selectbox_param", vblnLogFlg) = SQL_SUCCESS Then
        cfIsExistHacchuBunruiGyotaiList_Param = True
    End If
    Set xParameterList = Nothing
    
End Function

Function cfGetHacchuBunruiGyotaiListQuery_Param(ByVal vintMode, ByVal vlngLogonKigyoCd, ByVal vstrLogonUserId, ByVal vintTenpoKubun, ByVal vstrKitenDay, ByVal vlngSelKigyoCd, ByVal vstrSelGyotai, _
                                                ByVal vintValueType, ByVal vstrCodeFrom, ByVal vstrCodeTo, ByVal vstrName, ByRef rParameterList)
'************************************************************************
'*  関数名      : Function cfGetHacchuBunruiGyotaiListQuery_Param
'*  機能概要    : 業態発注分類セレクト・検索レイヤでのSQL取得処理（★内部機能★）
'*  引数        : ByVal vintMode                : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR(IN)
'*              : ByVal vlngLogonKigyoCd        : ログオン企業CD(IN)
'*              : ByVal vstrLogonUserId         : ログオンユーザID(IN)
'*              : ByVal vintTenpoKubun          : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て(IN)
'*              : ByVal vstrKitenDay            : 基点日(IN)
'*              : ByVal vlngSelKigyoCd          : 選択企業CD(IN)
'*              : ByVal vstrSelGyotai           : 選択業態CD(IN)
'*              : ByVal vintValueType           : 値の持ち方(IN)
'*              : ByVal vstrCodeFrom            : 検索条件 - コード(From)(IN)
'*              : ByVal vstrCodeTo              : 検索条件 - コード(To)(IN)
'*              : ByVal vstrName                : 検索条件 - 名称(IN)
'*              : ByRef rParameterList          : ParameterListオブジェクト(IN/OUT)
'*  戻り値      : SQL
'*  備考        : 部門セレクト・検索レイヤでのSQL共通化
'*              : ★重要★
'*              : この関数は業態発注分類セレクト・検索レイヤ共通部品内専用であり、
'*              : 他の共通部品・各画面で使用してはならない。
'*  更新履歴    : Rev 15.2.10  SQLの共通化 by 吉村
'************************************************************************
    Dim xSql
    
    xSql = "SELECT DISTINCT"
    xSql = xSql & " [発注分類CD]"
    Select Case vintValueType
    Case G_CON_HACCHU_BUNRUI_GYOTAI_SELECT_VALUE_TYPE_CODE
        xSql = xSql & ",[発注分類名称] AS 名称"
    Case G_CON_HACCHU_BUNRUI_GYOTAI_SELECT_VALUE_TYPE_CODE_TEXT_TYPE_2
        xSql = xSql & ",'(業態)[' + CONVERT(varchar, [発注分類CD]) + ']' + [発注分類名称] AS 名称"
    End Select
    xSql = xSql & ",[発注分類CD] AS SELECT_VALUE"
    xSql = xSql & " FROM [M_業態発注分類] WITH(NOLOCK)"
    xSql = xSql & " WHERE EXISTS "
    xSql = xSql & "(SELECT * FROM ("
    xSql = xSql & cfGetSelectedTenpoSubQuery_Param(vintMode, vlngLogonKigyoCd, vstrLogonUserId, vintTenpoKubun, vstrKitenDay, vlngSelKigyoCd, "0", rParameterList)
    xSql = xSql & ") AS WK_店舗"
    xSql = xSql & " WHERE WK_店舗.企業CD = [M_業態発注分類].[企業CD]"
    xSql = xSql & ")"
    If (CInt(vintMode) = 0 And (Trim(Session("wk_ComType")) = CON_TENPO)) Then
        '店舗ユーザ
        xSql = xSql & " AND EXISTS"
        xSql = xSql & "(SELECT * FROM [M_店舗]"
        xSql = xSql & " WHERE [M_店舗].[企業CD] = ?"
        xSql = xSql & " AND [M_店舗].[店舗CD] = ?"
        xSql = xSql & " AND [M_店舗].[業態CD] = [M_業態発注分類].[業態CD]"
        xSql = xSql & ")"
        Call rParameterList.AddNumeric(Trim(Session("wk_ComCd")), 8, 0) '企業CD…Numeric(8, 0)
        Call rParameterList.AddNumeric(Trim(Session("wk_BrcCd")), 4, 0) '店舗CD…Numeric(4, 0)
    End If
    If vstrSelGyotai <> "0" Then
        xSql = xSql & " AND [業態CD] = ?"
        Call rParameterList.AddNumeric(CInt(vstrSelGyotai), 4, 0)   '業態CD…Numeric(4, 0)
    End If
    xSql = xSql & " AND [発注分類CD] BETWEEN ? AND ?"
    Call rParameterList.AddNumeric(vstrCodeFrom, 4, 0)  '発注分類CD…Numeric(4, 0)
    Call rParameterList.AddNumeric(vstrCodeTo, 4, 0)    '発注分類CD…Numeric(4, 0)
    If vstrName <> "" Then
        xSql = xSql & " AND [発注分類名称] LIKE ?"
        Call rParameterList.AddVarchar("%" & vstrName & "%", 20)    '発注分類名称…Varchar(20)
    End If
    xSql = xSql & " ORDER BY"
    xSql = xSql & " [発注分類CD]"
    xSql = xSql & ",名称"
    
    cfGetHacchuBunruiGyotaiListQuery_Param = xSql
    
End Function
%>
