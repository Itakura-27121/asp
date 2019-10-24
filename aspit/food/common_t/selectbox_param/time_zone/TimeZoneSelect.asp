<!-- TimeZoneSelect.asp -->

<%
'************************************************************************
'*  モジュール名    : TimeZoneSelect.asp
'*  機能概要        : 時間帯セレクト共通処理
'*  備考            : 
'*  更新履歴        : Rev 17.3.1   時間帯セレクト追加対応 by 吉村
'************************************************************************


Function cfIsExistTimeZoneList_Param(ByVal vintMode, ByVal vlngLogonKigyoCd, ByVal vstrLogonUserId, ByVal vintTenpoKubun, ByVal vstrKitenDay, ByVal vblnLogFlg)
'************************************************************************
'*  関数名      : Function cfIsExistTimeZoneList_Param
'*  機能概要    : 時間帯リストデータの存在チェック
'*  引数        : ByVal vintMode               : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR(IN)
'*              : ByVal vlngLogonKigyoCd       : ログオン企業CD(IN)
'*              : ByVal vstrLogonUserId        : ログオンユーザID(IN)
'*              : ByVal vintTenpoKubun         : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て(IN)
'*              : ByVal vstrKitenDay           : 基点日(IN)
'*              : ByVal vblnLogFlg             : デバッグログ出力フラグ(True時のみデバッグログ出力)(IN)
'*  戻り値      : True:存在する False:存在しない
'*  備考        : 
'*  更新履歴    : Rev 17.3.1   時間帯セレクト追加対応 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    
    cfIsExistTimeZoneList_Param = False
    
    Set xParameterList = New ParameterList
    xSql = cfGetTimeZoneListQuery_Param(vintMode, vlngLogonKigyoCd, vstrLogonUserId, vintTenpoKubun, vstrKitenDay, _
                                            0, 0, G_CON_TIME_ZONE_SELECT_VALUE_TYPE_CODE, "0", "9999", "", xParameterList)
    'SQL実行
    If cfIsExistData_Param(xSql, xParameterList, "cfIsExistTimeZoneList_Param(TimeZoneSelect.asp)", "selectbox_param", vblnLogFlg) = SQL_SUCCESS Then
        cfIsExistTimeZoneList_Param = True
    End If
    Set xParameterList = Nothing
    
End Function


Function cfGetTimeZoneListQuery_Param(ByVal vlngMode, ByVal vlngLogonKigyoCd, ByVal vstrLogonUserId, ByVal vlngTenpoKubun, ByVal vstrKitenDay, _
                                      ByVal vlngSelKigyoCd, ByVal vlngSelGyotaiCd, ByVal vlngValueType, ByVal vstrCodeFrom, ByVal vstrCodeTo, ByVal vstrName, ByRef rParameterList)
'************************************************************************
'*  関数名      : Function cfGetTenpoListQuery_Param
'*  機能概要    : 時間帯セレクト・検索レイヤでのSQL取得処理（★内部機能★）
'*  引数        : ByVal vintMode                : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR(IN)
'*              : ByVal vlngLogonKigyoCd        : ログオン企業CD(IN)
'*              : ByVal vstrLogonUserId         : ログオンユーザID(IN)
'*              : ByVal vintTenpoKubun          : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て(IN)
'*              : ByVal vstrKitenDay            : 基点日(IN)
'*              : ByVal vlngSelKigyoCd          : 選択企業CD(IN)
'*              : ByVal vlngSelGyotaiCd         : 選択業態CD(IN)
'*              : ByVal vintValueType           : 値の持ち方(IN)
'*              : ByVal vstrCodeFrom            : 検索条件 - 出力順(From)(IN) ※現在無効
'*              : ByVal vstrCodeTo              : 検索条件 - 出力順(To)(IN)   ※現在無効
'*              : ByVal vstrName                : 検索条件 - 名称(IN)         ※現在無効
'*              : ByRef rParameterList          : ParameterListオブジェクト(IN/OUT)
'*  戻り値      : SQL
'*  備考        : 時間帯セレクト・検索レイヤでのSQL共通化
'*              : ★重要★
'*              : この関数は時間帯セレクト・検索レイヤ共通部品内専用であり、
'*              : 他の共通部品・各画面で使用してはならない。
'*              : ★共通部品の内部のオプションが増えた場合、この関数の引数を増やすこと★
'*  更新履歴    : Rev 17.3.1   時間帯セレクト追加対応 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xlngLogonTenpoCd
    Dim xlngGyotaiCd
    
    If Trim(Session("wk_ComType")) = CON_TENPO Then
        '店舗ログインの場合、[M_時間帯業態]の定義があればそちらだけを使用し、無ければ[M_時間帯]だけを使用する。
        xlngLogonTenpoCd = cfTryCLng(Trim(Session("wk_BrcCd")), 0)
        
        Set xParameterList = New ParameterList
        'SQL文
        xSql = ""
        xSql = xSql & "SELECT TOP 1"
        xSql = xSql & " [M_時間帯業態].[業態CD]"
        xSql = xSql & " FROM [M_時間帯業態] WITH(NOLOCK)"
        xSql = xSql & " WHERE EXISTS "
        xSql = xSql & "(SELECT * FROM [M_店舗] WITH(NOLOCK)"
        xSql = xSql & " WHERE [M_店舗].[企業CD] = [M_時間帯業態].[企業CD]"
        xSql = xSql & " AND [M_店舗].[業態CD] = [M_時間帯業態].[業態CD]"
        xSql = xSql & " AND [M_店舗].[企業CD] = ?"
        xSql = xSql & " AND [M_店舗].[店舗CD] = ?"
        xSql = xSql & ")"
        Call xParameterList.AddNumeric(vlngLogonKigyoCd, 8, 0)  '企業CD…Numeric(8, 0)
        Call xParameterList.AddNumeric(xlngLogonTenpoCd, 4, 0)  '店舗CD…Numeric(4, 0)
        
        Set xDBResult = cfSelectFirstData(xSql, xParameterList, "cfGetTimeZoneListQuery_Param(TimeZoneSelect.asp)")
        Select Case xDBResult.Code
        Case SQL_SUCCESS
            xlngGyotaiCd = CLng(xDBResult.FirstData)
        Case SQL_DATA_NONE
            'OK
            xlngGyotaiCd = 0
        Case Else
            'SQL_NG
            xlngGyotaiCd = 0
        End Select
        Set xParameterList = Nothing
    End If
    
    xSql = ""
    xSql = xSql & "SELECT"
    Select Case vlngValueType
    Case G_CON_TIME_ZONE_SELECT_VALUE_TYPE_CODE
        xSql = xSql & " DISTINCT"
        xSql = xSql & " 時間帯マスタ.[出力順] AS VALUE"
        xSql = xSql & ",時間帯マスタ.[時間帯名称] AS TEXT"
    Case G_CON_TIME_ZONE_SELECT_VALUE_TYPE_KIGYO_TIME_ZONE
        xSql = xSql & " RIGHT('00000000' + CONVERT(VARCHAR, 時間帯マスタ.[企業CD]), 8) + RIGHT('00' + CONVERT(VARCHAR, 時間帯マスタ.[出力順]), 2) AS VALUE"
        xSql = xSql & ",時間帯マスタ.[時間帯名称] AS TEXT"
    Case G_CON_TIME_ZONE_SELECT_VALUE_TYPE_UNION_KIGYO_GYOTAI_TIME_ZONE
        xSql = xSql & " RIGHT('00000000' + CONVERT(VARCHAR, 時間帯マスタ.[企業CD]), 8) + RIGHT('0000' + CONVERT(VARCHAR, 時間帯マスタ.[業態CD]), 4) + RIGHT('00' + CONVERT(VARCHAR, 時間帯マスタ.[出力順]), 2) AS VALUE"
        xSql = xSql & ",時間帯マスタ.[時間帯名称] + CASE WHEN 時間帯マスタ.[業態CD] > 0 THEN ' (' + [M_業態].[業態名称] + ')' ELSE '' END AS TEXT"
    End Select
    'FROM句
    xSql = xSql & " FROM ("
    If Trim(Session("wk_ComType")) = CON_TENPO Then
        If xlngGyotaiCd > 0 Then
            xSql = xSql & "SELECT [企業CD],[業態CD],[出力順],[時間帯名称] FROM [M_時間帯業態] WITH(NOLOCK)"
            xSql = xSql & " WHERE [企業CD] = ?"
            xSql = xSql & " AND [業態CD] = ?"
            Call rParameterList.AddNumeric(vlngLogonKigyoCd, 8, 0)  '企業CD…Numeric(8, 0)
            Call rParameterList.AddNumeric(xlngGyotaiCd, 4, 0)      '業態CD…Numeric(4, 0)
        Else
            xSql = xSql & "SELECT [企業CD],0 AS 業態CD,[出力順],[時間帯名称] FROM [M_時間帯] WITH(NOLOCK)"
            xSql = xSql & " WHERE [企業CD] = ?"
            Call rParameterList.AddNumeric(vlngLogonKigyoCd, 8, 0)  '企業CD…Numeric(8, 0)
        End If
    Else
        If vlngValueType = G_CON_TIME_ZONE_SELECT_VALUE_TYPE_UNION_KIGYO_GYOTAI_TIME_ZONE Then
            '[M_時間帯業態]と[M_時間帯]を" UNION ALL "
            xSql = xSql & "SELECT [企業CD],[業態CD],[出力順],[時間帯名称] FROM [M_時間帯業態] WITH(NOLOCK)"
            xSql = xSql & " WHERE EXISTS "
            xSql = xSql & "(SELECT * FROM ("
            xSql = xSql & cfGetSelectedTenpoSubQuery_Param(vlngMode, vlngLogonKigyoCd, vstrLogonUserId, vlngTenpoKubun, vstrKitenDay, vlngSelKigyoCd, "0", rParameterList)
            xSql = xSql & ") AS WK_店舗"
            xSql = xSql & " WHERE WK_店舗.[企業CD] = [M_時間帯業態].[企業CD]"
            If vlngSelGyotaiCd > 0 Then
                xSql = xSql & " AND [業態CD] = ?"
                Call rParameterList.AddNumeric(vlngSelGyotaiCd, 4, 0)   '業態CD…Numeric(4, 0)
            End If
            xSql = xSql & ")"
            xSql = xSql & " UNION ALL "
            xSql = xSql & "SELECT [企業CD],0 AS 業態CD,[出力順],[時間帯名称] FROM [M_時間帯] WITH(NOLOCK)"
            xSql = xSql & " WHERE EXISTS "
            xSql = xSql & "(SELECT * FROM ("
            xSql = xSql & cfGetSelectedTenpoSubQuery_Param(vlngMode, vlngLogonKigyoCd, vstrLogonUserId, vlngTenpoKubun, vstrKitenDay, vlngSelKigyoCd, "0", rParameterList)
            xSql = xSql & ") AS WK_店舗"
            xSql = xSql & " WHERE WK_店舗.[企業CD] = [M_時間帯].[企業CD]"
            xSql = xSql & ")"
        Else
            '[M_時間帯業態]と[M_時間帯]の有効な方だけ取得
            If vlngSelGyotaiCd > 0 Then
                xSql = xSql & "SELECT [企業CD],[業態CD],[出力順],[時間帯名称] FROM [M_時間帯業態] WITH(NOLOCK)"
                xSql = xSql & " WHERE EXISTS "
                xSql = xSql & "(SELECT * FROM ("
                xSql = xSql & cfGetSelectedTenpoSubQuery_Param(vlngMode, vlngLogonKigyoCd, vstrLogonUserId, vlngTenpoKubun, vstrKitenDay, vlngSelKigyoCd, "0", rParameterList)
                xSql = xSql & ") AS WK_店舗"
                xSql = xSql & " WHERE WK_店舗.[企業CD] = [M_時間帯業態].[企業CD]"
                xSql = xSql & ")"
                xSql = xSql & " AND [業態CD] = ?"
                Call rParameterList.AddNumeric(vlngSelGyotaiCd, 4, 0)   '業態CD…Numeric(4, 0)
                xSql = xSql & " UNION ALL "
            End If
            xSql = xSql & "SELECT [企業CD],0 AS 業態CD,[出力順],[時間帯名称] FROM [M_時間帯] WITH(NOLOCK)"
            xSql = xSql & " WHERE EXISTS "
            xSql = xSql & "(SELECT * FROM ("
            xSql = xSql & cfGetSelectedTenpoSubQuery_Param(vlngMode, vlngLogonKigyoCd, vstrLogonUserId, vlngTenpoKubun, vstrKitenDay, vlngSelKigyoCd, "0", rParameterList)
            xSql = xSql & ") AS WK_店舗"
            xSql = xSql & " WHERE WK_店舗.[企業CD] = [M_時間帯].[企業CD]"
            xSql = xSql & ")"
            If vlngSelGyotaiCd > 0 Then
                xSql = xSql & " AND NOT EXISTS "
                xSql = xSql & "(SELECT [企業CD],[出力順],[時間帯名称] FROM [M_時間帯業態] WITH(NOLOCK)"
                xSql = xSql & " WHERE [企業CD] = [M_時間帯].[企業CD]"
                xSql = xSql & " AND [業態CD] = ?"
                Call rParameterList.AddNumeric(vlngSelGyotaiCd, 4, 0)   '業態CD…Numeric(4, 0)
                xSql = xSql & ")"
            End If
        End If
    End If
    xSql = xSql & ") AS 時間帯マスタ"
    If vlngValueType = G_CON_TIME_ZONE_SELECT_VALUE_TYPE_UNION_KIGYO_GYOTAI_TIME_ZONE Then
        xSql = xSql & " LEFT JOIN [M_業態] WITH(NOLOCK)"
        xSql = xSql & " ON [M_業態].[企業CD] = 時間帯マスタ.[企業CD]"
        xSql = xSql & " AND [M_業態].[業態CD] = 時間帯マスタ.[業態CD]"
    End If
If False Then
    '★当面検索レイヤが無いためWHERE句は封印
    '検索条件 - コード
    xSql = xSql & " WHERE 時間帯マスタ.[出力順] BETWEEN ? AND ?"
    Call rParameterList.AddNumeric(vstrCodeFrom, 2, 0)  '出力順…Numeric(2, 0)
    Call rParameterList.AddNumeric(vstrCodeTo, 2, 0)    '出力順…Numeric(2, 0)
    '検索条件 - 名称
    If vstrName <> "" Then
        xSql = xSql & " AND 時間帯マスタ.[時間帯名称] LIKE ?"
        Call rParameterList.AddVarchar("%" & vstrName & "%", 52)    '時間帯名称…Varchar(50)
    End If
End If
    xSql = xSql & " ORDER BY"
    Select Case vlngValueType
    Case G_CON_TIME_ZONE_SELECT_VALUE_TYPE_CODE
        xSql = xSql & " 時間帯マスタ.[出力順]"
    Case G_CON_TIME_ZONE_SELECT_VALUE_TYPE_KIGYO_TIME_ZONE
        xSql = xSql & " CASE WHEN 時間帯マスタ.[企業CD] = ? THEN 0 ELSE 時間帯マスタ.[企業CD] END"
        xSql = xSql & ",時間帯マスタ.[出力順]"
        Call rParameterList.AddNumeric(vlngLogonKigyoCd, 8, 0)  '企業CD…Numeric(8, 0)
    Case G_CON_TIME_ZONE_SELECT_VALUE_TYPE_UNION_KIGYO_GYOTAI_TIME_ZONE
        xSql = xSql & " CASE WHEN 時間帯マスタ.[企業CD] = ? THEN 0 ELSE 時間帯マスタ.[企業CD] END"
        xSql = xSql & ",時間帯マスタ.[業態CD]"
        xSql = xSql & ",時間帯マスタ.[出力順]"
        Call rParameterList.AddNumeric(vlngLogonKigyoCd, 8, 0)  '企業CD…Numeric(8, 0)
    End Select
    
    cfGetTimeZoneListQuery_Param = xSql
    
End Function
%>
