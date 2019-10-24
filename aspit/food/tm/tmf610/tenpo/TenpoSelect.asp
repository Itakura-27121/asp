<!-- TenpoSelect.asp -->

<%
'************************************************************************
'*  モジュール名    : TenpoSelect.asp
'*  機能概要        : 店舗セレクト共通処理
'*  備考            : 
'*  更新履歴        : Rev 15.8.27  №15_035 店舗ごとに部署作成・時間表記対応 新規作成(common_t/tenpoより) by 藤本
'*				    : Rev 15.11.13 No15-053 エラー検知対応 by 力久
'************************************************************************


Function afIsExistTenpoList_Param(ByVal vintMode, ByVal vlngLogonKigyoCd, ByVal vstrLogonUserId, ByVal vintTenpoKubun, ByVal vstrKitenDay, ByVal vblnLogFlg)
'************************************************************************
'*  関数名      : Function afIsExistTenpoList_Param
'*  機能概要    : 店舗リストデータの存在チェック
'*  引数        : ByVal vintMode               : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR(IN)
'*              : ByVal vlngLogonKigyoCd       : ログオン企業CD(IN)
'*              : ByVal vstrLogonUserId        : ログオンユーザID(IN)
'*              : ByVal vintTenpoKubun         : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て(IN)
'*              : ByVal vstrKitenDay           : 基点日(IN)
'*              : ByVal vblnLogFlg             : デバッグログ出力フラグ(True時のみデバッグログ出力)(IN)
'*  戻り値      : True:存在する False:存在しない
'*  備考        : 
'*  更新履歴    : Rev 15.8.27  №15_035 店舗ごとに部署作成・時間表記対応 新規作成(common_t/tenpoより) by 藤本
'************************************************************************
    
    afIsExistTenpoList_Param = afIsExistTenpoList_Param_2(vintMode, _
                                                          vlngLogonKigyoCd, _
                                                          vstrLogonUserId, _
                                                          vintTenpoKubun, _
                                                          vstrKitenDay, _
                                                          G_CON_TENPO_SELECT_FILTER_TANKA_KUBUN_ALL, _
                                                          0, _
                                                          G_CON_KIGYO_DATA_FILTER_NONE, _
                                                          vblnLogFlg)
    
End Function

Function afIsExistTenpoList_Param_2(ByVal vintMode, ByVal vlngLogonKigyoCd, ByVal vstrLogonUserId, ByVal vintTenpoKubun, ByVal vstrKitenDay, ByVal vblnLogFlg)
'************************************************************************
'*  関数名      : Function afIsExistTenpoList_Param_2
'*  機能概要    : 店舗リストデータの存在チェック
'*  引数        : ByVal vintMode                : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR(IN)
'*              : ByVal vlngLogonKigyoCd        : ログオン企業CD(IN)
'*              : ByVal vstrLogonUserId         : ログオンユーザID(IN)
'*              : ByVal vintTenpoKubun          : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て(IN)
'*              : ByVal vstrKitenDay            : 基点日(IN)
'*              : ByVal vblnLogFlg              : デバッグログ出力フラグ(True時のみデバッグログ出力)(IN)
'*  戻り値      : True:存在する False:存在しない
'*  備考        : 
'*  更新履歴    : Rev 15.8.27  №15_035 店舗ごとに部署作成・時間表記対応 新規作成(common_t/tenpoより) by 藤本
'*              : Rev 15.11.17  エラー検知対応 by 力久
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    
    afIsExistTenpoList_Param_2 = False
    
    Set xParameterList = New ParameterList
    xSql = afGetTenpoListQuery_Param(vintMode, vlngLogonKigyoCd, vstrLogonUserId, vintTenpoKubun, vstrKitenDay, _
                                     0, "0", "0", G_CON_TENPO_SELECT_VALUE_TYPE_INDEX, "0", "9999", "", xParameterList)
    'SQL実行
    xResultCode = cfIsExistData_CPT(xSql, xParameterList, "afIsExistTenpoList_Param_2(KigyoSelect.asp)", "selectbox_param", vblnLogFlg)
    Select Case xResultCode
    Case SQL_SUCCESS
        afIsExistTenpoList_Param_2 = True
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
    End Select

    Set xParameterList = Nothing
    
End Function


Function afGetTenpoListQuery_Param(ByVal vintMode, ByVal vlngLogonKigyoCd, ByVal vstrLogonUserId, ByVal vintTenpoKubun, ByVal vstrKitenDay, _
                                   ByVal vlngSelKigyoCd, ByVal vstrSelGyotaiCd, ByVal vintValueType, ByVal vstrCodeFrom, ByVal vstrCodeTo, ByVal vstrName, ByRef rParameterList)
'************************************************************************
'*  関数名      : Function afGetTenpoListQuery_Param
'*  機能概要    : 店舗セレクト・検索レイヤでのSQL取得処理（★内部機能★）
'*  引数        : ByVal vintMode                : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR(IN)
'*              : ByVal vlngLogonKigyoCd        : ログオン企業CD(IN)
'*              : ByVal vstrLogonUserId         : ログオンユーザID(IN)
'*              : ByVal vintTenpoKubun          : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て(IN)
'*              : ByVal vstrKitenDay            : 基点日(IN)
'*              : ByVal vlngSelKigyoCd          : 選択企業CD(IN)
'*              : ByVal vstrSelGyotaiCd         : 選択業態CD(IN)
'*              : ByVal vintValueType           : 値の持ち方(IN)
'*              : ByVal vstrCodeFrom            : 検索条件 - コード(From)(IN)
'*              : ByVal vstrCodeTo              : 検索条件 - コード(To)(IN)
'*              : ByVal vstrName                : 検索条件 - 名称(IN)
'*              : ByRef rParameterList          : ParameterListオブジェクト(IN/OUT)
'*  戻り値      : SQL
'*  備考        : 店舗セレクト・検索レイヤでのSQL共通化
'*              : ★重要★
'*              : この関数は店舗セレクト・検索レイヤ共通部品内専用であり、
'*              : 他の共通部品・各画面で使用してはならない。
'*              : ★メモ★ 分析グループはオプションとしては現在使用されていない
'*  更新履歴    : Rev 15.8.27  №15_035 店舗ごとに部署作成・時間表記対応 新規作成(common_t/tenpoより) by 藤本
'************************************************************************
    Dim xSql
    
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [M_店舗].[店舗CD] AS コード"
    xSql = xSql & ",WK_店舗.店舗名称 AS 名称"
    If vintMode = G_CON_FC_MODE_SEE Then
        xSql = xSql & ",CONVERT(varchar,[M_店舗].[企業CD]) + ':' + CONVERT(varchar,[M_店舗].[店舗CD]) AS SELECT_VALUE"
    Else
        Select Case vintValueType
        Case G_CON_TENPO_SELECT_VALUE_TYPE_INDEX
            xSql = xSql & ",[M_店舗].[店舗CD] AS SELECT_VALUE"
        End Select
    End If
    xSql = xSql & " FROM [M_店舗]"
    xSql = xSql & " INNER JOIN ( "
    xSql = xSql & cfGetSelectedTenpoSubQuery_Param(vintMode, vlngLogonKigyoCd, vstrLogonUserId, vintTenpoKubun, vstrKitenDay, vlngSelKigyoCd, "0", rParameterList)
    xSql = xSql & ") AS WK_店舗"
    xSql = xSql & " ON WK_店舗.企業CD = [M_店舗].[企業CD]"
    xSql = xSql & " AND WK_店舗.店舗CD = [M_店舗].[店舗CD]"

    xSql = xSql & "  LEFT JOIN M_企業修正 FC設定 "
    xSql = xSql & "    ON M_店舗.FCｵｰﾅｰ企業CD = FC設定.企業CD "
    xSql = xSql & "  INNER JOIN M_勤怠基本 "
    xSql = xSql & "    ON M_勤怠基本.企業CD = CASE WHEN FC設定.ＦＣ店舗設定 = 1 THEN M_店舗.FCｵｰﾅｰ企業CD ELSE M_店舗.企業CD END "

    '検索条件 - コード
    xSql = xSql & " WHERE [M_店舗].[店舗CD] BETWEEN ? AND ?"
    Call rParameterList.AddNumeric(vstrCodeFrom, 4, 0)  '店舗CD…Numeric(4, 0)
    Call rParameterList.AddNumeric(vstrCodeTo, 4, 0)    '店舗CD…Numeric(4, 0)
    '検索条件 - 名称
    If vstrName <> "" Then
        xSql = xSql & " AND [M_店舗].[店舗名称] LIKE ?"
        Call rParameterList.AddVarchar("%" & vstrName & "%", 32)    '店舗名称…Varchar(30)
    End If
    '選択業態CD
    If vstrSelGyotaiCd <> "0" Then
        xSql = xSql & " AND [M_店舗].[業態CD] = ?"
        Call rParameterList.AddNumeric(vstrSelGyotaiCd, 4, 0) '業態CD…Numeric(4, 0)
    End If
    xSql = xSql & " ORDER BY"
    xSql = xSql & " WK_店舗.表示順"
    
    afGetTenpoListQuery_Param = xSql
    
End Function
%>
