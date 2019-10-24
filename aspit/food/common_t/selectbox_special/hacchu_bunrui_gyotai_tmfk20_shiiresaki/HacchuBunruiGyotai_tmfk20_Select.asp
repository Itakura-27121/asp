<!-- HacchuBunruiGyotai_tmfk20_Select.asp -->

<%
'************************************************************************
'*  モジュール名    : HacchuBunruiGyotai_tmfk20_Select.asp
'*  機能概要        : 業態発注分類セレクト共通処理
'*  備考            : 
'*  更新履歴        : Rev 16.2.4  新規作成 by 八太
'************************************************************************


Function cfIsExistHacchuBunruiGyotai_tmfk20_List_Shiiresaki(ByVal vintMstReferType, ByVal vblnFlagMaintenanceOnly, ByVal vlngLogonShiiresakiCd, _
                                                            ByVal vintTenpoKubun, ByVal vstrKitenDay, ByVal vblnLogFlg)
'************************************************************************
'*  関数名      : Function cfIsExistHacchuBunruiGyotai_tmfk20_List_Shiiresaki
'*  機能概要    : 業態発注分類リストデータの存在チェック
'*  引数        : ByVal vintMode               : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR(IN)
'*              : ByVal vlngLogonKigyoCd       : ログオン企業CD(IN)
'*              : ByVal vstrLogonUserId        : ログオンユーザID(IN)
'*              : ByVal vintTenpoKubun         : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て(IN)
'*              : ByVal vstrKitenDay           : 基点日(IN)
'*              : ByVal vblnLogFlg             : デバッグログ出力フラグ(True時のみデバッグログ出力)(IN)
'*  戻り値      : True:存在する False:存在しない
'*  備考        : 
'*  更新履歴    : Rev 16.2.4  新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    
    cfIsExistHacchuBunruiGyotai_tmfk20_List_Shiiresaki = False
    
    Set xParameterList = New ParameterList
    xSql = cfGetHacchuBunruiGyotai_tmfk20_ListQuery_Shiiresaki(xintMstReferType, xblnFlagMaintenanceOnly, xlngLogonShiiresakiCd, xintLogonEigyoshoCd, xintTenpoKubun, xstrKitenDay, xlngSelKigyoCd, xstrSelGyotai, _
                                                                xintValueType, "0", "9999", "", xParameterList)        
    'SQL実行
    If cfIsExistData_Param(xSql, xParameterList, "cfIsExistHacchuBunruiGyotai_tmfk20_List_Shiiresaki(HacchuBunruiGyotai_tmfk20_Select.asp)", "selectbox_special", vblnLogFlg) = SQL_SUCCESS Then
        cfIsExistHacchuBunruiGyotai_tmfk20_List_Shiiresaki = True
    End If
    Set xParameterList = Nothing
    
End Function

Function cfGetHacchuBunruiGyotai_tmfk20_ListQuery_Shiiresaki(ByVal vintMstReferType, ByVal vblnFlagMaintenanceOnly, ByVal vlngLogonShiiresakiCd, ByVal vintLogonEigyoshoCd, ByVal vintTenpoKbn , ByVal vstrKitenDay, _
                                                             ByVal vlngSelKigyoCd, ByVal vstrSelGyotai, ByVal vintValueType, ByVal vstrCodeFrom, ByVal vstrCodeTo, ByVal vstrName, ByRef rParameterList)
'************************************************************************
'*  関数名      : Function cfGetHacchuBunruiGyotai_tmfk20_ListQuery_Shiiresaki
'*  機能概要    : 業態発注分類セレクト・検索レイヤでのSQL取得処理（★内部機能★）
'*  引数        : ByVal vintMstReferType        : マスタ参照区分(IN)
'*              :                               （0:[M_企業選択]を参照）
'*              :                               （1:[M_企業仕入先]を参照）
'*              :                               （2:[M_仕入先営業所設定]を参照）
'*              :                               （3:[M_店舗仕入先選択]を参照）
'*              :                               （4:[M_店舗仕入先選択]と[M_仕入先営業所設定]を参照）
'*              : ByVal vblnFlagMaintenanceOnly : メンテナンス企業限定フラグ(IN)
'*              : ByVal vlngLogonShiiresakiCd   : ログオン仕入先CD(IN)
'*              : ByVal vintLogonEigyoshoCd     : ログオン営業所CD(IN)
'*              : ByVal vintTenpoKbn            : 表示店舗区分（0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て）(IN)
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
'*  更新履歴    : Rev 16.2.4  新規作成 by 八太
'************************************************************************
    Dim xSql
    
    xSql = "SELECT DISTINCT"
    xSql = xSql & " [発注分類CD]"
    Select Case vintValueType
    Case G_CON_HACCHU_BUNRUI_GYOTAI_SELECT_VALUE_TYPE_CODE
        xSql = xSql & ",[M_業態発注分類].[発注分類名称] + '（' + [M_業態].[業態名称] + '）' AS 名称"
    Case G_CON_HACCHU_BUNRUI_GYOTAI_SELECT_VALUE_TYPE_CODE_TEXT_TYPE_2
        xSql = xSql & ",'(業態)[' + CONVERT(varchar, [発注分類CD]) + ']' + [発注分類名称] AS 名称"
    End Select
    xSql = xSql & ",[発注分類CD] AS SELECT_VALUE"
    xSql = xSql & ",[M_業態発注分類].[業態CD]"
    xSql = xSql & " FROM [M_業態発注分類] WITH(NOLOCK)"
    xSql = xSql & "   INNER JOIN [M_業態] WITH(NOLOCK)"
    xSql = xSql & "           ON [M_業態発注分類].[企業CD] = [M_業態].[企業CD] "
    xSql = xSql & "          AND [M_業態発注分類].[業態CD] = [M_業態].[業態CD] "
    xSql = xSql & " WHERE EXISTS "
    xSql = xSql & "(SELECT * FROM ("
	xSql = xSql & cfGetSelectedTenpoSubQuery_ShiiresakiE(vintMstReferType, vblnFlagMaintenanceOnly, vlngLogonShiiresakiCd, vintLogonEigyoshoCd, vintTenpoKbn, vstrKitenDay, vlngSelKigyoCd, "0", xParameterList)
    xSql = xSql & ") AS WK_店舗"
    xSql = xSql & " WHERE WK_店舗.企業CD = [M_業態発注分類].[企業CD]"
    xSql = xSql & ")"
    If vstrSelGyotai <> "0" Then
        xSql = xSql & " AND [M_業態発注分類].[業態CD] = ?"
        Call rParameterList.AddNumeric(CInt(vstrSelGyotai), 4, 0)   '業態CD…Numeric(4, 0)
    End If
    xSql = xSql & " AND [使用区分] IN (0, 1) "          '仕入先では「在庫」は不要（2は不要）
    xSql = xSql & " AND [発注分類CD] BETWEEN ? AND ?"
    Call rParameterList.AddNumeric(vstrCodeFrom, 4, 0)  '発注分類CD…Numeric(4, 0)
    Call rParameterList.AddNumeric(vstrCodeTo, 4, 0)    '発注分類CD…Numeric(4, 0)
    If vstrName <> "" Then
        xSql = xSql & " AND [発注分類名称] LIKE ?"
        Call rParameterList.AddVarchar("%" & vstrName & "%", 20)    '発注分類名称…Varchar(20)
    End If
    xSql = xSql & " ORDER BY"
    xSql = xSql & " [M_業態発注分類].[業態CD], [発注分類CD]"
    xSql = xSql & ",名称"
    
    cfGetHacchuBunruiGyotai_tmfk20_ListQuery_Shiiresaki = xSql
    
End Function
%>
