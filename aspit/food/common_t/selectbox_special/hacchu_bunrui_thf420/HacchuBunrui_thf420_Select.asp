<!-- hacchuBunrui_thf420_Select.asp -->

<%
'************************************************************************
'*  モジュール名    : hacchuBunrui_thf420_Select.asp
'*  機能概要        : 発注分類セレクト共通処理
'*  備考            : 
'*  更新履歴        : Rev 16.01.05 新規作成 by 田坂
'*                  : Rev 19.05.31 No.19_007  イートアンド新受発注対応 by 白水
'************************************************************************

'************************************************************************
'*  関数名      : afCreateSqlHacchuBunrui_thf420
'*  機能概要    : SQL生成
'*  引数        : ByRef rSql                ：SQL
'*              : ByRef rParameterList      ：パラメーターリスト
'*              : ByVal vstrKitenDay        ：基点日
'*              : ByVal vDisplayNoSelect    ：True：全ての発注分類を表示する、False：全ての発注分類を表示しない
'*              : ByVal vValueType          ：値の持ち方（0:発注分類CD、1:業態CD4桁 + 発注分類CD4桁、）
'*              : ByVal vlngButsuryuCenterCd：物流センターCD(親セレクトで"全ての物流センター"の場合は0)(複数選択時はカンマ区切り)
'*  備考        :
'*  更新履歴    : Rev 16.01.05 新規作成 by 田坂
'*              : Rev 19.05.31 No.19_007  イートアンド新受発注対応 by 白水
'************************************************************************
Sub afCreateSqlHacchuBunrui_thf420(ByRef rSql _
                                    ,ByRef rParameterList _
                                    ,ByVal vstrKitenDay _
                                    ,ByVal vDisplayNoSelect _
                                    ,ByVal vValueType _
                                    ,ByVal vlngButsuryuCenterCd _
                                    )
    Dim xStrArrShiiresakiCdButsuryuCenterCd
    Dim xTmpShiiresakiCdButsuryuCenterCd
    Dim xIsIncludeZero  '選択した物流センターに"全ての物流センター"を含む場合 True
    Dim xTempSql

    xStrArrShiiresakiCdButsuryuCenterCd = Split(vlngButsuryuCenterCd,",")
    xIsIncludeZero = False
    For Each xTmpShiiresakiCdButsuryuCenterCd In xStrArrShiiresakiCdButsuryuCenterCd
        If xTmpShiiresakiCdButsuryuCenterCd = 0 Then
            xIsIncludeZero = True
            Exit For
        End If
    Next

    rSql = ""
    If vDisplayNoSelect Then
        '全ての発注分類を表示する場合
        rSql = rSql & "SELECT "
        Select Case vValueType
        Case G_CON_HACCHUBUNRUI_THF420_SELECT_VALUE_TYPE_CODE
            rSql = rSql & "     0 AS 発注分類CD "
            rSql = rSql & "    , '全ての発注分類' AS 発注分類名称  "
            rSql = rSql & "    , 0 AS 業態CD "
        Case G_CON_HACCHUBUNRUI_THF420_SELECT_VALUE_TYPE_GYOTAICD_HATYUBUNRUICD
            rSql = rSql & "    '0' AS 業態CD発注分類CD "
            rSql = rSql & "    , '全ての発注分類' AS 発注分類名称  "
            rSql = rSql & "    , 0 AS 業態CD "
            rSql = rSql & "    , 0 AS 発注分類CD "
        End Select
        rSql = rSql & "UNION "
    End If

    rSql = rSql & "SELECT "
        Select Case vValueType
        Case G_CON_HACCHUBUNRUI_THF420_SELECT_VALUE_TYPE_CODE
            rSql = rSql & "    M_業態発注分類.発注分類CD "
            rSql = rSql & "    , M_業態発注分類.発注分類名称 "
            rSql = rSql & "    , M_業態発注分類.業態CD "
        Case G_CON_HACCHUBUNRUI_THF420_SELECT_VALUE_TYPE_GYOTAICD_HATYUBUNRUICD
            rSql = rSql & "    RIGHT ('000' + CONVERT(VARCHAR, M_業態発注分類.業態CD), 4) "
            rSql = rSql & "    + RIGHT ('000' + CONVERT(VARCHAR, M_業態発注分類.発注分類CD), 4) "
            rSql = rSql & "    , M_業態発注分類.発注分類名称 "
            rSql = rSql & "    , M_業態発注分類.業態CD "
            rSql = rSql & "    , M_業態発注分類.発注分類CD "
        End Select
    rSql = rSql & "FROM "
    rSql = rSql & "    M_業態発注分類 WITH (NOLOCK)  "
    rSql = rSql & "WHERE "
    rSql = rSql & "    M_業態発注分類.企業CD = ? "
    Call rParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)       '企業CD
    rSql = rSql & "    AND M_業態発注分類.業態CD IN (  "
    rSql = rSql & "        SELECT "
    rSql = rSql & "            M_店舗.業態CD  "
    rSql = rSql & "        FROM "
    rSql = rSql & "            M_店舗 WITH (NOLOCK)  "
	If Not CStr(Session("wk_ComType")) = CON_TENPO Then
        '企業本部ログインの場合
        rSql = rSql & "    INNER JOIN ("
	    rSql = rSql &                   cfGetSelectedTenpoSubQuery_Param(0, Session("Wk_ComCd"), "", 9, vstrKitenDay, "0", "0", rParameterList)
	    rSql = rSql & "                ) AS WK_店舗"
	    rSql = rSql & "        ON WK_店舗.企業CD = M_店舗.企業CD"
	    rSql = rSql & "        AND WK_店舗.店舗CD = M_店舗.店舗CD"
    End If
    rSql = rSql & "        WHERE "
    rSql = rSql & "            M_店舗.企業CD = M_業態発注分類.企業CD  "
	If CStr(Session("wk_ComType")) = CON_TENPO Then
        '企業店舗ログインの場合
        rSql = rSql & "        AND M_店舗.店舗CD = ? ) "
	    Call rParameterList.AddNumeric(Session("wk_BrcCd"), 4, 0)   '店舗CD
    Else
        '企業本部ログインの場合
        rSql = rSql & "            AND M_店舗.店舗CD IN (  "
        rSql = rSql & "                SELECT "
        rSql = rSql & "                    M_物流ｾﾝﾀｰ営業所店舗関連.店舗CD  "
        rSql = rSql & "                FROM "
        rSql = rSql & "                    M_物流ｾﾝﾀｰ営業所店舗関連 WITH (NOLOCK)  "
        rSql = rSql & "                WHERE "
        rSql = rSql & "                    M_物流ｾﾝﾀｰ営業所店舗関連.企業CD = M_業態発注分類.企業CD  "
        If Not xIsIncludeZero Then
            rSql = rSql & "    AND ( "
            For Each xTmpShiiresakiCdButsuryuCenterCd In xStrArrShiiresakiCdButsuryuCenterCd
            	If xTempSql <> "" Then
                	xTempSql = xTempSql & "    OR "
            	End If
                xTempSql = xTempSql & "    (M_物流ｾﾝﾀｰ営業所店舗関連.仕入先CD = ? "
                Call rParameterList.AddNumeric(Left(xTmpShiiresakiCdButsuryuCenterCd,8), 8, 0)   '仕入先CD
                xTempSql = xTempSql & "    AND M_物流ｾﾝﾀｰ営業所店舗関連.物流ｾﾝﾀｰCD = ? ) "
                Call rParameterList.AddNumeric(Right(xTmpShiiresakiCdButsuryuCenterCd,4), 4, 0)  '物流センターCD
            Next
            rSql = rSql & xTempSql
            rSql = rSql & "    ) "
        End If
        rSql = rSql & "            ) "
        rSql = rSql & "    )  "
    End If

    rSql = rSql & "ORDER BY "
    rSql = rSql & "    業態CD "
    rSql = rSql & "    , 発注分類CD "

End Sub
%>
