<!-- haisou_pattern_thf420_Select.asp -->

<%
'************************************************************************
'*  モジュール名    : haisou_pattern_thf420_Select.asp
'*  機能概要        : 配送パターンセレクト共通処理
'*  備考            : 
'*  更新履歴        : Rev 15.12.28 新規作成 by 田坂
'*                  : Rev 19.05.31 No.19_007  イートアンド新受発注対応 by 白水
'************************************************************************

'************************************************************************
'*  関数名      : afCreateSqlHaisou_pattern_thf420
'*  機能概要    : SQL生成
'*  引数        : ByRef rSql                ：SQL
'*              : ByRef rParameterList      ：パラメーターリスト
'*              : ByVal vstrKitenDay        ：基点日
'*              : ByVal vDisplayNoSelect    ：True：全ての配送パターンを表示する、False：全ての配送パターンを表示しない
'*              : ByVal vValueType          ：値の持ち方（0:配送パターンCD、1:仕入先CD8桁 + 配送パターンCD4桁、）
'*              : ByVal vlngShiiresakiCd    ：仕入先CD(親セレクトで"全ての仕入先"の場合は0)
'*  備考        :
'*  更新履歴    : Rev 15.12.28 新規作成 by 田坂
'*              : Rev 19.05.31 No.19_007  イートアンド新受発注対応 by 白水
'************************************************************************
Sub afCreateSqlHaisou_pattern_thf420(ByRef rSql _
                                    ,ByRef rParameterList _
                                    ,ByVal vstrKitenDay _
                                    ,ByVal vDisplayNoSelect _
                                    ,ByVal vValueType _
                                    ,ByVal vlngShiiresakiCd _
                                    )
    rSql = ""
    If vDisplayNoSelect Then
        '選択無しを表示する場合
        rSql = rSql & "SELECT "
        Select Case vValueType
        Case G_CON_HAISOUPATTERN_THF420_SELECT_VALUE_TYPE_CODE
            rSql = rSql & "    '-999' AS 配送ﾊﾟﾀｰﾝCD "           'Value値はselectbox_param\shiresaki_haisou_patternの値と合わせた
            rSql = rSql & "    , '全ての配送パターン' AS 配送ﾊﾟﾀｰﾝ名称  "
            rSql = rSql & "    , 0 AS 仕入先CD "
            rSql = rSql & "    , 0 AS 表示順 "
        Case G_CON_HAISOUPATTERN_THF420_SELECT_VALUE_TYPE_SHIIRESAKICD_HAISOUPATTERNCD
            rSql = rSql & "    '-999' AS 仕入先CD配送ﾊﾟﾀｰﾝCD "   'Value値はselectbox_param\shiresaki_haisou_patternの値と合わせた
            rSql = rSql & "    , '全ての配送パターン' AS 配送ﾊﾟﾀｰﾝ名称  "
            rSql = rSql & "    , 0 AS 仕入先CD "
            rSql = rSql & "    , 0 AS 配送ﾊﾟﾀｰﾝCD "
            rSql = rSql & "    , 0 AS 表示順 "
        End Select
        If vlngShiiresakiCd = 0 Then
            '仕入先セレクトが"選択無し"の場合は"選択無し"のみを表示
            Exit Sub
        End If
        rSql = rSql & "UNION "
    End If

    rSql = rSql & "SELECT "
    Select Case vValueType
    Case G_CON_HAISOUPATTERN_THF420_SELECT_VALUE_TYPE_CODE
        rSql = rSql & "    '0' AS 配送ﾊﾟﾀｰﾝCD "
        rSql = rSql & "    , '基本配送' AS 配送ﾊﾟﾀｰﾝ名称  "
        rSql = rSql & "    , 0 AS 仕入先CD "
        rSql = rSql & "    , 1 AS 表示順 "
    Case G_CON_HAISOUPATTERN_THF420_SELECT_VALUE_TYPE_SHIIRESAKICD_HAISOUPATTERNCD
        rSql = rSql & "    '0' AS 仕入先CD配送ﾊﾟﾀｰﾝCD "
        rSql = rSql & "    , '基本配送' AS 配送ﾊﾟﾀｰﾝ名称  "
        rSql = rSql & "    , 0 AS 仕入先CD "
        rSql = rSql & "    , 0 AS 配送ﾊﾟﾀｰﾝCD "
        rSql = rSql & "    , 1 AS 表示順 "
    End Select
    rSql = rSql & "UNION "

    rSql = rSql & "SELECT "
    Select Case vValueType
    Case G_CON_HAISOUPATTERN_THF420_SELECT_VALUE_TYPE_CODE
        rSql = rSql & "    M_仕入先配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD "
        rSql = rSql & "    ,M_仕入先配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝ名称 "
        rSql = rSql & "    ,M_仕入先配送ﾊﾟﾀｰﾝ.仕入先CD "
        rSql = rSql & "    , 2 AS 表示順 "
    Case G_CON_HAISOUPATTERN_THF420_SELECT_VALUE_TYPE_SHIIRESAKICD_HAISOUPATTERNCD
        rSql = rSql & "    RIGHT ('0000000' + CONVERT(VARCHAR, M_仕入先配送ﾊﾟﾀｰﾝ.仕入先CD), 8)  "
        rSql = rSql & "    + RIGHT ('000' + CONVERT(VARCHAR, M_仕入先配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD), 4) AS 仕入先CD配送ﾊﾟﾀｰﾝCD "
        rSql = rSql & "    ,M_仕入先配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝ名称 "
        rSql = rSql & "    ,M_仕入先配送ﾊﾟﾀｰﾝ.仕入先CD "
        rSql = rSql & "    ,M_仕入先配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD "
        rSql = rSql & "    , 2 AS 表示順 "
    End Select
    rSql = rSql & "FROM "
    rSql = rSql & "    M_仕入先配送ﾊﾟﾀｰﾝ WITH (NOLOCK) "
    rSql = rSql & "WHERE "
    rSql = rSql & "    M_仕入先配送ﾊﾟﾀｰﾝ.企業CD = ? "
    rSql = rSql & "    AND M_仕入先配送ﾊﾟﾀｰﾝ.仕入先CD = ? "
    Call rParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '企業CD
    Call rParameterList.AddNumeric(vlngShiiresakiCd, 8, 0)      '仕入先CD
    rSql = rSql & "    AND EXISTS (  "
    rSql = rSql & "        SELECT "
    rSql = rSql & "            *  "
    rSql = rSql & "        FROM "
    rSql = rSql & "            M_店舗仕入先選択 WITH (NOLOCK) "
    rSql = rSql & "        WHERE "
    rSql = rSql & "            M_店舗仕入先選択.企業CD = M_仕入先配送ﾊﾟﾀｰﾝ.企業CD  "
    rSql = rSql & "            AND M_店舗仕入先選択.仕入先CD = M_仕入先配送ﾊﾟﾀｰﾝ.仕入先CD "
    rSql = rSql & "    )  "
    rSql = rSql & "    AND EXISTS (  "
    rSql = rSql & "        SELECT "
    rSql = rSql & "            *  "
    rSql = rSql & "        FROM "
    rSql = rSql & "            M_物流ｾﾝﾀｰ営業所店舗関連 WITH (NOLOCK) "
    rSql = rSql & "        WHERE "
    rSql = rSql & "            M_物流ｾﾝﾀｰ営業所店舗関連.企業CD = M_仕入先配送ﾊﾟﾀｰﾝ.企業CD  "
    rSql = rSql & "    )  "

    rSql = rSql & "ORDER BY "
    rSql = rSql & "    表示順 "
    rSql = rSql & "    , 仕入先CD "
    rSql = rSql & "    , 配送ﾊﾟﾀｰﾝCD "

End Sub
%>
