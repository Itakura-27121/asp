<!-- toriatsukaiShohinGroup_thf420_Select.asp -->

<%
'************************************************************************
'*  モジュール名    : toriatsukaiShohinGroup_thf420_Select.asp
'*  機能概要        : 取扱商品グループセレクト共通処理
'*  備考            : 
'*  更新履歴        : Rev 15.12.25 新規作成 by 田坂
'*                  : Rev 19.05.31 No.19_007  イートアンド新受発注対応 by 白水
'************************************************************************


'************************************************************************
'*  関数名      : Function cfIsExistToriatsukaiShohinGroup_thf420_List_Param
'*  機能概要    : 取扱商品グループリストデータの存在チェック
'*  引数        : ByVal vstrKitenDay  ：基点日(IN)
'*              : ByVal vblnLogFlg    ：デバッグログ出力フラグ(True時のみデバッグログ出力)(IN)
'*  戻り値      : True:存在する False:存在しない
'*  備考        :
'*  更新履歴    : Rev 15.12.25 新規作成 by 田坂
'************************************************************************
Function cfIsExistToriatsukaiShohinGroup_thf420_List_Param(ByVal vstrKitenDay _
                                                  ,ByVal vblnLogFlg _
                                                   )
	Dim xSql
	Dim xParameterList
	Set xParameterList = New ParameterList

    cfIsExistToriatsukaiShohinGroup_thf420_List_Param = False

    'SQL生成
    Call afCreateSqlToriatsukaiShohinGroup_thf420(xSql _
                                         ,xParameterList _
                                         ,vstrKitenDay _
                                         ,False _
                                         ,G_CON_TORIATSUKAISHOHINGROUP_THF420_SELECT_VALUE_TYPE_CODE _  
                                         )  '存在チェック時は選択無しはカウントしない、値の持ち方は不問

	'SQL実行
	If cfIsExistData_Param(xSql, xParameterList, "cfIsExistToriatsukaiShohinGroup_thf420_List_Param(toriatsukaiShohinGroup_thf420_Select.asp)", "selectbox_param", vblnLogFlg) = SQL_SUCCESS Then
		cfIsExistToriatsukaiShohinGroup_thf420_List_Param = True
	End If
	Set xParameterList = Nothing
	
End Function

'************************************************************************
'*  関数名      : afCreateSqlToriatsukaiShohinGroup_thf420
'*  機能概要    : SQL生成
'*  引数        : ByRef rSql                ：SQL
'*              : ByRef rParameterList      ：パラメーターリスト
'*              : ByVal vstrKitenDay        ：基点日
'*              : ByVal vDisplayNoSelect    ：True：全ての取扱商品グループを表示する、False：全ての取扱商品グループを表示しない
'*              : ByVal vValueType          ：値の持ち方（0:取扱商品グループCD、1:仕入先CD8桁 + 物流センターCD4桁 + 取扱商品グループCD4桁、）
'*              : ByVal vlngButsuryuCenterCd：物流センターCD(親セレクトで"全ての物流センター"の場合は0)(複数選択時はカンマ区切り)
'*  備考        :
'*  更新履歴    : Rev 15.12.25 新規作成 by 田坂
'*              : Rev 19.05.31 No.19_007  イートアンド新受発注対応 by 白水
'************************************************************************
Sub afCreateSqlToriatsukaiShohinGroup_thf420(ByRef rSql _
                                    ,ByRef rParameterList _
                                    ,ByVal vstrKitenDay _
                                    ,ByVal vDisplayNoSelect _
                                    ,ByVal vValueType _
                                    ,ByVal vlngButsuryuCenterCd _
                                    )
    Dim xStrArrShiiresakiCdButsuryuCenterCd
    Dim xTmpShiiresakiCdButsuryuCenterCd
    Dim xIsIncludeZero  '選択した物流センターに"全ての物流センター"を含む場合 True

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
        '全ての取扱商品グループを表示する場合
        rSql = rSql & "SELECT "
        Select Case vValueType
        Case G_CON_TORIATSUKAISHOHINGROUP_THF420_SELECT_VALUE_TYPE_CODE
            rSql = rSql & "     0 AS 仕分ｸﾞﾙｰﾌﾟCD "
            rSql = rSql & "    , '全ての取扱商品グループ' AS 仕分ｸﾞﾙｰﾌﾟ名称  "
            rSql = rSql & "    , 0 AS 物流ｾﾝﾀｰ仕入先CD "
            rSql = rSql & "    , 0 AS 物流ｾﾝﾀｰCD "
        Case G_CON_TORIATSUKAISHOHINGROUP_THF420_SELECT_VALUE_TYPE_SHIIRESAKICD_BUTSURYUCENTERCD_SHIWAKEGROUPCD
            rSql = rSql & "    '0' AS 物流ｾﾝﾀｰ仕入先CD物流ｾﾝﾀｰCD仕分ｸﾞﾙｰﾌﾟCD "
            rSql = rSql & "    , '全ての取扱商品グループ' AS 仕分ｸﾞﾙｰﾌﾟ名称  "
            rSql = rSql & "    , 0 AS 物流ｾﾝﾀｰ仕入先CD "
            rSql = rSql & "    , 0 AS 物流ｾﾝﾀｰCD "
            rSql = rSql & "    , 0 AS 仕分ｸﾞﾙｰﾌﾟCD "
            rSql = rSql & "    , 0 AS 表示順 "
        End Select
        rSql = rSql & "UNION "
    End If

    rSql = rSql & "SELECT "
    Select Case vValueType
    Case G_CON_TORIATSUKAISHOHINGROUP_THF420_SELECT_VALUE_TYPE_CODE
        rSql = rSql & "    M_仕分ｸﾞﾙｰﾌﾟ_物流ｾﾝﾀｰ在庫.仕分ｸﾞﾙｰﾌﾟCD  "
        rSql = rSql & "    , M_仕分ｸﾞﾙｰﾌﾟ_物流ｾﾝﾀｰ在庫.仕分ｸﾞﾙｰﾌﾟ名称 "
        rSql = rSql & "    , M_仕分ｸﾞﾙｰﾌﾟ_物流ｾﾝﾀｰ在庫.物流ｾﾝﾀｰ仕入先CD "
        rSql = rSql & "    , M_仕分ｸﾞﾙｰﾌﾟ_物流ｾﾝﾀｰ在庫.物流ｾﾝﾀｰCD "
    Case G_CON_TORIATSUKAISHOHINGROUP_THF420_SELECT_VALUE_TYPE_SHIIRESAKICD_BUTSURYUCENTERCD_SHIWAKEGROUPCD
        rSql = rSql & "    RIGHT ('0000000' + CONVERT(VARCHAR, M_仕分ｸﾞﾙｰﾌﾟ_物流ｾﾝﾀｰ在庫.物流ｾﾝﾀｰ仕入先CD), 8)  "
        rSql = rSql & "    + RIGHT ('000' + CONVERT(VARCHAR, M_仕分ｸﾞﾙｰﾌﾟ_物流ｾﾝﾀｰ在庫.物流ｾﾝﾀｰCD), 4)  "
        rSql = rSql & "    + RIGHT ('000' + CONVERT(VARCHAR, M_仕分ｸﾞﾙｰﾌﾟ_物流ｾﾝﾀｰ在庫.仕分ｸﾞﾙｰﾌﾟCD), 4) 物流ｾﾝﾀｰ仕入先CD物流ｾﾝﾀｰCD仕分ｸﾞﾙｰﾌﾟCD "
        rSql = rSql & "    , M_仕分ｸﾞﾙｰﾌﾟ_物流ｾﾝﾀｰ在庫.仕分ｸﾞﾙｰﾌﾟ名称 "
        rSql = rSql & "    , M_仕分ｸﾞﾙｰﾌﾟ_物流ｾﾝﾀｰ在庫.物流ｾﾝﾀｰ仕入先CD "
        rSql = rSql & "    , M_仕分ｸﾞﾙｰﾌﾟ_物流ｾﾝﾀｰ在庫.物流ｾﾝﾀｰCD "
        rSql = rSql & "    , M_仕分ｸﾞﾙｰﾌﾟ_物流ｾﾝﾀｰ在庫.仕分ｸﾞﾙｰﾌﾟCD "
        rSql = rSql & "    , CASE WHEN 物流ｾﾝﾀｰCD = 0 THEN 2 ELSE 1 END 表示順 "
    End Select

    rSql = rSql & "FROM "
    rSql = rSql & "    M_仕分ｸﾞﾙｰﾌﾟ_物流ｾﾝﾀｰ在庫 WITH (NOLOCK) "
    rSql = rSql & "WHERE "
    rSql = rSql & "    (M_仕分ｸﾞﾙｰﾌﾟ_物流ｾﾝﾀｰ在庫.物流ｾﾝﾀｰ仕入先CD IN (  "
    rSql = rSql & "        SELECT "
    rSql = rSql & "            M_物流ｾﾝﾀｰ営業所店舗関連.仕入先CD  "
    rSql = rSql & "        FROM "
    rSql = rSql & "            M_物流ｾﾝﾀｰ営業所店舗関連 WITH (NOLOCK)  "
    rSql = rSql & "        WHERE "
    rSql = rSql & "            M_物流ｾﾝﾀｰ営業所店舗関連.企業CD = ? "
	Call rParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)       '企業CD
    If CStr(Session("wk_ComType")) = CON_TENPO Then
        rSql = rSql & "            AND M_物流ｾﾝﾀｰ営業所店舗関連.店舗CD = ? "
        Call rParameterList.AddNumeric(Session("wk_BrcCd"), 4, 0)   '店舗CD
    End If
    rSql = rSql & "            AND (  "
    rSql = rSql & "                M_物流ｾﾝﾀｰ営業所店舗関連.物流ｾﾝﾀｰCD = M_仕分ｸﾞﾙｰﾌﾟ_物流ｾﾝﾀｰ在庫.物流ｾﾝﾀｰCD  "
    rSql = rSql & "                OR M_仕分ｸﾞﾙｰﾌﾟ_物流ｾﾝﾀｰ在庫.物流ｾﾝﾀｰCD = 0 "
    rSql = rSql & "            )  "
    rSql = rSql & "            AND M_物流ｾﾝﾀｰ営業所店舗関連.仕入先CD = M_仕分ｸﾞﾙｰﾌﾟ_物流ｾﾝﾀｰ在庫.物流ｾﾝﾀｰ仕入先CD "
    If xIsIncludeZero Then
        rSql = rSql & "    ))"
    Else
        rSql = rSql & "    ) AND M_仕分ｸﾞﾙｰﾌﾟ_物流ｾﾝﾀｰ在庫.物流ｾﾝﾀｰCD = 0)"
        For Each xTmpShiiresakiCdButsuryuCenterCd In xStrArrShiiresakiCdButsuryuCenterCd
            rSql = rSql & "    OR (M_仕分ｸﾞﾙｰﾌﾟ_物流ｾﾝﾀｰ在庫.物流ｾﾝﾀｰ仕入先CD = ? "
            Call rParameterList.AddNumeric(Left(xTmpShiiresakiCdButsuryuCenterCd,8), 8, 0)   '仕入先CD
            rSql = rSql & "    AND M_仕分ｸﾞﾙｰﾌﾟ_物流ｾﾝﾀｰ在庫.物流ｾﾝﾀｰCD = ? ) "
            Call rParameterList.AddNumeric(Right(xTmpShiiresakiCdButsuryuCenterCd,4), 4, 0)  '物流センターCD
        Next
    End If

    rSql = rSql & "ORDER BY "
    rSql = rSql & "    表示順 "
    rSql = rSql & "    , 物流ｾﾝﾀｰ仕入先CD "
    rSql = rSql & "    , 物流ｾﾝﾀｰCD "
    rSql = rSql & "    , 仕分ｸﾞﾙｰﾌﾟCD "

End Sub
%>
