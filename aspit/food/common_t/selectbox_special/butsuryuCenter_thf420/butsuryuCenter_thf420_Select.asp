<!-- butsuryuCenter_thf420_Select.asp -->

<%
'************************************************************************
'*  モジュール名    : butsuryuCenter_thf420_Select.asp
'*  機能概要        : 物流センターセレクト共通処理
'*  備考            : 
'*  更新履歴        : Rev 15.12.25 新規作成 by 田坂
'*                  : Rev 20.8.12  No.156 イートアンド様ホールディングス化に伴う分社化対応（s-1067） by 松尾
'************************************************************************

'************************************************************************
'*  関数名      : Function cfIsExistButsuryuCenter_thf420_List_Param
'*  機能概要    : 物流センターリストデータの存在チェック
'*  引数        : ByVal vstrKitenDay  ：基点日(IN)
'*              : ByVal vblnLogFlg    ：デバッグログ出力フラグ(True時のみデバッグログ出力)(IN)
'*  戻り値      : True:存在する False:存在しない
'*  備考        :
'*  更新履歴    : Rev 15.12.25 新規作成 by 田坂
'************************************************************************
Function cfIsExistButsuryuCenter_thf420_List_Param(ByVal vstrKitenDay _
                                                  ,ByVal vblnLogFlg _
                                                   )
	Dim xSql
	Dim xParameterList
	Set xParameterList = New ParameterList

    cfIsExistButsuryuCenter_thf420_List_Param = False

    'SQL生成
    Call afCreateSqlButsuryuCenter_thf420(xSql _
                                         ,xParameterList _
                                         ,vstrKitenDay _
                                         ,False _
                                         ,G_CON_BUTSURYUCENTER_THF420_SELECT_VALUE_TYPE_CODE _  
                                         )  '存在チェック時は選択無しはカウントしない、値の持ち方は不問

	'SQL実行
	If cfIsExistData_Param(xSql, xParameterList, "cfIsExistButsuryuCenter_thf420_List_Param(butsuryuCenter_thf420_Select.asp)", "selectbox_param", vblnLogFlg) = SQL_SUCCESS Then
		cfIsExistButsuryuCenter_thf420_List_Param = True
	End If
	Set xParameterList = Nothing
	
End Function

'************************************************************************
'*  関数名      : afCreateSqlButsuryuCenter_thf420
'*  機能概要    : SQL生成
'*  引数        : ByRef rSql                ：SQL
'*              : ByRef rParameterList      ：パラメーターリスト
'*              : ByVal vstrKitenDay        ：基点日
'*              : ByVal vDisplayNoSelect    ：True：全ての物流センターを表示する、False：全ての物流センターを表示しない
'*              : ByVal vValueType          ：値の持ち方（0:物流センターCD、1:仕入先CD8桁 + 物流センターCD4桁）
'*  備考        :
'*  更新履歴    : Rev 15.12.25 新規作成 by 田坂
'*              : Rev 19.05.31 No.19_007  イートアンド新受発注対応 by 白水
'*              : Rev 20.8.12  No.156 イートアンド様ホールディングス化に伴う分社化対応（s-1067） by 松尾
'************************************************************************
Sub afCreateSqlButsuryuCenter_thf420(ByRef rSql _
                                    ,ByRef rParameterList _
                                    ,ByVal vstrKitenDay _
                                    ,ByVal vDisplayNoSelect _
                                    ,ByVal vValueType _
                                    )
    '■物流センター利用企業CD
    Dim P_CON_BUTSURYU_KIGYO_CODE
    P_CON_BUTSURYU_KIGYO_CODE = "92005000"

    rSql = ""
    If vDisplayNoSelect Then
        '選択無しを表示する場合
        rSql = rSql & "SELECT "
        Select Case vValueType
        Case G_CON_BUTSURYUCENTER_THF420_SELECT_VALUE_TYPE_CODE
            rSql = rSql & "     0 AS 物流ｾﾝﾀｰCD "
            rSql = rSql & "    , '全ての物流センター' AS 物流ｾﾝﾀｰ名称  "
            rSql = rSql & "    , 0 AS 仕入先CD "
        Case G_CON_BUTSURYUCENTER_THF420_SELECT_VALUE_TYPE_SHIIRESAKICD_BUTSURYUCENTERCODE
            rSql = rSql & "    '0' AS 仕入先CD物流ｾﾝﾀｰCD "
            rSql = rSql & "    , '全ての物流センター' AS 物流ｾﾝﾀｰ名称  "
            rSql = rSql & "    , 0 AS 仕入先CD "
            rSql = rSql & "    , 0 AS 物流ｾﾝﾀｰCD "
        End Select
        rSql = rSql & "UNION "
    End If

    rSql = rSql & "SELECT "
        Select Case vValueType
        Case G_CON_BUTSURYUCENTER_THF420_SELECT_VALUE_TYPE_CODE
            rSql = rSql & "    M_物流ｾﾝﾀｰ.物流ｾﾝﾀｰCD  "
            rSql = rSql & "    , M_物流ｾﾝﾀｰ.物流ｾﾝﾀｰ名称 "
            rSql = rSql & "    , M_物流ｾﾝﾀｰ.仕入先CD "
        Case G_CON_BUTSURYUCENTER_THF420_SELECT_VALUE_TYPE_SHIIRESAKICD_BUTSURYUCENTERCODE
            rSql = rSql & "    RIGHT ('0000000' + M_物流ｾﾝﾀｰ.仕入先CD, 8) + RIGHT ('000' + M_物流ｾﾝﾀｰ.物流ｾﾝﾀｰCD, 4) 仕入先CD物流ｾﾝﾀｰCD"
            rSql = rSql & "    , M_物流ｾﾝﾀｰ.物流ｾﾝﾀｰ名称 "
            rSql = rSql & "    , M_物流ｾﾝﾀｰ.仕入先CD "
            rSql = rSql & "    , M_物流ｾﾝﾀｰ.物流ｾﾝﾀｰCD "
        End Select
    rSql = rSql & "FROM "
    rSql = rSql & "    M_物流ｾﾝﾀｰ WITH (NOLOCK)"
    rSql = rSql & "WHERE "
    rSql = rSql & "    EXISTS (  "
    rSql = rSql & "        SELECT "
    rSql = rSql & "            *  "
    rSql = rSql & "        FROM "
    rSql = rSql & "            M_物流ｾﾝﾀｰ営業所店舗関連 WITH (NOLOCK) "
	If Not CStr(Session("wk_ComType")) = CON_TENPO Then
        '企業本部ログインの場合
        rSql = rSql & "    INNER JOIN ("
	    '新旧企業考慮のため共通SQLをもとに個別実装（cfGetSelectedTenpoSubQuery_Param()）
	    rSql = rSql & "                SELECT 表示企業CD AS 企業CD"
	    rSql = rSql & "                      ,表示店舗CD AS 店舗CD"
	    rSql = rSql & "                      ,表示順"
	    rSql = rSql & "                      ,表示名称 AS 店舗名称"
	    rSql = rSql & "                      ,表示店舗区分 AS 店舗区分"
	    rSql = rSql & "                  FROM MT_店舗選択表示 "
        If Session("wk_ComCd") = P_CON_BUTSURYU_KIGYO_CODE Then
            rSql = rSql & "                 WHERE ﾛｸﾞｵﾝ企業CD IN (SELECT DISTINCT 新企業CD "
            rSql = rSql & "                                         FROM MNT_物流ｾﾝﾀｰ利用企業CD切替 WITH(NOLOCK) "
            rSql = rSql & "                                      ) "
        Else
            rSql = rSql & "                 WHERE ﾛｸﾞｵﾝ企業CD = ? "
            Call rParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)     '企業CD
        End If
	    If CStr(vstrKitenDay) <> "" Then
		    rSql = rSql & "               AND 表示切替日 >= ?"
		    Call rParameterList.AddVarchar(vstrKitenDay, 10)		'表示切替日…Varchar(10)
	    End If
	    rSql = rSql & "                ) AS WK_店舗"
	    rSql = rSql & "        ON WK_店舗.企業CD = [M_物流ｾﾝﾀｰ営業所店舗関連].[企業CD]"
	    rSql = rSql & "        AND WK_店舗.店舗CD = [M_物流ｾﾝﾀｰ営業所店舗関連].[店舗CD]"
    End If
    rSql = rSql & "        WHERE "
    If Session("wk_ComCd") = P_CON_BUTSURYU_KIGYO_CODE Then
        rSql = rSql & "   M_物流ｾﾝﾀｰ営業所店舗関連.企業CD IN (SELECT DISTINCT 新企業CD "
        rSql = rSql & "                                         FROM MNT_物流ｾﾝﾀｰ利用企業CD切替 WITH(NOLOCK) "
        rSql = rSql & "                                      ) "
    Else
        rSql = rSql & "   M_物流ｾﾝﾀｰ営業所店舗関連.企業CD = ? "
        Call rParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)     '企業CD
    End If
	If CStr(Session("wk_ComType")) = CON_TENPO Then
        '企業店舗ログインの場合
        rSql = rSql & "        AND M_物流ｾﾝﾀｰ営業所店舗関連.店舗CD = ? "
	    Call rParameterList.AddNumeric(Session("wk_BrcCd"), 4, 0)   '店舗CD
    End If
    rSql = rSql & "            AND M_物流ｾﾝﾀｰ営業所店舗関連.物流ｾﾝﾀｰCD = M_物流ｾﾝﾀｰ.物流ｾﾝﾀｰCD  "
    rSql = rSql & "            AND M_物流ｾﾝﾀｰ営業所店舗関連.仕入先CD = M_物流ｾﾝﾀｰ.仕入先CD "
    rSql = rSql & "    )  "

    rSql = rSql & "ORDER BY "
    rSql = rSql & "    仕入先CD "
    rSql = rSql & "    , 物流ｾﾝﾀｰCD "

End Sub
%>
