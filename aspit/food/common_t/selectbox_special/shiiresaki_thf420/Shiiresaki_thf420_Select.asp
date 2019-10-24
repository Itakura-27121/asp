<!-- Shiiresaki_thf420_Select.asp -->

<%
'************************************************************************
'*  モジュール名    : Shiiresaki_thf420_Select.asp
'*  機能概要        : 仕入先セレクト共通処理
'*  備考            : 
'*  更新履歴        : Rev 15.12.24 新規作成 by 田坂
'*                  : Rev 19.05.31 No.19_007  イートアンド新受発注対応 by 白水
'************************************************************************


'************************************************************************
'*  関数名      : Function cfIsExistShiiresaki_thf420_List_Param
'*  機能概要    : 仕入先リストデータの存在チェック
'*  引数        : ByVal vstrKitenDay  ：基点日(IN)
'*              : ByVal vblnLogFlg    ：デバッグログ出力フラグ(True時のみデバッグログ出力)(IN)
'*  戻り値      : True:存在する False:存在しない
'*  備考        :
'*  更新履歴    : Rev 15.12.24 新規作成 by 田坂
'*              : Rev 19.05.31 No.19_007  イートアンド新受発注対応 by 白水
'************************************************************************
Function cfIsExistShiiresaki_thf420_List_Param(ByVal vstrKitenDay _
                                              ,ByVal vblnLogFlg _
                                               )
	Dim xSql
	Dim xParameterList
	Set xParameterList = New ParameterList

    cfIsExistShiiresaki_thf420_List_Param = False

    'SQL生成
    Call afCreateSqlShiiresaki_thf420(xSql _
                                     ,xParameterList _
                                     ,vstrKitenDay _
                                     ,False _
                                     ,False)    '存在チェック時は全ての仕入先はカウントしない

	'SQL実行
	If cfIsExistData_Param(xSql, xParameterList, "cfIsExistShiiresaki_thf420_List_Param(Shiiresaki_thf420_Select.asp)", "selectbox_param", vblnLogFlg) = SQL_SUCCESS Then
		cfIsExistShiiresaki_thf420_List_Param = True
	End If
	Set xParameterList = Nothing
	
End Function

'************************************************************************
'*  関数名      : afCreateSqlShiiresaki_thf420
'*  機能概要    : SQL生成
'*  引数        : ByRef rSql            ：SQL
'*              : ByRef rParameterList  ：パラメーターリスト
'*              : ByVal vstrKitenDay    ：基点日
'*              : ByVal vIsSubQuery     ：True：サブクエリとして使う、False：サブクエリとして使わない
'*              : ByVal vDisplayNoSelect：True：全ての仕入先を表示する、False：全ての仕入先を表示しない
'*  備考        :
'*  更新履歴    : Rev 15.12.24 新規作成 by 田坂
'*              : Rev 19.05.31 No.19_007  イートアンド新受発注対応 by 白水
'************************************************************************
Sub afCreateSqlShiiresaki_thf420(ByRef rSql _
                                ,ByRef rParameterList _
                                ,ByVal vstrKitenDay _
                                ,ByVal vIsSubQuery _
                                ,ByVal vDisplayNoSelect)

    If vDisplayNoSelect Then
        '選択無しを表示する場合
        rSql = rSql & "SELECT "
        rSql = rSql & "      0                           AS 仕入先CD "
        rSql = rSql & "    , '全ての仕入先'              AS 仕入先略称 "
        rSql = rSql & "    , 0                           AS 優先順位 "
        rSql = rSql & "UNION ALL "
    End If

    rSql = rSql & "SELECT DISTINCT"
    rSql = rSql & "    M_店舗仕入先選択.仕入先CD "
    rSql = rSql & "    , M_企業仕入先.仕入先略称  "
    rSql = rSql & "    , M_店舗仕入先選択.優先順位  "
    rSql = rSql & "FROM "
    rSql = rSql & "    M_店舗仕入先選択 WITH (NOLOCK)  "
    rSql = rSql & "    INNER JOIN M_物流ｾﾝﾀｰ営業所店舗関連 WITH (NOLOCK)  "
    rSql = rSql & "        ON M_物流ｾﾝﾀｰ営業所店舗関連.企業CD = M_店舗仕入先選択.企業CD  "
    rSql = rSql & "        AND M_物流ｾﾝﾀｰ営業所店舗関連.店舗CD = M_店舗仕入先選択.店舗CD  "
    rSql = rSql & "    INNER JOIN M_企業仕入先 WITH (NOLOCK)  "
    rSql = rSql & "        ON M_企業仕入先.企業CD = M_店舗仕入先選択.企業CD  "
    rSql = rSql & "        AND M_企業仕入先.仕入先CD = M_店舗仕入先選択.仕入先CD  "
	If Not CStr(Session("wk_ComType")) = CON_TENPO Then
        '企業本部ログインの場合
        rSql = rSql & "    INNER JOIN ("
	    rSql = rSql &                   cfGetSelectedTenpoSubQuery_Param(0, Session("Wk_ComCd"), "", 9, vstrKitenDay, "0", "0", rParameterList)
	    rSql = rSql & "                ) AS WK_店舗"
	    rSql = rSql & "        ON WK_店舗.企業CD = [M_店舗仕入先選択].[企業CD]"
	    rSql = rSql & "        AND WK_店舗.店舗CD = [M_店舗仕入先選択].[店舗CD]"
    End If
    rSql = rSql & "WHERE "
    rSql = rSql & "    M_店舗仕入先選択.企業CD = ? "
	Call rParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)       '企業CD
	If CStr(Session("wk_ComType")) = CON_TENPO Then
        '企業店舗ログインの場合
        rSql = rSql & "    AND M_店舗仕入先選択.店舗CD = ? "
	    Call rParameterList.AddNumeric(Session("wk_BrcCd"), 4, 0)   '店舗CD
    End If
    rSql = rSql & "    AND M_店舗仕入先選択.取引終了日 >= ? "
	Call rParameterList.AddVarchar(vstrKitenDay, 10)                '基点日

    If vIsSubQuery = False Then
        rSql = rSql & "ORDER BY "
        rSql = rSql & "    優先順位 "
        rSql = rSql & "    , 仕入先CD "
    End If

End Sub
%>
