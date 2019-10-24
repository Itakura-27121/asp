<!-- HacchuBunruiTenpo_tmfk20_Select.asp -->

<%
'************************************************************************
'*  モジュール名    : HacchuBunruiTenpo_tmfk20_Select.asp
'*  機能概要        : 店舗発注分類セレクト共通処理
'*  備考            : 
'*  更新履歴        : Rev 16.2.4  新規作成 by 八太
'************************************************************************


Function cfIsExistHacchuBunruiTenpo_tmfk20_List_Param(ByVal vintMode, ByVal vlngLogonKigyoCd, ByVal vstrLogonUserId, ByVal vintTenpoKubun, ByVal vstrKitenDay, ByVal vblnLogFlg)
'************************************************************************
'*  関数名      : Function cfIsExistHacchuBunruiTenpo_tmfk20_List_Param
'*  機能概要    : 店舗発注分類リストデータの存在チェック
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
    
    cfIsExistHacchuBunruiTenpo_tmfk20_List_Param = False
    
    Set xParameterList = New ParameterList
    xSql = cfGetHacchuBunruiTenpo_tmfk20_ListQuery_Param(vintMode, vlngLogonKigyoCd, vstrLogonUserId, vintTenpoKubun, vstrKitenDay, 0, "0", _
                                                  G_CON_HACCHU_BUNRUI_GYOTAI_SELECT_VALUE_TYPE_CODE, "0", "9999", "", xParameterList)
    'SQL実行
    If cfIsExistData_Param(xSql, xParameterList, "cfIsExistHacchuBunruiTenpo_tmfk20_List_Param(HacchuBunruiTenpo_tmfk20_Select.asp)", "selectbox_special", vblnLogFlg) = SQL_SUCCESS Then
        cfIsExistHacchuBunruiTenpo_tmfk20_List_Param = True
    End If
    Set xParameterList = Nothing
    
End Function

Function cfGetHacchuBunruiTenpo_tmfk20_ListQuery_Param(ByVal vintMode, ByVal vlngLogonKigyoCd, ByVal vstrLogonUserId, ByVal vintTenpoKubun, ByVal vstrKitenDay, ByVal vlngSelKigyoCd, ByVal vstrSelGyotai, ByVal vstrSelTenpo, _
                                                ByVal vintValueType, ByVal vstrCodeFrom, ByVal vstrCodeTo, ByVal vstrName, ByRef rParameterList)
'************************************************************************
'*  関数名      : Function cfGetHacchuBunruiTenpo_tmfk20_ListQuery_Param
'*  機能概要    : 店舗発注分類セレクト・検索レイヤでのSQL取得処理（★内部機能★）
'*  引数        : ByVal vintMode                : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR(IN)
'*              : ByVal vlngLogonKigyoCd        : ログオン企業CD(IN)
'*              : ByVal vstrLogonUserId         : ログオンユーザID(IN)
'*              : ByVal vintTenpoKubun          : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て(IN)
'*              : ByVal vstrKitenDay            : 基点日(IN)
'*              : ByVal vlngSelKigyoCd          : 選択企業CD(IN)
'*              : ByVal vstrSelGyotai           : 選択業態CD(IN)
'*              : ByVal vstrSelTenpo            : 選択店舗CD(IN)
'*              : ByVal vintValueType           : 値の持ち方(IN)
'*              : ByVal vstrCodeFrom            : 検索条件 - コード(From)(IN)
'*              : ByVal vstrCodeTo              : 検索条件 - コード(To)(IN)
'*              : ByVal vstrName                : 検索条件 - 名称(IN)
'*              : ByRef rParameterList          : ParameterListオブジェクト(IN/OUT)
'*  戻り値      : SQL
'*  備考        : 部門セレクト・検索レイヤでのSQL共通化
'*              : ★重要★
'*              : この関数は業態発注分類Special（TMFK00,TMFK20）セレクト・検索レイヤ
'*              : 共通部品内専用であり、他の共通部品・各画面で使用してはならない。
'*  更新履歴    : Rev 16.2.4  新規作成 by 八太
'************************************************************************
    Dim xSql


	xSql = ""
	xSql = xSql & "SELECT "
	xSql = xSql & " [発注分類CD]"
	xSql = xSql & ",[表示用発注分類名称]"
	xSql = xSql & ",[表示用発注分類CD]"
	xSql = xSql & ",[店舗CD]"
	xSql = xSql & " FROM "
	xSql = xSql & "("
	xSql = xSql & "SELECT"
	xSql = xSql & "  [M_業態].[業態CD]"
	xSql = xSql & ",0 AS [店舗CD]"
	xSql = xSql & ",[発注分類CD]"
	xSql = xSql & ",[発注分類名称]"
	xSql = xSql & ",'0' + RIGHT('0000' + CONVERT(VARCHAR, [発注分類CD]), 4) AS 表示用発注分類CD"
	xSql = xSql & ",[M_業態発注分類].[発注分類名称] + '（' + [M_業態].[業態名称] + '）' AS 表示用発注分類名称"
	xSql = xSql & ",0 AS 業態店舗区分"
	xSql = xSql & " FROM [M_業態発注分類] WITH(NOLOCK)"
    xSql = xSql & "   INNER JOIN [M_業態] WITH(NOLOCK)"
    xSql = xSql & "           ON [M_業態発注分類].[企業CD] = [M_業態].[企業CD] "
    xSql = xSql & "          AND [M_業態発注分類].[業態CD] = [M_業態].[業態CD] "
	xSql = xSql & " WHERE EXISTS "
	xSql = xSql & "(SELECT * FROM [M_店舗] WITH(NOLOCK)"
	xSql = xSql & " WHERE [M_店舗].[企業CD] = [M_業態発注分類].[企業CD]"
	xSql = xSql & " AND [M_店舗].[業態CD] = [M_業態発注分類].[業態CD]"
	If (CInt(vintMode) = 0 And (Trim(Session("wk_ComType")) = CON_TENPO)) Then
		'店舗ユーザ
		xSql = xSql & " AND [M_店舗].[企業CD] = ?"
		xSql = xSql & " AND [M_店舗].[店舗CD] = ?"
		Call xParameterList.AddNumeric(Trim(Session("wk_ComCd")), 8, 0)	'企業CD…Numeric(8, 0)
		Call xParameterList.AddNumeric(Trim(Session("wk_BrcCd")), 4, 0)	'店舗CD…Numeric(4, 0)
	Else
		xSql = xSql & " AND EXISTS "
		xSql = xSql & "(SELECT * FROM ("
		xSql = xSql & cfGetSelectedTenpoSubQuery_Param(vintMode, vlngLogonKigyoCd, vstrLogonUserId, vintTenpoKubun, vstrKitenDay, vlngSelKigyoCd, vstrSelTenpo, rParameterList)
		xSql = xSql & ") AS WK_店舗"
		xSql = xSql & " WHERE WK_店舗.企業CD = [M_店舗].[企業CD]"
		xSql = xSql & " AND WK_店舗.店舗CD = [M_店舗].[店舗CD]"
		xSql = xSql & ")"
	End If
	If InStr("," & vstrSelTenpo & ",", ",0,") > 0 And vstrSelTenpo <> "0" Then
		'業態選択あり＋店舗選択なし
		xSql = xSql & " AND [M_店舗].[店舗CD] = ?"
		Call xParameterList.AddNumeric(vstrSelGyotai, 4, 0)	'業態CD…Numeric(4, 0)
	End If
	xSql = xSql & ")"
	xSql = xSql & " "
	xSql = xSql & "UNION ALL"
	xSql = xSql & " "
	xSql = xSql & "SELECT"
	xSql = xSql & " 0 AS [業態CD]"
	xSql = xSql & ",[M_店舗].[店舗CD]"
	xSql = xSql & ",[発注分類CD]"
	xSql = xSql & ",[発注分類名称]"
	xSql = xSql & ",'1' + RIGHT('0000' + CONVERT(VARCHAR, [発注分類CD]), 4) AS 表示用発注分類CD"
	xSql = xSql & ",[M_発注分類].[発注分類名称] + '（' + [M_店舗].[店舗名称] + '）' AS 表示用発注分類名称"
	xSql = xSql & ",1 AS 業態店舗区分"
	xSql = xSql & " FROM [M_発注分類] WITH(NOLOCK)"
    xSql = xSql & "   INNER JOIN [M_店舗] WITH(NOLOCK)"
    xSql = xSql & "           ON [M_発注分類].[企業CD] = [M_店舗].[企業CD] "
    xSql = xSql & "          AND [M_発注分類].[店舗CD] = [M_店舗].[店舗CD] "
	If (CInt(vintMode) = 0 And (Trim(Session("wk_ComType")) = CON_TENPO)) Then
		'店舗ユーザ
		xSql = xSql & " WHERE [企業CD] = ?"
		xSql = xSql & " AND [店舗CD] = ?"
		Call xParameterList.AddNumeric(Trim(Session("wk_ComCd")), 8, 0)	'企業CD…Numeric(8, 0)
		Call xParameterList.AddNumeric(Trim(Session("wk_BrcCd")), 4, 0)	'店舗CD…Numeric(4, 0)
	Else
		xSql = xSql & " WHERE EXISTS "
		xSql = xSql & "(SELECT * FROM ("
		xSql = xSql & cfGetSelectedTenpoSubQuery_Param(vintMode, vlngLogonKigyoCd, vstrLogonUserId, vintTenpoKubun, vstrKitenDay, vlngSelKigyoCd, vstrSelTenpo, rParameterList)
		xSql = xSql & ") AS WK_店舗"
		If InStr("," & vstrSelTenpo & ",", ",0,") > 0 And vstrSelTenpo <> "0" Then
			'業態選択あり＋店舗選択なし
			xSql = xSql & " INNER JOIN [M_店舗] WITH(NOLOCK)"
			xSql = xSql & " ON [M_店舗].[企業CD] = WK_店舗.企業CD"
			xSql = xSql & " AND [M_店舗].[店舗CD] = WK_店舗.店舗CD"
			xSql = xSql & " AND [M_店舗].[店舗CD] = ?"
			Call xParameterList.AddNumeric(vstrSelGyotai, 4, 0)	'業態CD…Numeric(4, 0)
		End If
		xSql = xSql & " WHERE WK_店舗.企業CD = [M_発注分類].[企業CD]"
		xSql = xSql & " AND WK_店舗.店舗CD = [M_発注分類].[店舗CD]"
		xSql = xSql & ")"
	End If
	xSql = xSql & ") AS TMP"

    xSql = xSql & " WHERE TMP.[発注分類CD] BETWEEN ? AND ?"
    Call rParameterList.AddNumeric(vstrCodeFrom, 4, 0)  '発注分類CD…Numeric(4, 0)
    Call rParameterList.AddNumeric(vstrCodeTo, 4, 0)    '発注分類CD…Numeric(4, 0)
    If vstrName <> "" Then
        xSql = xSql & " AND TMP.[発注分類名称] LIKE ?"
        Call rParameterList.AddVarchar("%" & vstrName & "%", 20)    '発注分類名称…Varchar(20)
    End If

	xSql = xSql & " ORDER BY"
	xSql = xSql & " [業態店舗区分]"
	xSql = xSql & ",[業態CD]"
	xSql = xSql & ",[店舗CD]"
	xSql = xSql & ",[表示用発注分類CD]"
	xSql = xSql & ",[表示用発注分類名称]"


    cfGetHacchuBunruiTenpo_tmfk20_ListQuery_Param = xSql
    
End Function
%>
