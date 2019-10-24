<!-- Rev 11.9.7 HacchuBunruiSelect.asp -->

<%
'************************************************************************
'*  モジュール名	: HacchuBunruiSelect.asp
'*  機能概要		: 発注分類セレクト共通処理
'*  備考			: 
'*  更新履歴		: Rev 12.10.22 新規作成 by tamura
'************************************************************************
%>

<%
Function afIsExsistHacchuBunruiList(xintMode, xstrLogonKigyoCd, xstrLogonTenpoIndex, xstrLogonUserId, xintTenpoKbn, xstrKitenDay, xDbConnectFlag)
'************************************************************************
'*  関数名		: Function afIsExsistHacchuBunruiList()
'*  機能概要	: 発注分類リストデータの存在チェック
'*  引数		: xintMode	          : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR
'*				: xstrLogonKigyoCd    : ログオン企業CD
'*				: xstrLogonTenpoIndex : 選択店舗CD(0:全店舗)
'*				: xstrLogonUserId     : ログオンユーザID
'*      　　　	: xintTenpoKbn        : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て
'*      　　　	: xstrKitenDay        : 基点日
'*      　　　	: xDbConnectFlag      : DB接続フラグ
'*  戻り値		: True:存在する False:存在しない
'*  備考		: 
'*  更新履歴	: Rev 12.10.22 新規作成 by tamura
'************************************************************************
	Dim xSql
	Dim xTempTbl()
	Dim xTempCnt
	
	afIsExsistHacchuBunruiList = False
	
	xSql = ""
	xSql = xSql & "SELECT TOP 1 M_発注分類.*"
	xSql = xSql & "  FROM M_発注分類"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       (" & cfGetSelectedTenpoSubQuery(xintMode, xstrLogonKigyoCd, xstrLogonUserId, xintTenpoKbn, xstrKitenDay, 0, xstrLogonTenpoIndex)
	xSql = xSql & "       ) WK_企業"
	xSql = xSql & "    ON M_発注分類.企業CD = WK_企業.企業CD"
	xSql = xSql & "   AND M_発注分類.店舗CD = WK_企業.店舗CD"
	xSql = xSql & " UNION "
	xSql = xSql & "SELECT TOP 1 M_業態発注分類.*"
	xSql = xSql & "  FROM M_業態発注分類"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       (SELECT WK_企業.企業CD"
	xSql = xSql & "             , M_店舗.業態CD"
	xSql = xSql & "          FROM (" & cfGetSelectedTenpoSubQuery(xintMode, xstrLogonKigyoCd, xstrLogonUserId, xintTenpoKbn, xstrKitenDay, 0, xstrLogonTenpoIndex)
	xSql = xSql & "               ) WK_企業"
	xSql = xSql & "         INNER JOIN M_店舗"
	xSql = xSql & "            ON WK_企業.企業CD = M_店舗.企業CD"
	xSql = xSql & "           AND WK_企業.店舗CD = M_店舗.店舗CD"
	xSql = xSql & "         GROUP BY WK_企業.企業CD"
	xSql = xSql & "                , M_店舗.業態CD"
	xSql = xSql & "       ) WK_店舗"
	xSql = xSql & "    ON M_業態発注分類.企業CD = WK_店舗.企業CD"
	xSql = xSql & "   AND M_業態発注分類.業態CD = WK_店舗.業態CD"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, xDbConnectFlag)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afIsExsistHacchuBunruiList(HacchuBunruiSelect.asp):" & err.Description & "【SQL】" & xSql, "Error", "selectbox")
			Exit Function
		Case SQL_DATA_NONE
			Exit Function
		Case SQL_SUCCESS
			afIsExsistHacchuBunruiList = True
	End Select
	
End Function
%>
