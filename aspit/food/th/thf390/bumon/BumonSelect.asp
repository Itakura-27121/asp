<!-- Rev 11.9.7 BumonSelect.asp -->

<%
'************************************************************************
'*  モジュール名	: BumonSelect.asp
'*  機能概要		: 部門セレクト共通処理
'*  備考			: iPad/iPhone用
'*  更新履歴		: Rev 12.10.22 新規作成 by tamura
'************************************************************************
%>

<%
Function afIsExsistBumonList(xintMode, xstrLogonKigyoCd, xstrLogonTenpoIndex, xstrLogonUserId, xintTenpoKbn, xstrKitenDay, xDbConnectFlag)
'************************************************************************
'*  関数名		: Function cfIsExsistBumonList()
'*  機能概要	: 部門リストデータの存在チェック
'*  引数		: xintMode	          : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR
'*				: xstrLogonKigyoCd    : ログオン企業CD
'*				: xstrLogonTenpoIndex : 選択店舗Index(0:全店舗)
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
	
	afIsExsistBumonList = False
	
	xSql = ""
	xSql = xSql & "SELECT TOP 1 M_部門.*"
	xSql = xSql & "  FROM M_部門"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       (" & cfGetSelectedTenpoSubQuery(xintMode, xstrLogonKigyoCd, xstrLogonUserId, xintTenpoKbn, xstrKitenDay, 0, xstrLogonTenpoIndex)
	xSql = xSql & "       ) WK_企業"
	xSql = xSql & "    ON M_部門.企業CD = WK_企業.企業CD"
	xSql = xSql & "   AND M_部門.店舗CD = WK_企業.店舗CD"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, xDbConnectFlag)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "cfIsExsistBumonList(BumonSelect.asp):" & err.Description & "【SQL】" & xSql, "Error", "selectbox")
			Exit Function
		Case SQL_SUCCESS
			afIsExsistBumonList = True
	End Select
	
End Function
%>
