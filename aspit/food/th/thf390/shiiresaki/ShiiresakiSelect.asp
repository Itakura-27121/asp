<!-- Rev 11.10.14 ShiiresakiSelect.asp -->

<%
'************************************************************************
'*  モジュール名	: ShiiresakiSelect.asp
'*  機能概要		: 仕入先セレクト共通処理
'*  備考			: 
'*  更新履歴	    : Rev 12.10.22 新規作成 by tamura
'************************************************************************
%>

<%
Function afIsExsistShiiresakiList(xintMode, xstrLogonKigyoCd, xstrLogonUserId, xintTenpoKbn, xstrKitenDay, xDbConnectFlag)
'************************************************************************
'*  関数名		: Function cfIsExsistShiiresakiList()
'*  機能概要	: 仕入先リストデータの存在チェック
'*  引数		: xintMode	       : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR
'*				: xstrLogonKigyoCd : ログオン企業CD
'*				: xstrLogonUserId  : ログオンユーザID
'*      　　　	: xintTenpoKbn     : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て
'*      　　　	: xstrKitenDay     : 基点日
'*      　　　	: xDbConnectFlag   : DB接続フラグ
'*  戻り値		: True:存在する False:存在しない
'*  備考		: 
'*  更新履歴	: Rev 12.10.22 新規作成 by tamura
'************************************************************************
	Dim xSql
	Dim xTempTbl()
	Dim xTempCnt
	
	afIsExsistShiiresakiList = False
	
	xSql = ""
	xSql = xSql & "SELECT TOP 1 M_企業仕入先.*"
	xSql = xSql & "  FROM M_企業仕入先"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       (" & cfGetSelectedTenpoSubQuery(xintMode, xstrLogonKigyoCd, xstrLogonUserId, xintTenpoKbn, xstrKitenDay, 0, 0)
	xSql = xSql & "       ) WK_企業"
	xSql = xSql & "    ON M_企業仕入先.企業CD = WK_企業.企業CD"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, xDbConnectFlag)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "cfIsExsistShiiresakiList(DaiBunruiSelect.asp):" & err.Description & "【SQL】" & xSql, "Error", "selectbox")
			Exit Function
		Case SQL_SUCCESS
			afIsExsistShiiresakiList = True
	End Select
	
End Function
%>
