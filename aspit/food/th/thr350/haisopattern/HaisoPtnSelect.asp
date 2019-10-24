<!-- HaisoPtnSelect.asp -->

<%
'************************************************************************
'*  モジュール名	: HaisoPtnSelect.asp
'*  機能概要		: 配送ﾊﾟﾀｰﾝセレクト共通処理
'*  備考			: 
'*  更新履歴		: Rev 11.10.14 新規作成 By 高木
'************************************************************************
%>

<%
Function cfIsExsistHaisoPtnList(xintMode, xstrLogonKigyoCd, xstrLogonUserId, xintTenpoKbn, xstrKitenDay, xDbConnectFlag)
'************************************************************************
'*  関数名		: Function cfIsExsistHaisoPtnList()
'*  機能概要	: 配送ﾊﾟﾀｰﾝリストデータの存在チェック
'*  引数		: xintMode	       : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR
'*				: xstrLogonKigyoCd : ログオン企業CD
'*				: xstrLogonUserId  : ログオンユーザID
'*      　　　	: xintTenpoKbn     : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て
'*      　　　	: xstrKitenDay     : 基点日
'*      　　　	: xDbConnectFlag   : DB接続フラグ
'*  戻り値		: True:存在する False:存在しない
'*  備考		: 
'*  更新履歴	: Rev 11.10.14 新規作成 By 高木
'************************************************************************
	Dim xSql
	Dim xTempTbl()
	Dim xTempCnt
	
	cfIsExsistHaisoPtnList = False
	
	xSql = ""
	xSql = xSql & "SELECT TOP 1 M_仕入先配送ﾊﾟﾀｰﾝ.*"
	xSql = xSql & "  FROM M_仕入先配送ﾊﾟﾀｰﾝ"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       (" & cfGetSelectedTenpoSubQuery(xintMode, xstrLogonKigyoCd, xstrLogonUserId, xintTenpoKbn, xstrKitenDay, 0, 0)
	xSql = xSql & "       ) WK_企業"
	xSql = xSql & "    ON M_仕入先配送ﾊﾟﾀｰﾝ.企業CD = WK_企業.企業CD"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, xDbConnectFlag)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "cfIsExsistHaisoPtnList(DaiBunruiSelect.asp):" & err.Description & "【SQL】" & xSql, "Error", "selectbox")
			Exit Function
		Case SQL_SUCCESS
			cfIsExsistHaisoPtnList = True
	End Select
	
End Function
%>
