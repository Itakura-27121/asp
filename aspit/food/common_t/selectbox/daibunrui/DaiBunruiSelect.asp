<!-- Rev 11.12.5 DaiBunruiSelect.asp -->

<%
'************************************************************************
'*  モジュール名	: DaiBunruiSelect.asp
'*  機能概要		: 大分類セレクト共通処理
'*  備考			: 
'*  更新履歴		: Rev 11.9.7 新規作成 By 神田
'************************************************************************
%>

<%
Function cfIsExsistDaiBunruiList(xintMode, xstrLogonKigyoCd, xstrLogonUserId, xintTenpoKbn, xstrKitenDay, xDbConnectFlag)
'************************************************************************
'*  関数名		: Function cfIsExsistDaiBunruiList()
'*  機能概要	: 大分類リストデータの存在チェック
'*  引数		: xintMode	       : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR
'*				: xstrLogonKigyoCd : ログオン企業CD
'*				: xstrLogonUserId  : ログオンユーザID
'*      　　　	: xintTenpoKbn     : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て
'*      　　　	: xstrKitenDay     : 基点日
'*      　　　	: xDbConnectFlag   : DB接続フラグ
'*  戻り値		: True:存在する False:存在しない
'*  備考		: 
'*  更新履歴	: Rev 11.9.7 新規作成 By 神田
'************************************************************************
	Dim xSql
	Dim xTempTbl()
	Dim xTempCnt
	
	cfIsExsistDaiBunruiList = False
	
	xSql = ""
	xSql = xSql & "SELECT TOP 1 M_大分類.*"
	xSql = xSql & "  FROM M_大分類"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       (" & cfGetSelectedTenpoSubQuery(xintMode, xstrLogonKigyoCd, xstrLogonUserId, xintTenpoKbn, xstrKitenDay, 0, 0)
	xSql = xSql & "       ) WK_企業"
	xSql = xSql & "    ON M_大分類.企業CD = WK_企業.企業CD"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, xDbConnectFlag)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "cfIsExsistDaiBunruiList(DaiBunruiSelect.asp):" & err.Description & "【SQL】" & xSql, "Error", "selectbox")
			Exit Function
		Case SQL_SUCCESS
			cfIsExsistDaiBunruiList = True
	End Select
	
End Function
%>

<%
Function cfIsExsistDaiBunruiList2(xintMode, xstrLogonKigyoCd, xstrLogonUserId, xintTenpoKbn, xstrKitenDay, xDbConnectFlag)
'************************************************************************
'*  関数名		: Function cfIsExsistDaiBunruiList2()
'*  機能概要	: 大分類リストデータの存在チェック
'*  引数		: xintMode	       : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR
'*				: xstrLogonKigyoCd : ログオン企業CD
'*				: xstrLogonUserId  : ログオンユーザID
'*      　　　	: xintTenpoKbn     : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て
'*      　　　	: xstrKitenDay     : 基点日
'*      　　　	: xDbConnectFlag   : DB接続フラグ
'*  戻り値		: True:存在する False:存在しない
'*  備考		: ※店舗選択テーブルとJOINしない場合の関数
'*  更新履歴	: Rev 11.12.5 新規作成 By 土井
'************************************************************************
	Dim xSql
	Dim xTempTbl()
	Dim xTempCnt
	
	cfIsExsistDaiBunruiList2 = False
	
	xSql = ""
	xSql = xSql & "SELECT TOP 1 M_大分類.*"
	xSql = xSql & "  FROM M_大分類"
	xSql = xSql & " INNER JOIN M_企業"
	xSql = xSql & "    ON M_大分類.企業CD = M_企業.企業CD"
	xSql = xSql & " WHERE M_企業.企業CD = " & Clng(Session("Wk_ComCd"))
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, xDbConnectFlag)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "cfIsExsistDaiBunruiList(DaiBunruiSelect.asp):" & err.Description & "【SQL】" & xSql, "Error", "selectbox")
			Exit Function
		Case SQL_SUCCESS, SQL_DATA_NONE
			cfIsExsistDaiBunruiList2 = True
	End Select
	
End Function
%>
