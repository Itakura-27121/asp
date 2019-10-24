<!-- Rev 11.6.20 TenpoSelect.asp -->

<%
'************************************************************************
'*  モジュール名	: TenpoSelect.asp
'*  機能概要		: 店舗セレクト共通処理
'*  備考			: 
'*  更新履歴		: Rev 11.6.20 新規作成 By 鈴木
'************************************************************************
%>

<%
Function cfIsExsistTenpoList(xintMode, xstrLogonKigyoCd, xstrLogonUserId, xintTenpoKbn, xstrKitenDay, xDbConnectFlag)
'************************************************************************
'*  関数名		: Function cfIsExsistTenpoList()
'*  機能概要	: 店舗リストデータの存在チェック
'*  引数		: xintMode	       : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR
'*				: xstrLogonKigyoCd : ログオン企業CD
'*				: xstrLogonUserId  : ログオンユーザID
'*      　　　	: xintTenpoKbn     : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て
'*      　　　	: xstrKitenDay     : 基点日
'*      　　　	: xDbConnectFlag   : DB接続フラグ
'*  戻り値		: True:存在する False:存在しない
'*  備考		: 
'*  更新履歴	: Rev 11.6.20 新規作成 By 鈴木
'************************************************************************
	Dim xSql
	Dim xTempTbl()
	Dim xTempCnt
	
	cfIsExsistTenpoList = False
	
	xSql = ""
	xSql = xSql & cfGetSelectedTenpoSubQuery(xintMode, xstrLogonKigyoCd, xstrLogonUserId, xintTenpoKbn, xstrKitenDay, 0, 0)
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, xDbConnectFlag)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "cfIsExsistTenpoList(TenpoSelect.asp):" & err.Description & "【SQL】" & xSql, "Error", "selectbox")
			Exit Function
		Case SQL_SUCCESS
			cfIsExsistTenpoList = True
	End Select
	
End Function
%>


<%
Function cfGetLogonTenpoIndex(xintMode, xstrLogonKigyoCd, xstrLogonTenpoCd, xstrLogonUserId, xDbConnectFlag)
'************************************************************************
'*  関数名		: Function cfGetLogonTenpoIndex()
'*  機能概要	: 
'*  引数		: xintMode	       : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR
'*				: xstrLogonKigyoCd : ログオン企業CD
'*				: xstrLogonTenpoCd : ログオン店舗CD
'*				: xstrLogonUserId  : ログオンユーザID
'*      　　　	: xDbConnectFlag   : DB接続フラグ
'*  戻り値		: ログオン店舗のインデックス
'*  備考		: 
'*  更新履歴	: Rev 11.6.20 新規作成 By 鈴木
'*          	: Rev 12.1.24 cfGetSelTenpoIndexを呼出よう修正 By 西野
'************************************************************************
	Dim xSql
	Dim xTempTbl()
	Dim xTempCnt
	
	cfGetLogonTenpoIndex = ""
	
	cfGetLogonTenpoIndex = cfGetSelTenpoIndex(xintMode, xstrLogonKigyoCd, xstrLogonTenpoCd, xstrLogonUserId,xstrLogonKigyoCd,xDbConnectFlag)
	
End Function
%>

<%
Function cfGetSelTenpoIndex(xintMode, xstrLogonKigyoCd, xstrLogonTenpoCd, xstrLogonUserId, xstrSelKigyoCd, xDbConnectFlag)
'************************************************************************
'*  関数名		: Function cfGetLogonTenpoIndex()
'*  機能概要	: 
'*  引数		: xintMode	       : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR
'*				: xstrLogonKigyoCd : ログオン企業CD
'*				: xstrLogonTenpoCd : ログオン店舗CD
'*				: xstrLogonUserId  : ログオンユーザID
'*				: xstrSelKigyoCd   : 選択企業CD
'*      　　　	: xDbConnectFlag   : DB接続フラグ
'*  戻り値		: ログオン店舗のインデックス
'*  備考		: 通常ﾛｸﾞｲﾝ時以外で店舗ｲﾝﾃﾞｯｸｽを取得する必要がある場合は、こちらを使用すること
'*  更新履歴	: Rev 12.1.24 新規作成 By 西野
'************************************************************************
	Dim xSql
	Dim xTempTbl()
	Dim xTempCnt
	
	cfGetSelTenpoIndex = ""
	
	xSql = ""
	xSql = xSql & "SELECT 表示順"
	xSql = xSql & "  FROM " & cfGetTargetMasterTableName(xintMode) & " WK_TBL"
	xSql = xSql & " WHERE WK_TBL.ﾛｸﾞｵﾝ企業CD = " & xstrLogonKigyoCd
	If xintMode = 3 Then
		xSql = xSql & "   AND WK_TBL.ﾛｸﾞｵﾝﾕｰｻﾞID = '" & xstrLogonUserId & "'"
	End If
	xSql = xSql & "   AND WK_TBL.表示企業CD = " & xstrSelKigyoCd
	xSql = xSql & "   AND WK_TBL.表示店舗CD = " & xstrLogonTenpoCd
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, xDbConnectFlag)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "cfGetSelTenpoIndex(TenpoSelect.asp):" & err.Description & "【SQL】" & xSql, "Error", "selectbox")
			
		Case SQL_DATA_NONE
			
		Case SQL_SUCCESS
			cfGetSelTenpoIndex = Trim(CStr(xTempTbl(0,0)))
	End Select
	
End Function
%>


