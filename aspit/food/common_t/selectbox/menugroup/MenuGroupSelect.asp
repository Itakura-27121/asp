<!-- Rev 11.6.20 MenuGroupSelect.asp -->

<%
'************************************************************************
'*  モジュール名	: MenuGroupSelect.asp
'*  機能概要		: メニューグループセレクト共通処理
'*  備考			: 
'*  更新履歴		: Rev 11.6.20 新規作成 By 鈴木
'************************************************************************
%>


<%
Function cfIsExsistMenuGroupList(xintMode, xstrLogonKigyoCd, xstrLogonUserId, xintTenpoKbn, xstrKitenDay, xintGyotaiCode, xDbConnectFlag)
'************************************************************************
'*  関数名		: Function cfIsExsistBushoList()
'*  機能概要	: メニューグループリストデータの存在チェック
'*  引数		: xintMode	       : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR
'*				: xstrLogonKigyoCd : ログオン企業CD
'*				: xstrLogonUserId  : ログオンユーザID
'*      　　　	: xintTenpoKbn     : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て
'*      　　　	: xstrKitenDay     : 基点日
'*				: xintGyotaiCode   : 業態CD(店舗ユーザの場合に自業態CDを渡す)
'*      　　　	: xDbConnectFlag   : DB接続フラグ
'*  戻り値		: True:存在する False:存在しない
'*  備考		: 
'*  更新履歴	: Rev 11.6.20 新規作成 By 鈴木
'************************************************************************
	Dim xSql
	Dim xTempTbl()
	Dim xTempCnt
	
	cfIsExsistMenuGroupList = False
	
	xSql = ""
	xSql = xSql & "SELECT TOP 1 M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.*"
	xSql = xSql & "  FROM M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       (" & cfGetSelectedTenpoSubQuery(xintMode, xstrLogonKigyoCd, xstrLogonUserId, xintTenpoKbn, xstrKitenDay, 0, 0)
	xSql = xSql & "       ) WK_企業"
	xSql = xSql & "    ON M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.企業CD = WK_企業.企業CD"
	If xintGyotaiCode <> 0 Then
		xSql = xSql & " WHERE M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.業態CD = " & xintGyotaiCode
	End If
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, xDbConnectFlag)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "cfIsExsistMenuGroupList(MenuGroupSelect.asp):" & err.Description & "【SQL】" & xSql, "Error", "selectbox")
			Exit Function
		Case SQL_SUCCESS
			cfIsExsistMenuGroupList = True
	End Select
	
End Function
%>
