<!-- Rev 11.6.20 MenuBumonSelect.asp -->

<%
'************************************************************************
'*  モジュール名	: MenuBumonSelect.asp
'*  機能概要		: ﾒﾆｭｰ部門セレクト共通処理
'*  備考			: 
'*  更新履歴		: Rev 11.6.20 新規作成 By 鈴木
'************************************************************************
%>

<%
Function cfIsExsistMenuBumonList(xintMode, xstrLogonKigyoCd, xstrLogonUserId, xintTenpoKbn, xstrKitenDay, xintGyotaiCode, xDbConnectFlag)
'************************************************************************
'*  関数名		: Function cfIsExsistMenuBumonList()
'*  機能概要	: ﾒﾆｭｰ部門リストデータの存在チェック
'*  引数		: xstrLogonKigyoCd : ログオン企業CD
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
	
	cfIsExsistMenuBumonList = False
	
	xSql = ""
	xSql = xSql & "SELECT TOP 1 M_ﾒﾆｭｰ部門.*"
	xSql = xSql & "  FROM M_ﾒﾆｭｰ部門"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       (" & cfGetSelectedTenpoSubQuery(xintMode, xstrLogonKigyoCd, xstrLogonUserId, xintTenpoKbn, xstrKitenDay, 0, 0)
	xSql = xSql & "       ) WK_企業"
	xSql = xSql & "    ON M_ﾒﾆｭｰ部門.企業CD = WK_企業.企業CD"
	If xintGyotaiCode <> 0 Then
		xSql = xSql & " WHERE M_ﾒﾆｭｰ部門.業態CD = " & xintGyotaiCode
	End If
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, xDbConnectFlag)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "cfIsExsistMenuBumonList(MenuBumonSelect.asp):" & err.Description & "【SQL】" & xSql, "Error", "selectbox")
			Exit Function
		Case SQL_SUCCESS
			cfIsExsistMenuBumonList = True
	End Select
	
End Function
%>
