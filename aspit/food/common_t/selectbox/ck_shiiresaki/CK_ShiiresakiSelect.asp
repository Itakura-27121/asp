<!-- CK_ShiiresakiSelect.asp -->

<%
'************************************************************************
'*  モジュール名	: CK_ShiiresakiSelect.asp
'*  機能概要		: 仕入先セレクト共通処理
'*  備考			: 
'*  更新履歴		: Rev 11.11.16 新規作成 By 高木
'************************************************************************
%>

<%
Function cfIsExsistCK_ShiiresakiList(xintMode, xstrLogonKigyoCd, xstrLogonTenpoCd, xstrLogonUserId, xintKigyoKbn, xintTenpoKbn, xstrKitenDay, xDbConnectFlag)
'************************************************************************
'*  関数名		: Function cfIsExsistCK_ShiiresakiList()
'*  機能概要	: 仕入先リストデータの存在チェック
'*  引数		: xintMode	       : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR
'*				: xstrLogonKigyoCd : ログオン企業CD
'*				: xstrLogonTenpoCd : ログオン店舗CD
'*				: xstrLogonUserId  : ログオンユーザID
'*				: xintKigyoKbn     : 企業区分
'*      　　　	: xintTenpoKbn     : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て
'*      　　　	: xstrKitenDay     : 基点日
'*      　　　	: xDbConnectFlag   : DB接続フラグ
'*  戻り値		: True:存在する False:存在しない
'*  備考		: 
'*  更新履歴	: Rev 11.11.16 新規作成 By 高木
'************************************************************************
	Dim xSql
	Dim xTempTbl()
	Dim xTempCnt
	
	cfIsExsistCK_ShiiresakiList = False
	
	xSql = ""
	xSql = xSql & "SELECT TOP 1 M_取引設定.*"
	xSql = xSql & "  FROM M_取引設定"
	xSql = xSql & " INNER JOIN M_仕入先"
	xSql = xSql & "    ON M_取引設定.仕入先CD = M_仕入先.仕入先CD"
''	xSql = xSql & " INNER JOIN"
''	xSql = xSql & "       (" & cfGetSelectedTenpoSubQuery(xintMode, xstrLogonKigyoCd, xstrLogonUserId, xintTenpoKbn, xstrKitenDay, 0, 0)
''	xSql = xSql & "       ) WK_企業"
''	xSql = xSql & "    ON M_取引設定.企業CD = WK_企業.企業CD"
	xSql = xSql & " INNER JOIN M_食材在庫情報_卸"
	xSql = xSql & "    ON M_取引設定.企業CD = M_食材在庫情報_卸.企業CD"
	xSql = xSql & "   AND M_取引設定.仕入先CD = M_食材在庫情報_卸.業者CD"
	If xintKigyoKbn = 4 Then
	'--- 店舗
		xSql = xSql & " INNER JOIN M_店舗仕入先選択"
		xSql = xSql & "    ON M_取引設定.企業CD = M_店舗仕入先選択.企業CD"
		xSql = xSql & "   AND M_取引設定.仕入先CD = M_店舗仕入先選択.仕入先CD"
	End If
	xSql = xSql & " WHERE M_取引設定.企業CD = " & xstrLogonKigyoCd
	If xintKigyoKbn = 4 Then
	'--- 店舗
		xSql = xSql & "    AND M_店舗仕入先選択.店舗CD = " & xstrLogonTenpoCd
	End If
	xSql = xSql & "   AND M_取引設定.卸在庫管理使用区分 = 1"
	xSql = xSql & "   AND M_食材在庫情報_卸.在庫管理区分1 <> 0"

	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, xDbConnectFlag)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "cfIsExsistCK_ShiiresakiList(CK_ShiiresakiSelect.asp):" & err.Description & "【SQL】" & xSql, "Error", "selectbox")
			Exit Function
		Case SQL_DATA_NONE
			Exit Function
	End Select
	cfIsExsistCK_ShiiresakiList = True	
End Function
%>
