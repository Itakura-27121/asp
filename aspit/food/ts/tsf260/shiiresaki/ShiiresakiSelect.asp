<!-- ShiiresakiSelect.asp -->

<%
'************************************************************************
'*  モジュール名	: ShiiresakiSelect.asp
'*  機能概要		: 仕入先セレクト共通処理
'*  備考			: 
'*  更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'************************************************************************

Function afIsExistShiiresakiList(xintMode, xstrLogonKigyoCd, xstrLogonUserId, xintTenpoKbn, xstrKitenDay, xDbConnectFlag)
'************************************************************************
'*	関数名			: Function afIsExistShiiresakiList
'*	機能概要		: 仕入先リストデータの存在チェック
'*	引数			: xintMode	       : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR
'*					: xstrLogonKigyoCd : ログオン企業CD
'*					: xstrLogonUserId  : ログオンユーザID
'*					: xintTenpoKbn     : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て
'*					: xstrKitenDay     : 基点日
'*					: xDbConnectFlag   : DB接続フラグ
'*	戻り値			: True:存在する False:存在しない
'*	備考			:
'*	更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xTempTbl()
	Dim xTempCnt
	
	afIsExistShiiresakiList = False
	
	xSql = ""
	xSql = xSql & "SELECT TOP 1 M_企業仕入先.*"
	xSql = xSql & " FROM M_企業仕入先"
	xSql = xSql & " INNER JOIN M_店舗仕入先選択"
	xSql = xSql & " ON M_店舗仕入先選択.企業CD = M_企業仕入先.企業CD"
	xSql = xSql & " AND M_店舗仕入先選択.仕入先CD = M_企業仕入先.仕入先CD"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       (" & cfGetSelectedTenpoSubQuery(xintMode, xstrLogonKigyoCd, xstrLogonUserId, xintTenpoKbn, xstrKitenDay, 0, 0)
	xSql = xSql & "       ) WK_店舗"
	xSql = xSql & "    ON WK_店舗.企業CD = M_企業仕入先.企業CD"
	If (cfTryCInt(Right(Session("PROCID") ,1), 0) = 0 And (Trim(Session("wk_ComType")) = CON_TENPO)) Then
		'店舗ユーザ
		xSql = xSql & " AND WK_店舗.店舗CD = M_店舗仕入先選択.店舗CD"
	End If
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, xDbConnectFlag)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afIsExistShiiresakiList(ShiiresakiSelect.asp):" & err.Description & "【SQL】" & xSql, "Error", "selectbox")
			Exit Function
		Case SQL_SUCCESS
			afIsExistShiiresakiList = True
	End Select
	
End Function
%>
