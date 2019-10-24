<!-- DaiChuBunruiSelect.asp -->

<%
'************************************************************************
'*  モジュール名	: DaiChuBunruiSelect.asp
'*  機能概要		: 食材分類セレクト共通処理
'*  備考			: 
'*  更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'************************************************************************

Function afIsExistDaiChuBunruiList(xintMode, xstrLogonKigyoCd, xstrLogonUserId, xintTenpoKbn, xstrKitenDay, xDbConnectFlag)
'************************************************************************
'*	関数名			: Function afIsExistDaiChuBunruiList
'*	機能概要		: 食材分類リストデータの存在チェック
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
	
	afIsExistDaiChuBunruiList = False
	
	xSql = ""
	xSql = xSql & "SELECT TOP 1 M_食材分類.*"
	xSql = xSql & "  FROM "
	xSql = xSql & "(SELECT TOP 1 企業CD FROM M_大分類"
	xSql = xSql & " WHERE EXISTS "
	xSql = xSql & "(SELECT * FROM (" & cfGetSelectedTenpoSubQuery(xintMode, xstrLogonKigyoCd, xstrLogonUserId, xintTenpoKbn, xstrKitenDay, 0, 0) & ") AS WK_企業"
	xSql = xSql & " WHERE WK_企業.企業CD = M_大分類.企業CD"
	xSql = xSql & ")"
	xSql = xSql & " UNION"
	xSql = xSql & " SELECT TOP 1 企業CD FROM M_中分類"
	xSql = xSql & " WHERE EXISTS "
	xSql = xSql & "(SELECT * FROM (" & cfGetSelectedTenpoSubQuery(xintMode, xstrLogonKigyoCd, xstrLogonUserId, xintTenpoKbn, xstrKitenDay, 0, 0) & ") AS WK_企業"
	xSql = xSql & " WHERE WK_企業.企業CD = M_中分類.企業CD"
	xSql = xSql & ")"
	xSql = xSql & ") AS M_食材分類"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, xDbConnectFlag)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afIsExistDaiChuBunruiList(DaiChuBunruiSelect.asp):" & err.Description & "【SQL】" & xSql, "Error", "selectbox")
			Exit Function
		Case SQL_SUCCESS
			afIsExistDaiChuBunruiList = True
	End Select
	
End Function
%>
