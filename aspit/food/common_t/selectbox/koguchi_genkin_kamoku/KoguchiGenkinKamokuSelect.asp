<!-- Rev 12.12.19 KoguchiGenkinKamokuSelect.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: KoguchiGenkinKamokuSelect.asp
'*	機能概要		: 小口現金科目セレクト共通処理
'*	備考			: 
'*	更新履歴		: Rev 12.12.19 No.12_029 [標準対応] 小口現金管理 by 吉村
'************************************************************************


Function cfIsExsistKoguchiGenkinKamokuList(xintMode, xstrLogonKigyoCd, xstrLogonUserId, xintTenpoKbn, xstrKitenDay, xDbConnectFlag)
'************************************************************************
'*	関数名			: Function cfIsExsistBusho2List
'*	機能概要		: 小口現金科目リストデータの存在チェック
'*	引数			: xintMode         :0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR(IN)
'*					: xstrLogonKigyoCd :ログオン企業CD(IN)
'*					: xstrLogonUserId  :ログオンユーザID(IN)
'*					: xintTenpoKbn     :0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て(IN)
'*					: xstrKitenDay     :基点日(IN)
'*					: xDbConnectFlag   :DB接続フラグ(IN)
'*	戻り値			: True:存在する False:存在しない
'*	備考			:
'*	更新履歴		: Rev 12.12.19 No.12_029 [標準対応] 小口現金管理 by 吉村
'************************************************************************
	Dim xSql
	Dim xTempTbl()
	Dim xTempCnt
	
	cfIsExsistKoguchiGenkinKamokuList = False
	
	xSql = "SELECT"
	xSql = xSql & " [科目CD]"
	xSql = xSql & ",CAST([科目CD] AS VARCHAR) + ':' + [科目名称]"
	xSql = xSql & " FROM [M_小口現金科目]"
	'WHERE句
	xSql = xSql & " WHERE EXISTS ("
	xSql = xSql & " SELECT * FROM ("
	xSql = xSql & cfGetSelectedTenpoSubQuery(xintMode, xstrLogonKigyoCd, xstrLogonUserId, xintTenpoKbn, xstrKitenDay, 0, 0)
	xSql = xSql & ") TMP_店舗"
	xSql = xSql & " WHERE TMP_店舗.企業CD = [M_小口現金科目].[企業CD]"
	xSql = xSql & ")"
	xSql = xSql & " AND [小口区分] = 1"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, xDbConnectFlag)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "cfIsExsistKoguchiGenkinKamokuList(KoguchiGenkinKamokuSelect.asp):" & err.Description & "【SQL】" & xSql, "Error", "selectbox")
			Exit Function
		Case SQL_SUCCESS
			cfIsExsistKoguchiGenkinKamokuList = True
	End Select
	
End Function
%>
