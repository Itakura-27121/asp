<!-- FCOwnerSelect.asp -->

<%
'************************************************************************
'*  モジュール名	: FCOwnerSelect.asp
'*  機能概要		: FCｵｰﾅｰ セレクト共通処理
'*  備考			: 
'*  更新履歴		: Rev 11.10.13 新規作成 By 高木
'************************************************************************
%>

<%
''Function cfIsExsistFCOwnerList(xintMode, xstrLogonKigyoCd, xstrLogonUserId, xintTenpoKbn, xstrKitenDay, xTenpoTankaFlg, xDbConnectFlag)
Function cfIsExsistFCOwnerList(xintMode, xstrLogonKigyoCd, xstrLogonUserId, xintTenpoKbn, xstrKitenDay, xDbConnectFlag)
'************************************************************************
'*  関数名		: Function cfIsExsistFCOwnerList()
'*  機能概要	: FCｵｰﾅｰリストデータの存在チェック
'*  引数		: xintMode	       : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR
'*				: xstrLogonKigyoCd : ログオン企業CD
'*				: xstrLogonUserId  : ログオンユーザID
'*      　　　	: xintTenpoKbn     : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て
'*      　　　	: xstrKitenDay     : 基点日
'''*      　　　	: xTenpoTankaFlg   : 店舗単価適用ﾌﾗｸﾞ（0:適用しない、1:適用する、9:全て）
'*      　　　	: xDbConnectFlag   : DB接続フラグ
'*  戻り値		: True:存在する False:存在しない
'*  備考		: 
'*  更新履歴	: Rev 11.10.13 新規作成 By 高木
'************************************************************************
	Dim xSql
	Dim xTempTbl()
	Dim xTempCnt
	
	cfIsExsistFCOwnerList = False
	
	xSql = ""
	xSql = xSql & "SELECT TOP 1 WK_FC.*"
	xSql = xSql & "  FROM ("
	xSql = xSql & "		   SELECT * FROM M_店舗 WHERE 企業CD = " & xstrLogonKigyoCd & " AND FCｵｰﾅｰ企業CD > 0"
''	Select Case xTenpoTankaFlg
''		Case "0"  '店舗単価適用しない
''			xSql = xSql & " AND FC区分 = 0"
''		Case "1"  '店舗単価適用する
''			xSql = xSql & " AND FC区分 = 1"
''		Case else '全て
''	End Select
	xSql = xSql & "       ) WK_FC"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       (" & cfGetSelectedTenpoSubQuery(xintMode, xstrLogonKigyoCd, xstrLogonUserId, xintTenpoKbn, xstrKitenDay, 0, 0)
	xSql = xSql & "       ) WK_企業"
	xSql = xSql & "    ON WK_FC.企業CD = WK_企業.企業CD"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, xDbConnectFlag)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "cfIsExsistFCOwnerList(cfIsExsistFCOwnerList.asp):" & err.Description & "【SQL】" & xSql, "Error", "selectbox")
			Exit Function
		Case SQL_SUCCESS
			cfIsExsistFCOwnerList = True
	End Select
	
End Function
%>
