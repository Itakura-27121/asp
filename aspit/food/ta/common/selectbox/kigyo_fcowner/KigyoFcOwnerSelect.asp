<!-- Rev 13.1.18 KigyoFcOwnerSelect.asp -->

<%
'************************************************************************
'*  モジュール名　　: KigyoFcOwnerSelect.asp
'*  機能概要　　　　: FCｵｰﾅｰ企業セレクト共通処理
'*  備考　　　　　　: 
'*  更新履歴　　　　: Rev 13.1.18 新規作成 by 神田
'************************************************************************
%>

<%
Function cfIsExsistKigyoFcOwnerList(xintMode, xstrLogonKigyoCd, xstrLogonUserId, xintTenpoKbn, xstrKitenDay, xDbConnectFlag)
'************************************************************************
'*  関数名　　　: Function cfIsExsistKigyoFcOwnerList()
'*  機能概要　　: FCｵｰﾅｰ企業リストデータの存在チェック
'*  引数　　　　: xintMode	       : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR
'*  　　　　　　: xstrLogonKigyoCd : ログオン企業CD
'*  　　　　　　: xstrLogonUserId  : ログオンユーザID
'*  　　　　　　: xintTenpoKbn     : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て
'*  　　　　　　: xstrKitenDay     : 基点日
'*  　　　　　　: xDbConnectFlag   : DB接続フラグ
'*  戻り値　　　: True:存在する False:存在しない
'*  備考　　　　: 
'*  更新履歴　　: Rev 13.1.18 新規作成 by 神田
'************************************************************************
	Dim xSql
	Dim xTempTbl()
	Dim xTempCnt
	
	cfIsExsistKigyoFcOwnerList = False

	Select Case CStr(xintMode)
		Case "1", "2", "3"
		'ジー・ザー・SVR時は、データ無しとみなす
			Exit Function
		Case "0"
			xSql = ""
			xSql = xSql & "SELECT TOP 1 M_店舗.店舗CD "
			xSql = xSql & "  FROM M_店舗 "
			xSql = xSql & " INNER JOIN "
			xSql = xSql & "       ( "
			xSql = xSql &           cfGetSelectedTenpoSubQuery(xintMode, xstrLogonKigyoCd, xstrLogonUserId, xintTenpoKbn, xstrKitenDay, 0, 0)
			xSql = xSql & "       ) WK_表示店舗 "
			xSql = xSql & "    ON M_店舗.企業CD = WK_表示店舗.企業CD "
			xSql = xSql & "   AND M_店舗.店舗CD = WK_表示店舗.店舗CD "
			xSql = xSql & " WHERE M_店舗.真FC区分 = 1 "
			xSql = xSql & "   AND ( (M_店舗.FCｵｰﾅｰ企業CD <> 0) "
			xSql = xSql & "        OR "
			xSql = xSql & "         (M_店舗.FCｵｰﾅｰ企業CD = 0 AND M_店舗.FCｻﾞｰ企業CD = 0) "
			xSql = xSql & "       ) "
			'SQL実行
			Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, xDbConnectFlag)
				Case SQL_NG
					Call csOutputLogTxt(err.number, "cfIsExsistKigyoFcOwnerList(KigyoFcOwnerSelect.asp):" & err.Description & "【SQL】" & xSql, "Error", "selectbox")
					Exit Function
				Case SQL_SUCCESS
					cfIsExsistKigyoFcOwnerList = True
			End Select
	End Select

End Function
%>
