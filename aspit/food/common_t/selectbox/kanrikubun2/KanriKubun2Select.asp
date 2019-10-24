<!-- Rev 12.3.12 Busho2Select.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: KanriKubun2Select.asp
'*	機能概要		: 管理区分セレクト(企業識別なし版)共通処理
'*	備考			: 
'*	更新履歴		: Rev 12.3.12 企業識別なし版新規作成 by 吉村
'************************************************************************


Function cfIsExsistKanriKubunList(xintMode, xstrLogonKigyoCd, xstrLogonUserId, xintTenpoKbn, xstrKitenDay, xDbConnectFlag)
'************************************************************************
'*	関数名			: Function cfIsExsistBusho2List
'*	機能概要		: 管理区分リストデータの存在チェック
'*	引数			: xintMode         :0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR(IN)
'*					: xstrLogonKigyoCd :ログオン企業CD(IN)
'*					: xstrLogonUserId  :ログオンユーザID(IN)
'*					: xintTenpoKbn     :0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て(IN)
'*					: xstrKitenDay     :基点日(IN)
'*					: xDbConnectFlag   :DB接続フラグ(IN)
'*	戻り値			: True:存在する False:存在しない
'*	備考			:
'*	更新履歴		: Rev 12.3.12 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xTempTbl()
	Dim xTempCnt
	
	cfIsExsistKanriKubun2List = False
	
	xSql = ""
	xSql = xSql & "SELECT TOP 1 M_管理区分.*"
	xSql = xSql & "  FROM M_管理区分"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       (" & cfGetSelectedTenpoSubQuery(xintMode, xstrLogonKigyoCd, xstrLogonUserId, xintTenpoKbn, xstrKitenDay, 0, 0)
	xSql = xSql & "       ) WK_企業"
	xSql = xSql & "    ON M_管理区分.企業CD = WK_企業.企業CD"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, xDbConnectFlag)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "cfIsExsistKanriKubun2List(KanriKubunSelect.asp):" & err.Description & "【SQL】" & xSql, "Error", "selectbox")
			Exit Function
		Case SQL_SUCCESS
			cfIsExsistKanriKubun2List = True
	End Select
	
End Function
%>
