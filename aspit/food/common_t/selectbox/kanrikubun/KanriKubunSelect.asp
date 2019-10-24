<!-- Rev 11.9.7 KanriKubunSelect.asp -->

<%
'************************************************************************
'*  モジュール名	: KanriKubunSelect.asp
'*  機能概要		: 管理区分セレクト共通処理
'*  備考			: 
'*  更新履歴		: Rev 11.12.5 No.303 新勤怠管理 by 吉村
'************************************************************************
%>

<%
Function cfIsExsistKanriKubunList(xintMode, xstrLogonKigyoCd, xstrLogonTenpoIndex, xstrLogonUserId, xintTenpoKbn, xstrKitenDay, xDbConnectFlag)
'************************************************************************
'*	関数名			: Function cfIsExsistKanriKubunList()
'*	機能概要		: 管理区分リストデータの存在チェック
'*	引数			: xintMode	          : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR
'*					: xstrLogonKigyoCd    : ログオン企業CD
'*					: xstrLogonTenpoIndex : 選択店舗Index(0:全店舗)
'*					: xstrLogonUserId     : ログオンユーザID
'*					: xintTenpoKbn        : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て
'*					: xstrKitenDay        : 基点日
'*					: xDbConnectFlag      : DB接続フラグ
'*  戻り値			: True:存在する False:存在しない
'*	備考			:
'*	更新履歴		: Rev 11.12.5 No.303 新勤怠管理 by 吉村
'************************************************************************
	Dim xSql
	Dim xTempTbl()
	Dim xTempCnt
	
	cfIsExsistKanriKubunList = False
	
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
			Call csOutputLogTxt(err.number, "cfIsExsistKanriKubunList(KanriKubunSelect.asp):" & err.Description & "【SQL】" & xSql, "Error", "selectbox")
			Exit Function
		Case SQL_SUCCESS
			cfIsExsistKanriKubunList = True
	End Select
	
End Function
%>
