<!-- Rev 13.3.19 ExistsTenpoSelect.asp -->

<%
'************************************************************************
'*  モジュール名	: TenpoSelect.asp
'*  機能概要		: 店舗セレクト共通処理
'*  備考			: 
'*  更新履歴		: Rev 13.3.19 新規作成 by tamura
'************************************************************************
%>

<%
Function cfIsExsistExsistTenpoList(xintMode, xstrLogonKigyoCd, xstrLogonUserId, xintTenpoKbn, xstrKitenDay, xDbConnectFlag, xExistsTable,xExistsJoinSu)
'************************************************************************
'*  関数名		: Function cfIsExsistExsistTenpoList()
'*  機能概要	: 店舗リストデータの存在チェック
'*  引数		: xintMode	       : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR
'*				: xstrLogonKigyoCd : ログオン企業CD
'*				: xstrLogonUserId  : ログオンユーザID
'*      　　　	: xintTenpoKbn     : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て
'*      　　　	: xstrKitenDay     : 基点日
'*      　　　	: xDbConnectFlag   : DB接続フラグ
'*      　　　	: xExistsTable			 : 存在必須テーブル
'*      　　　	: xExistsJoinSu			 : 存在必須テーブルjoin数 (1:企業CD、2:企業CD、店舗CD)
'*  戻り値		: True:存在する False:存在しない
'*  備考		: 
'*  更新履歴	: Rev 13.3.19 新規作成 by tamura
'************************************************************************
	Dim xSql
	Dim xTempTbl()
	Dim xTempCnt
	
	cfIsExsistExsistTenpoList = False
	
	xSql = ""
	xSql = xSql & afGetSelectedTenpoSubQuery(xstrLogonKigyoCd,xintTenpoKbn,xstrKitenDay,xExistsTable,xExistsJoinSu)
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, xDbConnectFlag)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "cfIsExsistExsistTenpoList(TenpoSelect.asp):" & err.Description & "【SQL】" & xSql, "Error", "selectbox")
			Exit Function
		Case SQL_SUCCESS
			cfIsExsistExsistTenpoList = True
	End Select
	
End Function

Function afGetSelectedTenpoSubQuery(xstrLogonKigyoCd, xintTenpoKbn, xstrKitenDay,xExistsTable,xExistsJoinSu)
'************************************************************************
'*  関数名		: Function afGetSelectedTenpoSubQuery()
'*  機能概要	: 表示対象店舗セレクトのサブクエリを生成(通常)
'*				: xstrLogonKigyoCd       : ログオン企業CD
'*      　　　	: xintTenpoKbn           : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て
'*      　　　	: xstrKitenDay           : 基点日
'*      　　　	: xExistsTable			 : 存在必須テーブル
'*      　　　	: xExistsJoinSu			 : 存在必須テーブルjoin数 (1:企業CD、2:企業CD、店舗CD)
'*  戻り値		: SQL文字列
'*  備考		: 
'*  更新履歴	: Rev 13.3.19 新規作成 by tamura
'************************************************************************
	Dim xSql
	Dim xTableName
	
	xSql = ""
	xSql = xSql & "SELECT  top 1 M_店舗.企業CD"
	xSql = xSql & "     , M_店舗.店舗CD"
	xSql = xSql & "     , 店舗名称"
	xSql = xSql & "     , M_店舗.店舗CD"
	xSql = xSql & "  FROM M_店舗"
	xSql = xSql & " INNER JOIN "
	xSql = xSql & " (SELECT "
	select case xExistsJoinSu
		case "1"
			xSql = xSql & " 企業CD "
		case "2"			
			xSql = xSql & " 企業CD,店舗CD "
	end select
	xSql = xSql & " FROM " & xExistsTable 
	select case xExistsJoinSu
		case "1"
			xSql = xSql & " "
		case "2"			
			xSql = xSql & " GROUP BY 企業CD,店舗CD "
	end select
	xSql = xSql & " ) AS EXISTSTABLE"
	select case xExistsJoinSu
		case "1"
			xSql = xSql & "    ON M_店舗.企業CD=EXISTSTABLE.企業CD  "
		case "2"			
			xSql = xSql & "    ON M_店舗.企業CD=EXISTSTABLE.企業CD  "
			xSql = xSql & "    AND M_店舗.店舗CD=EXISTSTABLE.店舗CD  "
	end select
	
	xSql = xSql & "  LEFT JOIN M_店舗詳細"
	xSql = xSql & "    ON M_店舗.企業CD = M_店舗詳細.企業CD"
	xSql = xSql & "   AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	
	if xstrLogonKigyoCd <> "" then
		xSql = xSql & "  LEFT JOIN M_企業修正"
		xSql = xSql & "     ON M_店舗.企業CD = M_企業修正.企業CD"
		xSql = xSql & " WHERE M_店舗.企業CD = " & xstrLogonKigyoCd
		xSql = xSql & "   AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
		xSql = xSql & "             THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
		xSql = xSql & "             ELSE '9999/99/99' END) >= '" & xstrKitenDay & "'"
	else
		xSql = xSql & " WHERE (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
		xSql = xSql & "             THEN CONVERT(VARCHAR,DATEADD(MONTH,60,M_店舗詳細.aspitデータ終了日付),111) "
		xSql = xSql & "             ELSE '9999/99/99' END) >= '" & Format(Now(), "yyyy/mm/dd") & "'"
	end if
	Select Case CStr(xintTenpoKbn)
		Case "0" '店舗
			xSql = xSql & "   AND 店舗区分 = 0"
		Case "1" '店舗+本部
			xSql = xSql & "   AND 店舗区分 IN (0, 1)"
		Case "2" '店舗+配送
			xSql = xSql & "   AND 店舗区分 IN (0, 2)"
		Case "3" '本部+配送
			xSql = xSql & "   AND 店舗区分 IN (1, 2)"
		Case "4" '配送
			xSql = xSql & "   AND 店舗区分 = 2"
	End Select
	
	'生成SQLを返却
	afGetSelectedTenpoSubQuery = xSql
	
End Function
%>


