<!-- CK_EigyosyoSelect.asp -->

<%
'************************************************************************
'*  モジュール名	: CK_EigyosyoSelect.asp
'*  機能概要		: 営業所セレクト共通処理
'*  備考			: 
'*  更新履歴		: Rev 11.11.17 新規作成 By 高木
'************************************************************************
%>

<%
Function cfIsExsistCK_EigyosyoList(xintMode, xstrLogonKigyoCd, xstrLogonTenpoCd, xstrLogonUserId, xintKigyoKbn, xintTenpoKbn, xstrKitenDay, xDbConnectFlag)
'************************************************************************
'*  関数名		: Function cfIsExsistCK_EigyosyoList()
'*  機能概要	: 営業所リストデータの存在チェック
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
	
	cfIsExsistCK_EigyosyoList = False
	xSql = ""

	If Cstr(xintKigyoKbn) = CON_SIIRE Then		
	'--- 仕入先ﾛｸﾞｲﾝ時
		xSql = xSql & " SELECT TOP 1 M_仕入先営業所.*"
		xSql = xSql & " FROM"
		xSql = xSql & "		M_仕入先営業所"
		xSql = xSql & " WHERE"
		xSql = xSql & "			仕入先CD = " & Session("WK_ComCd")
''		xSql = xSql & "		AND 営業所CD = " & Session("WK_BrcCd")

	Else
	'--- 企業本部・店舗ﾛｸﾞｲﾝ時
		xSql = xSql & " SELECT TOP 1 M_仕入先営業所設定.*"
		xSql = xSql & " FROM"
		xSql = xSql & "     M_仕入先営業所設定"
		xSql = xSql & "     INNER JOIN"
		xSql = xSql & "     M_仕入先営業所"
		xSql = xSql & "     ON"
		xSql = xSql & "         M_仕入先営業所設定.仕入先CD = M_仕入先営業所.仕入先CD"
		xSql = xSql & "     AND M_仕入先営業所設定.営業所CD = M_仕入先営業所.営業所CD"
		If Cstr(xintKigyoKbn) = CON_TENPO Then
		'--- 企業店舗ログイン時
			xSql = xSql & "     INNER JOIN"
			xSql = xSql & "     M_店舗仕入先選択"
			xSql = xSql & "     ON"
			xSql = xSql & "         M_仕入先営業所設定.企業CD = M_店舗仕入先選択.企業CD"
			xSql = xSql & "     AND M_仕入先営業所設定.仕入先CD = M_店舗仕入先選択.仕入先CD"
		End If
		xSql = xSql & " WHERE"
		xSql = xSql & "         M_仕入先営業所設定.企業CD = " & Session("WK_ComCd")
		If Cstr(xintKigyoKbn) = CON_TENPO Then
		'--- 企業店舗ログイン時
			xSql = xSql & " AND M_店舗仕入先選択.店舗CD = " & Session("WK_BrcCd")
		End If
	End If

	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, xDbConnectFlag)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "cfIsExsistCK_EigyosyoList(CK_EigyosyoSelect.asp):" & err.Description & "【SQL】" & xSql, "Error", "CK_EigyosyoSelect")
			Exit Function
	End Select
	cfIsExsistCK_EigyosyoList = True
	
End Function
%>
