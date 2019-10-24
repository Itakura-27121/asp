<!-- MenuGroupSelect.asp -->

<%
'************************************************************************
'*  モジュール名    : MenuGroupSelect.asp
'*  機能概要        : メニューグループセレクト共通処理
'*  備考            : 
'*  更新履歴        : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************


Function cfIsExistMenuGroupList_Param(ByVal vintMode, ByVal vlngLogonKigyoCd, ByVal vstrLogonUserId, ByVal vintTenpoKubun, ByVal vstrKitenDay, ByVal vblnLogFlg)
'************************************************************************
'*  関数名      : Function cfIsExistMenuGroupList_Param
'*  機能概要    : メニューグループリストデータの存在チェック
'*  引数        : ByVal vintMode               : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR(IN)
'*              : ByVal vlngLogonKigyoCd       : ログオン企業CD(IN)
'*              : ByVal vstrLogonUserId        : ログオンユーザID(IN)
'*              : ByVal vintTenpoKubun         : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て(IN)
'*              : ByVal vstrKitenDay           : 基点日(IN)
'*              : ByVal vblnLogFlg             : デバッグログ出力フラグ(True時のみデバッグログ出力)(IN)
'*  戻り値      : True:存在する False:存在しない
'*  備考        : 
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	cfIsExistMenuGroupList_Param = False
	
	Set xParameterList = New ParameterList
	xSql = "SELECT TOP 1"
	xSql = xSql & " *"
	xSql = xSql & " FROM [M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ]"
	xSql = xSql & " WHERE EXISTS"
	xSql = xSql & "(SELECT * FROM [M_店舗]"
	xSql = xSql & " WHERE [M_店舗].[企業CD] = [M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ].[企業CD]"
	xSql = xSql & " AND [M_店舗].[業態CD] = [M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ].[業態CD]"
	If CInt(vintMode) = 0 And (Trim(Session("wk_ComType")) = CON_TENPO) Then
		'店舗ユーザ
		xSql = xSql & " AND [M_店舗].[企業CD] = ?"
		xSql = xSql & " AND [M_店舗].[店舗CD] = ?"
		Call xParameterList.AddNumeric(Trim(Session("wk_ComCd")), 8, 0)	'企業CD…Numeric(8, 0)
		Call xParameterList.AddNumeric(Trim(Session("wk_BrcCd")), 4, 0)	'店舗CD…Numeric(4, 0)
	Else
		xSql = xSql & " AND EXISTS "
		xSql = xSql & "(SELECT * FROM ("
		xSql = xSql & cfGetSelectedTenpoSubQuery_Param(vintMode, vlngLogonKigyoCd, vstrLogonUserId, vintTenpoKubun, vstrKitenDay, "0", "0", xParameterList)
		xSql = xSql & ") AS WK_店舗"
		xSql = xSql & " WHERE WK_店舗.企業CD = [M_店舗].[企業CD]"
		xSql = xSql & " AND WK_店舗.店舗CD = [M_店舗].[店舗CD]"
		xSql = xSql & ")"
	End If
	xSql = xSql & ")"
	'SQL実行
	If cfIsExistData_Param(xSql, xParameterList, "cfIsExistMenuGroupList_Param(MenuGroupSelect.asp)", "selectbox_param", vblnLogFlg) = SQL_SUCCESS Then
		cfIsExistMenuGroupList_Param = True
	End If
	Set xParameterList = Nothing
	
End Function
%>
