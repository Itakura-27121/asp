<!-- MenuBumonSelect.asp -->

<%
'************************************************************************
'*  モジュール名    : MenuBumonSelect.asp
'*  機能概要        : メニュー部門セレクト共通処理
'*  備考            : 
'*  更新履歴        : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'*                  : Rev 16.2.4   業態店舗区分に区分値３を追加 by 吉村
'************************************************************************


Function cfIsExistMenuBumonList_Param(ByVal vintMode, ByVal vlngLogonKigyoCd, ByVal vstrLogonUserId, ByVal vintTenpoKubun, ByVal vstrKitenDay, ByVal vintGyotaiTenpoKubun, ByVal vblnLogFlg)
'************************************************************************
'*  関数名      : Function cfIsExistMenuBumonList_Param
'*  機能概要    : メニュー部門リストデータの存在チェック
'*  引数        : ByVal vintMode               : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR(IN)
'*              : ByVal vlngLogonKigyoCd       : ログオン企業CD(IN)
'*              : ByVal vstrLogonUserId        : ログオンユーザID(IN)
'*              : ByVal vintTenpoKubun         : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て(IN)
'*              : ByVal vstrKitenDay           : 基点日(IN)
'*              : ByVal vintGyotaiTenpoKubun   : 業態店舗区分（0:業態メニュー部門と店舗メニュー部門のUNION、1:業態メニュー部門、2:店舗メニュー部門、3:店舗メニュー使用か業態メニュー使用かを判断）(IN)
'*              : ByVal vblnLogFlg             : デバッグログ出力フラグ(True時のみデバッグログ出力)(IN)
'*  戻り値      : True:存在する False:存在しない
'*  備考        : 
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'*              : Rev 16.2.4   業態店舗区分に区分値３を追加 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	cfIsExistMenuBumonList_Param = False
	
	Set xParameterList = New ParameterList
	xSql = "SELECT TOP 1 * FROM "
	xSql = xSql & "("
	If CInt(vintGyotaiTenpoKubun) = G_CON_MENU_BUMON_SELECT_GYOTAI_TENPO_KUBUN_UNION Or CInt(vintGyotaiTenpoKubun) = G_CON_MENU_BUMON_SELECT_GYOTAI_TENPO_KUBUN_ANALYZE Or CInt(vintGyotaiTenpoKubun) = G_CON_MENU_BUMON_SELECT_GYOTAI_TENPO_KUBUN_GYOTAI Then
		xSql = xSql & "SELECT "
		xSql = xSql & " [M_ﾒﾆｭｰ部門].[ﾒﾆｭｰ部門CD]"
		xSql = xSql & " FROM [M_ﾒﾆｭｰ部門]"
		xSql = xSql & " WHERE EXISTS"
		xSql = xSql & "(SELECT * FROM [M_店舗]"
		xSql = xSql & " WHERE [M_店舗].[企業CD] = [M_ﾒﾆｭｰ部門].[企業CD]"
		xSql = xSql & " AND [M_店舗].[業態CD] = [M_ﾒﾆｭｰ部門].[業態CD]"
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
	End If
	If CInt(vintGyotaiTenpoKubun) = G_CON_MENU_BUMON_SELECT_GYOTAI_TENPO_KUBUN_UNION Or CInt(vintGyotaiTenpoKubun) = G_CON_MENU_BUMON_SELECT_GYOTAI_TENPO_KUBUN_ANALYZE Then
		xSql = xSql & " "
		xSql = xSql & "UNION"
		xSql = xSql & " "
	End If
	If CInt(vintGyotaiTenpoKubun) = G_CON_MENU_BUMON_SELECT_GYOTAI_TENPO_KUBUN_UNION Or CInt(vintGyotaiTenpoKubun) = G_CON_MENU_BUMON_SELECT_GYOTAI_TENPO_KUBUN_ANALYZE Or CInt(vintGyotaiTenpoKubun) = G_CON_MENU_BUMON_SELECT_GYOTAI_TENPO_KUBUN_TENPO Then
		xSql = xSql & "SELECT "
		xSql = xSql & " [M_店舗ﾒﾆｭｰ部門].[ﾒﾆｭｰ部門CD]"
		xSql = xSql & " FROM [M_店舗ﾒﾆｭｰ部門]"
		If CInt(vintMode) = 0 And (Trim(Session("wk_ComType")) = CON_TENPO) Then
			'店舗ユーザ
			xSql = xSql & " WHERE [M_店舗ﾒﾆｭｰ部門].[企業CD] = ?"
			xSql = xSql & " AND [M_店舗ﾒﾆｭｰ部門].[店舗CD] = ?"
			Call xParameterList.AddNumeric(Trim(Session("wk_ComCd")), 8, 0)	'企業CD…Numeric(8, 0)
			Call xParameterList.AddNumeric(Trim(Session("wk_BrcCd")), 4, 0)	'店舗CD…Numeric(4, 0)
		Else
			xSql = xSql & " WHERE EXISTS "
			xSql = xSql & "(SELECT * FROM ("
			xSql = xSql & cfGetSelectedTenpoSubQuery_Param(vintMode, vlngLogonKigyoCd, vstrLogonUserId, vintTenpoKubun, vstrKitenDay, "0", "0", xParameterList)
			xSql = xSql & ") AS WK_店舗"
			xSql = xSql & " WHERE WK_店舗.企業CD = [M_店舗ﾒﾆｭｰ部門].[企業CD]"
			xSql = xSql & " AND WK_店舗.店舗CD = [M_店舗ﾒﾆｭｰ部門].[店舗CD]"
			xSql = xSql & ")"
		End If
	End If
	xSql = xSql & ") AS メニュー部門"
	'SQL実行
	If cfIsExistData_Param(xSql, xParameterList, "cfIsExistMenuBumonList_Param(MenuBumonSelect.asp)", "selectbox_param", vblnLogFlg) = SQL_SUCCESS Then
		cfIsExistMenuBumonList_Param = True
	End If
	Set xParameterList = Nothing
	
End Function
%>
