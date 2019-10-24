<!-- MenuBunruiSelect.asp -->

<%
'************************************************************************
'*  モジュール名    : MenuBunruiSelect.asp
'*  機能概要        : メニュー分類セレクト共通処理
'*  備考            : 
'*  更新履歴        : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************


Function cfIsExistMenuBunruiList_Param(ByVal vintMode, ByVal vlngLogonKigyoCd, ByVal vstrLogonUserId, ByVal vintTenpoKubun, ByVal vstrKitenDay, ByVal vintMenuBunruiKubun, ByVal vblnLogFlg)
'************************************************************************
'*  関数名      : Function cfIsExistMenuBunruiList_Param
'*  機能概要    : メニュー分類リストデータの存在チェック
'*  引数        : ByVal vintMode               : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR(IN)
'*              : ByVal vlngLogonKigyoCd       : ログオン企業CD(IN)
'*              : ByVal vstrLogonUserId        : ログオンユーザID(IN)
'*              : ByVal vintTenpoKubun         : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て(IN)
'*              : ByVal vstrKitenDay           : 基点日(IN)
'*              : ByVal vintMenuBunruiKubun    : 1:分類1のみ、2:分類2のみ、その他:エラー(IN)
'*              : ByVal vblnLogFlg             : デバッグログ出力フラグ(True時のみデバッグログ出力)(IN)
'*  戻り値      : True:存在する False:存在しない
'*  備考        : 
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	cfIsExistMenuBunruiList_Param = False
	If CInt(vintMenuBunruiKubun) <> 1 And CInt(vintMenuBunruiKubun) <> 2 Then
		Call csOutputLogTxt(err.number, "cfIsExistMenuBunruiList_Param(MenuBunruiSelect.asp):ﾒﾆｭｰ分類区分が不正です＝" & vintMenuBunruiKubun, "Error", "selectbox_param")
		Exit Function
	End If
	
	Set xParameterList = New ParameterList
	xSql = "SELECT TOP 1"
	xSql = xSql & " *"
	xSql = xSql & " FROM [M_ﾒﾆｭｰ分類]"
	xSql = xSql & " WHERE EXISTS "
	xSql = xSql & "(SELECT * FROM ("
	xSql = xSql & cfGetSelectedTenpoSubQuery_Param(vintMode, vlngLogonKigyoCd, vstrLogonUserId, vintTenpoKubun, vstrKitenDay, "0", "0", xParameterList)
	xSql = xSql & ") AS WK_店舗"
	xSql = xSql & " WHERE WK_店舗.企業CD = [M_ﾒﾆｭｰ分類].[企業CD]"
	xSql = xSql & ")"
	Select Case CInt(vintMenuBunruiKubun)
	Case 1
		xSql = xSql & " AND [ﾒﾆｭｰ分類区分] = 1"
	Case 2
		xSql = xSql & " AND [ﾒﾆｭｰ分類区分] = 2"
	End Select
	'SQL実行
	If cfIsExistData_Param(xSql, xParameterList, "cfIsExistMenuBunruiList_Param(MenuBunruiSelect.asp)", "selectbox_param", vblnLogFlg) = SQL_SUCCESS Then
		cfIsExistMenuBunruiList_Param = True
	End If
	Set xParameterList = Nothing
	
End Function
%>
