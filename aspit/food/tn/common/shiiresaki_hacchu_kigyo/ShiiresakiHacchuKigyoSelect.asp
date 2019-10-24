<!-- ShiiresakiHacchuKigyoSelect.asp -->

<%
'************************************************************************
'*  モジュール名    : ShiiresakiHacchuKigyoSelect.asp
'*  機能概要        : 仕入先発注企業(仕入先発注用)セレクト共通処理
'*  備考            : 
'*  更新履歴        : Rev 14.1.31  No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
'■定数（値の持ち方）
Const G_CON_SHIIRESAKI_HACCHU_KIGYO_SELECT_VALUE_TYPE_CODE				= 0		'企業CD

Function cfIsExistShiiresakiHacchuKigyoList_TN(ByVal vlngLogonShiiresakiCd, ByVal vintLogonEigyoshoCd, ByVal vblnLogFlg)
'************************************************************************
'*  関数名      : Function cfIsExistShiiresakiHacchuKigyoList_TN
'*  機能概要    : 仕入先発注企業リストデータの存在チェック
'*  引数        : ByVal vlngLogonShiiresakiCd   : ログオン仕入先CD(IN)
'*              : ByVal vintLogonEigyoshoCd     : ログオン営業所CD(IN) ※-1指定時営業所参照無し
'*              : ByVal vblnLogFlg              : デバッグログ出力フラグ(True時のみデバッグログ出力)(IN)
'*  戻り値      : True:存在する False:存在しない
'*  備考        : 
'*  更新履歴    : Rev 14.1.31  No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	cfIsExistShiiresakiHacchuKigyoList_TN = False
	
	Set xParameterList = New ParameterList
	xSql = "SELECT TOP 1"
	xSql = xSql & " *"
	xSql = xSql & " FROM [M_企業仕入先] WITH(NOLOCK)"
	xSql = xSql & " WHERE [仕入先CD] = ?"
	Call xParameterList.AddNumeric(vlngLogonShiiresakiCd, 8, 0)	'仕入先CD…Numeric(8, 0)
	xSql = xSql & " AND EXISTS "
	xSql = xSql & "(SELECT * FROM [M_店舗仕入先選択] WITH(NOLOCK)"
	xSql = xSql & " WHERE [M_店舗仕入先選択].[企業CD] = [M_企業仕入先].[企業CD]"
	xSql = xSql & " AND [M_店舗仕入先選択].[仕入先CD] = [M_企業仕入先].[仕入先CD]"
	xSql = xSql & ")"
	If vintLogonEigyoshoCd >= 0 Then
		xSql = xSql & " AND EXISTS "
		xSql = xSql & "(SELECT * FROM [M_仕入先営業所設定] WITH(NOLOCK)"
		xSql = xSql & " WHERE [M_仕入先営業所設定].[企業CD] = [M_企業仕入先].[企業CD]"
		xSql = xSql & " AND [M_仕入先営業所設定].[仕入先CD] = [M_企業仕入先].[仕入先CD]"
		xSql = xSql & " AND [M_仕入先営業所設定].[営業所CD] = ?"
		xSql = xSql & ")"
		Call xParameterList.AddNumeric(vintLogonEigyoshoCd, 8, 0)	'営業所CD…Numeric(8, 0)
	End If
	'SQL実行
	If cfIsExistData_Param(xSql, xParameterList, "cfIsExistShiiresakiHacchuKigyoList_TN(ShiiresakiHacchuKigyoSelect.asp)", "selectbox_param", vblnLogFlg) = SQL_SUCCESS Then
		cfIsExistShiiresakiHacchuKigyoList_TN = True
	End If
	Set xParameterList = Nothing
	
End Function
%>
