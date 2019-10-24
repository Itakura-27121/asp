<!-- HacchuMotoShiiresakiEigyoshoSelectSelect.asp -->

<%
'************************************************************************
'*  モジュール名    : HacchuMotoShiiresakiEigyoshoSelectSelect.asp
'*  機能概要        : 発注元仕入先営業所(仕入先発注用)セレクト共通処理
'*  備考            : 
'*  更新履歴        : Rev 14.3.24  No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
'■定数（値の持ち方）
Const G_CON_HACCHU_MOTO_SHIIRESAKI_EIGYOSHO_SELECT_VALUE_TYPE_CODE				= 0		'発注元営業所CD

Function cfIsExistHacchuMotoShiiresakiEigyoshoSelectList_TN(ByVal vlngLogonShiiresakiCd, ByVal vintLogonEigyoshoCd, ByVal vblnLogFlg)
'************************************************************************
'*  関数名      : Function cfIsExistHacchuMotoShiiresakiEigyoshoSelectList_TN
'*  機能概要    : 発注元仕入先営業所リストデータの存在チェック
'*  引数        : ByVal vlngLogonShiiresakiCd   : ログオン仕入先CD(IN)
'*              : ByVal vintLogonEigyoshoCd     : ログオン営業所CD(IN)
'*              : ByVal vblnLogFlg              : デバッグログ出力フラグ(True時のみデバッグログ出力)(IN)
'*  戻り値      : True:存在する False:存在しない
'*  備考        : 
'*  更新履歴    : Rev 14.3.24  No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	cfIsExistHacchuMotoShiiresakiEigyoshoSelectList_TN = False
	
	Set xParameterList = New ParameterList
	xSql = "SELECT TOP 1"
	xSql = xSql & " *"
	xSql = xSql & " FROM [M_仕入先発注_営業所関連] WITH(NOLOCK)"
	xSql = xSql & " WHERE [発注先仕入先CD] = ?"
	xSql = xSql & " AND [発注先営業所CD] = ?"
	xSql = xSql & " AND EXISTS "
	xSql = xSql & "(SELECT * FROM [M_仕入先発注_仕入先関連] WITH(NOLOCK)"
	xSql = xSql & " WHERE [M_仕入先発注_仕入先関連].[発注元仕入先CD] = [M_仕入先発注_営業所関連].[発注元仕入先CD]"
	xSql = xSql & " AND [M_仕入先発注_仕入先関連].[発注先仕入先CD] = [M_仕入先発注_営業所関連].[発注先仕入先CD]"
	xSql = xSql & ")"
	Call xParameterList.AddNumeric(vlngLogonShiiresakiCd, 8, 0)	'仕入先CD…Numeric(8, 0)
	Call xParameterList.AddNumeric(vintLogonEigyoshoCd, 3, 0)	'営業所CD…Numeric(3, 0)
	'SQL実行
	If cfIsExistData_Param(xSql, xParameterList, "cfIsExistHacchuMotoShiiresakiEigyoshoSelectList_TN(HacchuMotoShiiresakiEigyoshoSelectSelect.asp)", "selectbox_param", vblnLogFlg) = SQL_SUCCESS Then
		cfIsExistHacchuMotoShiiresakiEigyoshoSelectList_TN = True
	End If
	Set xParameterList = Nothing
	
End Function
%>
