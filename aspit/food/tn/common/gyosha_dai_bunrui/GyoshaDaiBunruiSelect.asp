<!-- GyoshaDaiBunruiSelect.asp -->

<%
'************************************************************************
'*  モジュール名    : GyoshaDaiBunruiSelect.asp
'*  機能概要        : 業者大分類(仕入先発注用)セレクト共通処理
'*  備考            : 
'*  更新履歴        : Rev 14.1.31  No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
'■定数（値の持ち方）
Const G_CON_GYOSHA_DAIBUNRUI_SELECT_VALUE_TYPE_CODE				= 0		'大分類CD

Function cfIsExistGyoshaDaiBunruiList_TN(ByVal vlngLogonShiiresakiCd, ByVal vblnLogFlg)
'************************************************************************
'*  関数名      : Function cfIsExistGyoshaDaiBunruiList_TN
'*  機能概要    : 業者大分類リストデータの存在チェック
'*  引数        : ByVal vlngLogonShiiresakiCd   : ログオン仕入先CD(IN)
'*              : ByVal vblnLogFlg              : デバッグログ出力フラグ(True時のみデバッグログ出力)(IN)
'*  戻り値      : True:存在する False:存在しない
'*  備考        : 
'*  更新履歴    : Rev 14.1.31  No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	cfIsExistGyoshaDaiBunruiList_TN = False
	
	Set xParameterList = New ParameterList
	xSql = "SELECT TOP 1"
	xSql = xSql & " *"
	xSql = xSql & " FROM [M_業者食材_大分類] WITH(NOLOCK)"
	xSql = xSql & " WHERE [仕入先CD] = ?"
	Call xParameterList.AddNumeric(vlngLogonShiiresakiCd, 8, 0)	'仕入先CD…Numeric(8, 0)
	'SQL実行
	If cfIsExistData_Param(xSql, xParameterList, "cfIsExistGyoshaDaiBunruiList_TN(GyoshaDaiBunruiSelect.asp)", "selectbox_param", vblnLogFlg) = SQL_SUCCESS Then
		cfIsExistGyoshaDaiBunruiList_TN = True
	End If
	Set xParameterList = Nothing
	
End Function
%>
