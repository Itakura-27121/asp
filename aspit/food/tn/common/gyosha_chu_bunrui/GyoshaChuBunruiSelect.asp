<!-- GyoshaChuBunruiSelect.asp -->

<%
'************************************************************************
'*  モジュール名    : GyoshaChuBunruiSelect.asp
'*  機能概要        : 業者中分類(仕入先発注用)セレクト共通処理
'*  備考            : 
'*  更新履歴        : Rev 14.1.31  No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
'■定数（値の持ち方）
Const G_CON_GYOSHA_CHUBUNRUI_SELECT_VALUE_TYPE_CODE				= 0		'中分類CD

Function cfIsExistGyoshaChuBunruiList_TN(ByVal vlngLogonShiiresakiCd, ByVal vblnLogFlg)
'************************************************************************
'*  関数名      : Function cfIsExistGyoshaChuBunruiList_TN
'*  機能概要    : 業者中分類リストデータの存在チェック
'*  引数        : ByVal vlngLogonShiiresakiCd   : ログオン仕入先CD(IN)
'*              : ByVal vblnLogFlg              : デバッグログ出力フラグ(True時のみデバッグログ出力)(IN)
'*  戻り値      : True:存在する False:存在しない
'*  備考        : 
'*  更新履歴    : Rev 14.1.31  No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	cfIsExistGyoshaChuBunruiList_TN = False
	
	Set xParameterList = New ParameterList
	xSql = "SELECT TOP 1"
	xSql = xSql & " *"
	xSql = xSql & " FROM [M_業者食材_中分類] WITH(NOLOCK)"
	xSql = xSql & " WHERE [仕入先CD] = ?"
	Call xParameterList.AddNumeric(vlngLogonShiiresakiCd, 8, 0)	'仕入先CD…Numeric(8, 0)
	'SQL実行
	If cfIsExistData_Param(xSql, xParameterList, "cfIsExistGyoshaChuBunruiList_TN(GyoshaChuBunruiSelect.asp)", "selectbox_param", vblnLogFlg) = SQL_SUCCESS Then
		cfIsExistGyoshaChuBunruiList_TN = True
	End If
	Set xParameterList = Nothing
	
End Function
%>
