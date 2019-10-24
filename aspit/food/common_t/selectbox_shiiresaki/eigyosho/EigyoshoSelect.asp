<!-- EigyoshoSelect.asp -->

<%
'************************************************************************
'*  モジュール名    : EigyoshoSelect.asp
'*  機能概要        : 営業所セレクト(仕入先ログイン用)共通処理
'*  備考            : 
'*  更新履歴        : Rev 13.10.24 新規作成 by 吉村
'*                  : Rev 14.3.20  VALUE_TYPE追加 by 吉村
'************************************************************************


Function cfIsExistEigyoshoList_Shiiresaki(ByVal vlngLogonShiiresakiCd, ByVal vblnLogFlg)
'************************************************************************
'*  関数名      : Function cfIsExistEigyoshoList_Shiiresaki
'*  機能概要    : 営業所リストデータの存在チェック
'*  引数        : ByVal vlngLogonShiiresakiCd   : ログオン仕入先CD(IN)
'*              : ByVal vblnLogFlg              : デバッグログ出力フラグ(True時のみデバッグログ出力)(IN)
'*  戻り値      : True:存在する False:存在しない
'*  備考        : 
'*  更新履歴    : Rev 13.10.24 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	cfIsExistEigyoshoList_Shiiresaki = False
	
	Set xParameterList = New ParameterList
	xSql = "SELECT TOP 1"
	xSql = xSql & " *"
	xSql = xSql & " FROM [M_仕入先営業所] WITH(NOLOCK)"
	xSql = xSql & " WHERE [仕入先CD] = ?"
	Call xParameterList.AddNumeric(vlngLogonShiiresakiCd, 8, 0)	'仕入先CD…Numeric(8, 0)
	'SQL実行
	If cfIsExistData_Param(xSql, xParameterList, "cfIsExistEigyoshoList_Shiiresaki(EigyoshoSelect.asp)", "selectbox_param", vblnLogFlg) = SQL_SUCCESS Then
		cfIsExistEigyoshoList_Shiiresaki = True
	End If
	Set xParameterList = Nothing
	
End Function
%>
