<!-- HaisoPatternSelect.asp -->

<%
'************************************************************************
'*  モジュール名    : HaisoPatternSelect.asp
'*  機能概要        : 配送パターンセレクト(仕入先ログイン用)
'*  備考            : 
'*  更新履歴        : Rev 13.10.24 新規作成 by 吉村
'************************************************************************
'■定数（値の持ち方）
Const G_CON_S_HAISOPATTERN_SELECT_VALUE_TYPE_CODE			= 100		'配送ﾊﾟﾀｰﾝCD

Function cfIsExistHaisoPatternList_Shiiresaki(ByVal vlngLogonShiiresakiCd, ByVal vblnLogFlg)
'************************************************************************
'*  関数名      : Function cfIsExistHaisoPatternList_Shiiresaki
'*  機能概要    : 配送パターンリストデータの存在チェック
'*  引数        : ByVal vlngLogonShiiresakiCd   : ログオン仕入先CD(IN)
'*              : ByVal vblnLogFlg              : デバッグログ出力フラグ(True時のみデバッグログ出力)(IN)
'*  戻り値      : True:存在する False:存在しない
'*  備考        : 
'*  更新履歴    : Rev 13.10.24 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	cfIsExistHaisoPatternList_Shiiresaki = False
	
	Set xParameterList = New ParameterList
	xSql = "SELECT TOP 1"
	xSql = xSql & " *"
	xSql = xSql & " FROM [M_仕入先配送パターン] WITH(NOLOCK)"
	xSql = xSql & " WHERE [仕入先CD] = ?"
	Call xParameterList.AddNumeric(vlngLogonShiiresakiCd, 8, 0)	'仕入先CD…Numeric(8, 0)
	'SQL実行
	If cfIsExistData_Param(xSql, xParameterList, "cfIsExistHaisoPatternList_Shiiresaki(HaisoPatternSelect.asp)", "selectbox_param", vblnLogFlg) = SQL_SUCCESS Then
		cfIsExistHaisoPatternList_Shiiresaki = True
	End If
	Set xParameterList = Nothing
	
End Function
%>
