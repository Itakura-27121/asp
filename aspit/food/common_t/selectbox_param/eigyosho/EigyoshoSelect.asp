<!-- EigyoshoSelect.asp -->

<%
'************************************************************************
'*  モジュール名    : EigyoshoSelect.asp
'*  機能概要        : 営業所セレクト共通処理
'*  備考            : 
'*  更新履歴        : Rev 14.3.20  新規作成 by 吉村
'************************************************************************


Function cfIsExistEigyoshoList_Param(ByVal vintMode, ByVal vlngLogonKigyoCd, ByVal vstrLogonUserId, ByVal vintTenpoKubun, ByVal vstrKitenDay, ByVal vintFlagRefineOnlyKigyo, ByVal vblnLogFlg)
'************************************************************************
'*  関数名      : Function cfIsExistEigyoshoList_Param
'*  機能概要    : 営業所リストデータの存在チェック
'*  引数        : ByVal vintMode               : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR(IN)
'*              : ByVal vlngLogonKigyoCd       : ログオン企業CD(IN)
'*              : ByVal vstrLogonUserId        : ログオンユーザID(IN)
'*              : ByVal vintTenpoKubun         : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て(IN)
'*              : ByVal vstrKitenDay           : 基点日(IN)
'*              : ByVal vintFlagRefineOnlyKigyo : 絞り込み条件企業限定フラグ(0:店舗でも絞り込む 1:企業のみで絞り込む)(IN)
'*              : ByVal vblnLogFlg             : デバッグログ出力フラグ(True時のみデバッグログ出力)(IN)
'*  戻り値      : True:存在する False:存在しない
'*  備考        : 
'*  更新履歴    : Rev 14.3.20  新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	cfIsExistEigyoshoList_Param = False
	
	Set xParameterList = New ParameterList
	xSql = "SELECT TOP 1"
	xSql = xSql & " *"
	xSql = xSql & " FROM [M_仕入先営業所] WITH(NOLOCK)"
	xSql = xSql & " WHERE EXISTS "
	xSql = xSql & "(SELECT * FROM [M_企業仕入先] WITH(NOLOCK)"
	xSql = xSql & " WHERE [M_企業仕入先].[仕入先CD] = [M_仕入先営業所].[仕入先CD]"
	If vintFlagRefineOnlyKigyo = 1 Then
		'企業のみで絞り込み
		xSql = xSql & " AND EXISTS "
		xSql = xSql & "(SELECT * FROM ("
		xSql = xSql & cfGetSelectedTenpoSubQuery_Param(vintMode, vlngLogonKigyoCd, vstrLogonUserId, vintTenpoKubun, vstrKitenDay, "0", "0", xParameterList)
		xSql = xSql & ") AS WK_店舗"
		xSql = xSql & " WHERE WK_店舗.企業CD = [M_企業仕入先].[企業CD]"
		xSql = xSql & ")"
	Else
		xSql = xSql & " AND EXISTS "
		xSql = xSql & "(SELECT * FROM [M_店舗仕入先選択]"
		xSql = xSql & " WHERE [M_店舗仕入先選択].[企業CD] = [M_企業仕入先].[企業CD]"
		xSql = xSql & " AND [M_店舗仕入先選択].[仕入先CD] = [M_企業仕入先].[仕入先CD]"
		If CInt(vintMode) = 0 And (Trim(Session("wk_ComType")) = CON_TENPO) Then
			'店舗ユーザ
			xSql = xSql & " AND [M_店舗仕入先選択].[企業CD] = ?"
			xSql = xSql & " AND [M_店舗仕入先選択].[店舗CD] = ?"
			Call xParameterList.AddNumeric(Trim(Session("wk_ComCd")), 8, 0)	'企業CD…Numeric(8, 0)
			Call xParameterList.AddNumeric(Trim(Session("wk_BrcCd")), 4, 0)	'店舗CD…Numeric(4, 0)
		Else
			xSql = xSql & " AND EXISTS "
			xSql = xSql & "(SELECT * FROM ("
			xSql = xSql & cfGetSelectedTenpoSubQuery_Param(vintMode, vlngLogonKigyoCd, vstrLogonUserId, vintTenpoKubun, vstrKitenDay, "0", "0", xParameterList)
			xSql = xSql & ") AS WK_店舗"
			xSql = xSql & " WHERE WK_店舗.企業CD = [M_店舗仕入先選択].[企業CD]"
			xSql = xSql & " AND WK_店舗.店舗CD = [M_店舗仕入先選択].[店舗CD]"
			xSql = xSql & ")"
		End If
		xSql = xSql & ")"
	End If
	xSql = xSql & ")"
	'SQL実行
	If cfIsExistData_Param(xSql, xParameterList, "cfIsExistEigyoshoList_Param(EigyoshoSelect.asp)", "selectbox_param", vblnLogFlg) = SQL_SUCCESS Then
		cfIsExistEigyoshoList_Param = True
	End If
	Set xParameterList = Nothing
	
End Function
%>
