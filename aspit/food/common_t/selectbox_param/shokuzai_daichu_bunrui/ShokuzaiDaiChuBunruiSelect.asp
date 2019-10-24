<!-- ShokuzaiDaiChuBunruiSelect.asp -->

<%
'************************************************************************
'*  モジュール名	: ShokuzaiDaiChuBunruiSelect.asp
'*  機能概要		: 食材分類セレクト共通処理
'*  備考			: 
'*  更新履歴		: Rev 14.12.8  新規作成 by 末永
'************************************************************************

Function cfIsExistDaiChuBunruiList_Param(ByVal vintMode, ByVal vlngLogonKigyoCd, ByVal vstrLogonUserId, ByVal vintTenpoKubun, ByVal vstrKitenDay, ByVal vblnLogFlg)
'************************************************************************
'*	関数名			: Function cfIsExistDaiChuBunruiList_Param
'*	機能概要		: 食材分類リストデータの存在チェック
'*	引数			: vintMode			: 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR
'*					: vstrLogonKigyoCd	: ログオン企業CD
'*					: vstrLogonUserId	: ログオンユーザID
'*					: vintTenpoKbn		: 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て
'*					: vstrKitenDay		: 基点日
'*					: vblnLogFlg		: デバッグログ出力フラグ(True時のみデバッグログ出力)(IN)
'*	戻り値			: True:存在する False:存在しない
'*	備考			:
'*	更新履歴		: Rev 14.12.8  新規作成 by 末永
'************************************************************************
	Dim xSql
	Dim xTempTbl()
	Dim xTempCnt
	Dim xParameterList
	
	cfIsExistDaiChuBunruiList_Param = False
	
	Set xParameterList = New ParameterList
	xSql = ""
	xSql = xSql & "SELECT TOP 1 M_食材分類.*"
	xSql = xSql & "  FROM "
	xSql = xSql & "(SELECT TOP 1 企業CD FROM M_大分類"
	xSql = xSql & " WHERE EXISTS "
	xSql = xSql & "(SELECT * FROM (" & cfGetSelectedTenpoSubQuery(xintMode, xstrLogonKigyoCd, xstrLogonUserId, xintTenpoKbn, xstrKitenDay, 0, 0) & ") AS WK_企業"
	xSql = xSql & " WHERE WK_企業.企業CD = M_大分類.企業CD"
	xSql = xSql & ")"
	xSql = xSql & " UNION"
	xSql = xSql & " SELECT TOP 1 企業CD FROM M_中分類"
	xSql = xSql & " WHERE EXISTS "
	xSql = xSql & "(SELECT * FROM (" & cfGetSelectedTenpoSubQuery(xintMode, xstrLogonKigyoCd, xstrLogonUserId, xintTenpoKbn, xstrKitenDay, 0, 0) & ") AS WK_企業"
	xSql = xSql & " WHERE WK_企業.企業CD = M_中分類.企業CD"
	xSql = xSql & ")"
	xSql = xSql & ") AS M_食材分類"
	'SQL実行
	If cfIsExistData_Param(xSql, xParameterList, "cfIsExistShokuzaiDaiChuBunruiList_Param(ShokuzaiDaiChuBunruiSelect.asp)", "selectbox_param", vblnLogFlg) = SQL_SUCCESS Then
		cfIsExistDaiChuBunruiList_Param = True
	End If
	Set xParameterList = Nothing
	
End Function
%>
