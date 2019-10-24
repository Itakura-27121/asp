<!-- Tenpo_tmf410_Select.asp -->

<%
'************************************************************************
'*  モジュール名    : Tenpo_tmf410_Select.asp
'*  機能概要        : 店舗セレクト共通処理
'*  備考            : ★★★★★★★★★★★★★★★★★★★
'*                  : 標準店舗セレクトのRev 13.12.18から分岐
'*                  : 業態CDによる絞り込みを実装した
'*                  : ★★★★★★★★★★★★★★★★★★★
'*  更新履歴        : Rev 14.2.4   No.13_001 新受発注システム 新規作成 by 吉村
'************************************************************************


Function cfIsExistTenpo_tmf410_List_Param(ByVal vintMode, ByVal vlngLogonKigyoCd, ByVal vstrLogonUserId, ByVal vintTenpoKubun, ByVal vstrKitenDay, ByVal vblnLogFlg)
'************************************************************************
'*  関数名      : Function cfIsExistTenpo_tmf410_List_Param
'*  機能概要    : 店舗リストデータの存在チェック
'*  引数        : ByVal vintMode               : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR(IN)
'*              : ByVal vlngLogonKigyoCd       : ログオン企業CD(IN)
'*              : ByVal vstrLogonUserId        : ログオンユーザID(IN)
'*              : ByVal vintTenpoKubun         : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て(IN)
'*              : ByVal vstrKitenDay           : 基点日(IN)
'*              : ByVal vblnLogFlg             : デバッグログ出力フラグ(True時のみデバッグログ出力)(IN)
'*  戻り値      : True:存在する False:存在しない
'*  備考        : 
'*  更新履歴    : Rev 14.2.4   No.13_001 新受発注システム 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	cfIsExistTenpo_tmf410_List_Param = False
	
	Set xParameterList = New ParameterList
	xSql = cfGetSelectedTenpoSubQuery_Param(vintMode, vlngLogonKigyoCd, vstrLogonUserId, vintTenpoKubun, vstrKitenDay, "0", "0", xParameterList)
	'SQL実行
	If cfIsExistData_Param(xSql, xParameterList, "cfIsExistTenpo_tmf410_List_Param(Tenpo_tmf410_Select.asp)", "selectbox_param", vblnLogFlg) = SQL_SUCCESS Then
		cfIsExistTenpo_tmf410_List_Param = True
	End If
	Set xParameterList = Nothing
	
End Function
%>
