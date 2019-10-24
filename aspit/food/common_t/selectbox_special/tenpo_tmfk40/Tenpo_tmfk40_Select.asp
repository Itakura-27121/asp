<!-- Tenpo_tmfk40_Select.asp -->

<%
'************************************************************************
'*  モジュール名    : Tenpo_tmfk40_Select.asp
'*  機能概要        : 店舗セレクト共通処理
'*  備考            : 複写先店舗用
'*  更新履歴        : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************


Function afIsExistTenpo_tmfk40_List_Param(ByVal vintMode, ByVal vlngLogonKigyoCd, ByVal vstrLogonUserId, ByVal vintTenpo_Kubun, ByVal vstrKitenDay, ByVal vblnLogFlg)
'************************************************************************
'*  関数名      : Function afIsExistTenpo_tmfk40_List_Param
'*  機能概要    : 店舗リストデータの存在チェック
'*  引数        : ByVal vintMode               : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR(IN)
'*              : ByVal vlngLogonKigyoCd       : ログオン企業CD(IN)
'*              : ByVal vstrLogonUserId        : ログオンユーザID(IN)
'*              : ByVal vintTenpo_Kubun        : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て(IN)
'*              : ByVal vstrKitenDay           : 基点日(IN)
'*              : ByVal vblnLogFlg             : デバッグログ出力フラグ(True時のみデバッグログ出力)(IN)
'*  戻り値      : True:存在する False:存在しない
'*  備考        : 
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	afIsExistTenpo_tmfk40_List_Param = False
	
	Set xParameterList = New ParameterList
	xSql = cfGetSelectedTenpoSubQuery_Param(vintMode, vlngLogonKigyoCd, vstrLogonUserId, vintTenpo_Kubun, vstrKitenDay, "0", "0", xParameterList)
	'SQL実行
	If cfIsExistData_Param(xSql, xParameterList, "afIsExistTenpo_tmfk40_List_Param(Tenpo_tmfk40_Select.asp)", "selectbox_param", vblnLogFlg) = SQL_SUCCESS Then
		afIsExistTenpo_tmfk40_List_Param = True
	End If
	Set xParameterList = Nothing
	
End Function
%>
