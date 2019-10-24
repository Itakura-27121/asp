<!-- ChikuSelect.asp -->

<%
'************************************************************************
'*  モジュール名    : ChikuSelect.asp
'*  機能概要        : 地区セレクト(仕入先ログイン用)共通処理
'*  備考            : 
'*  更新履歴        : Rev 16.1.12  新規作成 by 鈴木
'************************************************************************


Function cfIsExistChikuList_Shiiresaki(ByVal vintMstReferType, ByVal vblnFlagMaintenanceOnly, ByVal vlngLogonShiiresakiCd, _
										 ByVal vintTenpoKubun, ByVal vstrKitenDay, ByVal vblnLogFlg)
'************************************************************************
'*  関数名      : Function cfIsExistChikuList_Shiiresaki
'*  機能概要    : 地区リストデータの存在チェック
'*  引数        : ByVal vintMstReferType        : マスタ参照区分(IN)
'*              :                               （0:[M_企業選択]を参照）
'*              :                               （1:[M_企業仕入先]を参照）
'*              :                               （2:[M_仕入先営業所設定]を参照）
'*              :                               （3:[M_店舗仕入先選択]を参照）
'*              :                               （4:[M_店舗仕入先選択]と[M_仕入先営業所設定]を参照）
'*              : ByVal vblnFlagMaintenanceOnly : メンテナンス企業限定フラグ(IN)
'*              : ByVal vlngLogonShiiresakiCd   : ログオン仕入先CD(IN)
'*              : ByVal vintTenpoKubun          : 表示店舗区分（0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て）(IN)
'*              : ByVal vstrKitenDay            : 基点日(IN)
'*              : ByVal vblnLogFlg              : デバッグログ出力フラグ(True時のみデバッグログ出力)(IN)
'*  戻り値      : True:存在する False:存在しない
'*  備考        : 
'*  更新履歴    : Rev 16.1.12  新規作成 by 鈴木
'************************************************************************
	
	cfIsExistChikuList_Shiiresaki = _
		cfIsExistChikuList_ShiiresakiE( _
			vintMstReferType, _
			vblnFlagMaintenanceOnly, _
			vlngLogonShiiresakiCd, _
			cfTryCInt(Trim(Session("wk_BrcCd")), 0), _
			vintTenpoKubun, _
			vstrKitenDay, _
			vblnLogFlg)
	
End Function

Function cfIsExistChikuList_ShiiresakiE(ByVal vintMstReferType, ByVal vblnFlagMaintenanceOnly, ByVal vlngLogonShiiresakiCd, ByVal vintLogonEigyoshoCd, _
										 ByVal vintTenpoKubun, ByVal vstrKitenDay, ByVal vblnLogFlg)
'************************************************************************
'*  関数名      : Function cfIsExistChikuList_ShiiresakiE
'*  機能概要    : 地区リストデータの存在チェック
'*  引数        : ByVal vintMstReferType        : マスタ参照区分(IN)
'*              :                               （0:[M_企業選択]を参照）
'*              :                               （1:[M_企業仕入先]を参照）
'*              :                               （2:[M_仕入先営業所設定]を参照）
'*              :                               （3:[M_店舗仕入先選択]を参照）
'*              :                               （4:[M_店舗仕入先選択]と[M_仕入先営業所設定]を参照）
'*              : ByVal vblnFlagMaintenanceOnly : メンテナンス企業限定フラグ(IN)
'*              : ByVal vlngLogonShiiresakiCd   : ログオン仕入先CD(IN)
'*              : ByVal vintLogonEigyoshoCd     : ログオン営業所CD(IN)
'*              : ByVal vintTenpoKubun          : 表示店舗区分（0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て）(IN)
'*              : ByVal vstrKitenDay            : 基点日(IN)
'*              : ByVal vblnLogFlg              : デバッグログ出力フラグ(True時のみデバッグログ出力)(IN)
'*  戻り値      : True:存在する False:存在しない
'*  備考        : 
'*  更新履歴    : Rev 16.1.12  新規作成 by 鈴木
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	cfIsExistChikuList_ShiiresakiE = False
	
	Set xParameterList = New ParameterList
	xSql = "SELECT TOP 1"
	xSql = xSql & " *"
	xSql = xSql & " FROM [M_地区]"
	xSql = xSql & " WHERE EXISTS "
	xSql = xSql & "(SELECT * FROM ("
	xSql = xSql & cfGetSelectedTenpoSubQuery_ShiiresakiE(vintMstReferType, vblnFlagMaintenanceOnly, vlngLogonShiiresakiCd, vintLogonEigyoshoCd, vintTenpoKubun, vstrKitenDay, "0", "0", xParameterList)
	xSql = xSql & ") AS WK_店舗"
	xSql = xSql & " WHERE WK_店舗.企業CD = [M_地区].[企業CD]"
	xSql = xSql & ")"
	'SQL実行
	If cfIsExistData_Param(xSql, xParameterList, "cfIsExistChikuList_ShiiresakiE(ChikuSelect.asp)", "selectbox_param", vblnLogFlg) = SQL_SUCCESS Then
		cfIsExistChikuList_ShiiresakiE = True
	End If
	Set xParameterList = Nothing
	
End Function
%>
