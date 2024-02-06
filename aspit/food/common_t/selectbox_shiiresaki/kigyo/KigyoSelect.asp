<!-- KigyoSelect.asp -->

<%
'************************************************************************
'*  モジュール名    : KigyoSelect.asp
'*  機能概要        : 企業セレクト(仕入先ログイン用)共通処理
'*  備考            : 
'*  更新履歴        : Rev 13.9.25  仕入先ログイン用追加 新規作成 by 吉村
'*                  : Rev 17.9.25  No.17_040 マスタ参照区分追加 by 鈴木
'*                  : Rev 24.1.17  V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 廣瀬
'************************************************************************


Function cfIsExistKigyoList_Shiiresaki(ByVal vintMstReferType, ByVal vblnFlagMaintenanceOnly, ByVal vlngLogonShiiresakiCd, _
										ByVal vintTenpoKubun, ByVal vstrKitenDay, ByVal vblnLogFlg)
'************************************************************************
'*  関数名      : Function cfIsExistKigyoList_Shiiresaki
'*  機能概要    : 企業リストデータの存在チェック
'*  引数        : ByVal vintMstReferType        : マスタ参照区分(IN)
'*              :                               （0:[M_企業選択]を参照）
'*              :                               （1:[M_企業仕入先]を参照）
'*              :                               （2:[M_仕入先営業所設定]を参照）
'*              :                               （3:[M_店舗仕入先選択]を参照）
'*              :                               （4:[M_店舗仕入先選択]と[M_仕入先営業所設定]を参照）
'*              :                               （5:[M_企業仕入先]と[M_店舗仕入先選択]と[M_仕入先営業所設定]を参照）
'*              : ByVal vblnFlagMaintenanceOnly : メンテナンス企業限定フラグ(IN)
'*              : ByVal vlngLogonShiiresakiCd   : ログオン仕入先CD(IN)
'*              : ByVal vintTenpoKubun          : 表示店舗区分（0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て）(IN)
'*              : ByVal vstrKitenDay            : 基点日(IN)
'*              : ByVal vblnLogFlg              : デバッグログ出力フラグ(True時のみデバッグログ出力)(IN)
'*  戻り値      : True:存在する False:存在しない
'*  備考        : 
'*  更新履歴    : Rev 13.9.25  仕入先ログイン用追加 新規作成 by 吉村
'*              : Rev 14.3.17  cfIsExistTenpoList_ShiiresakiEに処理を委譲 by 吉村
'*              : Rev 17.9.25  No.17_040 マスタ参照区分追加 by 鈴木
'************************************************************************
	
	cfIsExistKigyoList_Shiiresaki = _
		cfIsExistKigyoList_ShiiresakiE( _
			vintMstReferType, _
			vblnFlagMaintenanceOnly, _
			vlngLogonShiiresakiCd, _
			cfTryCInt(Trim(Session("wk_BrcCd")), 0), _
			vintTenpoKubun, _
			vstrKitenDay, _
			vblnLogFlg)
	
End Function

Function cfIsExistKigyoList_ShiiresakiE(ByVal vintMstReferType, ByVal vblnFlagMaintenanceOnly, ByVal vlngLogonShiiresakiCd, ByVal vintLogonEigyoshoCd, _
										ByVal vintTenpoKubun, ByVal vstrKitenDay, ByVal vblnLogFlg)
'************************************************************************
'*  関数名      : Function cfIsExistKigyoList_ShiiresakiE
'*  機能概要    : 企業リストデータの存在チェック
'*  引数        : ByVal vintMstReferType        : マスタ参照区分(IN)
'*              :                               （0:[M_企業選択]を参照）
'*              :                               （1:[M_企業仕入先]を参照）
'*              :                               （2:[M_仕入先営業所設定]を参照）
'*              :                               （3:[M_店舗仕入先選択]を参照）
'*              :                               （4:[M_店舗仕入先選択]と[M_仕入先営業所設定]を参照）
'*              :                               （5:[M_企業仕入先]と[M_店舗仕入先選択]と[M_仕入先営業所設定]を参照）
'*              : ByVal vblnFlagMaintenanceOnly : メンテナンス企業限定フラグ(IN)
'*              : ByVal vlngLogonShiiresakiCd   : ログオン仕入先CD(IN)
'*              : ByVal vintLogonEigyoshoCd     : ログオン営業所CD(IN)
'*              : ByVal vintTenpoKubun          : 表示店舗区分（0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て）(IN)
'*              : ByVal vstrKitenDay            : 基点日(IN)
'*              : ByVal vblnLogFlg              : デバッグログ出力フラグ(True時のみデバッグログ出力)(IN)
'*  戻り値      : True:存在する False:存在しない
'*  備考        : 
'*  更新履歴    : Rev 13.9.25  仕入先ログイン用追加 新規作成 by 吉村
'*              : Rev 14.3.17  vintMstReferType＝4に対応。 by 吉村
'*              : Rev 17.9.25  No.17_040 マスタ参照区分追加 by 鈴木
'************************************************************************

	cfIsExistKigyoList_ShiiresakiE = _
		cfIsExistKigyoList_ShiiresakiE2( _
			vintMstReferType, _
			vblnFlagMaintenanceOnly, _
			vlngLogonShiiresakiCd, _
			vintLogonEigyoshoCd, _
			vintTenpoKubun, _
			vstrKitenDay, _
			vblnLogFlg, _
			0)

End Function

Function cfIsExistKigyoList_ShiiresakiE2(ByVal vintMstReferType, ByVal vblnFlagMaintenanceOnly, ByVal vlngLogonShiiresakiCd, ByVal vintLogonEigyoshoCd, _
										ByVal vintTenpoKubun, ByVal vstrKitenDay, ByVal vblnLogFlg, ByVal vintExcludeUnavailable)
'************************************************************************
'*  関数名      : Function cfIsExistKigyoList_ShiiresakiE2
'*  機能概要    : 企業リストデータの存在チェック
'*  引数        : ByVal vintMstReferType        : マスタ参照区分(IN)
'*              :                               （0:[M_企業選択]を参照）
'*              :                               （1:[M_企業仕入先]を参照）
'*              :                               （2:[M_仕入先営業所設定]を参照）
'*              :                               （3:[M_店舗仕入先選択]を参照）
'*              :                               （4:[M_店舗仕入先選択]と[M_仕入先営業所設定]を参照）
'*              :                               （5:[M_企業仕入先]と[M_店舗仕入先選択]と[M_仕入先営業所設定]を参照）
'*              : ByVal vblnFlagMaintenanceOnly : メンテナンス企業限定フラグ(IN)
'*              : ByVal vlngLogonShiiresakiCd   : ログオン仕入先CD(IN)
'*              : ByVal vintLogonEigyoshoCd     : ログオン営業所CD(IN)
'*              : ByVal vintTenpoKubun          : 表示店舗区分（0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て）(IN)
'*              : ByVal vstrKitenDay            : 基点日(IN)
'*              : ByVal vblnLogFlg              : デバッグログ出力フラグ(True時のみデバッグログ出力)(IN)
'*              : ByVal vintExcludeUnavailable  : 参照不可店舗除外フラグ（0:参照不可店舗を含める、1:参照不可店舗を省く）
'*  戻り値      : True:存在する False:存在しない
'*  備考        : 
'*  更新履歴    : Rev 24.1.17  参照不可店舗除外フラグ追加 新規作成 by 廣瀬
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	cfIsExistKigyoList_ShiiresakiE2 = False
	
	Set xParameterList = New ParameterList
	xSql = cfGetSelectedTenpoSubQuery_ShiiresakiE2(vintMstReferType, vblnFlagMaintenanceOnly, vlngLogonShiiresakiCd, vintLogonEigyoshoCd, vintTenpoKubun, vstrKitenDay, "0", "0", xParameterList, vintExcludeUnavailable)
	'SQL実行
	If cfIsExistData_Param(xSql, xParameterList, "cfIsExistKigyoList_ShiiresakiE(KigyoSelect.asp)", "selectbox_param", vblnLogFlg) = SQL_SUCCESS Then
		cfIsExistKigyoList_ShiiresakiE2 = True
	End If
	Set xParameterList = Nothing
	
End Function
%>
