<!-- KamokuSelect.asp -->

<%
'************************************************************************
'*  モジュール名    : KamokuSelect.asp
'*  機能概要        : 科目セレクト(仕入先ログイン用)共通処理
'*  備考            : 
'*  更新履歴        : Rev 14.2.17  新規作成 by 吉村
'************************************************************************


Function cfIsExistKamokuList_Shiiresaki(ByVal vintMstReferType, ByVal vblnFlagMaintenanceOnly, ByVal vlngLogonShiiresakiCd, _
										ByVal vintTenpoKubun, ByVal vstrKitenDay, _
										ByVal vintSummaryKubun, ByVal vstrCostKubun, ByVal vstrDisplayGyomuKubun, ByVal vblnLogFlg)
'************************************************************************
'*  関数名      : Function cfIsExistKamokuList_Shiiresaki
'*  機能概要    : 科目リストデータの存在チェック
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
'*              : ByVal vintSummaryKubun        : 集計区分（0:集計科目以外、1:集計科目、9:全て）(IN)
'*              : ByVal vstrCostKubun           : 経費区分（0:仕入、1:経費科目、2:原価科目 (※カンマ区切りで複数指定可)、9:全て(絞り込みなし)）(IN)
'*              : ByVal vstrDisplayGyomuKubun   : 表示業務区分（0:全てで使用、1:発注・仕入・在庫管理のみで使用 (※カンマ区切りで複数指定可)、9:全て(絞り込みなし)）(IN)
'*              : ByVal vblnLogFlg              : デバッグログ出力フラグ(True時のみデバッグログ出力)(IN)
'*  戻り値      : True:存在する False:存在しない
'*  備考        : 
'*  更新履歴    : Rev 14.2.17  新規作成 by 吉村
'*              : Rev 14.3.17  cfIsExistTenpoList_ShiiresakiEに処理を委譲 by 吉村
'************************************************************************
	
	cfIsExistKamokuList_Shiiresaki = _
		cfIsExistKamokuList_ShiiresakiE( _
			vintMstReferType, _
			vblnFlagMaintenanceOnly, _
			vlngLogonShiiresakiCd, _
			cfTryCInt(Trim(Session("wk_BrcCd")), 0), _
			vintTenpoKubun, _
			vstrKitenDay, _
			vintSummaryKubun, _
			vstrCostKubun, _
			vstrDisplayGyomuKubun, _
			vblnLogFlg)
	
End Function

Function cfIsExistKamokuList_ShiiresakiE(ByVal vintMstReferType, ByVal vblnFlagMaintenanceOnly, ByVal vlngLogonShiiresakiCd, ByVal vintLogonEigyoshoCd, _
										ByVal vintTenpoKubun, ByVal vstrKitenDay, _
										ByVal vintSummaryKubun, ByVal vstrCostKubun, ByVal vstrDisplayGyomuKubun, ByVal vblnLogFlg)
'************************************************************************
'*  関数名      : Function cfIsExistKamokuList_ShiiresakiE
'*  機能概要    : 科目リストデータの存在チェック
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
'*              : ByVal vintSummaryKubun        : 集計区分（0:集計科目以外、1:集計科目、9:全て）(IN)
'*              : ByVal vstrCostKubun           : 経費区分（0:仕入、1:経費科目、2:原価科目 (※カンマ区切りで複数指定可)、9:全て(絞り込みなし)）(IN)
'*              : ByVal vstrDisplayGyomuKubun   : 表示業務区分（0:全てで使用、1:発注・仕入・在庫管理のみで使用 (※カンマ区切りで複数指定可)、9:全て(絞り込みなし)）(IN)
'*              : ByVal vblnLogFlg              : デバッグログ出力フラグ(True時のみデバッグログ出力)(IN)
'*  戻り値      : True:存在する False:存在しない
'*  備考        : 
'*  更新履歴    : Rev 14.2.17  新規作成 by 吉村
'*              : Rev 14.3.17  vintMstReferType＝4に対応。 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xArray
	Dim xIdx
	
	cfIsExistKamokuList_ShiiresakiE = False
	
	If CStr(vstrCostKubun) = CStr(G_CON_S_KAMOKU_SELECT_COST_KUBUN_ALL) Then
		vstrCostKubun = ""
	End If
	If CStr(vstrDisplayGyomuKubun) = CStr(G_CON_S_KAMOKU_SELECT_DISPLAY_GYOMU_KUBUN_ALL) Then
		vstrDisplayGyomuKubun = ""
	End If
	
	Set xParameterList = New ParameterList
	xSql = "SELECT TOP 1"
	xSql = xSql & " *"
	xSql = xSql & " FROM [M_科目] WITH(NOLOCK)"
	xSql = xSql & " WHERE EXISTS "
	xSql = xSql & "(SELECT * FROM ("
	xSql = xSql & cfGetSelectedTenpoSubQuery_ShiiresakiE(vintMstReferType, vblnFlagMaintenanceOnly, vlngLogonShiiresakiCd, vintLogonEigyoshoCd, vintTenpoKubun, vstrKitenDay, "0", "0", xParameterList)
	xSql = xSql & ") AS WK_店舗"
	xSql = xSql & " WHERE WK_店舗.企業CD = [M_科目].[企業CD]"
	xSql = xSql & ")"
	If vintSummaryKubun < G_CON_KAMOKU_SELECT_SUMMARY_KUBUN_ALL Then
		xSql = xSql & " AND [M_科目].[集計区分] = ?"
		Call xParameterList.AddNumeric(vintSummaryKubun, 1, 0)	'集計区分…Numeric(1, 0)
	End If
	If vstrCostKubun <> "" Then
		xArray = Split(vstrCostKubun, ",")
		xSql = xSql & " AND [M_科目].[経費区分] IN ("
		For xIdx = 0 To UBound(xArray)
			If xIdx = 0 Then
				xSql = xSql & "?"
			Else
				xSql = xSql & ", ?"
			End If
			Call xParameterList.AddNumeric(Trim(xArray(xIdx)), 1, 0)	'経費区分…Numeric(1, 0)
		Next
		xSql = xSql & ")"
	End If
	If vstrDisplayGyomuKubun <> "" Then
		xArray = Split(vstrDisplayGyomuKubun, ",")
		xSql = xSql & " AND [M_科目].[表示業務区分] IN ("
		For xIdx = 0 To UBound(xArray)
			If xIdx = 0 Then
				xSql = xSql & "?"
			Else
				xSql = xSql & ", ?"
			End If
			Call xParameterList.AddNumeric(Trim(xArray(xIdx)), 1, 0)	'表示業務区分…Numeric(1, 0)
		Next
		xSql = xSql & ")"
	End If
	'SQL実行
	If cfIsExistData_Param(xSql, xParameterList, "cfIsExistKamokuList_ShiiresakiE(KamokuSelect.asp)", "selectbox_param", vblnLogFlg) = SQL_SUCCESS Then
		cfIsExistKamokuList_ShiiresakiE = True
	End If
	Set xParameterList = Nothing
	
End Function
%>
