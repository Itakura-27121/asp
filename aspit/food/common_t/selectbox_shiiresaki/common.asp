<!-- common.asp -->
<%
'************************************************************************
'*  モジュール名    : common.asp
'*  機能概要        : セレクトボックス共通関数（パラメータクエリ対応版）
'*  備考            : 
'*  更新履歴        : Rev 13.9.25  仕入先ログイン用追加 新規作成 by 吉村
'*                  : Rev 13.10.24 vintMstReferType＝0に対応。=2は暫定対応 by 吉村
'*                  : Rev 13.11.29 vintMstReferType＝3に対応。  by 吉村
'*                  : Rev 14.2.24  vblnFlagMaintenanceOnlyの挙動変更 by 吉村
'*                  : Rev 16.12.7  cfGetSelectedTenpoSubQuery_ShiiresakiEの選択企業CDについて、(カンマ区切り)指定可に変更 by 吉村
'*                  : Rev 17.10.6  vintMstReferType=5に対応 by 鈴木
'*                  : Rev 23.4.26  V2A9-488 トーホー様買掛システム（1次フェーズ）（s-1190） by 吉村
'*                  : Rev 23.12.19 V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 廣瀬
'************************************************************************


Function cfGetKitenDay_Shiiresaki(ByVal vlngLogonShiiresakiCd, ByVal vstrBaseDay, ByRef rstrKitenDay, ByVal vblnLogFlg)
'************************************************************************
'*  関数名      : Function cfGetKitenDay_Shiiresaki()
'*  機能概要    : 仕入先ログイン時用の起点日取得処理
'*  引数        : ByVal vlngLogonShiiresakiCd : ログオン仕入先CD(IN)
'*              : ByVal vstrBaseDay           : 基準日(IN)
'*              : ByVal rstrKitenDay          : 起点日(OUT)
'*              : ByVal vblnLogFlg            : デバッグログ出力フラグ(True時のみデバッグログ出力)(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 呼出例：cfGetKitenDay_Shiiresaki(Session("wk_ComCd"), cfSetDatetime, apstrKitenDay, apblnConst_DebugMode)
'*  更新履歴    : Rev 13.9.25  仕入先ログイン用追加 新規作成 by 吉村
'************************************************************************
	Dim xTmpDate
	Dim xNum
	Dim xSql
	Dim xParameterList
	
	cfGetKitenDay_Shiiresaki = False
	
	'---------------------------------------------
	' M_受注基本から終了店舗表示期間取得
	'---------------------------------------------
	Set xParameterList = New ParameterList
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " [終了店舗表示期間]"
	xSql = xSql & " FROM [M_受注基本] WITH(NOLOCK)"
	xSql = xSql & " WHERE [仕入先CD] = ?"
	Call xParameterList.AddNumeric(vlngLogonShiiresakiCd, 8, 0)	'仕入先CD…Numeric(8, 0)
	'SQL実行
'	Select Case cfGetSearchData_Param(xSql, xParameterList, xNum, "cfGetKitenDay_Shiiresaki(common.asp)", "selectbox_param", vblnLogFlg)
'	Case SQL_NG
'		Set xParameterList = Nothing
'		Exit Function
'	Case SQL_SUCCESS
'		xNum = CInt(xNum)
		xNum = 0
'	End Select
	Set xParameterList = Nothing
	
	xTmpDate = CDate(LEFT(vstrBaseDay, 10))
	xTmpDate = DateAdd("m", (-1 * xNum), xTmpDate)
	
	rstrKitenDay = DatePart("yyyy", xTmpDate) & "/" & Right("0" & DatePart("m", xTmpDate), 2) & "/" & Right("0" & DatePart("d", xTmpDate), 2)
	
	'正常終了
	cfGetKitenDay_Shiiresaki = True
	
End Function


Function cfGetSelectedTenpoSubQuery_Shiiresaki(ByVal vintMstReferType, ByVal vblnFlagMaintenanceOnly, ByVal vlngLogonShiiresakiCd, _
											   ByVal vintTenpoKbn, ByVal vstrKitenDay, _
											   ByVal vlngSelectedKigyoCd, ByVal vstrSelectedTenpoCd, ByRef rParameterList)
'************************************************************************
'*  関数名      : Function cfGetSelectedTenpoSubQuery_Shiiresaki()
'*  機能概要    : 表示対象店舗セレクトのサブクエリを生成(通常)
'*  引数        : ByVal vintMstReferType        : マスタ参照区分(IN)
'*              :                               （0:[M_企業選択]を参照）
'*              :                               （1:[M_企業仕入先]を参照）
'*              :                               （2:[M_仕入先営業所設定]を参照）
'*              :                               （3:[M_店舗仕入先選択]を参照）
'*              :                               （4:[M_店舗仕入先選択]と[M_仕入先営業所設定]を参照）
'*              :                               （5:[M_企業仕入先]と[M_店舗仕入先選択]と[M_仕入先営業所設定]を参照）
'*              : ByVal vblnFlagMaintenanceOnly : メンテナンス企業限定フラグ(IN)
'*              : ByVal vlngLogonShiiresakiCd   : ログオン仕入先CD(IN)
'*              : ByVal vintTenpoKbn            : 表示店舗区分（0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て）(IN)
'*              : ByVal vstrKitenDay            : 基点日(IN)
'*              : ByVal vlngSelectedKigyoCd     : 選択企業CD(IN)
'*              : ByVal vstrSelectedTenpoCd     : 選択店舗CD(カンマ区切り)(IN)
'*              : ByRef rParameterList          : ParameterListオブジェクト(IN/OUT)
'*  戻り値      : SQL文字列（パラメータ化クエリ対応版）
'*  備考        : ★★★！！こちらは原則使用しないようにする！！★★★
'*  更新履歴    : Rev 13.9.25  仕入先ログイン用追加 新規作成 by 吉村
'*              : Rev 13.10.24 vintMstReferType＝0に対応。=2は暫定対応 by 吉村
'*              : Rev 14.2.24  vblnFlagMaintenanceOnlyの挙動変更 by 吉村
'*              : Rev 14.3.17  cfGetSelectedTenpoSubQuery_ShiiresakiEに処理を委譲 by 吉村
'************************************************************************
	
	cfGetSelectedTenpoSubQuery_Shiiresaki = cfGetSelectedTenpoSubQuery_ShiiresakiE( _
												vintMstReferType, _
												vblnFlagMaintenanceOnly, _
												vlngLogonShiiresakiCd, _
												cfTryCInt(Trim(Session("wk_BrcCd")), 0), _
												vintTenpoKbn, _
												vstrKitenDay, _
												vlngSelectedKigyoCd, _
												vstrSelectedTenpoCd, _
												rParameterList, _
												0)
	
End Function


Function cfGetSelectedTenpoSubQuery_ShiiresakiE(ByVal vintMstReferType, ByVal vblnFlagMaintenanceOnly, ByVal vlngLogonShiiresakiCd, ByVal vintLogonEigyoshoCd, _
												ByVal vintTenpoKbn, ByVal vstrKitenDay, _
												ByVal vstrSelectedKigyoCd, ByVal vstrSelectedTenpoCd, ByRef rParameterList)
'************************************************************************
'*  関数名      : Function cfGetSelectedTenpoSubQuery_ShiiresakiE()
'*  機能概要    : 表示対象店舗セレクトのサブクエリを生成(通常)
'*  引数        : ByVal vintMstReferType        : マスタ参照区分(IN)
'*              :                               （0:[M_企業選択]を参照）
'*              :                               （1:[M_企業仕入先]を参照）
'*              :                               （2:[M_仕入先営業所設定]を参照）
'*              :                               （3:[M_店舗仕入先選択]を参照）
'*              :                               （4:[M_店舗仕入先選択]と[M_仕入先営業所設定]を参照）
'*              :                               （5:[M_企業仕入先]と[M_店舗仕入先選択]と[M_仕入先営業所設定]を参照）
'*              : ByVal vblnFlagMaintenanceOnly : メンテナンス企業限定フラグ(IN)
'*              : ByVal vlngLogonShiiresakiCd   : ログオン仕入先CD(IN)
'*              : ByVal vintLogonEigyoshoCd     : ログオン営業所CDまたは、選択営業所CD(IN)
'*              : ByVal vintTenpoKbn            : 表示店舗区分（0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て）(IN)
'*              : ByVal vstrKitenDay            : 基点日(IN)
'*              : ByVal vstrSelectedKigyoCd     : 選択企業CD(カンマ区切り)(IN)
'*              : ByVal vstrSelectedTenpoCd     : 選択店舗CD(カンマ区切り)(IN)
'*              : ByRef rParameterList          : ParameterListオブジェクト(IN/OUT)
'*  戻り値      : SQL文字列（パラメータ化クエリ対応版）
'*  備考        : ByRef rParameterListには引数に応じてパラメータが追加される。
'*  更新履歴    : Rev 13.9.25  仕入先ログイン用追加 新規作成 by 吉村
'*              : Rev 13.10.24 vintMstReferType＝0に対応。=2は暫定対応 by 吉村
'*              : Rev 14.2.24  vblnFlagMaintenanceOnlyの挙動変更 by 吉村
'*              : Rev 14.3.17  vintMstReferType＝4に対応。 by 吉村
'*              : Rev 16.12.7  選択企業CDについて、(カンマ区切り)指定可に変更 by 吉村
'*              : Rev 17.10.6  vintMstReferType=5に対応 by 鈴木
'*              : Rev 23.4.26  V2A9-488 トーホー様買掛システム（1次フェーズ）（s-1190） by 吉村
'*              : Rev 23.12.19 V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 廣瀬
'************************************************************************
	
	cfGetSelectedTenpoSubQuery_ShiiresakiE = cfGetSelectedTenpoSubQuery_ShiiresakiE2( _
												vintMstReferType, _
												vblnFlagMaintenanceOnly, _
												vlngLogonShiiresakiCd, _
												vintLogonEigyoshoCd, _
												vintTenpoKbn, _
												vstrKitenDay, _
												vstrSelectedKigyoCd, _
												vstrSelectedTenpoCd, _
												rParameterList, _
												0)
	
End Function


Function cfGetSelectedTenpoSubQuery_ShiiresakiE2(ByVal vintMstReferType, ByVal vblnFlagMaintenanceOnly, ByVal vlngLogonShiiresakiCd, ByVal vintLogonEigyoshoCd, _
												ByVal vintTenpoKbn, ByVal vstrKitenDay, _
												ByVal vstrSelectedKigyoCd, ByVal vstrSelectedTenpoCd, ByRef rParameterList, ByVal vintExcludeUnavailable)
'************************************************************************
'*  関数名      : Function cfGetSelectedTenpoSubQuery_ShiiresakiE2()
'*  機能概要    : 表示対象店舗セレクトのサブクエリを生成(通常)
'*  引数        : ByVal vintMstReferType        : マスタ参照区分(IN)
'*              :                               （0:[M_企業選択]を参照）
'*              :                               （1:[M_企業仕入先]を参照）
'*              :                               （2:[M_仕入先営業所設定]を参照）
'*              :                               （3:[M_店舗仕入先選択]を参照）
'*              :                               （4:[M_店舗仕入先選択]と[M_仕入先営業所設定]を参照）
'*              :                               （5:[M_企業仕入先]と[M_店舗仕入先選択]と[M_仕入先営業所設定]を参照）
'*              : ByVal vblnFlagMaintenanceOnly : メンテナンス企業限定フラグ(IN)
'*              : ByVal vlngLogonShiiresakiCd   : ログオン仕入先CD(IN)
'*              : ByVal vintLogonEigyoshoCd     : ログオン営業所CDまたは、選択営業所CD(IN)
'*              : ByVal vintTenpoKbn            : 表示店舗区分（0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て）(IN)
'*              : ByVal vstrKitenDay            : 基点日(IN)
'*              : ByVal vstrSelectedKigyoCd     : 選択企業CD(カンマ区切り)(IN)
'*              : ByVal vstrSelectedTenpoCd     : 選択店舗CD(カンマ区切り)(IN)
'*              : ByRef rParameterList          : ParameterListオブジェクト(IN/OUT)
'*              : ByVal vintExcludeUnavailable  : 参照不可店舗除外フラグ
'*  戻り値      : SQL文字列（パラメータ化クエリ対応版）
'*  備考        : ByRef rParameterListには引数に応じてパラメータが追加される。
'*  更新履歴    : Rev 13.9.25  仕入先ログイン用追加 新規作成 by 吉村
'*              : Rev 13.10.24 vintMstReferType＝0に対応。=2は暫定対応 by 吉村
'*              : Rev 14.2.24  vblnFlagMaintenanceOnlyの挙動変更 by 吉村
'*              : Rev 14.3.17  vintMstReferType＝4に対応。 by 吉村
'*              : Rev 16.12.7  選択企業CDについて、(カンマ区切り)指定可に変更 by 吉村
'*              : Rev 17.10.6  vintMstReferType=5に対応 by 鈴木
'*              : Rev 23.4.26  V2A9-488 トーホー様買掛システム（1次フェーズ）（s-1190） by 吉村
'*              : Rev 23.12.19 V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 廣瀬
'************************************************************************
	Dim xSql
	Dim xArray
	Dim xIdx
	
	xSql = ""
	Select Case CInt(vintMstReferType)
	Case G_CON_MASTER_REFER_TYPE_KIGYO_SELECTION			 '[M_企業選択]を参照
		xSql = xSql & "SELECT"
		xSql = xSql & " [M_店舗].[企業CD]"
		xSql = xSql & ",[M_店舗].[店舗CD]"
		xSql = xSql & ",[M_店舗].[店舗名称]"
		xSql = xSql & " FROM [M_店舗] WITH(NOLOCK)"
		xSql = xSql & " INNER JOIN [M_企業選択] WITH(NOLOCK)"
		xSql = xSql & " ON [M_企業選択].[企業CD] = [M_店舗].[企業CD]"
		xSql = xSql & " LEFT JOIN [M_企業修正] WITH(NOLOCK)"
		xSql = xSql & " ON [M_企業修正].[企業CD] = [M_店舗].[企業CD]"
		xSql = xSql & " LEFT JOIN [M_店舗詳細] WITH(NOLOCK)"
		xSql = xSql & " ON [M_店舗詳細].[企業CD] = [M_店舗].[企業CD]"
		xSql = xSql & " AND [M_店舗詳細].[店舗CD] = [M_店舗].[店舗CD]"
		xSql = xSql & " WHERE [M_企業選択].[仕入先CD] = ?"
		Call rParameterList.AddNumeric(vlngLogonShiiresakiCd, 8, 0)	'仕入先CD…Numeric(8, 0)
		If vstrSelectedKigyoCd > "" And InStr("," & Trim(CStr(vstrSelectedKigyoCd)) & ",", ",0,") = 0 Then
			xArray = Split(CStr(vstrSelectedKigyoCd), ",")
			xSql = xSql & " AND [M_企業選択].[企業CD] IN ("
			For xIdx = 0 To UBound(xArray)
				If xIdx = 0 Then
					xSql = xSql & "?"
				Else
					xSql = xSql & ", ?"
				End If
				Call rParameterList.AddNumeric(xArray(xIdx), 8, 0)		'企業CD…Numeric(8, 0)
			Next
			xSql = xSql & ")"
		End If
		If InStr("," & Trim(CStr(vstrSelectedTenpoCd)) & ",", ",0,") = 0 Then
			xArray = Split(vstrSelectedTenpoCd, ",")
			If Len(xArray(0)) = 12 Then
				xSql = xSql & " AND ("
				For xIdx = 0 To UBound(xArray)
					If xIdx = 0 Then
						xSql = xSql & "([M_店舗].[企業CD] = ? AND [M_店舗].[店舗CD] = ?)"
					Else
						xSql = xSql & " OR ([M_店舗].[企業CD] = ? AND [M_店舗].[店舗CD] = ?)"
					End If
					Call rParameterList.AddNumeric(CLng(Left(xArray(xIdx), 8)), 8, 0)	'企業CD…Numeric(8, 0)
					Call rParameterList.AddNumeric(CLng(Right(xArray(xIdx), 4)), 4, 0)	'店舗CD…Numeric(4, 0)
				Next
				xSql = xSql & ")"
			Else
				xSql = xSql & " AND [M_店舗].[店舗CD] IN ("
				For xIdx = 0 To UBound(xArray)
					If xIdx = 0 Then
						xSql = xSql & "?"
					Else
						xSql = xSql & ", ?"
					End If
					Call rParameterList.AddNumeric(xArray(xIdx), 4, 0)		'店舗CD…Numeric(4, 0)
				Next
				xSql = xSql & ")"
			End If
		End If
		Select Case CInt(vintTenpoKbn)
		Case G_CON_TENPO_KBN_TENPO			 '店舗
			xSql = xSql & " AND [M_店舗].[店舗区分] = 0"
		Case G_CON_TENPO_KBN_TENPO_HONBU	 '店舗+本部
			xSql = xSql & " AND [M_店舗].[店舗区分] IN (0, 1)"
		Case G_CON_TENPO_KBN_TENPO_HAISOU	 '店舗+配送
			xSql = xSql & " AND [M_店舗].[店舗区分] IN (0, 2)"
		Case G_CON_TENPO_KBN_HONBU_HAISOU	 '本部+配送
			xSql = xSql & " AND [M_店舗].[店舗区分] IN (1, 2)"
		Case G_CON_TENPO_KBN_HAISOU			 '配送
			xSql = xSql & " AND [M_店舗].[店舗区分] = 2"
		End Select
		If CStr(vstrKitenDay) <> "" Then
			xSql = xSql & " AND (CASE WHEN [M_店舗詳細].[ASPITﾃﾞｰﾀ終了日付] <> '9999/99/99'"
			xSql = xSql & " THEN CONVERT(VARCHAR, DATEADD(MONTH, [M_企業修正].[終了店舗表示期間], [M_店舗詳細].[ASPITﾃﾞｰﾀ終了日付]), 111)"
			xSql = xSql & " ELSE '9999/99/99'"
			xSql = xSql & " END) >= ?"
			Call rParameterList.AddVarchar(vstrKitenDay, 10)		'表示切替日…Varchar(10)
		End If
	Case G_CON_MASTER_REFER_TYPE_KIGYO_SHIIRESAKI			 '[M_企業仕入先]を参照
		xSql = xSql & "SELECT"
		xSql = xSql & " [M_店舗].[企業CD]"
		xSql = xSql & ",[M_店舗].[店舗CD]"
		xSql = xSql & ",[M_店舗].[店舗名称]"
		xSql = xSql & " FROM [M_店舗] WITH(NOLOCK)"
		xSql = xSql & " INNER JOIN [M_企業仕入先] WITH(NOLOCK)"
		xSql = xSql & " ON [M_企業仕入先].[企業CD] = [M_店舗].[企業CD]"
		xSql = xSql & " LEFT JOIN [M_企業修正] WITH(NOLOCK)"
		xSql = xSql & " ON [M_企業修正].[企業CD] = [M_店舗].[企業CD]"
		xSql = xSql & " LEFT JOIN [M_店舗詳細] WITH(NOLOCK)"
		xSql = xSql & " ON [M_店舗詳細].[企業CD] = [M_店舗].[企業CD]"
		xSql = xSql & " AND [M_店舗詳細].[店舗CD] = [M_店舗].[店舗CD]"
		xSql = xSql & " WHERE [M_企業仕入先].[仕入先CD] = ?"
		Call rParameterList.AddNumeric(vlngLogonShiiresakiCd, 8, 0)	'仕入先CD…Numeric(8, 0)
		If vstrSelectedKigyoCd > "" And InStr("," & Trim(CStr(vstrSelectedKigyoCd)) & ",", ",0,") = 0 Then
			xArray = Split(CStr(vstrSelectedKigyoCd), ",")
			xSql = xSql & " AND [M_企業仕入先].[企業CD] IN ("
			For xIdx = 0 To UBound(xArray)
				If xIdx = 0 Then
					xSql = xSql & "?"
				Else
					xSql = xSql & ", ?"
				End If
				Call rParameterList.AddNumeric(xArray(xIdx), 8, 0)		'企業CD…Numeric(8, 0)
			Next
			xSql = xSql & ")"
		End If
		If vblnFlagMaintenanceOnly Then
			xSql = xSql & " AND [M_企業仕入先].[OBﾒﾝﾃ区分] IN (1, 2)"
		End If
		If InStr("," & Trim(CStr(vstrSelectedTenpoCd)) & ",", ",0,") = 0 Then
			xArray = Split(vstrSelectedTenpoCd, ",")
			If Len(xArray(0)) = 12 Then
				xSql = xSql & " AND ("
				For xIdx = 0 To UBound(xArray)
					If xIdx = 0 Then
						xSql = xSql & "([M_店舗].[企業CD] = ? AND [M_店舗].[店舗CD] = ?)"
					Else
						xSql = xSql & " OR ([M_店舗].[企業CD] = ? AND [M_店舗].[店舗CD] = ?)"
					End If
					Call rParameterList.AddNumeric(CLng(Left(xArray(xIdx), 8)), 8, 0)	'企業CD…Numeric(8, 0)
					Call rParameterList.AddNumeric(CLng(Right(xArray(xIdx), 4)), 4, 0)	'店舗CD…Numeric(4, 0)
				Next
				xSql = xSql & ")"
			Else
				xSql = xSql & " AND [M_店舗].[店舗CD] IN ("
				For xIdx = 0 To UBound(xArray)
					If xIdx = 0 Then
						xSql = xSql & "?"
					Else
						xSql = xSql & ", ?"
					End If
					Call rParameterList.AddNumeric(xArray(xIdx), 4, 0)		'店舗CD…Numeric(4, 0)
				Next
				xSql = xSql & ")"
			End If
		End If
		Select Case CInt(vintTenpoKbn)
		Case G_CON_TENPO_KBN_TENPO			 '店舗
			xSql = xSql & " AND [M_店舗].[店舗区分] = 0"
		Case G_CON_TENPO_KBN_TENPO_HONBU	 '店舗+本部
			xSql = xSql & " AND [M_店舗].[店舗区分] IN (0, 1)"
		Case G_CON_TENPO_KBN_TENPO_HAISOU	 '店舗+配送
			xSql = xSql & " AND [M_店舗].[店舗区分] IN (0, 2)"
		Case G_CON_TENPO_KBN_HONBU_HAISOU	 '本部+配送
			xSql = xSql & " AND [M_店舗].[店舗区分] IN (1, 2)"
		Case G_CON_TENPO_KBN_HAISOU			 '配送
			xSql = xSql & " AND [M_店舗].[店舗区分] = 2"
		End Select
		If CStr(vstrKitenDay) <> "" Then
			xSql = xSql & " AND (CASE WHEN [M_店舗詳細].[ASPITﾃﾞｰﾀ終了日付] <> '9999/99/99'"
			xSql = xSql & " THEN CONVERT(VARCHAR, DATEADD(MONTH, [M_企業修正].[終了店舗表示期間], [M_店舗詳細].[ASPITﾃﾞｰﾀ終了日付]), 111)"
			xSql = xSql & " ELSE '9999/99/99'"
			xSql = xSql & " END) >= ?"
			Call rParameterList.AddVarchar(vstrKitenDay, 10)		'表示切替日…Varchar(10)
		End If
	Case G_CON_MASTER_REFER_TYPE_SHIIRE_EIGYOSHO			 '[M_仕入先営業所設定]を参照
		xSql = xSql & "SELECT"
		xSql = xSql & " [M_店舗].[企業CD]"
		xSql = xSql & ",[M_店舗].[店舗CD]"
		xSql = xSql & ",[M_店舗].[店舗名称]"
		xSql = xSql & " FROM [M_店舗] WITH(NOLOCK)"
		xSql = xSql & " INNER JOIN [M_仕入先営業所設定] WITH(NOLOCK)"
		xSql = xSql & " ON [M_仕入先営業所設定].[企業CD] = [M_店舗].[企業CD]"
		xSql = xSql & " AND [M_仕入先営業所設定].[店舗CD] = [M_店舗].[店舗CD]"
		xSql = xSql & " LEFT JOIN [M_企業修正] WITH(NOLOCK)"
		xSql = xSql & " ON [M_企業修正].[企業CD] = [M_店舗].[企業CD]"
		xSql = xSql & " LEFT JOIN [M_店舗詳細] WITH(NOLOCK)"
		xSql = xSql & " ON [M_店舗詳細].[企業CD] = [M_店舗].[企業CD]"
		xSql = xSql & " AND [M_店舗詳細].[店舗CD] = [M_店舗].[店舗CD]"
		xSql = xSql & " WHERE [M_仕入先営業所設定].[仕入先CD] = ?"
		Call rParameterList.AddNumeric(vlngLogonShiiresakiCd, 8, 0)	'仕入先CD…Numeric(8, 0)
		If vstrSelectedKigyoCd > "" And InStr("," & Trim(CStr(vstrSelectedKigyoCd)) & ",", ",0,") = 0 Then
			xArray = Split(CStr(vstrSelectedKigyoCd), ",")
			xSql = xSql & " AND [M_仕入先営業所設定].[企業CD] IN ("
			For xIdx = 0 To UBound(xArray)
				If xIdx = 0 Then
					xSql = xSql & "?"
				Else
					xSql = xSql & ", ?"
				End If
				Call rParameterList.AddNumeric(xArray(xIdx), 8, 0)		'企業CD…Numeric(8, 0)
			Next
			xSql = xSql & ")"
		End If
		If InStr("," & Trim(CStr(vstrSelectedTenpoCd)) & ",", ",0,") = 0 Then
			xArray = Split(vstrSelectedTenpoCd, ",")
			If Len(xArray(0)) = 12 Then
				xSql = xSql & " AND ("
				For xIdx = 0 To UBound(xArray)
					If xIdx = 0 Then
						xSql = xSql & "([M_店舗].[企業CD] = ? AND [M_店舗].[店舗CD] = ?)"
					Else
						xSql = xSql & " OR ([M_店舗].[企業CD] = ? AND [M_店舗].[店舗CD] = ?)"
					End If
					Call rParameterList.AddNumeric(CLng(Left(xArray(xIdx), 8)), 8, 0)	'企業CD…Numeric(8, 0)
					Call rParameterList.AddNumeric(CLng(Right(xArray(xIdx), 4)), 4, 0)	'店舗CD…Numeric(4, 0)
				Next
				xSql = xSql & ")"
			Else
				xSql = xSql & " AND [M_店舗].[店舗CD] IN ("
				For xIdx = 0 To UBound(xArray)
					If xIdx = 0 Then
						xSql = xSql & "?"
					Else
						xSql = xSql & ", ?"
					End If
					Call rParameterList.AddNumeric(xArray(xIdx), 4, 0)		'店舗CD…Numeric(4, 0)
				Next
				xSql = xSql & ")"
			End If
		End If
		Select Case CInt(vintTenpoKbn)
		Case G_CON_TENPO_KBN_TENPO			 '店舗
			xSql = xSql & " AND [M_店舗].[店舗区分] = 0"
		Case G_CON_TENPO_KBN_TENPO_HONBU	 '店舗+本部
			xSql = xSql & " AND [M_店舗].[店舗区分] IN (0, 1)"
		Case G_CON_TENPO_KBN_TENPO_HAISOU	 '店舗+配送
			xSql = xSql & " AND [M_店舗].[店舗区分] IN (0, 2)"
		Case G_CON_TENPO_KBN_HONBU_HAISOU	 '本部+配送
			xSql = xSql & " AND [M_店舗].[店舗区分] IN (1, 2)"
		Case G_CON_TENPO_KBN_HAISOU			 '配送
			xSql = xSql & " AND [M_店舗].[店舗区分] = 2"
		End Select
		If CStr(vstrKitenDay) <> "" Then
			xSql = xSql & " AND (CASE WHEN [M_店舗詳細].[ASPITﾃﾞｰﾀ終了日付] <> '9999/99/99'"
			xSql = xSql & " THEN CONVERT(VARCHAR, DATEADD(MONTH, [M_企業修正].[終了店舗表示期間], [M_店舗詳細].[ASPITﾃﾞｰﾀ終了日付]), 111)"
			xSql = xSql & " ELSE '9999/99/99'"
			xSql = xSql & " END) >= ?"
			Call rParameterList.AddVarchar(vstrKitenDay, 10)		'表示切替日…Varchar(10)
		End If
	Case G_CON_MASTER_REFER_TYPE_TENPO_SHIIRE_SELECTION		'[M_店舗仕入先選択]を参照
		xSql = xSql & "SELECT"
		xSql = xSql & " [M_店舗].[企業CD]"
		xSql = xSql & ",[M_店舗].[店舗CD]"
		xSql = xSql & ",[M_店舗].[店舗名称]"
		xSql = xSql & " FROM [M_店舗] WITH(NOLOCK)"
		xSql = xSql & " INNER JOIN [M_店舗仕入先選択] WITH(NOLOCK)"
		xSql = xSql & " ON [M_店舗仕入先選択].[企業CD] = [M_店舗].[企業CD]"
		xSql = xSql & " AND [M_店舗仕入先選択].[店舗CD] = [M_店舗].[店舗CD]"
		xSql = xSql & " LEFT JOIN [M_企業修正] WITH(NOLOCK)"
		xSql = xSql & " ON [M_企業修正].[企業CD] = [M_店舗].[企業CD]"
		xSql = xSql & " LEFT JOIN [M_店舗詳細] WITH(NOLOCK)"
		xSql = xSql & " ON [M_店舗詳細].[企業CD] = [M_店舗].[企業CD]"
		xSql = xSql & " AND [M_店舗詳細].[店舗CD] = [M_店舗].[店舗CD]"
		xSql = xSql & " WHERE [M_店舗仕入先選択].[仕入先CD] = ?"
		xSql = xSql & " AND [M_店舗仕入先選択].[店舗CD] > 0"
		Call rParameterList.AddNumeric(vlngLogonShiiresakiCd, 8, 0)	'仕入先CD…Numeric(8, 0)
		If vstrSelectedKigyoCd > "" And InStr("," & Trim(CStr(vstrSelectedKigyoCd)) & ",", ",0,") = 0 Then
			xArray = Split(CStr(vstrSelectedKigyoCd), ",")
			xSql = xSql & " AND [M_店舗仕入先選択].[企業CD] IN ("
			For xIdx = 0 To UBound(xArray)
				If xIdx = 0 Then
					xSql = xSql & "?"
				Else
					xSql = xSql & ", ?"
				End If
				Call rParameterList.AddNumeric(xArray(xIdx), 8, 0)		'企業CD…Numeric(8, 0)
			Next
			xSql = xSql & ")"
		End If
		If InStr("," & Trim(CStr(vstrSelectedTenpoCd)) & ",", ",0,") = 0 Then
			xArray = Split(vstrSelectedTenpoCd, ",")
			If Len(xArray(0)) = 12 Then
				xSql = xSql & " AND ("
				For xIdx = 0 To UBound(xArray)
					If xIdx = 0 Then
						xSql = xSql & "([M_店舗].[企業CD] = ? AND [M_店舗].[店舗CD] = ?)"
					Else
						xSql = xSql & " OR ([M_店舗].[企業CD] = ? AND [M_店舗].[店舗CD] = ?)"
					End If
					Call rParameterList.AddNumeric(CLng(Left(xArray(xIdx), 8)), 8, 0)	'企業CD…Numeric(8, 0)
					Call rParameterList.AddNumeric(CLng(Right(xArray(xIdx), 4)), 4, 0)	'店舗CD…Numeric(4, 0)
				Next
				xSql = xSql & ")"
			Else
				xSql = xSql & " AND [M_店舗].[店舗CD] IN ("
				For xIdx = 0 To UBound(xArray)
					If xIdx = 0 Then
						xSql = xSql & "?"
					Else
						xSql = xSql & ", ?"
					End If
					Call rParameterList.AddNumeric(xArray(xIdx), 4, 0)		'店舗CD…Numeric(4, 0)
				Next
				xSql = xSql & ")"
			End If
		End If
		Select Case CInt(vintTenpoKbn)
		Case G_CON_TENPO_KBN_TENPO			 '店舗
			xSql = xSql & " AND [M_店舗].[店舗区分] = 0"
		Case G_CON_TENPO_KBN_TENPO_HONBU	 '店舗+本部
			xSql = xSql & " AND [M_店舗].[店舗区分] IN (0, 1)"
		Case G_CON_TENPO_KBN_TENPO_HAISOU	 '店舗+配送
			xSql = xSql & " AND [M_店舗].[店舗区分] IN (0, 2)"
		Case G_CON_TENPO_KBN_HONBU_HAISOU	 '本部+配送
			xSql = xSql & " AND [M_店舗].[店舗区分] IN (1, 2)"
		Case G_CON_TENPO_KBN_HAISOU			 '配送
			xSql = xSql & " AND [M_店舗].[店舗区分] = 2"
		End Select
		If CStr(vstrKitenDay) <> "" Then
			xSql = xSql & " AND (CASE WHEN [M_店舗詳細].[ASPITﾃﾞｰﾀ終了日付] <> '9999/99/99'"
			xSql = xSql & " THEN CONVERT(VARCHAR, DATEADD(MONTH, [M_企業修正].[終了店舗表示期間], [M_店舗詳細].[ASPITﾃﾞｰﾀ終了日付]), 111)"
			xSql = xSql & " ELSE '9999/99/99'"
			xSql = xSql & " END) >= ?"
			Call rParameterList.AddVarchar(vstrKitenDay, 10)		'表示切替日…Varchar(10)
		End If
	Case G_CON_MASTER_REFER_TYPE_TENPO_SHIIRE_SELECTION_SHIIRE_EIGYOSHO			 '[M_店舗仕入先選択]と[M_仕入先営業所設定]を参照
		xSql = xSql & "SELECT"
		xSql = xSql & " [M_店舗].[企業CD]"
		xSql = xSql & ",[M_店舗].[店舗CD]"
		xSql = xSql & ",[M_店舗].[店舗名称]"
		xSql = xSql & " FROM [M_店舗] WITH(NOLOCK)"
		xSql = xSql & " INNER JOIN [M_店舗仕入先選択] WITH(NOLOCK)"
		xSql = xSql & " ON [M_店舗仕入先選択].[企業CD] = [M_店舗].[企業CD]"
		xSql = xSql & " AND [M_店舗仕入先選択].[店舗CD] = [M_店舗].[店舗CD]"
		xSql = xSql & " LEFT JOIN [M_仕入先営業所設定] WITH(NOLOCK)"
		xSql = xSql & " ON [M_仕入先営業所設定].[企業CD] = [M_店舗仕入先選択].[企業CD]"
		xSql = xSql & " AND [M_仕入先営業所設定].[仕入先CD] = [M_店舗仕入先選択].[仕入先CD]"
		xSql = xSql & " AND [M_仕入先営業所設定].[店舗CD] = [M_店舗仕入先選択].[店舗CD]"
		xSql = xSql & " LEFT JOIN [M_企業修正] WITH(NOLOCK)"
		xSql = xSql & " ON [M_企業修正].[企業CD] = [M_店舗].[企業CD]"
		xSql = xSql & " LEFT JOIN [M_店舗詳細] WITH(NOLOCK)"
		xSql = xSql & " ON [M_店舗詳細].[企業CD] = [M_店舗].[企業CD]"
		xSql = xSql & " AND [M_店舗詳細].[店舗CD] = [M_店舗].[店舗CD]"
        xSql = xSql & " LEFT JOIN [M_企業仕入先] WITH(NOLOCK)"
		xSql = xSql & " ON [M_企業仕入先].[企業CD] = [M_店舗仕入先選択].[企業CD]"
		xSql = xSql & " AND [M_企業仕入先].[仕入先CD] = [M_店舗仕入先選択].[仕入先CD]"
        xSql = xSql & " LEFT JOIN [M_仕入先] WITH(NOLOCK)"
		xSql = xSql & " ON [M_仕入先].[仕入先CD] = [M_店舗仕入先選択].[仕入先CD]"
		xSql = xSql & " WHERE [M_店舗仕入先選択].[仕入先CD] = ?"
		xSql = xSql & " AND [M_店舗仕入先選択].[店舗CD] > 0"
		Call rParameterList.AddNumeric(vlngLogonShiiresakiCd, 8, 0)	'仕入先CD…Numeric(8, 0)
		If vstrSelectedKigyoCd > "" And InStr("," & Trim(CStr(vstrSelectedKigyoCd)) & ",", ",0,") = 0 Then
			xArray = Split(CStr(vstrSelectedKigyoCd), ",")
			xSql = xSql & " AND [M_店舗仕入先選択].[企業CD] IN ("
			For xIdx = 0 To UBound(xArray)
				If xIdx = 0 Then
					xSql = xSql & "?"
				Else
					xSql = xSql & ", ?"
				End If
				Call rParameterList.AddNumeric(xArray(xIdx), 8, 0)		'企業CD…Numeric(8, 0)
			Next
			xSql = xSql & ")"
		End If
		If Session("Wk_BrcCd") > 0 Then
			'営業所ありユーザの場合
			If CStr(vintLogonEigyoshoCd) = Session("Wk_BrcCd") Or CStr(vintLogonEigyoshoCd) = G_CON_S_ALL_EIGYOSHO Then
				'ログオン営業所と同じ営業所または全ての営業所を指定
				xSql = xSql & " AND ([M_企業仕入先].[ﾄｰﾎｰ発注グループ利用フラグ] = 1 OR [M_仕入先営業所設定].[営業所CD] = ?)"
				Call rParameterList.AddNumeric(Session("Wk_BrcCd"), 4, 0)	'営業所CD…Numeric(4, 0)
			Else
				'ログオン営業所と異なる営業所または営業所未設定を指定
				xSql = xSql & " AND ([M_企業仕入先].[ﾄｰﾎｰ発注グループ利用フラグ] = 1)"
			End If
		Else
			'営業所なしユーザの場合
			If CStr(vintLogonEigyoshoCd) = "0" Or CStr(vintLogonEigyoshoCd) = G_CON_S_ALL_EIGYOSHO Then
				'営業所未設定または全ての営業所を指定
				xSql = xSql & " AND ([M_企業仕入先].[ﾄｰﾎｰ発注グループ利用フラグ] = 1 OR [M_仕入先営業所設定].[営業所CD] IS NULL)"
			Else
				'営業所指定あり
				xSql = xSql & " AND ([M_企業仕入先].[ﾄｰﾎｰ発注グループ利用フラグ] = 1 OR ([M_仕入先].[営業所無しユーザ全営業所操作フラグ] = 1 AND [M_仕入先営業所設定].[営業所CD] = ?))"
				Call rParameterList.AddNumeric(vintLogonEigyoshoCd, 4, 0)	'営業所CD…Numeric(4, 0)
			End If
		End If
		If InStr("," & Trim(CStr(vstrSelectedTenpoCd)) & ",", ",0,") = 0 Then
			xArray = Split(vstrSelectedTenpoCd, ",")
			If Len(xArray(0)) = 12 Then
				xSql = xSql & " AND ("
				For xIdx = 0 To UBound(xArray)
					If xIdx = 0 Then
						xSql = xSql & "([M_店舗].[企業CD] = ? AND [M_店舗].[店舗CD] = ?)"
					Else
						xSql = xSql & " OR ([M_店舗].[企業CD] = ? AND [M_店舗].[店舗CD] = ?)"
					End If
					Call rParameterList.AddNumeric(CLng(Left(xArray(xIdx), 8)), 8, 0)	'企業CD…Numeric(8, 0)
					Call rParameterList.AddNumeric(CLng(Right(xArray(xIdx), 4)), 4, 0)	'店舗CD…Numeric(4, 0)
				Next
				xSql = xSql & ")"
			Else
				xSql = xSql & " AND [M_店舗].[店舗CD] IN ("
				For xIdx = 0 To UBound(xArray)
					If xIdx = 0 Then
						xSql = xSql & "?"
					Else
						xSql = xSql & ", ?"
					End If
					Call rParameterList.AddNumeric(xArray(xIdx), 4, 0)		'店舗CD…Numeric(4, 0)
				Next
				xSql = xSql & ")"
			End If
		End If
		Select Case CInt(vintTenpoKbn)
		Case G_CON_TENPO_KBN_TENPO			 '店舗
			xSql = xSql & " AND [M_店舗].[店舗区分] = 0"
		Case G_CON_TENPO_KBN_TENPO_HONBU	 '店舗+本部
			xSql = xSql & " AND [M_店舗].[店舗区分] IN (0, 1)"
		Case G_CON_TENPO_KBN_TENPO_HAISOU	 '店舗+配送
			xSql = xSql & " AND [M_店舗].[店舗区分] IN (0, 2)"
		Case G_CON_TENPO_KBN_HONBU_HAISOU	 '本部+配送
			xSql = xSql & " AND [M_店舗].[店舗区分] IN (1, 2)"
		Case G_CON_TENPO_KBN_HAISOU			 '配送
			xSql = xSql & " AND [M_店舗].[店舗区分] = 2"
		End Select
		If CStr(vstrKitenDay) <> "" Then
			xSql = xSql & " AND (CASE WHEN [M_店舗詳細].[ASPITﾃﾞｰﾀ終了日付] <> '9999/99/99'"
			xSql = xSql & " THEN CONVERT(VARCHAR, DATEADD(MONTH, [M_企業修正].[終了店舗表示期間], [M_店舗詳細].[ASPITﾃﾞｰﾀ終了日付]), 111)"
			xSql = xSql & " ELSE '9999/99/99'"
			xSql = xSql & " END) >= ?"
			Call rParameterList.AddVarchar(vstrKitenDay, 10)		'表示切替日…Varchar(10)
		End If
    Case G_CON_MASTER_REFER_TYPE_KIGYO_SHIIRESAKI_TENPO_SHIIRE_SELECTION_SHIIRE_EIGYOSHO    '[M_企業仕入先]と[M_店舗仕入先選択]と[M_仕入先営業所設定]を参照
		xSql = xSql & "SELECT"
		xSql = xSql & " [M_店舗].[企業CD]"
		xSql = xSql & ",[M_店舗].[店舗CD]"
		xSql = xSql & ",[M_店舗].[店舗名称]"
		xSql = xSql & " FROM [M_店舗] WITH(NOLOCK)"
		xSql = xSql & " INNER JOIN [M_店舗仕入先選択] WITH(NOLOCK)"
		xSql = xSql & " ON [M_店舗仕入先選択].[企業CD] = [M_店舗].[企業CD]"
		xSql = xSql & " AND [M_店舗仕入先選択].[店舗CD] = [M_店舗].[店舗CD]"
        xSql = xSql & " INNER JOIN [M_企業仕入先] WITH(NOLOCK)"
		xSql = xSql & " ON [M_企業仕入先].[企業CD] = [M_店舗仕入先選択].[企業CD]"
		xSql = xSql & " AND [M_企業仕入先].[仕入先CD] = [M_店舗仕入先選択].[仕入先CD]"
		xSql = xSql & " LEFT JOIN [M_仕入先営業所設定] WITH(NOLOCK)"
		xSql = xSql & " ON [M_仕入先営業所設定].[企業CD] = [M_店舗仕入先選択].[企業CD]"
		xSql = xSql & " AND [M_仕入先営業所設定].[仕入先CD] = [M_店舗仕入先選択].[仕入先CD]"
		xSql = xSql & " AND [M_仕入先営業所設定].[店舗CD] = [M_店舗仕入先選択].[店舗CD]"
		xSql = xSql & " LEFT JOIN [M_企業修正] WITH(NOLOCK)"
		xSql = xSql & " ON [M_企業修正].[企業CD] = [M_店舗].[企業CD]"
		xSql = xSql & " LEFT JOIN [M_店舗詳細] WITH(NOLOCK)"
		xSql = xSql & " ON [M_店舗詳細].[企業CD] = [M_店舗].[企業CD]"
		xSql = xSql & " AND [M_店舗詳細].[店舗CD] = [M_店舗].[店舗CD]"
        xSql = xSql & " LEFT JOIN [M_仕入先] WITH(NOLOCK)"
		xSql = xSql & " ON [M_仕入先].[仕入先CD] = [M_店舗仕入先選択].[仕入先CD]"
		xSql = xSql & " WHERE [M_店舗仕入先選択].[仕入先CD] = ?"
		xSql = xSql & " AND [M_店舗仕入先選択].[店舗CD] > 0"
		Call rParameterList.AddNumeric(vlngLogonShiiresakiCd, 8, 0)	'仕入先CD…Numeric(8, 0)
		If vstrSelectedKigyoCd > "" And InStr("," & Trim(CStr(vstrSelectedKigyoCd)) & ",", ",0,") = 0 Then
			xArray = Split(CStr(vstrSelectedKigyoCd), ",")
			xSql = xSql & " AND [M_店舗仕入先選択].[企業CD] IN ("
			For xIdx = 0 To UBound(xArray)
				If xIdx = 0 Then
					xSql = xSql & "?"
				Else
					xSql = xSql & ", ?"
				End If
				Call rParameterList.AddNumeric(xArray(xIdx), 8, 0)		'企業CD…Numeric(8, 0)
			Next
			xSql = xSql & ")"
		End If
		If Session("Wk_BrcCd") > 0 Then
			'営業所ありユーザの場合
			If CStr(vintLogonEigyoshoCd) = Session("Wk_BrcCd") Or CStr(vintLogonEigyoshoCd) = G_CON_S_ALL_EIGYOSHO Then
				'ログオン営業所と同じ営業所または全ての営業所を指定
				xSql = xSql & " AND ([M_企業仕入先].[ﾄｰﾎｰ発注グループ利用フラグ] = 1 OR [M_仕入先営業所設定].[営業所CD] = ?)"
				Call rParameterList.AddNumeric(Session("Wk_BrcCd"), 4, 0)	'営業所CD…Numeric(4, 0)
			Else
				'ログオン営業所と異なる営業所または営業所未設定を指定
				xSql = xSql & " AND ([M_企業仕入先].[ﾄｰﾎｰ発注グループ利用フラグ] = 1)"
			End If
		Else
			'営業所なしユーザの場合
			If CStr(vintLogonEigyoshoCd) = "0" Or CStr(vintLogonEigyoshoCd) = G_CON_S_ALL_EIGYOSHO Then
				'営業所未設定または全ての営業所を指定
				xSql = xSql & " AND ([M_企業仕入先].[ﾄｰﾎｰ発注グループ利用フラグ] = 1 OR [M_仕入先営業所設定].[営業所CD] IS NULL)"
			Else
				'営業所指定あり
				xSql = xSql & " AND ([M_企業仕入先].[ﾄｰﾎｰ発注グループ利用フラグ] = 1 OR ([M_仕入先].[営業所無しユーザ全営業所操作フラグ] = 1 AND [M_仕入先営業所設定].[営業所CD] = ?))"
				Call rParameterList.AddNumeric(vintLogonEigyoshoCd, 4, 0)	'営業所CD…Numeric(4, 0)
			End If
		End If
		If InStr("," & Trim(CStr(vstrSelectedTenpoCd)) & ",", ",0,") = 0 Then
			xArray = Split(vstrSelectedTenpoCd, ",")
			If Len(xArray(0)) = 12 Then
				xSql = xSql & " AND ("
				For xIdx = 0 To UBound(xArray)
					If xIdx = 0 Then
						xSql = xSql & "([M_店舗].[企業CD] = ? AND [M_店舗].[店舗CD] = ?)"
					Else
						xSql = xSql & " OR ([M_店舗].[企業CD] = ? AND [M_店舗].[店舗CD] = ?)"
					End If
					Call rParameterList.AddNumeric(CLng(Left(xArray(xIdx), 8)), 8, 0)	'企業CD…Numeric(8, 0)
					Call rParameterList.AddNumeric(CLng(Right(xArray(xIdx), 4)), 4, 0)	'店舗CD…Numeric(4, 0)
				Next
				xSql = xSql & ")"
			Else
				xSql = xSql & " AND [M_店舗].[店舗CD] IN ("
				For xIdx = 0 To UBound(xArray)
					If xIdx = 0 Then
						xSql = xSql & "?"
					Else
						xSql = xSql & ", ?"
					End If
					Call rParameterList.AddNumeric(xArray(xIdx), 4, 0)		'店舗CD…Numeric(4, 0)
				Next
				xSql = xSql & ")"
			End If
		End If
		Select Case CInt(vintTenpoKbn)
		Case G_CON_TENPO_KBN_TENPO			 '店舗
			xSql = xSql & " AND [M_店舗].[店舗区分] = 0"
		Case G_CON_TENPO_KBN_TENPO_HONBU	 '店舗+本部
			xSql = xSql & " AND [M_店舗].[店舗区分] IN (0, 1)"
		Case G_CON_TENPO_KBN_TENPO_HAISOU	 '店舗+配送
			xSql = xSql & " AND [M_店舗].[店舗区分] IN (0, 2)"
		Case G_CON_TENPO_KBN_HONBU_HAISOU	 '本部+配送
			xSql = xSql & " AND [M_店舗].[店舗区分] IN (1, 2)"
		Case G_CON_TENPO_KBN_HAISOU			 '配送
			xSql = xSql & " AND [M_店舗].[店舗区分] = 2"
		End Select
		If CStr(vstrKitenDay) <> "" Then
			xSql = xSql & " AND (CASE WHEN [M_店舗詳細].[ASPITﾃﾞｰﾀ終了日付] <> '9999/99/99'"
			xSql = xSql & " THEN CONVERT(VARCHAR, DATEADD(MONTH, [M_企業修正].[終了店舗表示期間], [M_店舗詳細].[ASPITﾃﾞｰﾀ終了日付]), 111)"
			xSql = xSql & " ELSE '9999/99/99'"
			xSql = xSql & " END) >= ?"
			Call rParameterList.AddVarchar(vstrKitenDay, 10)		'表示切替日…Varchar(10)
		End If
    
	End Select
	

	If CInt(vintExcludeUnavailable) = 1 Then
		'参照不可店舗を省く
		xSql = xSql & " AND NOT EXISTS"
		xSql = xSql & " (SELECT * FROM [M_仕入先ユーザ参照不可店舗] WITH(NOLOCK)"
		xSql = xSql & " WHERE [M_仕入先ユーザ参照不可店舗].[参照不可企業CD] = [M_店舗].[企業CD]"
		xSql = xSql & " AND [M_仕入先ユーザ参照不可店舗].[参照不可店舗CD] IN (0, [M_店舗].[店舗CD])"
		xSql = xSql & " AND [M_仕入先ユーザ参照不可店舗].[企業CD] = ?"
		xSql = xSql & " AND [M_仕入先ユーザ参照不可店舗].[ﾕｰｻﾞID] = ?"
		xSql = xSql & " )"
		Call rParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)		'ログイン仕入先CD
		Call rParameterList.AddVarchar(Session("LogonId"), 8)		'ユーザID
	End If
	
	'生成SQLを返却
	cfGetSelectedTenpoSubQuery_ShiiresakiE2 = xSql
	
End Function

Function cfGetSelectedTenpoSubQuery_Choai(ByVal vlngLogonShiiresakiCd, ByVal vintTenpoKbn, _
											ByVal vstrKitenDay, ByRef rParameterList, ByVal vintExcludeUnavailable)
'************************************************************************
'*  関数名      : Function cfGetSelectedTenpoSubQuery_Choai()
'*  機能概要    : 表示対象店舗セレクトのサブクエリを生成(帳合先用)
'*              : ByVal vlngLogonShiiresakiCd   : ログオン仕入先CD(IN)
'*              : ByVal vintTenpoKbn            : 表示店舗区分（0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て）(IN)
'*              : ByVal vstrKitenDay            : 基点日(IN)
'*              : ByRef rParameterList          : ParameterListオブジェクト(IN/OUT)
'*              : ByVal vintExcludeUnavailable  : 参照不可店舗除外フラグ
'*  戻り値      : SQL文字列（パラメータ化クエリ対応版）
'*  備考        : ByRef rParameterListには引数に応じてパラメータが追加される。
'*  更新履歴    : Rev 23.12.19 V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 廣瀬
'************************************************************************
	Dim xSql

	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " [M_店舗].[企業CD]"
	xSql = xSql & ",[M_店舗].[店舗CD]"
	xSql = xSql & ",[M_店舗].[店舗名称]"
	xSql = xSql & " FROM [M_店舗] WITH(NOLOCK)"
	xSql = xSql & " INNER JOIN [M_ﾄｰﾎｰ取引帳合先店舗関連] WITH(NOLOCK)"
	xSql = xSql & " ON [M_店舗].[企業CD] = [M_ﾄｰﾎｰ取引帳合先店舗関連].[企業CD]"
	xSql = xSql & " AND [M_店舗].[店舗CD] = [M_ﾄｰﾎｰ取引帳合先店舗関連].[店舗CD]"
	xSql = xSql & " AND [M_ﾄｰﾎｰ取引帳合先店舗関連].[帳合仕入先CD] = ?"
	xSql = xSql & " LEFT JOIN [M_企業修正] WITH(NOLOCK)"
	xSql = xSql & " ON [M_企業修正].[企業CD] = [M_店舗].[企業CD]"
	xSql = xSql & " LEFT JOIN [M_店舗詳細] WITH(NOLOCK)"
	xSql = xSql & " ON [M_店舗詳細].[企業CD] = [M_店舗].[企業CD]"
	xSql = xSql & " AND [M_店舗詳細].[店舗CD] = [M_店舗].[店舗CD]"
	Call rParameterList.AddNumeric(vlngLogonShiiresakiCd, 8, 0)	'帳合仕入先CD…Numeric(8, 0)

	'店舗区分
	Select Case CInt(vintTenpoKbn)
		Case G_CON_TENPO_KBN_TENPO			 '店舗
			xSql = xSql & " AND [M_店舗].[店舗区分] = 0"
		Case G_CON_TENPO_KBN_TENPO_HONBU	 '店舗+本部
			xSql = xSql & " AND [M_店舗].[店舗区分] IN (0, 1)"
		Case G_CON_TENPO_KBN_TENPO_HAISOU	 '店舗+配送
			xSql = xSql & " AND [M_店舗].[店舗区分] IN (0, 2)"
		Case G_CON_TENPO_KBN_HONBU_HAISOU	 '本部+配送
			xSql = xSql & " AND [M_店舗].[店舗区分] IN (1, 2)"
		Case G_CON_TENPO_KBN_HAISOU			 '配送
			xSql = xSql & " AND [M_店舗].[店舗区分] = 2"
	End Select

	'基点日
	If CStr(vstrKitenDay) <> "" Then
		xSql = xSql & " AND (CASE WHEN [M_店舗詳細].[ASPITﾃﾞｰﾀ終了日付] <> '9999/99/99'"
		xSql = xSql & " THEN CONVERT(VARCHAR, DATEADD(MONTH, [M_企業修正].[終了店舗表示期間], [M_店舗詳細].[ASPITﾃﾞｰﾀ終了日付]), 111)"
		xSql = xSql & " ELSE '9999/99/99'"
		xSql = xSql & " END) >= ?"
		Call rParameterList.AddVarchar(vstrKitenDay, 10)		'表示切替日…Varchar(10)
	End If

	If CInt(vintExcludeUnavailable) = 1 Then
		'参照不可店舗を省く
		xSql = xSql & " AND NOT EXISTS"
		xSql = xSql & " (SELECT * FROM [M_仕入先ユーザ参照不可店舗] WITH(NOLOCK)"
		xSql = xSql & " WHERE [M_仕入先ユーザ参照不可店舗].[参照不可企業CD] = [M_店舗].[企業CD]"
		xSql = xSql & " AND [M_仕入先ユーザ参照不可店舗].[参照不可店舗CD] IN (0, [M_店舗].[店舗CD])"
		xSql = xSql & " AND [M_仕入先ユーザ参照不可店舗].[企業CD] = ?"
		xSql = xSql & " AND [M_仕入先ユーザ参照不可店舗].[ﾕｰｻﾞID] = ?"
		xSql = xSql & " )"
		Call rParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)		'ログイン仕入先CD
		Call rParameterList.AddVarchar(Session("LogonId"), 8)		'ユーザID
	End If

	'生成SQLを返却
	cfGetSelectedTenpoSubQuery_Choai = xSql

End Function
%>
