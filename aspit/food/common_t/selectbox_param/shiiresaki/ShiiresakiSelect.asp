<!-- ShiiresakiSelect.asp -->

<%
'************************************************************************
'*  モジュール名    : ShiiresakiSelect.asp
'*  機能概要        : 仕入先セレクト共通処理
'*  備考            : 
'*  更新履歴        : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'*                  : Rev 13.10.30 「FlagRefineOnlyKigyo」への対応 by 吉村
'*                  : Rev 17.8.18  「M_取引設定にレコードが無い仕入先を抽出」の条件不足バグ修正 by 吉村
'*                  : Rev 23.10.3  V2A9-509 未取引企業名の非表示対応について(s-1222)  by 鷺山
'************************************************************************


Function cfIsExistShiiresakiList_Param(ByVal vintMode, ByVal vlngLogonKigyoCd, ByVal vstrLogonUserId, ByVal vintTenpoKubun, ByVal vstrKitenDay, ByVal vblnLogFlg)
'************************************************************************
'*  関数名      : Function cfIsExistShiiresakiList_Param
'*  機能概要    : 仕入先リストデータの存在チェック
'*  引数        : ByVal vintMode               : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR(IN)
'*              : ByVal vlngLogonKigyoCd       : ログオン企業CD(IN)
'*              : ByVal vstrLogonUserId        : ログオンユーザID(IN)
'*              : ByVal vintTenpoKubun         : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て(IN)
'*              : ByVal vstrKitenDay           : 基点日(IN)
'*              : ByVal vblnLogFlg             : デバッグログ出力フラグ(True時のみデバッグログ出力)(IN)
'*  戻り値      : True:存在する False:存在しない
'*  備考        :
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
	
	cfIsExistShiiresakiList_Param = cfIsExistShiiresakiList_Param_3(vintMode, _
																	vlngLogonKigyoCd, _
																	vstrLogonUserId, _
																	vintTenpoKubun, _
																	vstrKitenDay, _
																	0, _
																	0, _
																	vblnLogFlg)
	
End Function


Function cfIsExistShiiresakiList_Param_2(ByVal vintMode, ByVal vlngLogonKigyoCd, ByVal vstrLogonUserId, ByVal vintTenpoKubun, ByVal vstrKitenDay, _
										 ByVal vintFlagRefineOnlyKigyo, ByVal vblnLogFlg)
'************************************************************************
'*  関数名      : Function cfIsExistShiiresakiList_Param_2
'*  機能概要    : 仕入先リストデータの存在チェック
'*  引数        : ByVal vintMode                : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR(IN)
'*              : ByVal vlngLogonKigyoCd        : ログオン企業CD(IN)
'*              : ByVal vstrLogonUserId         : ログオンユーザID(IN)
'*              : ByVal vintTenpoKubun          : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て(IN)
'*              : ByVal vstrKitenDay            : 基点日(IN)
'*              : ByVal vintFlagRefineOnlyKigyo : 絞り込み条件企業限定フラグ(0:店舗でも絞り込む 1:企業のみで絞り込む)(IN)
'*              : ByVal vblnLogFlg              : デバッグログ出力フラグ(True時のみデバッグログ出力)(IN)
'*  戻り値      : True:存在する False:存在しない
'*  備考        :
'*  更新履歴    : Rev 13.10.30 新規追加（「FlagRefineOnlyKigyo」への対応） by 吉村
'************************************************************************
	
	cfIsExistShiiresakiList_Param_2 = cfIsExistShiiresakiList_Param_3(vintMode, _
																	vlngLogonKigyoCd, _
																	vstrLogonUserId, _
																	vintTenpoKubun, _
																	vstrKitenDay, _
																	vintFlagRefineOnlyKigyo, _
																	0, _
																	vblnLogFlg)
	
End Function


Function cfIsExistShiiresakiList_Param_3(ByVal vintMode, ByVal vlngLogonKigyoCd, ByVal vstrLogonUserId, ByVal vintTenpoKubun, ByVal vstrKitenDay, _
										 ByVal vintFlagRefineOnlyKigyo, ByVal vintReferTorihikiSetting, ByVal vblnLogFlg)
'************************************************************************
'*  関数名      : Function cfIsExistShiiresakiList_Param_3
'*  機能概要    : 仕入先リストデータの存在チェック
'*  引数        : ByVal vintMode                 : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR(IN)
'*              : ByVal vlngLogonKigyoCd         : ログオン企業CD(IN)
'*              : ByVal vstrLogonUserId          : ログオンユーザID(IN)
'*              : ByVal vintTenpoKubun           : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て(IN)
'*              : ByVal vstrKitenDay             : 基点日(IN)
'*              : ByVal vintFlagRefineOnlyKigyo  : 絞り込み条件企業限定フラグ(0:店舗でも絞り込む 1:企業のみで絞り込む)(IN)
'*              : ByVal vintReferTorihikiSetting : 取引設定参照区分(0:参照無し 1:[M_取引設定].[企業営業所設定区分] = 1で絞り込み)(IN)
'*              : ByVal vblnLogFlg               : デバッグログ出力フラグ(True時のみデバッグログ出力)(IN)
'*  戻り値      : True:存在する False:存在しない
'*  備考        :
'*  更新履歴    : Rev 14.3.24  新規追加（「ReferTorihikiSetting」への対応） by 吉村
'*              : Rev 14.5.12  ﾃﾞｰﾀを1件のみ取得するTOP 1削除（取得速度が遅いため） by 安田
'*              : Rev 17.8.18  「M_取引設定にレコードが無い仕入先を抽出」の条件不足バグ修正 by 吉村
'*              : Rev 23.10.3  V2A9-509 未取引企業名の非表示対応について(s-1222)  by 鷺山
'************************************************************************
    cfIsExistShiiresakiList_Param_3 = cfIsExistShiiresakiList_Param_4(vintMode, _
                                                                      vlngLogonKigyoCd, _
                                                                      vstrLogonUserId, _
                                                                      vintTenpoKubun, _
                                                                      vstrKitenDay, _
                                                                      vintFlagRefineOnlyKigyo, _
                                                                      vintReferTorihikiSetting, _
                                                                      0, _
                                                                      vblnLogFlg)
End Function



    Function cfIsExistShiiresakiList_Param_4(ByVal vintMode, ByVal vlngLogonKigyoCd, ByVal vstrLogonUserId, ByVal vintTenpoKubun, ByVal vstrKitenDay, _
                                         ByVal vintFlagRefineOnlyKigyo, ByVal vintReferTorihikiSetting, ByVal vintShowNotTraded, ByVal vblnLogFlg)
'************************************************************************
'*  関数名      : Function cfIsExistShiiresakiList_Param_4
'*  機能概要    : 仕入先リストデータの存在チェック
'*  引数        : ByVal vintMode                 : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR(IN)
'*              : ByVal vlngLogonKigyoCd         : ログオン企業CD(IN)
'*              : ByVal vstrLogonUserId          : ログオンユーザID(IN)
'*              : ByVal vintTenpoKubun           : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て(IN)
'*              : ByVal vstrKitenDay             : 基点日(IN)
'*              : ByVal vintFlagRefineOnlyKigyo  : 絞り込み条件企業限定フラグ(0:店舗でも絞り込む 1:企業のみで絞り込む)(IN)
'*              : ByVal vintReferTorihikiSetting : 取引設定参照区分(0:参照無し 1:[M_取引設定].[企業営業所設定区分] = 1で絞り込み)(IN)
'*              : ByVal vintShowNotTraded        : 未取引表示フラグ（0:未取引の場合表示しない、1:未取引でも表示する）
'*              : ByVal vblnLogFlg               : デバッグログ出力フラグ(True時のみデバッグログ出力)(IN)
'*  戻り値      : True:存在する False:存在しない
'*  備考        :
'*  更新履歴    : Rev 23.10.3  新規追加（V2A9-509 未取引企業名の非表示対応について(s-1222)）by 鷺山
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	cfIsExistShiiresakiList_Param_4 = False
	
	Set xParameterList = New ParameterList
	xSql = "SELECT "
	xSql = xSql & " [M_企業仕入先].*"
	xSql = xSql & " FROM [M_企業仕入先]"
	If vintFlagRefineOnlyKigyo = 1 Then
		'企業のみで絞り込み
		xSql = xSql & " WHERE EXISTS "
		xSql = xSql & "(SELECT * FROM ("
		xSql = xSql & cfGetSelectedTenpoSubQuery_Param(vintMode, vlngLogonKigyoCd, vstrLogonUserId, vintTenpoKubun, vstrKitenDay, "0", "0", xParameterList)
		xSql = xSql & ") AS WK_店舗"
		xSql = xSql & " WHERE WK_店舗.企業CD = [M_企業仕入先].[企業CD]"
		xSql = xSql & ")"
        If vintShowNotTraded = 0 Then
            xSql = xSql & " AND ( EXISTS "
		    xSql = xSql & "(SELECT * FROM [M_店舗仕入先選択]"
		    xSql = xSql & " WHERE [M_店舗仕入先選択].[企業CD] = [M_企業仕入先].[企業CD]"
		    xSql = xSql & " AND [M_店舗仕入先選択].[仕入先CD] = [M_企業仕入先].[仕入先CD]"
            xSql = xSql & ")"
            xSql = xSql & "OR NOT EXISTS"
            xSql = xSql & "(SELECT * FROM [M_店舗仕入先選択]"
            xSql = xSql & " WHERE　[M_店舗仕入先選択].[取引終了日] < ?"
            xSql = xSql & " AND [企業CD] = ?"
            Call xParameterList.AddVarchar(vstrKitenDay,10)	'基点日
            Call xParameterList.AddNumeric(Trim(Session("wk_ComCd")), 8, 0)	'企業CD…Numeric(8, 0)
            xSql = xSql & ")"
            xSql = xSql & ")"
        End If
	Else
		xSql = xSql & " WHERE EXISTS "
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
        If vintShowNotTraded = 0 Then
            xSql = xSql & "OR NOT EXISTS"
            xSql = xSql & "(SELECT * FROM [M_店舗仕入先選択]"
            xSql = xSql & " WHERE　[M_店舗仕入先選択].[取引終了日] < ?"
            xSql = xSql & " AND [企業CD] = ?"
            Call xParameterList.AddVarchar(vstrKitenDay,10)	'基点日
            Call xParameterList.AddNumeric(Trim(Session("wk_ComCd")), 8, 0)	'企業CD…Numeric(8, 0)
            xSql = xSql & ")"
        End If
	End If
	If vintReferTorihikiSetting = 1 Then
		xSql = xSql & " AND (EXISTS "
		xSql = xSql & "(SELECT * FROM [M_取引設定]"
		xSql = xSql & " WHERE [M_取引設定].[企業CD] = [M_企業仕入先].[企業CD]"
		xSql = xSql & " AND [M_取引設定].[仕入先CD] = [M_企業仕入先].[仕入先CD]"
		xSql = xSql & " AND [M_取引設定].[企業営業所設定区分] = 1"
		xSql = xSql & ")"
		xSql = xSql & " OR NOT EXISTS "
		xSql = xSql & "(SELECT * FROM [M_取引設定]"
		xSql = xSql & " WHERE [M_取引設定].[企業CD] = [M_企業仕入先].[企業CD]"
		xSql = xSql & " AND [M_取引設定].[仕入先CD] = [M_企業仕入先].[仕入先CD]"
		xSql = xSql & ")"
		xSql = xSql & ")"
	End If
	'SQL実行
	If cfIsExistData_Param(xSql, xParameterList, "cfIsExistShiiresakiList_Param_4(ShiiresakiSelect.asp)", "selectbox_param", vblnLogFlg) = SQL_SUCCESS Then
		cfIsExistShiiresakiList_Param_4 = True
	End If
	Set xParameterList = Nothing
	
End Function
%>
