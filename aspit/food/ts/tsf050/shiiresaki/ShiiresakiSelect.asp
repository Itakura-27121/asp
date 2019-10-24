<!-- ShiiresakiSelect.asp -->

<%
'************************************************************************
'*  モジュール名    : ShiiresakiSelect.asp
'*  機能概要        : 仕入先セレクト共通処理
'*  備考            : 
'*  更新履歴        : Rev 15.10.14 No.15_055 伝票制御の区分追加 by 末永
'************************************************************************


Function afIsExistShiiresakiList_Param(ByVal vintMode, ByVal vlngLogonKigyoCd, ByVal vstrLogonUserId, ByVal vintTenpoKubun, ByVal vstrKitenDay, ByVal vblnLogFlg)
'************************************************************************
'*  関数名      : Function afIsExistShiiresakiList_Param
'*  機能概要    : 仕入先リストデータの存在チェック
'*  引数        : ByVal vintMode               : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR(IN)
'*              : ByVal vlngLogonKigyoCd       : ログオン企業CD(IN)
'*              : ByVal vstrLogonUserId        : ログオンユーザID(IN)
'*              : ByVal vintTenpoKubun         : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て(IN)
'*              : ByVal vstrKitenDay           : 基点日(IN)
'*              : ByVal vblnLogFlg             : デバッグログ出力フラグ(True時のみデバッグログ出力)(IN)
'*  戻り値      : True:存在する False:存在しない
'*  備考        :
'*  更新履歴    : Rev 15.10.14 No.15_055 伝票制御の区分追加 by 末永
'************************************************************************
	
	afIsExistShiiresakiList_Param = afIsExistShiiresakiList_Param_3(vintMode, _
																	vlngLogonKigyoCd, _
																	vstrLogonUserId, _
																	vintTenpoKubun, _
																	vstrKitenDay, _
																	0, _
																	vblnLogFlg)
	
End Function


Function afIsExistShiiresakiList_Param_2(ByVal vintMode, ByVal vlngLogonKigyoCd, ByVal vstrLogonUserId, ByVal vintTenpoKubun, ByVal vstrKitenDay, _
										 ByVal vintFlagRefineOnlyKigyo, ByVal vblnLogFlg)
'************************************************************************
'*  関数名      : Function afIsExistShiiresakiList_Param_2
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
'*  更新履歴    : Rev 15.10.14 No.15_055 伝票制御の区分追加 by 末永
'************************************************************************
	
	afIsExistShiiresakiList_Param_2 = afIsExistShiiresakiList_Param_3(vintMode, _
																	vlngLogonKigyoCd, _
																	vstrLogonUserId, _
																	vintTenpoKubun, _
																	vstrKitenDay, _
																	vintFlagRefineOnlyKigyo, _
																	vblnLogFlg)
	
End Function


Function afIsExistShiiresakiList_Param_3(ByVal vintMode, ByVal vlngLogonKigyoCd, ByVal vstrLogonUserId, ByVal vintTenpoKubun, ByVal vstrKitenDay, _
										 ByVal vintFlagRefineOnlyKigyo, ByVal vblnLogFlg)
'************************************************************************
'*  関数名      : Function afIsExistShiiresakiList_Param_3
'*  機能概要    : 仕入先リストデータの存在チェック
'*  引数        : ByVal vintMode                 : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR(IN)
'*              : ByVal vlngLogonKigyoCd         : ログオン企業CD(IN)
'*              : ByVal vstrLogonUserId          : ログオンユーザID(IN)
'*              : ByVal vintTenpoKubun           : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て(IN)
'*              : ByVal vstrKitenDay             : 基点日(IN)
'*              : ByVal vintFlagRefineOnlyKigyo  : 絞り込み条件企業限定フラグ(0:店舗でも絞り込む 1:企業のみで絞り込む)(IN)
'*              : ByVal vblnLogFlg               : デバッグログ出力フラグ(True時のみデバッグログ出力)(IN)
'*  戻り値      : True:存在する False:存在しない
'*  備考        :
'*  更新履歴    : Rev 15.10.14 No.15_055 伝票制御の区分追加 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
    Dim xResultCode
	
	afIsExistShiiresakiList_Param_3 = False
	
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
	Else
		xSql = xSql & " WHERE EXISTS "
		xSql = xSql & "(SELECT * FROM [M_店舗仕入先選択]"
		xSql = xSql & " WHERE [M_店舗仕入先選択].[企業CD] = [M_企業仕入先].[企業CD]"
		xSql = xSql & " AND [M_店舗仕入先選択].[仕入先CD] = [M_企業仕入先].[仕入先CD]"
		If CLng(vintMode) = 0 And (Trim(Session("wk_ComType")) = CON_TENPO) Then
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
		'自動検品が有効な仕入先は仕入伝票を作らせないためのオプション
		xSql = xSql & " AND [M_店舗仕入先選択].[自動検品区分] <> 1"
		xSql = xSql & ")"
	End If
    If apintWkComType = CON_TENPO Then
        xSql = xSql & " AND [M_企業仕入先].[新規伝票登録制御区分] = 0"
    Else
        xSql = xSql & " AND ([M_企業仕入先].[新規伝票登録制御区分] = 0 OR [M_企業仕入先].[新規伝票登録制御区分] = 1)"
    End If    
	'SQL実行
    xResultCode = cfIsExistData_CPT(xSql, xParameterList, "afIsExistShiiresakiList_Param_3(ShiiresakiSelect.asp)", "selectbox_param", vblnLogFlg)
    Select Case xResultCode
    Case SQL_SUCCESS
        afIsExistShiiresakiList_Param_3 = True
    Case SQL_DATA_NONE
        apintDefault_ErrCd = 3
    Case Else
        'SQL_NG
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
    End Select

    Set xParameterList = Nothing
	
End Function
%>
