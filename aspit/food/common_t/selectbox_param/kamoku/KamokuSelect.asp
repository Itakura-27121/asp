<!-- KamokuSelect.asp -->

<%
'************************************************************************
'*  モジュール名    : KamokuSelect.asp
'*  機能概要        : 科目セレクト共通処理
'*  備考            : 
'*  更新履歴        : Rev 13.8.6   新規作成 by 吉村
'*                  : Rev 13.9.12  使用区分を廃止し、表示業務区分に変更 by 吉村
'*                  : Rev 13.11.12 DisplayGyomuKubunで複数指定許可に変更 by 吉村
'************************************************************************


Function cfIsExistKamokuList_Param(ByVal vintMode, ByVal vlngLogonKigyoCd, ByVal vstrLogonUserId, ByVal vintTenpoKubun, ByVal vstrKitenDay, _
								   ByVal vintSummaryKubun, ByVal vintCostKubun, ByVal vstrDisplayGyomuKubun, ByVal vblnLogFlg)
'************************************************************************
'*  関数名      : Function cfIsExistKamokuList_Param
'*  機能概要    : 科目リストデータの存在チェック
'*  引数        : ByVal vintMode               : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR(IN)
'*              : ByVal vlngLogonKigyoCd       : ログオン企業CD(IN)
'*              : ByVal vstrLogonUserId        : ログオンユーザID(IN)
'*              : ByVal vintTenpoKubun         : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て(IN)
'*              : ByVal vstrKitenDay           : 基点日(IN)
'*              : ByVal vintSummaryKubun       : 集計区分（0:集計科目以外、1:集計科目、9:全て）(IN)
'*              : ByVal vintCostKubun          : 経費区分（0:仕入、1:経費科目、2:原価科目、9:全て）(IN)
'*              : ByVal vstrDisplayGyomuKubun  : 表示業務区分（0:全てで使用、1:発注・仕入・在庫管理のみで使用、9:全て(絞り込みなし) ※カンマ区切りで複数指定可）(IN)
'*              : ByVal vblnLogFlg             : デバッグログ出力フラグ(True時のみデバッグログ出力)(IN)
'*  戻り値      : True:存在する False:存在しない
'*  備考        : 
'*  更新履歴    : Rev 13.8.6   新規作成 by 吉村
'*              : Rev 13.9.12  使用区分を廃止し、表示業務区分に変更 by 吉村
'*              : Rev 13.11.12 DisplayGyomuKubunで複数指定許可に変更 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xArray
	Dim xIdx
	
	cfIsExistKamokuList_Param = False
	
	Set xParameterList = New ParameterList
	xSql = "SELECT TOP 1"
	xSql = xSql & " *"
	xSql = xSql & " FROM [M_科目] WITH(NOLOCK)"
	xSql = xSql & " WHERE EXISTS "
	xSql = xSql & "(SELECT * FROM ("
	xSql = xSql & cfGetSelectedTenpoSubQuery_Param(vintMode, vlngLogonKigyoCd, vstrLogonUserId, vintTenpoKubun, vstrKitenDay, "0", "0", xParameterList)
	xSql = xSql & ") AS WK_店舗"
	xSql = xSql & " WHERE WK_店舗.企業CD = [M_科目].[企業CD]"
	xSql = xSql & ")"
	If vintSummaryKubun < G_CON_KAMOKU_SELECT_SUMMARY_KUBUN_ALL Then
		xSql = xSql & " AND [M_科目].[集計区分] = ?"
		Call xParameterList.AddNumeric(vintSummaryKubun, 1, 0)	'集計区分…Numeric(1, 0)
	End If
	If vintCostKubun < G_CON_KAMOKU_SELECT_COST_KUBUN_ALL Then
		xSql = xSql & " AND [M_科目].[経費区分] = ?"
		Call xParameterList.AddNumeric(vintCostKubun, 1, 0)		'経費区分…Numeric(1, 0)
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
	If cfIsExistData_Param(xSql, xParameterList, "cfIsExistKamokuList_Param(KamokuSelect.asp)", "selectbox_param", vblnLogFlg) = SQL_SUCCESS Then
		cfIsExistKamokuList_Param = True
	End If
	Set xParameterList = Nothing
	
End Function

'※既存にある仕入先や営業所を指定するパターンが出てきた場合は関数を増やす予定
%>
