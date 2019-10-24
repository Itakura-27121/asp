<!-- default_Control.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: default_Control.asp
'*	機能概要		: 卸在庫実績ダウンロード：初期画面
'*	備考			: 
'*	更新履歴		: Rev 11.11.14 新規作成 by 高木
'************************************************************************
Dim xDispMode
Dim xIsExist

'セッションの値設定
Call cfSessionSet

'セッションチェック
If Not cfSessionCheck_t() Then
	Response.End()
End If

'現在ユーザがこの画面を使用可能でなければエラー画面に遷移する
Call csCheckUseFunction(SESSION("PROCID"))

'画面モード取得
xDispMode = cfNullToDefault(Trim(CStr(Request("hidDispMode"))), "9")
'データ存在有無取得
xIsExist = afIsExistOroshiZaikoZissekiDLPattern()

If xDispMode = "0" Or (xDispMode = "9" And xIsExist) Then
	'卸在庫実績ダウンロード
	apstrTitle = "卸在庫実績ダウンロード"
	%>
	<!--#INCLUDE FILE="../thf330/download_default.asp"-->
	<%
Else
	'卸在庫実績パターン設定
	apstrTitle = "卸在庫実績パターン設定"
	%>
	<!--#INCLUDE FILE="../thf330/pattern_default.asp"-->
	<%
End If


Function afIsExistOroshiZaikoZissekiDLPattern()
'************************************************************************
'*	関数名			: Function afIsExistOroshiZaikoZissekiDLPattern
'*	機能概要		: パターン設定有無の取得
'*	引数			: なし
'*	戻り値			: True:パターン設定有、False:それ以外（異常時含む）
'*	備考			:
'*	更新履歴		: Rev 11.11.14 新規作成 by 高木
'************************************************************************
Dim xValue
Dim xSql
	
	afIsExistOroshiZaikoZissekiDLPattern = False
	
	'SQL文
	xSql = "SELECT * FROM M_卸在庫DLﾊﾟﾀｰﾝ"
	xSql = xSql & " WHERE"
	xSql = xSql &    " (M_卸在庫DLﾊﾟﾀｰﾝ.企業区分 IN (0, " & cfIIf(CStr(Session("WK_ComType")) = CON_SIIRE, CON_SIIRE, CON_HONBU) & ")"
	xSql = xSql & " AND M_卸在庫DLﾊﾟﾀｰﾝ.企業CD IN (0, " & Session("WK_ComCd") & ")"
	xSql = xSql & " AND M_卸在庫DLﾊﾟﾀｰﾝ.DL対象 = 0)"
	xSql = xSql & " OR (M_卸在庫DLﾊﾟﾀｰﾝ.企業区分 IN (0, " & Session("WK_ComType") & ")"
	xSql = xSql & " AND M_卸在庫DLﾊﾟﾀｰﾝ.企業CD IN (0, " & Session("WK_ComCd") & ")"
	xSql = xSql & " AND M_卸在庫DLﾊﾟﾀｰﾝ.店舗CD = " & Session("WK_BrcCd")
	xSql = xSql & " AND M_卸在庫DLﾊﾟﾀｰﾝ.DL対象 = 1)"
	
	xStr = "SELECT"
	xStr = xStr & " 'X'"
	xStr = xStr & " WHERE EXISTS ("
	xStr = xStr & xSql
	xStr = xStr & " )"
	Call asOutputDebugModeSqlLogTxt("afIsExistOroshiZaikoZissekiDLPattern(default_Control.asp)", xStr)
	
	Select Case cfGetSearchData(xStr, xValue, True)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afIsExistOroshiZaikoZissekiDLPattern(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case SQL_DATA_NONE
		Exit Function
	Case Else
		'SQL_SUCCESS
	End Select
	
	afIsExistOroshiZaikoZissekiDLPattern = True
	
End Function
%>
