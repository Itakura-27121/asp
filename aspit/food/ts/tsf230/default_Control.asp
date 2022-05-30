<!-- default_Control.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: default_Control.asp
'*	機能概要		: 会計連携ダウンロード：初期画面
'*	備考			: 
'*	更新履歴		: Rev 11.11.4  新規作成 by 吉村
'*                  : Rev 22.5.26 V2A9-300 ファームバンキング対応（s-1133） by 川上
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
xIsExist = afIsExistKaikeiRenkeiDLPattern()

If xDispMode = "0" Or (xDispMode = "9" And xIsExist) Then
	'会計連携ダウンロード
	apstrTitle = "会計連携ダウンロード"
	%>
	<!--#INCLUDE FILE="../tsf230/download_default.asp"-->
	<%
ElseIf xDispMode = "1" Or (xDispMode = "9" And Not(xIsExist)) Then
	'会計連携パターン設定
	apstrTitle = "会計連携パターン設定"
	%>
	<!--#INCLUDE FILE="../tsf230/pattern_default.asp"-->
	<%
ElseIf xDispMode = "2" Or (xDispMode = "9" And Not(xIsExist)) Then
	'会計連携変換表設定
	apstrTitle = "会計連携変換表設定"
	%>
	<!--#INCLUDE FILE="../tsf230/convert_default.asp"-->
	<%
Else
	'先方負担手数料設定
	apstrTitle = "先方負担手数料設定"
	%>
	<!--#INCLUDE FILE="../tsf230/SenpouHutanTesuryoSettei_default.asp"-->
	<%
End If


Function afIsExistKaikeiRenkeiDLPattern()
'************************************************************************
'*	関数名			: Function afIsExistKaikeiRenkeiDLPattern
'*	機能概要		: パターン設定有無の取得
'*	引数			: なし
'*	戻り値			: True:パターン設定有、False:それ以外（異常時含む）
'*	備考			:
'*	更新履歴		: Rev 11.11.4  新規作成 by 吉村
'************************************************************************
Dim xValue
	
	afIsExistKaikeiRenkeiDLPattern = False
		
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " 'X'"
	xStr = xStr & " WHERE EXISTS "
	xStr = xStr & "(SELECT * FROM M_会計連携DLﾊﾟﾀｰﾝ"
	xStr = xStr & " WHERE 企業CD IN (0, " & Session("WK_ComCd") & ")"
	xStr = xStr & ")"
	Call asOutputDebugModeSqlLogTxt("afIsExistKaikeiRenkeiDLPattern(default_Control.asp)", xStr)
	
	Select Case cfGetSearchData(xStr, xValue, True)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afIsExistKaikeiRenkeiDLPattern(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case SQL_DATA_NONE
		Exit Function
	Case Else
		'SQL_SUCCESS
	End Select
	
	afIsExistKaikeiRenkeiDLPattern = True
	
End Function
%>
