<%@ Language=VBScript %>
<% Option Explicit %>
<!-- kakuninkaizyo.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../tbf080/common_vbs.asp"-->
<!--#INCLUDE FILE="../tbf080/error.asp"-->
<%
'************************************************************************
'*  ファイル名  : kakuninkaizyo.asp
'*  機能概要    : 確認解除処理
'*  備考        : 
'*  更新履歴    : Rev 11.12.22 新規作成 by 高木
'*              : Rev 15.1.26  include修正＆コードチェック対応 by 吉村
'*				: Rev 15.11.13 No15-053 勤怠強制更新 by 力久
'************************************************************************

	'結果出力
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
	
	
'◆◆変数宣言◆◆
Dim apintKbn			'--- 確認区分（0：社員、1：PA、2：社員・PA）
Dim aplngKigyoCd		'--- 企業CD
''Dim apstrTenpoCd		'--- 店舗CD
Dim apstrShimeYotei		'--- 締対象年月

	Call csCollectOperationLog("確認解除処理")
	Call asMain_kakuninkaizyo


Sub asMain_kakuninkaizyo()

On Error Resume Next

    'セッションチェック
	If Not(cfValidateSessionConnection) Then
		Call asErrorExit()
		Exit Sub
	End If

	'DB接続
	If Not cfConnectDatabase() Then
		Call asErrorExit()
		Exit Sub
	end if
	
	apstrID			= Trim(Cstr(Session("PROCID")))
	apintKbn		= Trim(CStr(Request("hidKbn")))
	aplngKigyoCd	= Trim(CStr(Request("hidKigyoCd")))
	apstrTenpoCd	= Trim(CStr(Request("hidTenpoCd")))
	apstrShimeYotei	= Trim(CStr(Request("hidShimeM")))
	apintErrCd		= 0

	'更新処理
	If Not(afUpdateKakunin()) Then
		Call asErrorExit()
		Exit Sub
	end if
	%>
	<div>
		<input type="hidden" id="hidErrCd" value="<%= apintErrCd %>">
	</div>
	<%
	'DB接続解除
	Call cfCloseDatabase()
	If err<>0 Then
		'ここのエラーに捕まる場合、「On Error Resume Next」を外してIEのF12開発者ツールでコンソールログを見ること
		Call csOutputLogTxt(err.number, "asMain_kakuninkaizyo(kakuninkaizyo.asp):" & err.Description & ":" & err.Source, "Error", apstrID)
		Response.Clear()
		Response.ContentType = "text/html"
		Response.Charset = "Shift_JIS"
		Call asErrorExit()
		Exit Sub
	End If

end sub

Sub asErrorExit()
'************************************************************************
'*  関数名      : Sub asEditError() 
'*  機能概要    : ｴﾗｰ終了用処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 15.1.26  include修正＆コードチェック対応 by 吉村
'************************************************************************
%>
<div>
	<input type="hidden" id="hidErrCd" value="99">
</div>
<%
end Sub


Function afUpdateKakunin()
'************************************************************************
'*  関数名　　: Function afUpdateKakunin()
'*  版数　　　: 001
'*  機能概要　: 確認解除処理実行
'*  引数　　　: 
'*  戻り値　　: True:処理成功 / False:処理失敗
'*  備考　　　:
'*  更新履歴　: Rev 11.12.22 新規作成 by 高木
'*			  : Rev 15.11.13 No15-053 勤怠強制更新 by 力久
'************************************************************************
Dim xSql
Dim xDatetime
Dim xWhere
Dim xResultCode
Dim xResultCnt

	afUpdateKakunin  = False
	xDatetime = cfSetDatetime
	xWhere = ""
	
	xSql = ""
	xSql = xSql & " UPDATE B_勤怠確認F SET"
	select case apintKbn
	case "0"
		xSql = xSql & " 	月度 = (CASE WHEN ISDATE(月度) = 0 THEN"
		xSql = xSql & " 				LEFT(CONVERT(varchar, DATEADD(month, -1, 月度+'/01'),111),7)"
		xSql = xSql & " 			ELSE"
		xSql = xSql & " 				''"
		xSql = xSql & " 			END)"
		xSql = xSql & " 	,確認日時 = '9999/99/99'"
		xSql = xSql & " 	,確認ﾕｰｻﾞID = ''"
		xSql = xSql & " 	,解除日時 = '" & xDatetime & "'"
		xSql = xSql & " 	,解除ﾕｰｻﾞID = '" & Session("LogonID") & "'"
		
		xWhere = "   AND 月度 = '" & apstrShimeYotei & "'"

	case "1"
		xSql = xSql & " 	月度PA = (CASE WHEN ISDATE(月度PA) = 0 THEN"
		xSql = xSql & " 				LEFT(CONVERT(varchar, DATEADD(month, -1, 月度PA+'/01'),111),7)"
		xSql = xSql & " 			ELSE"
		xSql = xSql & " 				''"
		xSql = xSql & " 			END)"
		xSql = xSql & " 	,確認日時PA = '9999/99/99'"
		xSql = xSql & " 	,確認ﾕｰｻﾞIDPA = ''"
		xSql = xSql & " 	,解除日時PA = '" & xDatetime & "'"
		xSql = xSql & " 	,解除ﾕｰｻﾞIDPA = '" & Session("LogonID") & "'"

		xWhere = "   AND 月度PA = '" & apstrShimeYotei & "'"

	case "2"
		xSql = xSql & " 	月度 = (CASE WHEN ISDATE(月度) = 0 THEN"
		xSql = xSql & " 				LEFT(CONVERT(varchar, DATEADD(month, -1, 月度+'/01'),111),7)"
		xSql = xSql & " 			ELSE"
		xSql = xSql & " 				''"
		xSql = xSql & " 			END)"
		xSql = xSql & " 	,月度PA = (CASE WHEN ISDATE(月度PA) = 0 THEN"
		xSql = xSql & " 				LEFT(CONVERT(varchar, DATEADD(month, -1, 月度PA+'/01'),111),7)"
		xSql = xSql & " 			ELSE"
		xSql = xSql & " 				''"
		xSql = xSql & " 			END)"
		xSql = xSql & " 	,確認日時 = '9999/99/99'"
		xSql = xSql & " 	,確認ﾕｰｻﾞID = ''"
		xSql = xSql & " 	,確認日時PA = '9999/99/99'"
		xSql = xSql & " 	,確認ﾕｰｻﾞIDPA = ''"
		xSql = xSql & " 	,解除日時 = '" & xDatetime & "'"
		xSql = xSql & " 	,解除ﾕｰｻﾞID = '" & Session("LogonID") & "'"
		xSql = xSql & " 	,解除日時PA = '" & xDatetime & "'"
		xSql = xSql & " 	,解除ﾕｰｻﾞIDPA = '" & Session("LogonID") & "'"

	end select
	xSql = xSql & " WHERE 企業CD = " & aplngKigyoCd
	xSql = xSql & "   AND 店舗CD = " & apstrTenpoCd
	xSql = xSql & xWhere
	
    xResultCode = cfExecuteSql_CPT(xSql, Nothing, xResultCnt, "afUpdateKakunin(kakuninkaizyo.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
		    apintErrCd = 99
        Else
		    apintErrCd = 98
        End If
		Exit Function
    End Select
	
	afUpdateKakunin = True

End Function
%>