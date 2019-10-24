<!-- default_Control.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: default_Control.asp
'*	機能概要		: 応援入力：初期画面
'*	備考			:
'*  更新履歴		: Rev 11.12.16 No.303 新勤怠管理 by 吉村
'*  		        : Rev 15.11.10 №15_053 勤怠強制更新対応 by 佐藤
'************************************************************************

'セッションの値設定
Call cfSessionSet

'セッションチェック
If Not cfValidateSessionConnection() Then
	Response.End()
End If

'現在ユーザがこの画面を使用可能でなければエラー画面に遷移する
If Not(apblnDegugMode) Then
	Call csCheckUseFunction(SESSION("PROCID"))
End If

	'応援入力
	apstrTitle = "応援入力"
	%>
	<!--#INCLUDE FILE="../tbf010/ouen_default.asp"-->
	<%
%>
