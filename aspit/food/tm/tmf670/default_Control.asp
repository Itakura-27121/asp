<!-- default_Control.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: default_Control.asp
'*	機能概要		: 従業員ダウンロード：初期画面
'*	備考			:
'*  更新履歴		: Rev 11.5.17 新規作成 by oisi
'*					: Rev 11.9.6 管理区分２，３追加対応  by 池松
'*					: Rev 12.1.11 No.303 新勤怠管理 by 吉村
'*					: Rev 15.11.13 No15-053 勤怠強制更新 by 力久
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

	apstrTitle = "従業員ダウンロード"
	%>
	<!--#INCLUDE FILE="../tmf670/download_default.asp"-->
	<%
%>
