<!-- convert_default.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../tafa60/convert_Control.asp"-->
<!--#INCLUDE FILE="../tafa60/convert_View.asp"-->
<!--#INCLUDE FILE="../tafa60/convert_js.asp"-->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: convert_default.asp
'*	機能概要		: 売上データダウンロード：売上データ変換表設定
'*	備考			: 
'*	更新履歴		: Rev 13.7.22  新規作成 by 佐藤
'*  更新履歴		: Rev 16.8.18  ｻﾌﾞﾀｲﾄﾙ追加(No.16_021 売上データダウンロードの汎用項目追加（#218)) by 藤本
'************************************************************************

Dim apConvertKbnTbl()		'M_売上データ変換区分表データ
Dim apConvertKbnCnt			'M_売上データ変換区分表データ件数

Sub asConvertMain()
'************************************************************************
'*	関数名			: Sub asPatternMain
'*	機能概要		: ダウンロード画面主処理
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev 13.7.22  新規作成 by 佐藤
'************************************************************************

	'DB接続
	If Not(cfConnectDatabase) Then
		apstrMessage = MSG_ERR001
		'エラーログ
		apstrDetail = "asConvertMain(convert_Control.asp):" & err.Description
		Call asErrorLogTxt(apstrDetail)
		Exit Sub
	End If

    'ｻﾌﾞﾀｲﾄﾙ取得
	apstrSubTitle = cfGetSubTitle(P_CON_SUB_TITLE_ID, P_CON_SUB_TITLE_NO_CONVERT, apstrPGID, apblnDebugMode)
	
	Select Case CStr(Request("hidShoriMode"))
	Case "1"
		'更新
		Call asMainLogic_ConvertUpdate()
	Case "2"
		'削除
		Call asMainLogic_ConvertDelete()
	Case Else
		'初期表示
		Call asMainLogic_ConvertInitialize()
	End Select

	Call cfCloseDatabase
	
	'HTMLを作成
	Call asCreateConvertHtml()
End Sub


Sub asMainLogic_ConvertInitialize()
'************************************************************************
'*	関数名			: Sub asMainLogic_ConvertInitialize
'*	機能概要		: 初期表示時の処理
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev 13.7.22  新規作成 by 佐藤
'************************************************************************
	
	If Not(afGetConvertData(apConvertKbnTbl, apConvertKbnCnt)) Then
		Call cfCloseDatabase
		Exit Sub
	End If
	
End Sub

Sub asMainLogic_ConvertUpdate()
'************************************************************************
'*	関数名			: Sub asMainLogic_ConvertUpdate
'*	機能概要		: 更新時の処理
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev 13.7.22  新規作成 by 佐藤
'************************************************************************
	
	objConn.BeginTrans
	
	If Not(afInsertConvertData()) Then
		objConn.RollbackTrans
		Call cfCloseDatabase
		Exit Sub
	End If
	If Not(afUpdateConvertData()) Then
		objConn.RollbackTrans
		Call cfCloseDatabase
		Exit Sub
	End If
	
	objConn.CommitTrans
	
	'更新が終了しました。
	apstrMessage = MSG_INF003
	
End Sub

Sub asMainLogic_ConvertDelete()
'************************************************************************
'*	関数名			: Sub asMainLogic_ConvertDelete
'*	機能概要		: 削除時の処理
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev 13.7.22  新規作成 by 佐藤
'************************************************************************
	
	objConn.BeginTrans
	
	If Not(afDeleteConvertData()) Then
		objConn.RollbackTrans
		Call cfCloseDatabase
		Exit Sub
	End If
	
	objConn.CommitTrans
	
	'削除が終了しました。
	apstrMessage = MSG_INF002
	
End Sub
%>
