<!-- convert_default.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../tsf230/convert_Control.asp"-->
<!--#INCLUDE FILE="../tsf230/convert_View.asp"-->
<!--#INCLUDE FILE="../tsf230/convert_js.asp"-->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: convert_default.asp
'*	機能概要		: 会計連携ダウンロード：会計連携変換表設定
'*	備考			: 
'*	更新履歴		: Rev 11.11.4  新規作成 by 吉村
'************************************************************************
Dim apConvertKbnTbl()		'M_会計連携変換区分表データ
Dim apConvertKbnCnt			'M_会計連携変換区分表データ件数

	'DB接続
	If Not(cfConnectDatabase) Then
		apstrMessage = MSG_ERR001
		'エラーログ
		apstrDetail = "asMainLogic_ChoiceColumn(pattern_default.asp):" & err.Description
		Call asErrorLogTxt(apstrDetail)
	End If

	apstrSubTitle = cfGetSubTitle(P_CON_SUB_TITLE_ID, P_CON_SUB_TITLE_NO, P_CON_LOG_NAME, apblnDegugMode)	

	Call cfCloseDatabase	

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
	
	'HTMLを作成
	Call asCreateConvertHtml()

Sub asMainLogic_ConvertInitialize()
'************************************************************************
'*	関数名			: Sub asMainLogic_ConvertInitialize
'*	機能概要		: 初期表示時の処理
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev 11.11.4  新規作成 by 吉村
'************************************************************************
	
	'DB接続
	If Not(cfConnectDatabase) Then
		apstrMessage = MSG_ERR001
		'エラーログ
		apstrDetail = "asMainLogic_ConvertInitialize(convert_Control.asp):" & err.Description
		Call asErrorLogTxt(apstrDetail)
		Exit Sub
	End If
	
	If Not(afGetConvertData(apConvertKbnTbl, apConvertKbnCnt)) Then
		Call cfCloseDatabase
		Exit Sub
	End If
	
	Call cfCloseDatabase
	
	apblnShowDeleteBtn = True
	apblnShowUpdateBtn = True
	
End Sub

Sub asMainLogic_ConvertUpdate()
'************************************************************************
'*	関数名			: Sub asMainLogic_ConvertUpdate
'*	機能概要		: 更新時の処理
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev 11.11.4  新規作成 by 吉村
'************************************************************************
	
	'DB接続
	If Not(cfConnectDatabase) Then
		apstrMessage = MSG_ERR001
		'エラーログ
		apstrDetail = "asMainLogic_ConvertUpdate(convert_Control.asp):" & err.Description
		Call asErrorLogTxt(apstrDetail)
		Exit Sub
	End If
	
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
	
	Call cfCloseDatabase
	
	'更新が終了しました。
	apstrMessage = MSG_INF003
	
End Sub

Sub asMainLogic_ConvertDelete()
'************************************************************************
'*	関数名			: Sub asMainLogic_ConvertDelete
'*	機能概要		: 削除時の処理
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev 11.11.4  新規作成 by 吉村
'************************************************************************
	
	'DB接続
	If Not(cfConnectDatabase) Then
		apstrMessage = MSG_ERR001
		'エラーログ
		apstrDetail = "asMainLogic_ConvertDelete(convert_Control.asp):" & err.Description
		Call asErrorLogTxt(apstrDetail)
		Exit Sub
	End If
	
	objConn.BeginTrans
	
	If Not(afDeleteConvertData()) Then
		objConn.RollbackTrans
		Call cfCloseDatabase
		Exit Sub
	End If
	
	objConn.CommitTrans
	
	Call cfCloseDatabase
	
	'削除が終了しました。
	apstrMessage = MSG_INF002
	
End Sub
%>
