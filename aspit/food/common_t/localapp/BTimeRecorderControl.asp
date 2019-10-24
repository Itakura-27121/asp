<!-- BTimeRecorderControl -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名　: BTimeRecorderControl.asp
'*  機能概要　　: ローカルアプリケーション通信用：BTimeRecorderからの要求を処理
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.2.28 新規作成 by 神田
'*  更新履歴　　: Rev 13.3.5  DB接続エラー時メッセージ変更 by 神田
'*              : Rev 13.12.20 打刻時まるめによる年月日バグ対応 by tamura
'*              : Rev 18.12.26 No.18_046  勤怠データ移行プログラム構築(s-885) by 力久
'*              : Rev 19.3.4   No.17_088  勤怠大改修PJ_2次 文言変更 by tamura
'************************************************************************

Sub cfBTimeRecorderControl()
'************************************************************************
'*  関数名　　　: Sub cfBTimeRecorderControl
'*  機能概要　　: メイン処理
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.2.28 新規作成 by 神田
'*  更新履歴　　: Rev 13.3.5  DB接続エラー時メッセージ変更 by 神田
'************************************************************************
'引数
Dim xPostKigyoCode		'企業CD
Dim xPostShainCode		'社員CD
Dim xPostNengappi		'年月日
Dim xPostDakokuNichiji	'打刻日時
Dim xPostDakokuKubun	'打刻区分
Dim xPostInputTenpoCode	'入力店舗CD
Dim xPostMarumeTime		'まるめ時刻
Dim xPostCountValue		'カウント
Dim xPostErrorMessage	'エラーメッセージ
Dim xPostUserId			'ユーザID
Dim xPostUpdateDate		'更新日付
'結果
Dim xMessage		'エラーメッセージ
Dim xUserId			'ユーザID

Dim xErrorMessage
Dim xErrorDetail
Dim xLogName
	xLogName = P_CON_LOG_NAME_LOCALAPP
	

	Select Case CInt(Trim(Cstr(Request("RequestCode"))))
	Case 0
		'データ要求処理
		
		'POSTされた値を取得
		xPostKigyoCode      = CStr(Trim(CStr(Request("KigyoCode"))))		'企業CD
		xPostShainCode      = CStr(Trim(CStr(Request("ShainCode"))))		'社員CD
		xPostNengappi       = CStr(Trim(CStr(Request("Nengappi"))))			'年月日
		xPostDakokuNichiji  = CStr(Trim(CStr(Request("DakokuNichiji"))))	'打刻日時
		xPostDakokuKubun    = CStr(Trim(CStr(Request("DakokuKubun"))))		'打刻区分
		xPostInputTenpoCode = CStr(Trim(CStr(Request("InputTenpoCode"))))	'入力店舗CD
		xPostMarumeTime     = CStr(Trim(CStr(Request("MarumeTime"))))		'まるめ時刻
		xPostCountValue     = CStr(Trim(CStr(Request("CountValue"))))		'カウント
		xPostErrorMessage   = CStr(Trim(CStr(Request("ErrorMessage"))))		'エラーメッセージ
		xPostUserId         = CStr(Trim(CStr(Request("UserId"))))			'ユーザID
		xPostUpdateDate     = CStr(Trim(CStr(Request("UpdateDate"))))		'更新日付

		'DB接続
		If Not(cfConnectDatabase) Then
''			xErrorMessage = Server.HTMLEncode(MSG_ERR001)
			xErrorMessage = Server.HTMLEncode(P_CON_MESSAGE_DB_UNCONNECTED)
			'エラーログ
			xErrorDetail = "cfBTimeRecorderControl(BTimeRecorderControl.asp):" & err.Description
			Call csOutputLogTxt(err.number, xErrorDetail, "Error", xLogName)
			Call csCreateResultXml(99, xErrorMessage)
			Exit Sub
		End If
		
		'データ登録処理
		If Not(cfInsertBTimeRecorder(xPostKigyoCode, xPostShainCode, xPostNengappi, _
		                             xPostDakokuNichiji, xPostDakokuKubun, xPostInputTenpoCode, _
		                             xPostMarumeTime, xPostCountValue, xPostErrorMessage, xPostUserId, xPostUpdateDate, _
		                             xMessage)) Then
			xErrorMessage = Server.HTMLEncode(xMessage)
			xErrorDetail = "cfSelectMTimeRecorder(BTimeRecorderControl.asp):" & err.Description & "【SQL】" & xStr
			Call csOutputLogTxt(err.number, xErrorDetail, "Error", xLogName)
			Call cfCloseDatabase
			Call csCreateResultXml(99, xErrorMessage)
			Exit Sub
		End If
		
		xUserId = ""
		xPostUserId = Split(xPostUserId,",")
		If Ubound(xPostUserId) < 0 Then
		Else
			xUserId = xPostUserId(0)
		End If
		
		'XML書き出し
		Call csCreateBTimeRecorderXml(0, "SUCCESSFUL", xUserId, xMessage)
		
		'DB接続解除
		Call cfCloseDatabase
		
	End Select
	
End Sub
%>

<%
Function cfInsertBTimeRecorder(ByVal vKigyoCd, ByVal vShainCd, ByVal vNengappi, _
                               ByVal vDakokuNichiji, ByVal vDakokuKubun, ByVal vInputTenpoCd, _
                               ByVal vMarumeTime, ByVal vCountVal, ByVal vErrorMessage, ByVal vUserId, ByVal vUpdateDate, _
                               ByRef rMessage)
'************************************************************************
'*  関数名　　: Function cfInsertBTimeRecorder()
'*  機能概要　: B_ﾀｲﾑﾚｺｰﾀﾞｰFのデータ登録処理
'*  引数　　　: vKigyoCd       : 企業CD
'*  　　　　　: vShainCd       : 社員CD
'*  　　　　　: vNengappi      : 年月日
'*  　　　　　: vDakokuNichiji : 打刻日時
'*  　　　　　: vDakokuKubun   : 打刻区分
'*  　　　　　: vInputTenpoCd  : 入力店舗CD
'*  　　　　　: vMarumeTime    : まるめ時刻
'*  　　　　　: vCountVal      : カウント
'*  　　　　　: vErrorMessage  : エラーメッセージ
'*  　　　　　: vUserId        : ユーザID
'*  　　　　　: vUpdateDate    : 更新日付
'*  　　　　　: rMessage       : エラーメッセージ
'*  戻り値　　: True:成功 / False:失敗
'*  備考　　　: 
'*  更新履歴　: Rev 12.2.28 新規作成 by 神田
'*            : Rev 13.12.20 打刻時まるめによる年月日バグ対応 by tamura
'*            : Rev 18.12.26 No.18_046  勤怠データ移行プログラム構築(s-885) by 力久
'*            : Rev 19.3.4   No.17_088  勤怠大改修PJ_2次 文言変更 by tamura
'************************************************************************
Dim xIdx
Dim xReturn
Dim xTourokuCount
Dim xArrayKigyoCode
Dim xArrayShainCode
Dim xArrayNengappi
Dim xArrayDakokuNichiji
Dim xArrayDakokuKubun
Dim xArrayInputTenpoCode
Dim xArrayMarumeTime
Dim xArrayCountValue
Dim xArrayErrorMessage
Dim xArrayUserId
Dim xArrayUpdateDate
Dim xKintaiConvertList()

Dim xNengappi

	cfInsertBTimeRecorder = False

	'配列化
	If InStr(1, vKigyoCd, ",") > 0 Then
		xArrayKigyoCode      = Split(vKigyoCd,",")		'企業CD
		xArrayShainCode      = Split(vShainCd,",")		'社員CD
		xArrayNengappi       = Split(vNengappi,",")		'年月日
		xArrayDakokuNichiji  = Split(vDakokuNichiji,",")'打刻日時
		xArrayDakokuKubun    = Split(vDakokuKubun,",")	'打刻区分
		xArrayInputTenpoCode = Split(vInputTenpoCd,",")	'入力店舗CD
		xArrayMarumeTime     = Split(vMarumeTime,",")	'まるめ時刻
		xArrayCountValue     = Split(vCountVal,",")		'カウント
		xArrayErrorMessage   = Split(vErrorMessage,",")	'エラーメッセージ
		xArrayUserId         = Split(vUserId,",")		'ユーザID
		xArrayUpdateDate     = Split(vUpdateDate,",")	'更新日付
	Else
		ReDim xArrayKigyoCode(0)
		ReDim xArrayShainCode(0)
		ReDim xArrayNengappi(0)
		ReDim xArrayDakokuNichiji(0)
		ReDim xArrayDakokuKubun(0)
		ReDim xArrayInputTenpoCode(0)
		ReDim xArrayMarumeTime(0)
		ReDim xArrayCountValue(0)
		ReDim xArrayErrorMessage(0)
		ReDim xArrayUserId(0)
		ReDim xArrayUpdateDate(0)
		xArrayKigyoCode(0)      = vKigyoCd		'企業CD
		xArrayShainCode(0)      = vShainCd		'社員CD
		xArrayNengappi(0)       = vNengappi		'年月日
		xArrayDakokuNichiji(0)  = vDakokuNichiji'打刻日時
		xArrayDakokuKubun(0)    = vDakokuKubun	'打刻区分
		xArrayInputTenpoCode(0) = vInputTenpoCd	'入力店舗CD
		xArrayMarumeTime(0)     = vMarumeTime	'まるめ時刻
		xArrayCountValue(0)     = vCountVal		'カウント
		xArrayErrorMessage(0)   = vErrorMessage	'エラーメッセージ
		xArrayUserId(0)         = vUserId		'ユーザID
		xArrayUpdateDate(0)     = vUpdateDate	'更新日付
	End If
        
	rMessage = ""
	'打刻データ登録
	xTourokuCount = 0
	For xIdx = 0 To Ubound(xArrayKigyoCode,1)

		If CStr(Trim(xArrayDakokuKubun(xIdx))) = "99" Or CStr(Trim(xArrayKigyoCode(xIdx))) = "0" Or CStr(Trim(xArrayInputTenpoCode(xIdx))) = "0" Then
			'●エラーログ出力●
			Call csPutLocalLog(Trim(xArrayKigyoCode(xIdx)), Trim(xArrayInputTenpoCode(xIdx)), Trim(xArrayErrorMessage(xIdx)))
		Else
			'●登録処理●
			xNengappi = Trim(xArrayNengappi(xIdx))
			'まるめによる年月日取得
			if cfGetMarumeDay(Trim(xArrayKigyoCode(xIdx)),Trim(xArrayInputTenpoCode(xIdx)),Trim(xArrayDakokuNichiji(xIdx)),"","",xNengappi) = false then
				Exit Function
			end if
    
	        '勤怠データ移行中チェック
            '移行中の場合、タイムレコーダーは使用不可
            If Not cfGetKintaiConvert(Trim(xArrayKigyoCode(xIdx)), xKintaiConvertList) Then
                'エラーの場合
		        rMessage = MSG_ERR001
                Exit Function
            Else
                '正常処理
                If xKintaiConvertList(0, 0) = "1" Then
                    '移行中の場合
			        rMessage = "データ移行処理中のため打刻することができません。"
	                cfInsertBTimeRecorder = True
			        Exit Function
                ElseIf xKintaiConvertList(1, 0) <> "1" Then
                    '移行後の場合
			        rMessage = "勤怠データは移行が行われたため、現在使用のタイムレコーダーはご利用出来ません。再度ログインしてください。"
	                cfInsertBTimeRecorder = True
			        Exit Function
                End If
            End If

			'登録
			If Not cfInsertDakokuTime(Trim(xArrayKigyoCode(xIdx)), Trim(xArrayInputTenpoCode(xIdx)), Trim(xArrayShainCode(xIdx)), xNengappi, _
			                          Trim(xArrayDakokuNichiji(xIdx)), Trim(xArrayDakokuKubun(xIdx)), Trim(xArrayMarumeTime(xIdx)), _
			                          Trim(xArrayCountValue(xIdx)), Trim(xArrayUserId(xIdx)),_
			                          xReturn, True) Then
				rMessage = MSG_ERR001
				Exit Function
			End If
			xTourokuCount = xTourokuCount + 1
			Select Case xReturn
				Case G_CON_TB_RETURN_VAL_SUCCESS
					'正常終了
'					rMessage = ""

				Case G_CON_TB_RETURN_VAL_SHIME_ZUMI
					'締済み
					rMessage = "勤怠締済のため更新できません。"

				Case G_CON_TB_RETURN_VAL_KAKUNINZUMI
					'勤怠確認済み
					rMessage = "確認済みのため更新できません。"

				Case G_CON_TB_RETURN_VAL_DAKOKUERR, G_CON_TB_RETURN_VAL_NODATA
					'打刻マージエラー
'					rMessage = ""

				Case Else
					'その他エラー
					rMessage = MSG_ERR001
					Exit Function

			End Select

		End If
	Next

	If xTourokuCount > 1 Then
		'複数更新の場合
		If rMessage = "勤怠締済のため更新できません。" Then
			rMessage = "勤怠締済のデータは更新されませんでした。"
		End If
		If rMessage = "確認済みのため更新できません。" Then
			rMessage = "確認済みのデータは更新されませんでした。"
		End If
	End If

	cfInsertBTimeRecorder = True
	
End Function
%>

<%
Sub csCreateBTimeRecorderXml(ByVal vResultCd, ByVal vDetail, ByVal vUserId, ByVal vResultMessage)
'************************************************************************
'*  関数名　　: Sub csCreateBTimeRecorderXml()
'*  機能概要　: 返却XML作成処理
'*  引数　　　: vResultCd      : 結果コード
'*  　　　　　: vDetail        : 結果詳細
'*  　　　　　: vResultMessage : エラーメッセージ
'*  備考　　　: 
'*  更新履歴　: Rev 12.2.28 新規作成 by 神田
'************************************************************************
Dim Stream
	
	Response.Clear()
	Response.Charset= "utf-8"
	Response.Write("<?xml version=""1.0"" encoding=""UTF-8"" ?>")
	Response.Write("<Result>")
	
	Call csResponseWriteResultCommonBlock(vResultCd, vDetail)
		
		Set Stream = Server.CreateObject( "ADODB.Stream" )
		Stream.Open
		
		Response.Write("<BTimeRecorder>")
		
		'ユーザID
		Response.Write("<UserID>")
		If Cstr(vUserId) <> "" Then
			Stream.Position = 0
			Stream.SetEOS
			Stream.Type = 2                ' テキスト
			Stream.Charset = "utf-8"
			Stream.WriteText Cstr(vUserId)
			Stream.Position = 0
			Stream.Type = 1                ' バイナリ
			Stream.Position = 3            ' BOM
			
			Response.BinaryWrite Stream.Read()
		End If
		Response.Write("</UserID>")
		'メッセージ
		Response.Write("<ErrorMessage>")
		If Cstr(vResultMessage) <> "" Then
			Stream.Position = 0
			Stream.SetEOS
			Stream.Type = 2                ' テキスト
			Stream.Charset = "utf-8"
			Stream.WriteText Cstr(vResultMessage)
			Stream.Position = 0
			Stream.Type = 1                ' バイナリ
			Stream.Position = 3            ' BOM
			
			Response.BinaryWrite Stream.Read()
		End If
		Response.Write("</ErrorMessage>")

		Response.Write("</BTimeRecorder>")
		
		Stream.Close
		Set Stream = Nothing
		
	Response.Write("</Result>")
	
End Sub
%>
