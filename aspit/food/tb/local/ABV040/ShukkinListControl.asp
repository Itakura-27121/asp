<!-- ShukkinListControl -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名　: ShukkinListControl.asp
'*  機能概要　　: ローカルアプリケーション通信用：ShukkinListからの要求を処理
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.2.28 新規作成 by 神田
'*  更新履歴　　: Rev 13.3.5  DB接続エラー時メッセージ変更 by 神田
'************************************************************************

Sub afShukkinListControl()
'************************************************************************
'*  関数名　　　: Sub afShukkinListControl
'*  機能概要　　: メイン処理
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.2.28 新規作成 by 神田
'*  更新履歴　　: Rev 13.3.5  DB接続エラー時メッセージ変更 by 神田
'************************************************************************
Dim xPostKigyoCode	'企業CD
Dim xPostTenpoCode	'店舗CD
Dim xPostToday		'本日日付

Dim xDataTbl()
Dim xDataCnt

Dim xErrorMessage
Dim xErrorDetail
Dim xLogName
	xLogName = P_CON_LOG_NAME_LOCALAPP
	

	Select Case CInt(Trim(Cstr(Request("RequestCode"))))
	Case 0
		'データ要求処理
		
		'POSTされた値を取得
		xPostKigyoCode = CLng(Trim(Cstr(Request("KigyoCode"))))
		xPostTenpoCode = CLng(Trim(CStr(Request("TenpoCode"))))
		xPostToday     = CStr(Trim(CStr(Request("Today"))))

		'DB接続
		If Not(cfConnectDatabase) Then
''			xErrorMessage = Server.HTMLEncode(MSG_ERR001)
			xErrorMessage = Server.HTMLEncode(P_CON_MESSAGE_DB_UNCONNECTED)
			'エラーログ
			xErrorDetail = "afShukkinListControl(MShainControl.asp):" & err.Description
			Call csOutputLogTxt(err.number, xErrorDetail, "Error", xLogName)
			Call csCreateResultXml(99, xErrorMessage)
			Exit Sub
		End If
		
		'マスタデータの取得
		If Not(afSelectShukkinListByKigyoTenpo(xPostKigyoCode, xPostTenpoCode, xPostToday, xDataTbl, xDataCnt)) Then
			xErrorMessage = Server.HTMLEncode(MSG_ERR001)
			xErrorDetail = "afSelectShukkinListByKigyoTenpo(MShainControl.asp):" & err.Description & "【SQL】" & xStr
			Call csOutputLogTxt(err.number, xErrorDetail, "Error", xLogName)
			Call cfCloseDatabase
			Call csCreateResultXml(99, xErrorMessage)
			Exit Sub
		End If
		
		'XMLの作成
		Call asCreateShukkinListXml(0, "SUCCESSFUL", xDataTbl, xDataCnt)
		
		'DB接続解除
		Call cfCloseDatabase
		
	End Select
	
End Sub
%>

<%
Function afSelectShukkinListByKigyoTenpo(ByVal vKigyoCd, ByVal vTempoCd, ByVal vDate, ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*  関数名　　: Function afSelectShukkinListByKigyoTenpo()
'*  機能概要　: 出勤者のデータ取得
'*  引数　　　: vKigyoCode : 企業CD
'*  　　　　　: vTempoCd   : 店舗CD
'*  　　　　　: vDate      : 年月日
'*  　　　　　: rListTbl() : 出勤者情報テーブル
'*  　　　　　: rListCnt   : 出勤者情報数
'*  戻り値　　: True:成功 / False:失敗
'*  備考　　　: 
'*  更新履歴　: Rev 12.2.28 新規作成 by 神田
'************************************************************************
Dim xBackKubun
Dim xBackIdx_S
Dim xBackIdx_E
Dim xIdx
Dim xIdxArrCnt
Dim xIdxArray()

	afSelectShukkinListByKigyoTenpo = False


	'●現在の出勤者データを取得 ※並べ替えも含む●●
	Select Case cfGetShukkinListByOrder(vKigyoCd, vTempoCd, vDate, "", rListTbl, rListCnt)
		Case SQL_NG
		'DBｴﾗｰ
			Exit Function

		Case SQL_DATA_NONE
		'ﾃﾞｰﾀ無し

		Case SQL_SUCCESS

	End Select


	afSelectShukkinListByKigyoTenpo = True
	
End Function
%>

<%
Sub asCreateShukkinListXml(ByVal vResultCd, ByVal vDetail, ByVal vListTbl(), ByRef rListCnt)
'************************************************************************
'*  関数名　　: Sub csCreateSelectShainXml()
'*  機能概要　: 返却XML作成処理
'*  引数　　　: vResultCd : 結果コード
'*  　　　　　: vDetail   : 結果詳細
'*  　　　　　: vListTbl() : 出勤者情報テーブル
'*  　　　　　: vListCnt   : 出勤者情報総数
'*  備考　　　: 
'*  更新履歴　: Rev 12.2.28 新規作成 by 神田
'************************************************************************
Dim Stream
Dim xIdx
	
	Response.Clear()
	Response.Charset= "utf-8"
	Response.Write("<?xml version=""1.0"" encoding=""UTF-8"" ?>")
	Response.Write("<Result>")
	
	Call csResponseWriteResultCommonBlock(vResultCd, vDetail)
	
	Response.Write("<List>")
	If rListCnt > 0 Then
		
		Set Stream = Server.CreateObject( "ADODB.Stream" )
		Stream.Open

		For xIdx = 0 To rListCnt - 1
			Response.Write("<ShukkinList>")

			'社員CD
			Response.Write("<ShainCode>" & Cstr(vListTbl(G_CON_SHUKKIN_LIST_SHAIN_CODE, xIdx)) & "</ShainCode>")
			'氏名
			Response.Write("<ShainName>")
			If vListTbl(G_CON_SHUKKIN_LIST_SHAIN_NAME, xIdx) <> "" Then
				Stream.Position = 0
				Stream.SetEOS
				Stream.Type = 2                ' テキスト
				Stream.Charset = "utf-8"
				Stream.WriteText cfMakeStringForXml(vListTbl(G_CON_SHUKKIN_LIST_SHAIN_NAME, xIdx))
				Stream.Position = 0
				Stream.Type = 1                ' バイナリ
				Stream.Position = 3            ' BOM
				
				Response.BinaryWrite Stream.Read()
			End If
			Response.Write("</ShainName>")
			'入力店舗CD
			Response.Write("<InputTenpoCode>" & Cstr(vListTbl(G_CON_SHUKKIN_LIST_INPUT_TENPO, xIdx)) & "</InputTenpoCode>")
			'応援区分(0:自店舗 1:他店舗で応援者)
			Response.Write("<OuenKubun>" & Cstr(vListTbl(G_CON_SHUKKIN_LIST_OUEN_KUBUN, xIdx)) & "</OuenKubun>")
			'入店時間
			Response.Write("<NyutenTime>")
			If vListTbl(G_CON_SHUKKIN_LIST_NYUTEN, xIdx) <> "" Then
				Stream.Position = 0
				Stream.SetEOS
				Stream.Type = 2                ' テキスト
				Stream.Charset = "utf-8"
				Stream.WriteText vListTbl(G_CON_SHUKKIN_LIST_NYUTEN, xIdx)
				Stream.Position = 0
				Stream.Type = 1                ' バイナリ
				Stream.Position = 3            ' BOM
				
				Response.BinaryWrite Stream.Read()
			End If
			Response.Write("</NyutenTime>")
			'退店時間
			Response.Write("<TaitenTime>")
			If vListTbl(G_CON_SHUKKIN_LIST_TAITEN, xIdx) <> "" Then
				Stream.Position = 0
				Stream.SetEOS
				Stream.Type = 2                ' テキスト
				Stream.Charset = "utf-8"
				Stream.WriteText vListTbl(G_CON_SHUKKIN_LIST_TAITEN, xIdx)
				Stream.Position = 0
				Stream.Type = 1                ' バイナリ
				Stream.Position = 3            ' BOM
				
				Response.BinaryWrite Stream.Read()
			End If
			Response.Write("</TaitenTime>")
			'ステータス
			Response.Write("<StatusText>")
			If vListTbl(G_CON_SHUKKIN_LIST_STATUS, xIdx) <> "" Then
				Stream.Position = 0
				Stream.SetEOS
				Stream.Type = 2                ' テキスト
				Stream.Charset = "utf-8"
				Stream.WriteText vListTbl(G_CON_SHUKKIN_LIST_STATUS, xIdx)
				Stream.Position = 0
				Stream.Type = 1                ' バイナリ
				Stream.Position = 3            ' BOM
				
				Response.BinaryWrite Stream.Read()
			End If
			Response.Write("</StatusText>")
			'エラー(0:エラー無し 1:エラー有り)
			Response.Write("<ErrorCode>" & Cstr(vListTbl(G_CON_SHUKKIN_LIST_ERROR, xIdx)) & "</ErrorCode>")
			'区分(0:通常 1:休憩中 2:退勤orエラー(背景グレー))
			Response.Write("<KubunCode>" & Cstr(vListTbl(G_CON_SHUKKIN_LIST_KUBUN, xIdx)) & "</KubunCode>")

			Response.Write("</ShukkinList>")
		Next
		
		Stream.Close
		Set Stream = Nothing
		
	End If
	Response.Write("</List>")
	Response.Write("</Result>")
	
End Sub
%>
