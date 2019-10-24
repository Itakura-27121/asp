<!-- common_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: common_vbs.asp
'*	機能概要		: ローカルアプリケーション通信用：共通部
'*	備考			:
'*	更新履歴		: Rev 11.11.28  新規作成 by 吉村
'*	更新履歴		: Rev 13.3.5    DB接続エラー時メッセージ変更 by 神田
'************************************************************************
'■定数宣言
Const P_CON_LOG_NAME_LOCALAPP = "localapp"
'DB接続エラー時のメッセージ ※ローカルでDB接続エラー時はサーバー未接続と判断するため
Const P_CON_MESSAGE_DB_UNCONNECTED = "DB接続に失敗しました。"


Sub csCreateResultXml(ByVal vResultCd, ByVal vDetail)
'************************************************************************
'*	関数名			: Sub csCreateResultXml
'*	機能概要		: 返却XML作成処理
'*	引数			: ByVal vResultCd:結果コード(IN)
'*					: ByVal vDetail:結果詳細(IN)
'*	備考			:
'*	更新履歴		: Rev 11.11.28  新規作成 by 吉村
'************************************************************************
	
	Response.Clear()
	Response.Charset= "utf-8"
	Response.Write("<?xml version=""1.0"" encoding=""UTF-8"" ?>")
	
	Response.Write("<Result>")
	
	Call csResponseWriteResultCommonBlock(vResultCd, vDetail)
	
	Response.Write("</Result>")
	
End Sub


Sub csResponseWriteResultCommonBlock(ByVal vResultCd, ByVal vDetail)
'************************************************************************
'*	関数名			: Sub csResponseWriteResultCommonBlock
'*	機能概要		: XMLの共通ブロックをResponse.Writeで書き出す。
'*	引数			: ByVal vResultCd:結果コード(IN)
'*					: ByVal vDetail:結果詳細(IN)
'*	備考			: 共通ブロックは現在以下の３つ
'*					: "<Code>"		：結果コード
'*					: "<Detail>"	：結果詳細
'*					: "<ServerTime>"：サーバ時刻(YYYY/MM/DD HH:MI:SS)
'*	更新履歴		: Rev 11.11.28  新規作成 by 吉村
'************************************************************************
Dim Stream
Dim xErrorDetail
Dim xServerTime

	'サーバー日付取得
	If Not csGetServerDate(xServerTime) Then
		xServerTime = ""
	End If
	
	Set Stream = Server.CreateObject( "ADODB.Stream" )
	Stream.Open
	
	Stream.Position = 0
	Stream.SetEOS
	Stream.Type = 2                ' テキスト
	Stream.Charset = "utf-8"
	Stream.WriteText vDetail
	Stream.Position = 0
	Stream.Type = 1                ' バイナリ
	Stream.Position = 3            ' BOM
	
	Response.Write("<Code>" & Cstr(vResultCd) & "</Code>")
	Response.Write("<Detail>")
	If vDetail <> "" Then
		Response.BinaryWrite Stream.Read()
	End If
	Response.Write("</Detail>")
'	Response.Write("<ServerTime>" & cfSetDateTime() & "</ServerTime>")
	Response.Write("<ServerTime>" & xServerTime & "</ServerTime>")
	
	Stream.Close
	Set Stream = Nothing
	
End Sub
%>

<%
Function cfMakeRandomString(ByVal vLength, ByVal vLowerFlg, ByVal vUpperFlg, ByVal vNumberFlg, ByVal vSignFlg)
'************************************************************************
'*  関数名　　: Function cfMakeRandomString()
'*  機能概要　: ランダム文字列を取得
'*  引数　　　: vLength : 取得する長さ
'*  戻り値　　: ランダム文字列
'*  備考　　　: 
'*  更新履歴　: Rev 12.2.28 新規作成 by 神田
'************************************************************************
Dim strPass
Dim xStringLower
Dim xStringUpper
Dim xStringNumber
Dim xStringSign
Dim xChars
Dim xCharLength
Dim xIdx
Dim xReturn

	xStringLower  = "qwertyuiopasdfghjklzxcvbnm"
	xStringUpper  = "QWERTYUIOPASDFGHJKLZXCVBNM"
	xStringNumber = "123456789"
	xStringSign   = "-^;.!#$=+_"
'	xStringSign   = "-^@[;:],./!""#$%&'()=~|`{+*}<>?_"
	
	'ランダム対象文字列の設定
	xChars = ""
	If vLowerFlg = True Then
		xChars = xChars & xStringLower
	End If
	If vUpperFlg = True Then
		xChars = xChars & xStringUpper
	End If
	If vNumberFlg = True Then
		xChars = xChars & xStringNumber
	End If
	If vSignFlg = True Then
		xChars = xChars & xStringSign
	End If
	
	If xChars = "" Then
		'対象文字列が設定されていない場合、""で返す
		cfMakeRandomString = ""
		Exit Function
	End If
	
	'ループ処理にてランダム文字列作成
	xCharLength = Len(xChars)
	xReturn = ""
	Randomize	'乱数ジェネレータを初期化
	For xIdx = 1 To vLength
		xReturn = Mid(xChars, Int((xCharLength - 1 + 1) * Rnd + 1), 1) & xReturn
	Next
	
	cfMakeRandomString = xReturn

End Function
%>

<%
Function cfMakeStringForXml(ByVal vValue)
'************************************************************************
'*  関数名　　: Function cfMakeStringForXml()
'*  機能概要　: XML用文字列を作成（ & < > をそれぞれ ＆ ＜ ＞ に変換する）
'*  引数　　　: vValue : 変換する文字列
'*  戻り値　　: 変換後文字列
'*  備考　　　: 
'*  更新履歴　: Rev 12.2.28 新規作成 by 神田
'************************************************************************
Dim xReturn

	xReturn = vValue
	xReturn = Replace(xReturn, "&", "＆")
	xReturn = Replace(xReturn, "<", "＜")
	xReturn = Replace(xReturn, ">", "＞")

	cfMakeStringForXml = xReturn

End Function
%>