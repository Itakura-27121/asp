<!-- MKigyoControl -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: MKigyoControl.asp
'*	機能概要		: ローカルアプリケーション通信用：MKigyoからの要求を処理
'*	備考			:
'*	更新履歴		: Rev 11.11.28  新規作成 by 吉村
'*	更新履歴		: Rev 12.2.28   新規作成引継 by 神田
'*	更新履歴		: Rev 13.3.5    DB接続エラー時メッセージ変更 by 神田
'************************************************************************

Sub cfMKigyoControl()
'************************************************************************
'*	関数名			: Sub cfMKigyoControl
'*	機能概要		: メイン処理
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 11.11.28  新規作成 by 吉村
'*	更新履歴		: Rev 13.3.5    DB接続エラー時メッセージ変更 by 神田
'************************************************************************
Dim xPostKigyoCode			'企業CD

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

		'DB接続
		If Not(cfConnectDatabase) Then
''			xErrorMessage = Server.HTMLEncode(MSG_ERR001)
			xErrorMessage = Server.HTMLEncode(P_CON_MESSAGE_DB_UNCONNECTED)
			'エラーログ
			xErrorDetail = "cfMKigyoControl(MKigyoControl.asp):" & err.Description
			Call csOutputLogTxt(err.number, xErrorDetail, "Error", xLogName)
			Call csCreateResultXml(99, xErrorMessage)
			Exit Sub
		End If
		
		'マスタデータの取得
		If Not(cfSelectMKigyoByKey(xPostKigyoCode, xDataTbl, xDataCnt)) Then
			xErrorMessage = Server.HTMLEncode(MSG_ERR001)
			xErrorDetail = "cfSelectMKigyoByKey(MKigyoControl.asp):" & err.Description & "【SQL】" & xStr
			Call csOutputLogTxt(err.number, xErrorDetail, "Error", xLogName)
			Call cfCloseDatabase
			Call csCreateResultXml(99, xErrorMessage)
			Exit Sub
		End If
		
		If xDataCnt = 1 Then
			'XML作成
			Call csCreateMKigyoXml(0, "SUCCESSFUL", xDataTbl)
		Else
			'マスタデータの取得失敗
			Call csCreateResultXml(1, Replace(MSG_ERR025,"{0}","M_企業"))
			Exit Sub
		End If
		
		'DB接続解除
		Call cfCloseDatabase
		
	End Select
	
End Sub

Function cfSelectMKigyoByKey(ByVal vKigyoCd, ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*	関数名			: Function cfSelectMKigyoByKey
'*	機能概要		: M_企業データの取得
'*	引数			: ByVal vKigyoCd:企業CD(IN)
'*					: ByRef rListTbl：リストデータ(OUT)
'*					: ByRef rListCnt：検索結果レコード数(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.11.28  新規作成 by 吉村
'************************************************************************
	
	cfSelectMKigyoByKey = False
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " [企業CD]"
	xStr = xStr & ",[企業名称]"
	xStr = xStr & ",[企業略称]"
	xStr = xStr & ",[企業ｶﾅ名称]"
	xStr = xStr & ",[代表者名]"
	xStr = xStr & ",[所在地郵便番号]"
	xStr = xStr & ",[所在地1]"
	xStr = xStr & ",[所在地2]"
	xStr = xStr & ",[電話番号]"
	xStr = xStr & ",[FAX番号]"
	xStr = xStr & ",[資本金]"
	xStr = xStr & ",[年商]"
	xStr = xStr & ",[従業員数]"
	xStr = xStr & ",[ASP担当窓口]"
	xStr = xStr & ",[ASP担当窓口連絡先]"
	xStr = xStr & ",[ASP担当窓口ﾒｰﾙｱﾄﾞﾚｽ]"
	xStr = xStr & ",[ASP担当窓口副窓口]"
	xStr = xStr & ",[ASP担当窓口副窓口連絡先]"
	xStr = xStr & ",[ASP担当窓口副窓口ﾒｰﾙｱﾄﾞﾚｽ]"
	xStr = xStr & ",[取引銀行CD]"
	xStr = xStr & ",[取引銀行支店CD]"
	xStr = xStr & ",[預金種別]"
	xStr = xStr & ",[口座番号]"
	xStr = xStr & ",[口座名]"
	xStr = xStr & ",[決算月]"
	xStr = xStr & ",[決算日]"
	xStr = xStr & ",[発注締時間1]"
	xStr = xStr & ",[発注締時間2]"
	xStr = xStr & ",[発注締時間3]"
	xStr = xStr & ",[発注締時間4]"
	xStr = xStr & ",[締日]"
	xStr = xStr & ",[支払ｻｲﾄ]"
	xStr = xStr & ",[支払日]"
	xStr = xStr & ",[支払方法]"
	xStr = xStr & ",[合計端数桁数]"
	xStr = xStr & ",[合計端数処理区分]"
	xStr = xStr & ",[消費税区分]"
	xStr = xStr & ",[消費税計算区分]"
	xStr = xStr & ",[消費税端数桁数]"
	xStr = xStr & ",[消費税端数処理区分]"
	xStr = xStr & ",[仕入開始伝票番号]"
	xStr = xStr & ",[仕入終了伝票番号]"
	xStr = xStr & ",[仕入最終伝票番号]"
	xStr = xStr & ",[支払開始伝票番号]"
	xStr = xStr & ",[支払終了伝票番号]"
	xStr = xStr & ",[支払最終伝票番号]"
	xStr = xStr & ",[単価訂正区分]"
	xStr = xStr & ",[売掛開始伝票番号]"
	xStr = xStr & ",[売掛終了伝票番号]"
	xStr = xStr & ",[売掛最終伝票番号]"
	xStr = xStr & ",[週初日]"
	xStr = xStr & ",[週初曜日]"
	xStr = xStr & ",[年度ﾌﾗｸﾞ]"
	xStr = xStr & ",[月度ﾌﾗｸﾞ]"
	xStr = xStr & ",[ﾕｰｻﾞID]"
	xStr = xStr & ",[更新日付]"
	xStr = xStr & " FROM [M_企業]"
	xStr = xStr & " WHERE 企業CD = " & vKigyoCd
	
	Select Case cfMkArraySearchData(xStr, rListCnt, rListTbl, False)
	Case SQL_NG
		Exit Function
	Case SQL_DATA_NONE
		Erase rListTbl
		rListCnt = 0
	Case Else
		'SQL_SUCCESS
	End Select
	
	cfSelectMKigyoByKey = True
	
End Function

Sub csCreateMKigyoXml(ByVal vResultCd, ByVal vDetail, ByVal vListTbl())
'************************************************************************
'*	関数名			: Sub csCreateMKigyoXml
'*	機能概要		: 返却XML作成処理
'*	引数			: ByVal vResultCd:結果コード(IN)
'*					: ByVal vDetail:結果詳細(IN)
'*					: ByVal vListTbl():データリスト(IN)
'*	備考			:
'*	更新履歴		: Rev 11.11.28  新規作成 by 吉村
'************************************************************************
Dim Stream
	
	Response.Clear()
	Response.Charset= "utf-8"
	Response.Write("<?xml version=""1.0"" encoding=""UTF-8"" ?>")
	Response.Write("<Result>")
	
	Call csResponseWriteResultCommonBlock(vResultCd, vDetail)
		
		Set Stream = Server.CreateObject( "ADODB.Stream" )
		Stream.Open
		
		Response.Write("<MKigyo>")
		'企業CD
		Response.Write("<KigyoCode>" & Cstr(vListTbl(0, 0)) & "</KigyoCode>")
		'企業名称
		Response.Write("<KigyoName>")
		If vListTbl(1, 0) <> "" Then
			Stream.Position = 0
			Stream.SetEOS
			Stream.Type = 2                ' テキスト
			Stream.Charset = "utf-8"
			Stream.WriteText cfMakeStringForXml(vListTbl(1, 0))
			Stream.Position = 0
			Stream.Type = 1                ' バイナリ
			Stream.Position = 3            ' BOM
			
			Response.BinaryWrite Stream.Read()
		End If
		Response.Write("</KigyoName>")
		'企業略称
		Response.Write("<KigyoShortName>")
		If vListTbl(2, 0) <> "" Then
			Stream.Position = 0
			Stream.SetEOS
			Stream.Type = 2                ' テキスト
			Stream.Charset = "utf-8"
			Stream.WriteText cfMakeStringForXml(vListTbl(2, 0))
			Stream.Position = 0
			Stream.Type = 1                ' バイナリ
			Stream.Position = 3            ' BOM
			
			Response.BinaryWrite Stream.Read()
		End If
		Response.Write("</KigyoShortName>")

		Response.Write("</MKigyo>")
		
		Stream.Close
		Set Stream = Nothing
		
	Response.Write("</Result>")
	
End Sub
%>
