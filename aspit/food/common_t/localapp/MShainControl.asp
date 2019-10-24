<!-- MShainControl -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : MShainControl.asp
'*  機能概要    : ローカルアプリケーション通信用：MShainからの要求を処理
'*  備考        :
'*  更新履歴    : Rev 11.11.28 新規作成 by 吉村
'*              : Rev 13.3.5   DB接続エラー時メッセージ変更 by 神田
'*              : Rev 13.10.2  閉店店舗対応 by 土井
'*              : Rev 14.7.14  打刻端数処理の個別化、出勤(予定)者一覧表示内容変更対応 by 内田
'*              : Rev 17.9.12  No.16_070 【その他】サーバ負荷とエラー対策(s-9) by 吉村
'*              :              ・社員データ取得のVM_社員設定を[VM_社員勤怠基本]に置換
'************************************************************************

Sub cfMShainControl()
'************************************************************************
'*	関数名			: Sub cfMShainControl
'*	機能概要		: メイン処理
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 11.11.28  新規作成 by 吉村
'*	更新履歴		: Rev 13.3.5    DB接続エラー時メッセージ変更 by 神田
'************************************************************************
Dim xPostKigyoCode	'企業CD
Dim xPostShainCode	'社員CD
Dim xPostTenpoCode	'店舗CD
Dim xPostLastUpdateTime	'最新更新日付(Local)

Dim xDataTbl()
Dim xDataCnt
Dim xDataUpdateTime
Dim xDataGetFlag

Dim xErrorMessage
Dim xErrorDetail
Dim xLogName
	xLogName = P_CON_LOG_NAME_LOCALAPP
	

	Select Case CInt(Trim(Cstr(Request("RequestCode"))))
	Case 0
		'データ要求処理
		
		'POSTされた値を取得
		
		xPostKigyoCode = CLng(Trim(Cstr(Request("KigyoCode"))))
		xPostShainCode = CLng(Trim(Cstr(Request("ShainCode"))))
		Call csCreateResultXml(99, "未実装です")
	Case 1
		'データ要求処理
		
		'POSTされた値を取得
		xPostKigyoCode      = CLng(Trim(CStr(Request("KigyoCode"))))
		xPostTenpoCode      = CLng(Trim(CStr(Request("TenpoCode"))))
		xPostLastUpdateTime = CStr(Trim(CStr(Request("LastUpdateTime"))))

		'DB接続
		If Not(cfConnectDatabase) Then
''			xErrorMessage = Server.HTMLEncode(MSG_ERR001)
			xErrorMessage = Server.HTMLEncode(P_CON_MESSAGE_DB_UNCONNECTED)
			'エラーログ
			xErrorDetail = "cfMShainControl(MShainControl.asp):" & err.Description
			Call csOutputLogTxt(err.number, xErrorDetail, "Error", xLogName)
			Call csCreateResultXml(99, xErrorMessage)
			Exit Sub
		End If
		
		'マスタデータの取得
		If Not(cfSelectMShainByKigyoTenpo(xPostKigyoCode, xPostTenpoCode, xPostLastUpdateTime, xDataTbl, xDataCnt, xDataUpdateTime, xDataGetFlag)) Then
			xErrorMessage = Server.HTMLEncode(MSG_ERR001)
			xErrorDetail = "cfSelectMShainByKigyoTenpo(MShainControl.asp):" & err.Description & "【SQL】" & xStr
			Call csOutputLogTxt(err.number, xErrorDetail, "Error", xLogName)
			Call cfCloseDatabase
			Call csCreateResultXml(99, xErrorMessage)
			Exit Sub
		End If

		If xDataCnt > 0 Or xDataGetFlag = False Then
			'XML作成
			Call csCreateMShainListXml(0, "SUCCESSFUL", xDataTbl, xDataCnt, xDataUpdateTime)
		Else
			'マスタデータの取得失敗
			Call csCreateResultXml(1, Replace(MSG_INF006, "{0}", "社員マスタ"))
			Exit Sub
		End If
		
		'DB接続解除
		Call cfCloseDatabase
		
	End Select
	
End Sub
%>

<%
Function cfSelectMShainByKigyoTenpo(ByVal vKigyoCd, ByVal vTenpoCd, ByVal vUpdateTime, ByRef rListTbl(), ByRef rListCnt, ByRef rNewUpdateTime, ByRef rDataGetFlag)
'************************************************************************
'*  関数名      : Function cfSelectMShainByKigyoTenpo
'*  機能概要    : M_社員データの取得
'*  引数        : ByVal vKigyoCd:企業CD(IN)
'*              : ByVal vTenpoCd:店舗CD(IN)
'*              : ByVal vUpdateTime:最新更新日付(IN)
'*              : ByRef rListTbl：リストデータ(OUT)
'*              : ByRef rListCnt：検索結果レコード数(OUT)
'*              : ByRef rNewUpdateTime:最新更新日付(OUT)
'*              : ByRef rDataGetFlag:データ取得フラグ(OUT) [True:データ取得 / False:データ取得しない]
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 11.11.28 新規作成 by 吉村
'*              : Rev 13.10.2  閉店店舗対応 by 土井
'*              : Rev 14.7.14  打刻端数処理の個別化、出勤(予定)者一覧表示内容変更対応 by 内田
'*              : Rev 17.9.12  No.16_070 【その他】サーバ負荷とエラー対策(s-9) by 吉村
'*              :              ・社員データ取得のVM_社員設定を[VM_社員勤怠基本]に置換
'************************************************************************
Dim xServerTime
Dim xServerDate
Dim xBefore

	cfSelectMShainByKigyoTenpo = False
	rDataGetFlag = True
	
	'最新更新日付を取得
	xStr = ""
	xStr = xStr & " SELECT ISNULL(更新日付,'') AS 更新日付 "
	xStr = xStr & "   FROM Z_従業員情報更新管理 "
	xStr = xStr & "  WHERE 企業CD = " & vKigyoCd
	xStr = xStr & "    AND 店舗CD = " & vTenpoCd
	Select Case cfGetSearchData(xStr, rNewUpdateTime, False)
		Case SQL_NG
			Exit Function
		Case SQL_DATA_NONE
			rNewUpdateTime = ""
		Case Else
	End Select
	
	'日付の大小関係を比較
	If rNewUpdateTime <> "" Then
		If rNewUpdateTime <= vUpdateTime Then
			'サーバー最新日付 <= ローカル最新日付の場合
			'データを取得しない
			Erase rListTbl
			rListCnt = 0
			rDataGetFlag = False
			cfSelectMShainByKigyoTenpo = True
			Exit Function
		End If
	End If
	
	'サーバー日付取得
	If Not csGetServerDate(xServerTime) Then
		Exit Function
	End If
	xServerDate = Format(xServerTime, "yyyy/mm/dd")

	'SQL文
	xStr = ""
	xStr = xStr & " SELECT VM_社員設定.企業CD "
	xStr = xStr & "      , VM_社員設定.社員CD "
	xStr = xStr & "      , VM_社員設定.社員区分 "
	xStr = xStr & "      , VM_社員設定.氏名 "
	xStr = xStr & "      , VM_社員設定.新店舗開始日 "
	xStr = xStr & "      , VM_社員設定.店舗CD "
	xStr = xStr & "      , VM_社員設定.新店舗CD "
	xStr = xStr & "      , ISNULL(VM_社員設定.ﾀｲﾑﾚｺｰﾀﾞｰﾊﾟｽﾜｰﾄﾞ,'') "
	xStr = xStr & "      , VM_社員設定.出勤時間まるめ分 "
	xStr = xStr & "      , VM_社員設定.休憩時間まるめ分 "
	xStr = xStr & "      , CASE WHEN "
	xStr = xStr & "             CASE WHEN VM_社員設定.新店舗開始日 > '" & xServerDate & "' THEN VM_社員設定.店舗CD ELSE VM_社員設定.新店舗CD END = " & vTenpoCd & " THEN 0 "
	xStr = xStr & "             ELSE 1 END AS 自店舗区分 "
	xStr = xStr & "      , VM_社員設定.退勤時間まるめ分 "
	xStr = xStr & "   FROM ( "
	xStr = xStr & "        SELECT DISTINCT VM_社員設定.* "
	xStr = xStr & "          FROM [VM_社員勤怠基本] AS VM_社員設定 "
	xStr = xStr & "          LEFT JOIN M_従業員別応援先店舗 "
	xStr = xStr & "            ON VM_社員設定.企業CD = M_従業員別応援先店舗.企業CD "
	xStr = xStr & "           AND VM_社員設定.社員CD = M_従業員別応援先店舗.社員CD "
	xStr = xStr & "         WHERE VM_社員設定.企業CD = " & vKigyoCd
	xStr = xStr & "           AND VM_社員設定.入社年月日 <= '" & DateAdd("d", 7, xServerDate) & "'"
	xStr = xStr & "           AND (  VM_社員設定.退社年月日 >= '" & DateAdd("d", -7, xServerDate) & "'"
	xStr = xStr & "               OR VM_社員設定.退社年月日 = '' ) "
	xStr = xStr & "           AND (  CASE WHEN VM_社員設定.新店舗開始日 > '" & xServerDate & "'"
	xStr = xStr & "                       THEN VM_社員設定.店舗CD "
	xStr = xStr & "                       ELSE VM_社員設定.新店舗CD "
	xStr = xStr & "                  END = " & vTenpoCd
	xStr = xStr & "               OR (    VM_社員設定.応援区分 = 1 "
	xStr = xStr & "                   AND CASE WHEN M_従業員別応援先店舗.応援先店舗CD IS NOT NULL "
	xStr = xStr & "                            THEN M_従業員別応援先店舗.応援先店舗CD "
	xStr = xStr & "                            ELSE " & vTenpoCd
	xStr = xStr & "                       END "
	xStr = xStr & "                       IN (" & vTenpoCd & ")"
	xStr = xStr & "                  )"
	xStr = xStr & "               ) "
	xStr = xStr & "        ) VM_社員設定 "
      'Start Rev 13.10.2 add
	xStr = xStr & "   LEFT JOIN M_企業修正 ON VM_社員設定.企業CD = M_企業修正.企業CD"
	xStr = xStr & "   LEFT JOIN M_店舗詳細 ON VM_社員設定.企業CD = M_店舗詳細.企業CD AND (CASE WHEN VM_社員設定.新店舗開始日 <= '" & xServerDate & "' THEN VM_社員設定.新店舗CD ELSE VM_社員設定.店舗CD END) = M_店舗詳細.店舗CD"
	xStr = xStr & "  WHERE (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) ELSE '9999/99/99' END)>='" & xServerDate & "'"
      'End
	xStr = xStr & "  ORDER BY CASE WHEN "
	xStr = xStr & "                CASE WHEN VM_社員設定.新店舗開始日 > '" & xServerDate & "' THEN VM_社員設定.店舗CD ELSE VM_社員設定.新店舗CD END = " & vTenpoCd & " THEN 0 "
	xStr = xStr & "                ELSE 1 END "
	xStr = xStr & "         , CASE WHEN "
	xStr = xStr & "                CASE WHEN VM_社員設定.新店舗開始日 > '" & xServerDate & "' THEN VM_社員設定.店舗CD ELSE VM_社員設定.新店舗CD END = " & vTenpoCd & " THEN VM_社員設定.社員区分 "
	xStr = xStr & "                ELSE 1 END "
	xStr = xStr & "         , CASE WHEN "
	xStr = xStr & "                CASE WHEN VM_社員設定.新店舗開始日 > '" & xServerDate & "' THEN VM_社員設定.店舗CD ELSE VM_社員設定.新店舗CD END = " & vTenpoCd & " THEN  "
	xStr = xStr & "                     CASE WHEN VM_社員設定.新店舗開始日 > '" & xServerDate & "' THEN VM_社員設定.部署CD ELSE VM_社員設定.新部署CD END "
	xStr = xStr & "                ELSE 1 END "
	xStr = xStr & "         , CASE WHEN "
	xStr = xStr & "                CASE WHEN VM_社員設定.新店舗開始日 > '" & xServerDate & "' THEN VM_社員設定.店舗CD ELSE VM_社員設定.新店舗CD END = " & vTenpoCd & " THEN VM_社員設定.社員CD "
	xStr = xStr & "                ELSE 1 END "
	xStr = xStr & "         , CASE WHEN "
	xStr = xStr & "                CASE WHEN VM_社員設定.新店舗開始日 > '" & xServerDate & "' THEN VM_社員設定.店舗CD ELSE VM_社員設定.新店舗CD END = " & vTenpoCd & " THEN '0' "
	xStr = xStr & "                ELSE VM_社員設定.ｶﾅ氏名 END "
	Select Case cfMkArraySearchData(xStr, rListCnt, rListTbl, False)
		Case SQL_NG
			Exit Function
		Case SQL_DATA_NONE
			Erase rListTbl
			rListCnt = 0
		Case Else
			'SQL_SUCCESS
	End Select
	
	cfSelectMShainByKigyoTenpo = True
	
End Function
%>

<%
Sub csCreateMShainListXml(ByVal vResultCd, ByVal vDetail, ByVal vListTbl(), ByVal vListCnt, ByVal vUpdateTime)
'************************************************************************
'*	関数名			: Sub csCreateMShainListXml
'*	機能概要		: 返却XML作成処理
'*	引数			: ByVal vResultCd:結果コード(IN)
'*					: ByVal vDetail:結果詳細(IN)
'*					: ByVal vListTbl():データリスト(IN)
'*					: ByRef rListCnt:検索結果レコード数(IN)
'*	備考			:
'*	更新履歴		: Rev 11.11.28  新規作成 by 吉村
'*  更新履歴        : Rev 14.7.14 打刻端数処理の個別化、出勤(予定)者一覧表示内容変更対応 by 内田
'************************************************************************
Dim Stream
Dim xIdx
Dim xPassWordString
	
	Response.Clear()
	Response.Charset= "utf-8"
	Response.Write("<?xml version=""1.0"" encoding=""UTF-8"" ?>")
	Response.Write("<Result>")
	
	Call csResponseWriteResultCommonBlock(vResultCd, vDetail)
	
	Response.Write("<List>")
	If vListCnt > 0 Then
		
		Set Stream = Server.CreateObject( "ADODB.Stream" )
		Stream.Open
		
		For xIdx = 0 To vListCnt - 1
			Response.Write("<MShain>")

			'企業CD
			Response.Write("<KigyoCode>" & Cstr(vListTbl(0, xIdx)) & "</KigyoCode>")
			'社員CD
			Response.Write("<ShainCode>" & Cstr(vListTbl(1, xIdx)) & "</ShainCode>")
			'社員区分
			Response.Write("<ShainKubun>" & Cstr(vListTbl(2, xIdx)) & "</ShainKubun>")
			'氏名
			Response.Write("<ShainName>")
			If vListTbl(3, xIdx) <> "" Then
				Stream.Position = 0
				Stream.SetEOS
				Stream.Type = 2                ' テキスト
				Stream.Charset = "utf-8"
				Stream.WriteText cfMakeStringForXml(vListTbl(3, xIdx))
				Stream.Position = 0
				Stream.Type = 1                ' バイナリ
				Stream.Position = 3            ' BOM
				
				Response.BinaryWrite Stream.Read()
			End If
			Response.Write("</ShainName>")
			'新店舗開始日
			Response.Write("<NewTenpoOpenDate>")
			If vListTbl(4, xIdx) <> "" Then
				Stream.Position = 0
				Stream.SetEOS
				Stream.Type = 2                ' テキスト
				Stream.Charset = "utf-8"
				Stream.WriteText vListTbl(4, xIdx)
				Stream.Position = 0
				Stream.Type = 1                ' バイナリ
				Stream.Position = 3            ' BOM
				
				Response.BinaryWrite Stream.Read()
			End If
			Response.Write("</NewTenpoOpenDate>")
			'店舗CD
			Response.Write("<TenpoCode>" & Cstr(vListTbl(5, xIdx)) & "</TenpoCode>")
			'新店舗CD
			Response.Write("<NewTenpoCode>" & Cstr(vListTbl(6, xIdx)) & "</NewTenpoCode>")
			'個別情報(ﾀｲﾑﾚｺｰﾀﾞｰﾊﾟｽﾜｰﾄﾞ)
			'Random
			xPassWordString = cfMakeKobetsuJoho(vListTbl(7, xIdx))
			Response.Write("<KobetsuJoho>")
			If xPassWordString <> "" Then
				Stream.Position = 0
				Stream.SetEOS
				Stream.Type = 2                ' テキスト
				Stream.Charset = "utf-8"
				Stream.WriteText xPassWordString
				Stream.Position = 0
				Stream.Type = 1                ' バイナリ
				Stream.Position = 3            ' BOM
				
				Response.BinaryWrite Stream.Read()
			End If
			Response.Write("</KobetsuJoho>")
			'出勤時間まるめ分
			Response.Write("<ShukkinTimeMarumeMinute>" & Cstr(vListTbl(8, xIdx)) & "</ShukkinTimeMarumeMinute>")
			'退勤時間まるめ分
			Response.Write("<TaikinTimeMarumeMinute>" & Cstr(vListTbl(11, xIdx)) & "</TaikinTimeMarumeMinute>")
			'休憩時間まるめ分
			Response.Write("<RestTimeMarumeMinute>" & Cstr(vListTbl(9, xIdx)) & "</RestTimeMarumeMinute>")
			'応援区分(自店舗区分)
			Response.Write("<OuenKubun>" & Cstr(vListTbl(10, xIdx)) & "</OuenKubun>")
			'最終更新日(※どのデータも同じ！)
			Response.Write("<LastUpdateTime>")
			If CStr(vUpdateTime) <> "" Then
				Stream.Position = 0
				Stream.SetEOS
				Stream.Type = 2                ' テキスト
				Stream.Charset = "utf-8"
				Stream.WriteText vUpdateTime
				Stream.Position = 0
				Stream.Type = 1                ' バイナリ
				Stream.Position = 3            ' BOM
				
				Response.BinaryWrite Stream.Read()
			End If
			Response.Write("</LastUpdateTime>")
			

			Response.Write("</MShain>")
		Next
		
		Stream.Close
		Set Stream = Nothing
		
	End If
	Response.Write("</List>")
	Response.Write("</Result>")
	
End Sub
%>

<%
Function cfMakeKobetsuJoho(ByVal vPassWord)
'************************************************************************
'*  関数名　　: Function cfMakeKobetsuJoho()
'*  機能概要　: パスワードから個別情報を作成
'*  引数　　　: vPassWord : パスワード
'*  戻り値　　: 作成した個別情報
'*  備考　　　: 
'*  更新履歴　: Rev 12.2.28 新規作成 by 神田
'************************************************************************
Dim xReturn

	xReturn = ""
	xReturn = xReturn & cfMakeRandomString(3,True,True,True,True)
	xReturn = xReturn & Len(CStr(vPassWord))'パスワード桁数
	xReturn = xReturn & cfMakeRandomString(8,True,True,True,True)
	'パスワード1文字目
	If Mid(vPassWord,1,1) <> "" Then
		xReturn = xReturn & Mid(vPassWord,1,1)
	End If
	xReturn = xReturn & cfMakeRandomString(3,True,True,True,True)
	'パスワード2文字目
	If Mid(vPassWord,2,1) <> "" Then
		xReturn = xReturn & Mid(vPassWord,2,1)
	End If
	xReturn = xReturn & cfMakeRandomString(6,True,True,True,True)
	'パスワード3文字目
	If Mid(vPassWord,3,1) <> "" Then
		xReturn = xReturn & Mid(vPassWord,3,1)
	End If
	xReturn = xReturn & cfMakeRandomString(2,True,True,True,True)
	'パスワード4文字目
	If Mid(vPassWord,4,1) <> "" Then
		xReturn = xReturn & Mid(vPassWord,4,1)
	End If
	xReturn = xReturn & cfMakeRandomString(7,True,True,True,True)
	'パスワード5文字目
	If Mid(vPassWord,5,1) <> "" Then
		xReturn = xReturn & Mid(vPassWord,5,1)
	End If
	xReturn = xReturn & cfMakeRandomString(4,True,True,True,True)
	'パスワード6文字目
	If Mid(vPassWord,6,1) <> "" Then
		xReturn = xReturn & Mid(vPassWord,6,1)
	End If
	xReturn = xReturn & cfMakeRandomString(5,True,True,True,True)
	'パスワード7文字目
	If Mid(vPassWord,7,1) <> "" Then
		xReturn = xReturn & Mid(vPassWord,7,1)
	End If
	xReturn = xReturn & cfMakeRandomString(1,True,True,True,True)
	'パスワード7文字目
	If Mid(vPassWord,8,1) <> "" Then
		xReturn = xReturn & Mid(vPassWord,8,1)
	End If

	cfMakeKobetsuJoho = xReturn

End Function
%>