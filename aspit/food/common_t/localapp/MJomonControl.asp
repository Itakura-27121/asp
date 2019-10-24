<!-- MJomonControl.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名　: MJomonControl.asp
'*  機能概要　　: ローカルアプリケーション通信用：MJomonからの要求を処理
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.2.28  新規作成 by 神田
'*              : Rev 12.9.24  新勤怠4次フェーズ対応(静紋パスワードをサーバーに保持) by 神田
'*              : Rev 12.11.29 静紋パスワードを店舗ごとにサーバーに保持 by 神田
'*              : Rev 13.3.5   DB接続エラー時メッセージ変更 by 神田
'*              : Rev 13.10.2  退職、応援を加味したSQLに変更 by 土井
'*              : Rev 14.7.22  静紋データ取得のタイムアウトに対応 by 鈴木
'*              : Rev 14.10.19 ダミーの静紋データをDLする処理追加(常時認証静紋なし時のｴﾗｰ対応) by 土井
'*              : Rev 16.4.10  SQL高速化 by 鈴木
'************************************************************************

Sub cfMJomonControl()
'************************************************************************
'*  関数名　　　: Sub cfMJomonControl
'*  機能概要　　: メイン処理
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.2.28 新規作成 by 神田
'*  更新履歴　　: Rev 13.3.5  DB接続エラー時メッセージ変更 by 神田
'************************************************************************
Dim xPostKigyoCode	'企業CD
Dim xPostTenpoCode	'店舗CD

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
		xPostTenpoCode = Trim(Cstr(Request("TenpoCode")))

		'DB接続
		If Not(cfConnectDatabase) Then
''			xErrorMessage = Server.HTMLEncode(MSG_ERR001)
			xErrorMessage = Server.HTMLEncode(P_CON_MESSAGE_DB_UNCONNECTED)
			'エラーログ
			xErrorDetail = "cfMJomonControl(MShainControl.asp):" & err.Description
			Call csOutputLogTxt(err.number, xErrorDetail, "Error", xLogName)
			Call csCreateResultXml(99, xErrorMessage)
			Exit Sub
		End If
		
		'マスタデータの取得
		If Not(cfSelectMJomon(xPostKigyoCode, xPostTenpoCode, xDataTbl, xDataCnt)) Then
			xErrorMessage = Server.HTMLEncode(MSG_ERR001)
			xErrorDetail = "cfSelectMJomon(MShainControl.asp):" & err.Description & "【SQL】" & xStr
			Call csOutputLogTxt(err.number, xErrorDetail, "Error", xLogName)
			Call cfCloseDatabase
			Call csCreateResultXml(99, xErrorMessage)
			Exit Sub
		End If
		
		'XML作成
		Call csCreateMJomonXml(0, "SUCCESSFUL", xDataTbl, xDataCnt)
		
		'DB接続解除
		Call cfCloseDatabase
		
	End Select
	
End Sub
%>

<%
Function cfSelectMJomon(ByVal vKigyoCd, ByVal vTenpoCd, ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*  関数名　　: Function cfSelectMJomon()
'*  機能概要　: 静紋データ取得
'*  引数　　　: vKigyoCode : 企業CD
'*  　　　　　: vTenpoCd   : 店舗CD
'*  　　　　　: rListTbl() : 出勤予定者情報テーブル
'*  　　　　　: rListCnt   : 出勤予定者情報数
'*  戻り値　　: True:成功 / False:失敗
'*  備考　　　: 
'*  更新履歴　: Rev 12.2.28 新規作成 by 神田
'*          　: Rev 13.10.2  退職、応援を加味したSQLに変更 by 土井
'*            : Rev 14.10.19 ダミーの静紋データをDLする処理追加(常時認証静紋なし時のｴﾗｰ対応) by 土井
'*            : Rev 16.4.10  SQL高速化 by 鈴木
'************************************************************************
Dim xData()
Dim xCnt
Dim xKijunHour
Dim xSysDate	'Rev 13.10.2 add

	cfSelectMJomon = False

	xSysDate = FormatDateTime(Now(), 2)	'Rev 13.10.2

	xStr = ""
	xStr = xStr & " SELECT M_静紋.企業CD "
	xStr = xStr & "      , M_静紋.社員CD "
	xStr = xStr & "      , M_静紋.KeyCd "
	xStr = xStr & "      , M_静紋.静紋CD "
	xStr = xStr & "      , M_静紋.更新日付 "
	xStr = xStr & "   FROM M_静紋 WITH(NOLOCK)"
	xStr = xStr & "  INNER JOIN M_社員 WITH(NOLOCK)"
    xStr = xStr & "     ON M_社員.企業CD = M_静紋.企業CD"
    xStr = xStr & "    AND M_社員.社員CD = M_静紋.社員CD"
    xStr = xStr & "   LEFT JOIN M_店舗詳細 WITH(NOLOCK)"
    xStr = xStr & "     ON M_店舗詳細.企業CD = M_静紋.企業CD"
    xStr = xStr & "    AND M_店舗詳細.店舗CD = (CASE WHEN M_社員.新店舗開始日 <= '" & xSysDate & "' THEN M_社員.新店舗CD ELSE M_社員.店舗CD END)"
	xStr = xStr & "   LEFT JOIN M_企業修正 WITH(NOLOCK)"
    xStr = xStr & "     ON M_企業修正.企業CD = M_静紋.企業CD"
	xStr = xStr & "  WHERE M_静紋.企業CD = " & vKigyoCd
    xStr = xStr & "    AND M_静紋.社員CD IN "
    xStr = xStr & "        (SELECT M_社員.社員CD"
    xStr = xStr & "           FROM M_店舗 WITH(NOLOCK)"
    xStr = xStr & "           LEFT JOIN M_社員 WITH(NOLOCK)"
    xStr = xStr & "             ON M_社員.企業CD = M_店舗.企業CD"
    xStr = xStr & "           LEFT JOIN M_従業員別応援先店舗 WITH(NOLOCK)"
    xStr = xStr & "             ON M_従業員別応援先店舗.企業CD = M_社員.企業CD"
    xStr = xStr & "            AND M_従業員別応援先店舗.社員CD = M_社員.社員CD"
    xStr = xStr & "          WHERE M_店舗.企業CD = " & vKigyoCd
    xStr = xStr & "            AND (  (    NOT (CASE WHEN M_社員.新店舗開始日 <= '" & xSysDate & "'"
    xStr = xStr & "                                  THEN M_社員.新店舗CD "
    xStr = xStr & "                                  ELSE M_社員.店舗CD"
    xStr = xStr & "                              END = " & vTenpoCd & ")"
    xStr = xStr & "                    AND NOT (    CASE WHEN M_社員.新店舗開始日 <= '" & xSysDate & "'"
    xStr = xStr & "                                      THEN M_社員.新店舗CD"
    xStr = xStr & "                                      ELSE M_社員.店舗CD"
    xStr = xStr & "                                  END = " & vTenpoCd
    xStr = xStr & "                             AND M_社員.社員区分 = 0"
    xStr = xStr & "                            )"
    xStr = xStr & "                    AND     (   ISNULL(M_従業員別応援先店舗.応援先店舗CD, M_店舗.店舗CD) = " & vTenpoCd
    xStr = xStr & "                             OR CASE WHEN M_社員.新店舗開始日 <= '" & xSysDate & "'"
    xStr = xStr & "                                     THEN M_社員.新店舗CD"
    xStr = xStr & "                                     ELSE M_社員.店舗CD"
    xStr = xStr & "                                 END = " & vTenpoCd
    xStr = xStr & "                            )"
    xStr = xStr & "                    AND M_社員.応援区分 = 1"
    xStr = xStr & "                   )"
    xStr = xStr & "                OR (CASE WHEN M_社員.新店舗開始日 <= '" & xSysDate & "'"
    xStr = xStr & "                         THEN M_社員.新店舗CD"
	xStr = xStr & "                         ELSE M_社員.店舗CD"
	xStr = xStr & "                     END = " & vTenpoCd & ")"
	xStr = xStr & "                )"
	xStr = xStr & "   AND M_社員.入社年月日 <= '" & DateAdd("d", 7, xSysDate) & "'"
	xStr = xStr & "   AND (M_社員.退社年月日 >= '" & DateAdd("d", -7, xSysDate) & "'"
	xStr = xStr & "      OR M_社員.退社年月日 IS NULL"
	xStr = xStr & "      OR M_社員.退社年月日=''"
	xStr = xStr & "      )"
	xStr = xStr & "  )"
	xStr = xStr & "    AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99'"
	xStr = xStr & "              THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111)"
	xStr = xStr & "              ELSE '9999/99/99'"
	xStr = xStr & "          END ) >= '" & xSysDate & "'"
	xStr = xStr & "  UNION "
	xStr = xStr & " SELECT 企業CD "
	xStr = xStr & "      , 0 AS 社員CD "
	xStr = xStr & "      , 0 AS KeyCd "
	xStr = xStr & "      , ﾊﾟｽﾜｰﾄﾞ AS 静紋CD "
	xStr = xStr & "      , 更新日付 "
	xStr = xStr & "   FROM M_静紋ﾊﾟｽﾜｰﾄﾞ WITH(NOLOCK) "
	xStr = xStr & "  WHERE 企業CD = " & vKigyoCd
	xStr = xStr & "    AND 店舗CD = " & vTenpoCd
	xStr = xStr & "  UNION "
	xStr = xStr & " SELECT " & vKigyoCd
	xStr = xStr & "      , 999999999 AS 社員CD "
	xStr = xStr & "      , KeyCd "
	xStr = xStr & "      , 静紋CD "
	xStr = xStr & "      , 更新日付"
	xStr = xStr & "   FROM M_静紋 WITH(NOLOCK) "
	xStr = xStr & "  WHERE 企業CD = 0"
	xStr = xStr & "    AND 社員CD = 0"
	Select Case cfMkArraySearchData(xStr, rListCnt, rListTbl, False)
	Case SQL_NG
		Exit Function
	Case SQL_DATA_NONE
		Erase rListTbl
		rListCnt = 0
	Case Else
		'SQL_SUCCESS
	End Select

	cfSelectMJomon = True
	
End Function
%>

<%
Sub csCreateMJomonXml(ByVal vResultCd, ByVal vDetail, ByVal vListTbl(), ByRef rListCnt)
'************************************************************************
'*  関数名　　: Sub csCreateSelectShainXml()
'*  機能概要　: 返却XML作成処理
'*  引数　　　: vResultCd  : 結果コード
'*  　　　　　: vDetail    : 結果詳細
'*  　　　　　: vListTbl() : 出勤者情報テーブル
'*  　　　　　: vListCnt   : 出勤者情報総数
'*  備考　　　: 
'*  更新履歴　: Rev 12.2.28 新規作成 by 神田
'************************************************************************
Dim Stream
Dim xIdx
Dim xIndex
Dim xTimeTable
Dim xJomonText
	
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
			Response.Write("<MJomon>")

			'企業CD
			Response.Write("<KigyoCode>" & Cstr(vListTbl(0, xIdx)) & "</KigyoCode>")
			'社員CD
			Response.Write("<ShainCode>" & Cstr(vListTbl(1, xIdx)) & "</ShainCode>")
			'KeyCd
			Response.Write("<KeyCode>" & Cstr(vListTbl(2, xIdx)) & "</KeyCode>")
			'静紋CD
			xJomonText = vListTbl(3, xIdx)
			If Cstr(vListTbl(1, xIdx)) = "0" And Cstr(vListTbl(2, xIdx)) = "0" Then
				'パスワードの場合は変換する
				xJomonText = cfMakeKobetsuJoho(xJomonText)
			End If
			Response.Write("<JomonCode>")
			If vListTbl(3, xIdx) <> "" Then
				Stream.Position = 0
				Stream.SetEOS
				Stream.Type = 2                ' テキスト
				Stream.Charset = "utf-8"
				Stream.WriteText xJomonText
				Stream.Position = 0
				Stream.Type = 1                ' バイナリ
				Stream.Position = 3            ' BOM
				
				Response.BinaryWrite Stream.Read()
			End If
			Response.Write("</JomonCode>")

			Response.Write("</MJomon>")
		Next
		
		Stream.Close
		Set Stream = Nothing
		
	End If
	Response.Write("</List>")
	Response.Write("</Result>")
	
End Sub
%>
