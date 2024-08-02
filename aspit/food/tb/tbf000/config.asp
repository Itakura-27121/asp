<!-- config.asp -->
<%
Response.Charset = "Shift_JIS"
%>	
<%
'************************************************************************
'*  ファイル名	: config.asp
'*  機能概要	: 勤怠ポータル（環境設定（基本））
'*  備考		: 
'*  更新履歴	: Rev 12.9.4 新規作成　by 高木
'*				: Rev 16.10.6 No.16_050 売上カレンダーコメント入力数の拡大対応 by 力久
'*              : Rev 18.7.20  No.18_014 勤怠応援エラー表示フラグ削除 by 松尾み
'*              : Rev 24.6.17  V2A9-856 iOS17・Android13対応（s-1248） by 横尾
'************************************************************************
	'■定数宣言
    'A_日別ｺﾒﾝﾄF
    Const P_CON_INPUT_COMMENT_LIMIT = 600 'コメント入力可能文字数

	'■変数宣言
	'テーブル『M_環境設定_勤怠_基本設定』の項目
	Dim apintConfig_DispItem1		'表示項目1（『MNT_環境設定_勤怠_ｶﾚﾝﾀﾞｰ設定』）
	Dim apintConfig_DispItem2		'表示項目2（『MNT_環境設定_勤怠_ｶﾚﾝﾀﾞｰ設定』）
	Dim apstrConfig_ImgKOError		'勤怠・応援エラー画像
	Dim apstrConfig_ImgWarning		'労働時間警告画像
	Dim apstrConfig_WarningFlg		'労働時間警告使用ﾌﾗｸﾞ
	Dim apstrConfig_CalendarLinkID	'ｶﾚﾝﾀﾞ押下時遷移先のID（『MNT_環境設定_ﾎﾟｰﾀﾙ_遷移』）
	'テーブル『MNT_環境設定_勤怠_ｶﾚﾝﾀﾞｰ設定』の配列
	'  列0 : 項目ID
	'  列1 : 項目名
	'  列2 : 表示単位
	'  列3 : 選択表示単位
	'  列4 : 備考
	Dim apintConfig_CalendarSettingCnt
	Dim aparrConfig_CalendarSettingTbl()
	'テーブル『MNT_環境設定_ﾎﾟｰﾀﾙ_遷移』の配列
	'  列0 : 機能ID
	'  列1 : 遷移先名称
	'  列2 : 初期選択ﾌﾗｸﾞ
	Dim apintConfig_SenisakiCnt
	Dim aparrConfig_SenisakiTbl()
	'テーブル『M_部署上位』の配列
	'  列0  : 部署上位名称
	Dim apintBusyoJoiCnt
	Dim aparrBusyoJoiTbl()
	'テーブル『M_環境設定_勤怠_日報設定』の配列
	'  列0  : 項目ID
	'  列1  : 表示名
	Dim apintConfig_OutputItemCnt
	Dim aparrConfig_OutputItemTbl()
%>

<%
Function afGetSettingData()
'************************************************************************
'*  関数名　　: Function afGetSettingData() 
'*  機能概要　: 環境設定マスタデータを取得する
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 12.9.4 新規作成 by 高木
'*            : Rev 18.7.20  No.18_014 勤怠応援エラー表示フラグ削除 by 松尾み
'************************************************************************
	Dim xIdx
	Dim xIdx2
	Dim xSql
	Dim xTempCnt
	Dim xTempTbl()
	
	afGetSettingData = False
	
	'--------------------------------------------------------
	' 『M_環境設定_勤怠_基本設定』の設定値を取得
	'--------------------------------------------------------
	xSql = ""
	xSql = xSql & "SELECT TOP 1"
	xSql = xSql & "     表示項目1"
	xSql = xSql & "     , 表示項目2"
	xSql = xSql & "     , 勤怠応援ｴﾗｰ画像"
	xSql = xSql & "     , 労働時間警告画像"
	xSql = xSql & "     , 労働時間警告使用ﾌﾗｸﾞ"
	xSql = xSql & "     , 機能ID"
	xSql = xSql & "  FROM M_環境設定_勤怠_基本設定"
	xSql = xSql & " WHERE 企業CD IN (0, " & Trim(CStr(Session("wk_ComCd"))) & ")"
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       企業CD DESC"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, False)
	Case SQL_NG
		Call csOutputLogTxt(err.number, "afGetSettingData(config.asp):" & err.description & "【SQL】" & xSql, "Error", apstrPortal_SessionID)
		apintPortal_ErrorCd = 99
		Exit Function
	Case SQL_DATA_NONE
		'初期値をセット ※企業CD=0の設定を持ってくるはずなので基本的には通らない
		apintConfig_DispItem1       = 1
		apintConfig_DispItem2       = 2
		apstrConfig_ImgKOError      = "error.gif"
		apstrConfig_ImgWarning      = P_CON_IMG_WARNING
		apstrConfig_WarningFlg      = 0
		apstrConfig_CalendarLinkID	= ""
	Case SQL_SUCCESS
		'取得値をセット
		apintConfig_DispItem1       = CInt(Trim(CStr(cfIIf(isnull(xTempTbl(0, 0)),1,xTempTbl(0, 0)))))
		apintConfig_DispItem2       = CInt(Trim(CStr(cfIIf(isnull(xTempTbl(1, 0)),2,xTempTbl(1, 0)))))
		apstrConfig_ImgKOError      = Trim(CStr(cfIIf(isnull(xTempTbl(2, 0)),"error.gif",xTempTbl(2, 0))))
		apstrConfig_ImgWarning      = Trim(CStr(cfIIf(isnull(xTempTbl(3, 0)),"working_warning.gif",xTempTbl(3, 0))))
		apstrConfig_WarningFlg      = CInt(Trim(CStr(cfIIf(isnull(xTempTbl(4, 0)),0,xTempTbl(4, 0)))))
		apstrConfig_CalendarLinkID	= Trim(CStr(cfIIf(isnull(xTempTbl(5, 0)),0,xTempTbl(5, 0))))
	End Select
	
	'--------------------------------------------------------
	' 『MNT_環境設定_勤怠_ｶﾚﾝﾀﾞｰ設定』の設定値を取得
	'--------------------------------------------------------
	xSql = ""
	xSql = xSql & "SELECT MNT_環境設定_勤怠_ｶﾚﾝﾀﾞｰ設定.項目ID"
	xSql = xSql & "     , MNT_環境設定_勤怠_ｶﾚﾝﾀﾞｰ設定.表示項目名"
	xSql = xSql & "     , MNT_環境設定_勤怠_ｶﾚﾝﾀﾞｰ設定.表示単位"
	xSql = xSql & "     , (SELECT 表示単位 FROM MNT_環境設定_勤怠_ｶﾚﾝﾀﾞｰ設定 WHERE 項目ID = " & apintConfig_DispItem1 & ") 選択表示単位"
	xSql = xSql & "     , MNT_環境設定_勤怠_ｶﾚﾝﾀﾞｰ設定.備考"
	xSql = xSql & "  FROM MNT_環境設定_勤怠_ｶﾚﾝﾀﾞｰ設定"
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       MNT_環境設定_勤怠_ｶﾚﾝﾀﾞｰ設定.表示単位, MNT_環境設定_勤怠_ｶﾚﾝﾀﾞｰ設定.項目ID"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, apintConfig_CalendarSettingCnt, aparrConfig_CalendarSettingTbl, False)
	Case SQL_NG
		Call csOutputLogTxt(err.number, "afGetSettingData(config.asp):" & err.description & "【SQL】" & xSql, "Error", apstrPortal_SessionID)
		apintPortal_ErrorCd = 99
		Exit Function
	End Select

	'--------------------------------------------------------
	' 『M_部署上位』の設定値を取得
	'--------------------------------------------------------
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & "     部署上位名称"
	xSql = xSql & "  FROM M_部署上位"
	xSql = xSql & " WHERE 企業CD = " & Trim(CStr(Session("wk_ComCd")))
	xSql = xSql & " ORDER BY"
	xSql = xSql & "		部署上位CD"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, apintBusyoJoiCnt, aparrBusyoJoiTbl, False)
	Case SQL_NG
		Call csOutputLogTxt(err.number, "afGetSettingData(config.asp):" & err.description & "【SQL】" & xSql, "Error", apstrPortal_SessionID)
		apintPortal_ErrorCd = 99
		Exit Function
	Case SQL_DATA_NONE
		redim preserve aparrBusyoJoiTbl(0, 1)
		aparrBusyoJoiTbl(0, 0) = "ﾎｰﾙ"
		aparrBusyoJoiTbl(0, 1) = "ｷｯﾁﾝ"
	End Select
	
	'--------------------------------------------------------
	' 『MNT_環境設定_ﾎﾟｰﾀﾙ_遷移』の設定値を取得
	'--------------------------------------------------------
	xSql = ""
	xSql = xSql & "SELECT MNT_環境設定_ﾎﾟｰﾀﾙ_遷移.機能ID"
	xSql = xSql & "     , MNT_環境設定_ﾎﾟｰﾀﾙ_遷移.遷移先名称"
	xSql = xSql & "     , CASE WHEN MNT_環境設定_ﾎﾟｰﾀﾙ_遷移.機能ID = '" & apstrConfig_CalendarLinkID & "'"
	xSql = xSql & "            THEN 1 ELSE 0 END AS 初期選択ﾌﾗｸﾞ"
	xSql = xSql & "  FROM MNT_環境設定_項目別遷移先関連付"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       MNT_環境設定_ﾎﾟｰﾀﾙ_遷移"
	xSql = xSql & "    ON MNT_環境設定_項目別遷移先関連付.ｼｽﾃﾑID = MNT_環境設定_ﾎﾟｰﾀﾙ_遷移.ｼｽﾃﾑID"
	xSql = xSql & "   AND MNT_環境設定_項目別遷移先関連付.機能ID = MNT_環境設定_ﾎﾟｰﾀﾙ_遷移.機能ID"
	xSql = xSql & " WHERE"
	xSql = xSql & "		  MNT_環境設定_項目別遷移先関連付.ｼｽﾃﾑID = " & SYS_PORTAL_ID_KINTAI
	xSql = xSql & "   AND MNT_環境設定_項目別遷移先関連付.項目ID = 0"
	Select Case CInt(Right(Session("PROCID"),1))
	Case "1"
		xSql = xSql & " AND NOT(MNT_環境設定_ﾎﾟｰﾀﾙ_遷移.遷移先URL_See Is Null)"
	Case "2"
		xSql = xSql & " AND NOT(MNT_環境設定_ﾎﾟｰﾀﾙ_遷移.遷移先URL_Sor Is Null)"
	Case "3"
		xSql = xSql & " AND NOT(MNT_環境設定_ﾎﾟｰﾀﾙ_遷移.遷移先URL_Svr Is Null)"
	Case Else
		xSql = xSql & " AND NOT(MNT_環境設定_ﾎﾟｰﾀﾙ_遷移.遷移先URL Is Null)"
	End Select
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       MNT_環境設定_ﾎﾟｰﾀﾙ_遷移.表示順"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, apintConfig_SenisakiCnt, aparrConfig_SenisakiTbl, False)
	Case SQL_NG
		Call csOutputLogTxt(err.number, "afGetSettingData(config.asp):" & err.description & "【SQL】" & xSql, "Error", apstrPortal_SessionID)
		apintPortal_ErrorCd = 99
		Exit Function
	Case SQL_DATA_NONE
		apintPortal_ErrorCd = 3
		Exit Function
	End Select
	
	'--------------------------------------------------------
	' 『MNT_環境設定_出力可能項目』、『M_環境設定_勤怠_日報設定』の設定値を取得
	'--------------------------------------------------------
	xSql = ""
	xSql = xSql & "SELECT MNT_環境設定_出力可能項目.項目ID"
	xSql = xSql & "     , MNT_環境設定_出力可能項目.表示項目名"
	xSql = xSql & "     , IsNull(M_環境設定_勤怠_日報設定.表示順, 0)"
	xSql = xSql & "  FROM MNT_環境設定_出力可能項目"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_環境設定_勤怠_日報設定"
	xSql = xSql & "    ON M_環境設定_勤怠_日報設定.企業CD = (SELECT MAX(企業CD) FROM M_環境設定_勤怠_日報設定 WHERE 企業CD IN (0, " & Trim(CStr(Session("wk_ComCd"))) & "))"
	xSql = xSql & "   AND MNT_環境設定_出力可能項目.項目ID = M_環境設定_勤怠_日報設定.項目ID"
	xSql = xSql & " WHERE"
	xSql = xSql & "		  MNT_環境設定_出力可能項目.ｼｽﾃﾑID = " & SYS_PORTAL_ID_KINTAI
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       MNT_環境設定_出力可能項目.項目ID"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, False)
	Case SQL_NG
		Call csOutputLogTxt(err.number, "afGetSettingData(config.asp):" & err.description & "【SQL】" & xSql, "Error", apstrPortal_SessionID)
		apintPortal_ErrorCd = 99
		Exit Function
	Case SQL_DATA_NONE
		aparrConfig_OutputItemTbl = 0
	Case SQL_SUCCESS
		apintConfig_OutputItemCnt = CInt(xTempCnt)
		Redim aparrConfig_OutputItemTbl(9, UBound(xTempTbl, 2))
		For xIdx = 0 To UBound(xTempTbl, 2)
			aparrConfig_OutputItemTbl(0, xIdx) = xTempTbl(0, xIdx)
			aparrConfig_OutputItemTbl(1, xIdx) = xTempTbl(1, xIdx)
			aparrConfig_OutputItemTbl(2, xIdx) = xTempTbl(2, xIdx)
		Next
	End Select

	'正常終了
	afGetSettingData = True
	
End Function
%>


<%
Function afRegistSettingData()
'************************************************************************
'*  関数名　　: Function afRegistSettingData() 
'*  機能概要　: 環境設定を登録する
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 12.9.4 新規作成 by 高木
'*            : Rev 18.7.20  No.18_014 勤怠応援エラー表示フラグ削除 by 松尾み
'************************************************************************
Dim xIdx
Dim xSql
Dim xViewItem1	
Dim xViewItem2
Dim xDate
	
On Error Resume Next
	
	afRegistSettingData = False
	
	'トランザクション開始
	objConn.begintrans
	
	xDate = cfSetDatetime()
	
	'---------------------------------------------------------
	' 『M_環境設定_勤怠_基本設定』の登録
	'---------------------------------------------------------
	'**** DELETE ****
	xSql = ""
	xSql = xSql & "DELETE "
	xSql = xSql & "  FROM M_環境設定_勤怠_基本設定"
	xSql = xSql & " WHERE 企業CD = " & Trim(CStr(Session("wk_ComCd")))
	'SQL実行
	objConn.execute xSql
	If err <> 0 Then 
	    Call csOutputLogTxt(err.number, "afRegistSettingData(config.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPortal_SessionID)
	    apintPortal_ErrorCd = 99
	    'ロールバック
		objConn.RollBackTrans
		Call csInsLog(1 ,xSql, 1, err.number, err.Description, False)
		Exit Function
	Else
		Call csInsLog(1 ,xSql, 1, err.number, err.Description, False)	  
	End If
	
	'-- 表示項目値
	xViewItem1 = Trim(CStr(Request("selViewItem1_" & Trim(CStr(Request("rdoDispItem1"))))))
	xViewItem2 = Trim(CStr(Request("selViewItem2_" & Trim(CStr(Request("rdoDispItem1"))))))
	
	'**** INSERT ****
	xSql = ""
	xSql = xSql & "INSERT INTO M_環境設定_勤怠_基本設定"
	xSql = xSql & "     ( 企業CD"
	xSql = xSql & "     , 表示項目1"
	xSql = xSql & "     , 表示項目2"
	xSql = xSql & "     , 勤怠応援ｴﾗｰ画像"
	xSql = xSql & "     , 労働時間警告画像"
	xSql = xSql & "     , 労働時間警告使用ﾌﾗｸﾞ"
	xSql = xSql & "     , 機能ID"
	xSql = xSql & "     , ﾕｰｻﾞID"
	xSql = xSql & "     , 更新日付"
	xSql = xSql & ") VALUES ("
	xSql = xSql & "       " & Trim(CStr(Session("wk_ComCd")))
	xSql = xSql & "     , " & xViewItem1
	xSql = xSql & "     , " & xViewItem2
	xSql = xSql & "     , '" & Trim(CStr(Request("hidImageName1"))) & ".gif'"
	xSql = xSql & "     , '" & Trim(CStr(Request("hidImageName2"))) & ".gif'"
	xSql = xSql & "     , " & Trim(CStr(Request("rdoUsedWarning")))
	xSql = xSql & "     , '" & Trim(CStr(Request("selCalendarLinkUrl"))) & "'"
	xSql = xSql & "     , '" & apstrPortal_UserID & "'"
	xSql = xSql & "     , '" & xDate & "'"
	xSql = xSql & ")"
	'SQL実行
	objConn.execute xSql
	If err <> 0 Then
	    Call csOutputLogTxt(err.number, "afRegistSettingData(config.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPortal_SessionID)
	    apintPortal_ErrorCd = 99
	    'ロールバック
		objConn.RollBackTrans
		Call csInsLog(1 ,xSql, 1, err.number, err.Description, False)
		Exit Function
	Else
		Call csInsLog(1 ,xSql, 1, err.number, err.Description, False)	  
	End If
	
	'---------------------------------------------------------
	' 『M_環境設定_勤怠_日報設定』の登録
	'---------------------------------------------------------
	'**** DELETE ****
	xSql = ""
	xSql = xSql & "DELETE "
	xSql = xSql & "  FROM M_環境設定_勤怠_日報設定"
	xSql = xSql & " WHERE 企業CD = " & Trim(CStr(Session("wk_ComCd")))
	'SQL実行
	objConn.execute xSql
	If err <> 0 Then
	    Call csOutputLogTxt(err.number, "afRegistSettingData(meisai_Control.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPortal_SessionID)
	    apintPortal_ErrorCd = 99
	    'ロールバック
		objConn.RollBackTrans
		Call csInsLog(1 ,xSql, 1, err.number, err.Description, False)
		Exit Function
	Else
		Call csInsLog(1 ,xSql, 1, err.number, err.Description, False)	  
	End If
	'**** INSERT ****
	If Trim(CStr(Request("hidItemId"))) <> "" Then
		'項目IDの配列を取得
		Dim xarrItemId
		xarrItemId = Split(Trim(CStr(Request("hidItemId"))), ",")
		For xIdx = 0 To UBound(xarrItemId)
			If Trim(CStr(Split(CStr(Request("selItemOrder")), ",")(xIdx))) <> "0" Then
				xSql = ""
				xSql = xSql & "INSERT INTO M_環境設定_勤怠_日報設定"
				xSql = xSql & "     ( 企業CD"
				xSql = xSql & "     , 項目ID"
				xSql = xSql & "     , 表示順"
				xSql = xSql & "     , ﾕｰｻﾞID"	
				xSql = xSql & "     , 更新日付"
				xSql = xSql & ") VALUES ("
				xSql = xSql & "       " & Trim(CStr(Session("wk_ComCd")))
				xSql = xSql & "     , " & Trim(CStr(xarrItemId(xIdx)))
				xSql = xSql & "     , " & Trim(CStr(Split(CStr(Request("selItemOrder")), ",")(xIdx)))
				xSql = xSql & "     , '" & apstrPortal_UserID & "'"
				xSql = xSql & "     , '" & xDate & "'"
				xSql = xSql & ")"
				'SQL実行
				objConn.execute xSql
				If err <> 0 Then
				    Call csOutputLogTxt(err.number, "afRegistSettingData(meisai_Control.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPortal_SessionID)
				    apintPortal_ErrorCd = 99
				    'ロールバック
					objConn.RollBackTrans
					Call csInsLog(1 ,xSql, 1, err.number, err.Description, False)
					Exit Function
				Else
					Call csInsLog(1 ,xSql, 1, err.number, err.Description, False)	  
				End If
			End If
		Next
	End If
	
	'コミット
	objConn.committrans
	
	'正常終了
	afRegistSettingData = True
	
End Function
%>

