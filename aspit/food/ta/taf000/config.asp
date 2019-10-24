<!-- config.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名	: config.asp
'*  機能概要	: 売上ポータル（環境設定（基本））
'*  備考		: 
'*  更新履歴	: Rev 11.5.6 新規作成
'*  			: Rev 12.12.6  日報表示設定に売上以外の項目が表示される不具合を修正 by 田坂
'*  			: Rev 13.4.1 売上ﾎﾟｰﾀﾙ改修（設定：表示項目4(月度累計表示)追加） by 高木
'*				: Rev 16.10.6 No.16_050 売上カレンダーコメント入力数の拡大対応 by 力久
'*				: Rev 18.8.6 No.18_035  売上カレンダーと売上比較分析の対象曜日に祝日項目の追加(s-831) by 松尾み
'************************************************************************
	'■定数宣言
    'A_日別ｺﾒﾝﾄF
    Const P_CON_INPUT_COMMENT_LIMIT = 600 'コメント入力可能文字数

	'■変数宣言
	'テーブル『MT_環境設定_売上_基本設定』の項目
	Dim apintConfig_DispItem1		'表示項目1(0:総売(税込) 1:総売(税抜) 2:純売(税込) 3:純売(税抜))
	Dim apintConfig_DispItem2		'表示項目2(0:客数 1:組数)
	Dim apintConfig_DispItem3		'表示項目3(0:客単価 1:組単価 2:客予算)
	Dim apintConfig_DispItem4		'表示項目4(0:予算比 1:客数予算比)
	Dim apintConfig_ImageKubun		'画像表示区分(1:表示項目1 2:表示項目2 3:表示項目3 4:表示項目4)
	Dim apstrConfig_BaseImage1		'基準1画像
	Dim apstrConfig_BaseImage2		'基準2画像
	Dim apstrConfig_BaseImage3		'基準3画像
	Dim apstrConfig_BaseImage4		'基準4画像
	Dim apstrConfig_BaseValue1		'基準1設定値
	Dim apstrConfig_BaseValue2		'基準2設定値
	Dim apstrConfig_BaseValue3		'基準3設定値
	Dim apstrConfig_CalendarLinkUrl	'ｶﾚﾝﾀﾞLink先URL
	Dim apintConfig_DispItem4sub	'表示項目4(月度累計表示)(0:月度期間の予算比、 1:初期表示日付までの予算比)
	Dim apintConfig_MailKubun		'ﾒｰﾙ送信区分(0:送信しない 1:送信する)
    Dim aplngConfig_YoubiKubun_Holiday		        '祝日売上(0:考慮しない 1:日 2:月 3:火 1:水 2:木 3:金 4:土)
	Dim aplngConfig_YoubiKubun_BeforeHoliday		'祝前日売上(0:考慮しない 1:日 2:月 3:火 1:水 2:木 3:金 4:土)
	Dim aplngConfig_Holiday_BeforeHoliday_Kubun		'祝日かつ祝前日の場合(1:祝日として扱う 2:祝前日として扱う)
	'テーブル『MNT_環境設定_ﾎﾟｰﾀﾙ_遷移』の配列
	'  列0 : 機能ID
	'  列1 : 遷移先名称
	'  列2 : 初期選択ﾌﾗｸﾞ
	Dim apintConfig_SenisakiCnt
	Dim aparrConfig_SenisakiTbl()
	'テーブル『M_環境設定_売上_日報設定』の配列
	'  列0  : 項目ID
	'  列1  : 表示名
	'  列2  : 比率ﾌﾗｸﾞ
	'  列3  : 数値ﾌﾗｸﾞ
	'  列4  : 表示順
	'  列5  : 基準値区分
	'  列6  : 基準値
	'  列7  : 選択機能ID
	'  列8  : 遷移先機能ID(▽▽ 『MNT_環境設定_項目別遷移先関連付』の設定値を"|"区切りで保持 ▽▽)
	'  列9  : 遷移先名称
	Dim apintConfig_OutputItemCnt
	Dim aparrConfig_OutputItemTbl()
	'テーブル『MT_環境設定_売上_ﾒｰﾙ送信設定』の配列
	'  列0 : 送信時間(hh:nn)
	'  列1 : 送信先アドレス
	Dim apintConfig_MailConfCnt
	Dim aparrConfig_MailCofTbl()
%>



<%
Function afGetSettingData()
'************************************************************************
'*  関数名　　: Function afGetSettingData() 
'*  機能概要　: 環境設定マスタデータを取得する
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 11.5.6   新規作成 by 鈴木
'*            : Rev 12.12.6  日報表示設定に売上以外の項目が表示される不具合を修正 by 田坂
'*  		  : Rev 13.4.1 売上ﾎﾟｰﾀﾙ改修（設定：表示項目4(月度累計表示)追加） by 高木
'*			  : Rev 18.8.6 No.18_035  売上カレンダーと売上比較分析の対象曜日に祝日項目の追加(s-831) by 松尾み
'************************************************************************
	Dim xIdx
	Dim xIdx2
	Dim xSql
	Dim xTempCnt
	Dim xTempTbl()
	
	afGetSettingData = False
	
	'--------------------------------------------------------
	' 『M_環境設定_売上_基本設定』の設定値を取得
	'--------------------------------------------------------
	xSql = ""
	xSql = xSql & "SELECT TOP 1 表示項目1"
	xSql = xSql & "     , 表示項目2"
	xSql = xSql & "     , 表示項目3"
	xSql = xSql & "     , 表示項目4"
	xSql = xSql & "     , 画像表示区分"
	xSql = xSql & "     , 基準1画像"
	xSql = xSql & "     , 基準2画像"
	xSql = xSql & "     , 基準3画像"
	xSql = xSql & "     , 基準4画像"
	xSql = xSql & "     , IsNull(基準1設定値, 0)"
	xSql = xSql & "     , IsNull(基準2設定値, 0)"
	xSql = xSql & "     , IsNull(基準3設定値, 0)"
	xSql = xSql & "     , 機能ID"
	xSql = xSql & "     , ﾒｰﾙ送信区分"
	xSql = xSql & "     , [表示項目4(月度累計表示)]"
    xSql = xSql & "     , 祝日売上分析曜日区分"
    xSql = xSql & "     , 祝前日売上分析曜日区分"
    xSql = xSql & "     , 祝日かつ祝前日取扱区分"
	xSql = xSql & "  FROM M_環境設定_売上_基本設定"
	xSql = xSql & " WHERE 企業CD IN (0, " & Trim(CStr(Session("wk_ComCd"))) & ")"
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       企業CD DESC"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetSettingData(config_Control.asp):" & err.description & "【SQL】" & xSql, "Error", "taf000")
			apintPortal_ErrorCd = 99
			Exit Function
		Case SQL_DATA_NONE
			'初期値をセット ※企業CD=0の設定を持ってくるはずなので基本的には通らない
			apintConfig_DispItem1       = 3
			apintConfig_DispItem2       = 0
			apintConfig_DispItem3       = 0
			apintConfig_DispItem4       = 0
			apintConfig_ImageKubun      = 4
			apstrConfig_BaseImage1      = "uri_kijun1.gif"
			apstrConfig_BaseImage2      = "uri_kijun2.gif"
			apstrConfig_BaseImage3      = "uri_kijun3.gif"
			apstrConfig_BaseImage4      = "uri_kijun4.gif"
			apstrConfig_BaseValue1      = "100"
			apstrConfig_BaseValue2      = ""
			apstrConfig_BaseValue3      = "50"
			apstrConfig_CalendarLinkUrl = ""
			apintConfig_MailKubun       = 0
			apintConfig_DispItem4sub    = 0
            aplngConfig_YoubiKubun_Holiday              = 0
			aplngConfig_YoubiKubun_BeforeHoliday        = 0
			aplngConfig_Holiday_BeforeHoliday_Kubun     = 1
		Case SQL_SUCCESS
			'取得値をセット
			apintConfig_DispItem1       = CInt(Trim(CStr(xTempTbl(0, 0))))
			apintConfig_DispItem2       = CInt(Trim(CStr(xTempTbl(1, 0))))
			apintConfig_DispItem3       = CInt(Trim(CStr(xTempTbl(2, 0))))
			apintConfig_DispItem4       = CInt(Trim(CStr(xTempTbl(3, 0))))
			apintConfig_ImageKubun      = CInt(Trim(CStr(xTempTbl(4, 0))))
			apstrConfig_BaseImage1      = Trim(CStr(xTempTbl(5, 0)))
			apstrConfig_BaseImage2      = Trim(CStr(xTempTbl(6, 0)))
			apstrConfig_BaseImage3      = Trim(CStr(xTempTbl(7, 0)))
			apstrConfig_BaseImage4      = Trim(CStr(xTempTbl(8, 0)))
			apstrConfig_BaseValue1      = Trim(CStr(xTempTbl(9, 0)))
			apstrConfig_BaseValue2      = Trim(CStr(xTempTbl(10, 0)))
			apstrConfig_BaseValue3      = Trim(CStr(xTempTbl(11, 0)))
			apstrConfig_CalendarLinkUrl = Trim(CStr(xTempTbl(12, 0)))
			apintConfig_MailKubun       = CInt(Trim(CStr(xTempTbl(13, 0))))
			apintConfig_DispItem4sub    = CInt(Trim(CStr(xTempTbl(14, 0))))
            aplngConfig_YoubiKubun_Holiday              = CLng(Trim(CStr(xTempTbl(15, 0))))
			aplngConfig_YoubiKubun_BeforeHoliday        = CLng(Trim(CStr(xTempTbl(16, 0))))
			aplngConfig_Holiday_BeforeHoliday_Kubun     = CLng(Trim(CStr(xTempTbl(17, 0))))
	End Select
	
	'--------------------------------------------------------
	' 『MNT_環境設定_ﾎﾟｰﾀﾙ_遷移』の設定値を取得
	'--------------------------------------------------------
	xSql = ""
	xSql = xSql & "SELECT MNT_環境設定_ﾎﾟｰﾀﾙ_遷移.機能ID"
	xSql = xSql & "     , MNT_環境設定_ﾎﾟｰﾀﾙ_遷移.遷移先名称"
	xSql = xSql & "     , CASE WHEN MNT_環境設定_ﾎﾟｰﾀﾙ_遷移.機能ID = '" & apstrConfig_CalendarLinkUrl & "'"
	xSql = xSql & "            THEN 1 ELSE 0 END AS 初期選択ﾌﾗｸﾞ"
	xSql = xSql & "  FROM MNT_環境設定_項目別遷移先関連付"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       MNT_環境設定_ﾎﾟｰﾀﾙ_遷移"
	xSql = xSql & "    ON MNT_環境設定_項目別遷移先関連付.ｼｽﾃﾑID = MNT_環境設定_ﾎﾟｰﾀﾙ_遷移.ｼｽﾃﾑID"
	xSql = xSql & "   AND MNT_環境設定_項目別遷移先関連付.機能ID = MNT_環境設定_ﾎﾟｰﾀﾙ_遷移.機能ID"
	xSql = xSql & " WHERE MNT_環境設定_項目別遷移先関連付.ｼｽﾃﾑID = " & SYS_PORTAL_ID_URIAGE
	xSql = xSql & "   AND MNT_環境設定_項目別遷移先関連付.項目ID = 0"
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       MNT_環境設定_ﾎﾟｰﾀﾙ_遷移.表示順"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, apintConfig_SenisakiCnt, aparrConfig_SenisakiTbl, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetSettingData(config_Control.asp):" & err.description & "【SQL】" & xSql, "Error", "taf000")
			apintPortal_ErrorCd = 99
			Exit Function
		Case SQL_DATA_NONE
			apintPortal_ErrorCd = 3
			Exit Function
	End Select
	
	'--------------------------------------------------------
	' 『MNT_環境設定_出力可能項目』、『M_環境設定_売上_日報設定』の設定値を取得
	'--------------------------------------------------------
	xSql = ""
	xSql = xSql & "SELECT MNT_環境設定_出力可能項目.項目ID"
	xSql = xSql & "     , MNT_環境設定_出力可能項目.表示項目名"
	xSql = xSql & "     , MNT_環境設定_出力可能項目.基準値_比率"
	xSql = xSql & "     , MNT_環境設定_出力可能項目.基準値_数値"
	xSql = xSql & "     , IsNull(M_環境設定_売上_日報設定.表示順, 0)"
	xSql = xSql & "     , IsNull(M_環境設定_売上_日報設定.基準値区分, 0)"
	xSql = xSql & "     , IsNull(M_環境設定_売上_日報設定.基準値, 0)"
	xSql = xSql & "     , IsNull(M_環境設定_売上_日報設定.機能ID, '')"
	xSql = xSql & "  FROM MNT_環境設定_出力可能項目"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_環境設定_売上_日報設定"
	xSql = xSql & "    ON MNT_環境設定_出力可能項目.ｼｽﾃﾑID = " & SYS_PORTAL_ID_URIAGE
	xSql = xSql & "   AND M_環境設定_売上_日報設定.企業CD = (SELECT MAX(企業CD) FROM M_環境設定_売上_日報設定 WHERE 企業CD IN (0, " & Trim(CStr(Session("wk_ComCd"))) & "))"
	xSql = xSql & "   AND MNT_環境設定_出力可能項目.項目ID = M_環境設定_売上_日報設定.項目ID"
	xSql = xSql & " WHERE "
	xSql = xSql & "       MNT_環境設定_出力可能項目.ｼｽﾃﾑID = " & SYS_PORTAL_ID_URIAGE
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       MNT_環境設定_出力可能項目.項目ID"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetSettingData(config_Control.asp):" & err.description & "【SQL】" & xSql, "Error", "taf000")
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
				aparrConfig_OutputItemTbl(3, xIdx) = xTempTbl(3, xIdx)
				aparrConfig_OutputItemTbl(4, xIdx) = xTempTbl(4, xIdx)
				aparrConfig_OutputItemTbl(5, xIdx) = xTempTbl(5, xIdx)
				aparrConfig_OutputItemTbl(6, xIdx) = xTempTbl(6, xIdx)
				aparrConfig_OutputItemTbl(7, xIdx) = xTempTbl(7, xIdx)
				aparrConfig_OutputItemTbl(8, xIdx) = ""
				aparrConfig_OutputItemTbl(9, xIdx) = ""
			Next
	End Select
	'『MNT_環境設定_項目別遷移先関連付』の設定値を取得
	If apintConfig_OutputItemCnt <> 0 Then
		For xIdx = 0 To UBound(aparrConfig_OutputItemTbl, 2)
			xSql = ""
			xSql = xSql & "SELECT MNT_環境設定_ﾎﾟｰﾀﾙ_遷移.機能ID"
			xSql = xSql & "     , MNT_環境設定_ﾎﾟｰﾀﾙ_遷移.遷移先名称"
			Select Case apintPortal_FcMode
				Case 1
					xSql = xSql & "     , MNT_環境設定_ﾎﾟｰﾀﾙ_遷移.遷移先URL_See"
				Case 2
					xSql = xSql & "     , MNT_環境設定_ﾎﾟｰﾀﾙ_遷移.遷移先URL_Sor"
				Case 3
					xSql = xSql & "     , MNT_環境設定_ﾎﾟｰﾀﾙ_遷移.遷移先URL_Svr"
				Case Else
					xSql = xSql & "     , MNT_環境設定_ﾎﾟｰﾀﾙ_遷移.遷移先URL"
			End Select
			xSql = xSql & "  FROM MNT_環境設定_出力可能項目"
			xSql = xSql & " INNER JOIN"
			xSql = xSql & "       MNT_環境設定_項目別遷移先関連付"
			xSql = xSql & "    ON MNT_環境設定_出力可能項目.ｼｽﾃﾑID = MNT_環境設定_項目別遷移先関連付.ｼｽﾃﾑID"
			xSql = xSql & "   AND MNT_環境設定_出力可能項目.項目ID = MNT_環境設定_項目別遷移先関連付.項目ID"
			xSql = xSql & " INNER JOIN"
			xSql = xSql & "       MNT_環境設定_ﾎﾟｰﾀﾙ_遷移"
			xSql = xSql & "    ON MNT_環境設定_項目別遷移先関連付.ｼｽﾃﾑID = MNT_環境設定_ﾎﾟｰﾀﾙ_遷移.ｼｽﾃﾑID"
			xSql = xSql & "   AND MNT_環境設定_項目別遷移先関連付.機能ID = MNT_環境設定_ﾎﾟｰﾀﾙ_遷移.機能ID"
			xSql = xSql & " WHERE MNT_環境設定_出力可能項目.ｼｽﾃﾑID = " & SYS_PORTAL_ID_URIAGE
			xSql = xSql & "   AND MNT_環境設定_項目別遷移先関連付.項目ID = " & aparrConfig_OutputItemTbl(0, xIdx)
			Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, False)
				Case SQL_NG
					Call csOutputLogTxt(err.number, "afGetSettingData(config_Control.asp):" & err.description & "【SQL】" & xSql, "Error", "taf000")
					apintPortal_ErrorCd = 99
					Exit Function
				Case SQL_SUCCESS
					For xIdx2 = 0 To UBound(xTempTbl, 2)
						If xIdx2 <> 0 Then
							aparrConfig_OutputItemTbl(8, xIdx) = aparrConfig_OutputItemTbl(8, xIdx) & "|"
							aparrConfig_OutputItemTbl(9, xIdx) = aparrConfig_OutputItemTbl(9, xIdx) & "|"
						End If
						aparrConfig_OutputItemTbl(8, xIdx) = aparrConfig_OutputItemTbl(8, xIdx) & xTempTbl(0, xIdx2)
						aparrConfig_OutputItemTbl(9, xIdx) = aparrConfig_OutputItemTbl(9, xIdx) & xTempTbl(1, xIdx2)
					Next
			End Select
		Next
	End If
	
	
	'---------------------------------------------------------
	' 『M_環境設定_売上_ﾒｰﾙ送信設定』の設定値を取得
	'---------------------------------------------------------
	xSql = ""
	xSql = xSql & "SELECT 送信先ｱﾄﾞﾚｽ"
	xSql = xSql & "     , 送信時間"
	xSql = xSql & "  FROM M_環境設定_売上_ﾒｰﾙ送信設定"
	xSql = xSql & " WHERE 企業CD = " & Trim(CStr(Session("wk_ComCd")))
	xSql = xSql & " ORDER BY 送信先ｱﾄﾞﾚｽ"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, apintConfig_MailConfCnt, aparrConfig_MailCofTbl, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetSettingData(config_Control.asp):" & err.description & "【SQL】" & xSql, "Error", "taf000")
			apintPortal_ErrorCd = 99
			Exit Function
		Case SQL_DATA_NONE
			apintConfig_MailConfCnt = 0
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
'*  更新履歴　: Rev 11.5.6 新規作成 by 鈴木
'*  		  : Rev 13.4.1 売上ﾎﾟｰﾀﾙ改修（設定：表示項目4(月度累計表示)追加） by 高木
'*			  : Rev 18.8.6 No.18_035  売上カレンダーと売上比較分析の対象曜日に祝日項目の追加(s-831) by 松尾み
'************************************************************************
	Dim xIdx
	Dim xSql
	Dim xValue
	
On Error Resume Next
	
	afRegistSettingData = False
	
	'トランザクション開始
	objConn.begintrans
	
	'---------------------------------------------------------
	' 『M_環境設定_売上_基本設定』の登録
	'---------------------------------------------------------
	'**** DELETE ****
	xSql = ""
	xSql = xSql & "DELETE "
	xSql = xSql & "  FROM M_環境設定_売上_基本設定"
	xSql = xSql & " WHERE 企業CD = " & Trim(CStr(Session("wk_ComCd")))
	'SQL実行
	objConn.execute xSql
	If err <> 0 Then
	    Call csOutputLogTxt(err.number, "afRegistSettingData(meisai_Control.asp):" & err.Description & "【SQL】" & xSql, "Error", "taf000")
	    apintPortal_ErrorCd = 99
	    'ロールバック
		objConn.RollBackTrans
		Call csInsLog(1 ,xSql, 1, err.number, err.Description, False)
		Exit Function
	Else
		Call csInsLog(1 ,xSql, 1, err.number, err.Description, False)	  
	End If
	'**** INSERT ****
	xSql = ""
	xSql = xSql & "INSERT INTO M_環境設定_売上_基本設定"
	xSql = xSql & "     ( 企業CD"
	xSql = xSql & "     , 表示項目1"
	xSql = xSql & "     , 表示項目2"
	xSql = xSql & "     , 表示項目3"
	xSql = xSql & "     , 表示項目4"
	xSql = xSql & "     , [表示項目4(月度累計表示)]"
	xSql = xSql & "     , 画像表示区分"
	xSql = xSql & "     , 基準1画像"
	xSql = xSql & "     , 基準2画像"
	xSql = xSql & "     , 基準3画像"
	xSql = xSql & "     , 基準4画像"
	xSql = xSql & "     , 基準1設定値"
	xSql = xSql & "     , 基準2設定値"
	xSql = xSql & "     , 基準3設定値"
	xSql = xSql & "     , 機能ID"
	xSql = xSql & "     , ﾒｰﾙ送信区分"
	xSql = xSql & "     , ﾕｰｻﾞID"
	xSql = xSql & "     , 更新日付"
    xSql = xSql & "     , 祝日売上分析曜日区分"
    xSql = xSql & "     , 祝前日売上分析曜日区分"
    xSql = xSql & "     , 祝日かつ祝前日取扱区分"
	xSql = xSql & ") VALUES ("
	xSql = xSql & "       " & Trim(CStr(Session("wk_ComCd")))
	xSql = xSql & "     , " & Trim(CStr(Request("rdoDispItem1")))
	xSql = xSql & "     , " & Trim(CStr(Request("rdoDispItem2")))
	xSql = xSql & "     , " & Trim(CStr(Request("rdoDispItem3")))
	xSql = xSql & "     , " & Trim(CStr(Request("rdoDispItem4")))
	xSql = xSql & "     , " & Trim(CStr(Request("rdoDispItem4sub")))
	xSql = xSql & "     , " & Trim(CStr(Request("rdoImageKubun")))
	xSql = xSql & "     , '" & Trim(CStr(Request("hidBaseImageName1"))) & ".gif'"
	xSql = xSql & "     , '" & Trim(CStr(Request("hidBaseImageName2"))) & ".gif'"
	xSql = xSql & "     , '" & Trim(CStr(Request("hidBaseImageName3"))) & ".gif'"
	xSql = xSql & "     , '" & Trim(CStr(Request("hidBaseImageName4"))) & ".gif'"
	xSql = xSql & "     , " & cfIIf(Trim(CStr(Request("txtBaseValue1"))) <> "", Trim(CStr(Request("txtBaseValue1"))), "NULL")
	xSql = xSql & "     , " & cfIIf(Trim(CStr(Request("txtBaseValue2"))) <> "", Trim(CStr(Request("txtBaseValue2"))), "NULL")
	xSql = xSql & "     , " & cfIIf(Trim(CStr(Request("txtBaseValue3"))) <> "", Trim(CStr(Request("txtBaseValue3"))), "NULL")
	xSql = xSql & "     , '" & Trim(CStr(Request("selCalendarLinkUrl"))) & "'"
	'↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓ メール機能不可の間だけ
	'xSql = xSql & "     , " & Trim(CStr(Request("rdoMailSendKubun")))
	xSql = xSql & "     , 1"
	'↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑
	xSql = xSql & "     , '" & Trim(CStr(Session("LogonId"))) & "'"
	xSql = xSql & "     , '" & cfSetDatetime() & "'"
    xSql = xSql & "     , " & cfTryCLng(Trim(CStr(Request("rdoYoubiKubun_Holiday"))),0)
    xSql = xSql & "     , " & cfTryCLng(Trim(CStr(Request("rdoYoubiKubun_BeforeHoliday"))),0)
    xSql = xSql & "     , " & cfTryCLng(Trim(CStr(Request("rdoHoliday_BeforeHoliday_Kubun"))),1)
	xSql = xSql & ")"
	'SQL実行
	objConn.execute xSql
	If err <> 0 Then
	    Call csOutputLogTxt(err.number, "afRegistSettingData(meisai_Control.asp):" & err.Description & "【SQL】" & xSql, "Error", "taf000")
	    apintPortal_ErrorCd = 99
	    'ロールバック
		objConn.RollBackTrans
		Call csInsLog(1 ,xSql, 1, err.number, err.Description, False)
		Exit Function
	Else
		Call csInsLog(1 ,xSql, 1, err.number, err.Description, False)	  
	End If
	
	'---------------------------------------------------------
	' 『M_環境設定_売上_日報設定』の登録
	'---------------------------------------------------------
	'**** DELETE ****
	xSql = ""
	xSql = xSql & "DELETE "
	xSql = xSql & "  FROM M_環境設定_売上_日報設定"
	xSql = xSql & " WHERE 企業CD = " & Trim(CStr(Session("wk_ComCd")))
	'SQL実行
	objConn.execute xSql
	If err <> 0 Then
	    Call csOutputLogTxt(err.number, "afRegistSettingData(meisai_Control.asp):" & err.Description & "【SQL】" & xSql, "Error", "taf000")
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
				xSql = xSql & "INSERT INTO M_環境設定_売上_日報設定"
				xSql = xSql & "     ( 企業CD"
				xSql = xSql & "     , 項目ID"
				xSql = xSql & "     , 表示順"
				xSql = xSql & "     , 基準値区分"
				xSql = xSql & "     , 基準値"
				xSql = xSql & "     , 機能ID"
				xSql = xSql & "     , ﾕｰｻﾞID"	
				xSql = xSql & "     , 更新日付"
				xSql = xSql & ") VALUES ("
				xSql = xSql & "       " & Trim(CStr(Session("wk_ComCd")))
				xSql = xSql & "     , " & Trim(CStr(xarrItemId(xIdx)))
				xSql = xSql & "     , " & Trim(CStr(Split(CStr(Request("selItemOrder")), ",")(xIdx)))
				xSql = xSql & "     , " & Trim(CStr(Split(CStr(Request("selItemKijyuKubun")), ",")(xIdx)))
				If Trim(CStr(Split(CStr(Request("selItemKijyuKubun")), ",")(xIdx))) = "0" Then
					xSql = xSql & "     , 0"
				Else
					xValue = Trim(CStr(Split(CStr(Request("txtItemKijyuValue")), ",")(xIdx)))
					if xValue = "" then
						xSql = xSql & "     , 0"
					else
						xSql = xSql & "     , " & xValue
					end if
				End If
				xSql = xSql & "     , '" & Trim(CStr(Split(CStr(Request("selItemLink")), ",")(xIdx))) & "'"
				xSql = xSql & "     , '" & Trim(CStr(Session("LogonId"))) & "'"
				xSql = xSql & "     , '" & cfSetDatetime() & "'"
				xSql = xSql & ")"
				'SQL実行
				objConn.execute xSql
				If err <> 0 Then
				    Call csOutputLogTxt(err.number, "afRegistSettingData(meisai_Control.asp):" & err.Description & "【SQL】" & xSql, "Error", "taf000")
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
	
	'---------------------------------------------------------
	' 『M_環境設定_売上_ﾒｰﾙ送信設定』の登録
	'---------------------------------------------------------
	'**** DELETE ****
	xSql = ""
	xSql = xSql & "DELETE "
	xSql = xSql & "  FROM M_環境設定_売上_ﾒｰﾙ送信設定"
	xSql = xSql & " WHERE 企業CD = " & Trim(CStr(Session("wk_ComCd")))
	'SQL実行
	objConn.execute xSql
	If err <> 0 Then
	    Call csOutputLogTxt(err.number, "afRegistSettingData(meisai_Control.asp):" & err.Description & "【SQL】" & xSql, "Error", "taf000")
	    apintPortal_ErrorCd = 99
	    'ロールバック
		objConn.RollBackTrans
		Call csInsLog(1 ,xSql, 1, err.number, err.Description, False)
		Exit Function
	Else
		Call csInsLog(1 ,xSql, 1, err.number, err.Description, False)	  
	End If
	'**** INSERT ****
	If Trim(CStr(Request("txtMailAddress"))) <> "" Then
		Dim xMailAddress
		Dim xMailSendHour
		Dim xMailSendMinute
		xMailAddress    = Split(Trim(CStr(Request("txtMailAddress"))), ",")
		xMailSendHour   = Split(Trim(CStr(Request("selMailSendHour"))), ",")
		xMailSendMinute = Split(Trim(CStr(Request("selMailSendMinute"))), ",")
		For xIdx = 0 To UBound(xMailAddress)
			If Trim(CStr(xMailAddress(xIdx))) <> "" Then
				xSql = ""
				xSql = xSql & "INSERT INTO M_環境設定_売上_ﾒｰﾙ送信設定"
				xSql = xSql & "     ( 企業CD"
				xSql = xSql & "     , 送信時間"
				xSql = xSql & "     , 送信先ｱﾄﾞﾚｽ"
				xSql = xSql & "     , ﾕｰｻﾞID"
				xSql = xSql & "     , 更新日付"
				xSql = xSql & ") VALUES ("
				xSql = xSql & "       " & Trim(CStr(Session("wk_ComCd")))
				xSql = xSql & "     , '" & Trim(CStr(xMailSendHour(xIdx))) & ":" & Trim(CStr(xMailSendMinute(xIdx))) & "'"
				xSql = xSql & "     , '" & Trim(CStr(xMailAddress(xIdx))) & "'"
				xSql = xSql & "     , '" & Trim(CStr(Session("LogonId"))) & "'"
				xSql = xSql & "     , '" & cfSetDatetime() & "'"
				xSql = xSql & ")"
				'SQL実行
				objConn.execute xSql
				If err <> 0 Then
				    Call csOutputLogTxt(err.number, "afRegistSettingData(meisai_Control.asp):" & err.Description & "【SQL】" & xSql, "Error", "taf000")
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

