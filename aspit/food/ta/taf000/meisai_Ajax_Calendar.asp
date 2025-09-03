<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../common/format.asp"-->			            <% 'format関数ファイル(スクリプト作成) %>
<!--#INCLUDE FILE="../../common_t/vbs_sql.asp"-->	                <% '共通SQL関数 %>
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_view.asp"-->	        <% 'VBScript標準関数ファイル（HTML用機能） %>
<!--#INCLUDE FILE="../../common_t/selectbox/common.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../common/multidevice.asp"-->
<!--#INCLUDE FILE="meisai_Ajax_Calendar_js.asp"-->
<%
'************************************************************************
'*  ファイル名	: meisai_Ajax_Calendar.asp
'*  機能概要	: 売上ポータルのカレンダー表示を行う
'*  備考		:
'*  更新履歴	: Rev 11.5.6   新規作成 by 鈴木
'*  			: Rev 12.3.27  年月日のプルダウン化 by 吉村
'*  			: Rev 13.4.1 売上ﾎﾟｰﾀﾙ改修（予算達成表示、月度累計の予算比表示の選択機能追加） by 高木
'*  			: Rev 14.6.26 コメント入力アイコンを全日付に表示 by酒匂
'*  			:             Android iframeによる画面要素(javascript)スクロールしない不具合対応 by tamura
'*				: Rev 15.8.28 コメント入力改修 by 末永
'*				: Rev 18.8.6 No.18_035  売上カレンダーと売上比較分析の対象曜日に祝日項目の追加(s-831) by 松尾み
'*              : Rev 19.5.29 タイムアウト対応(help-4064) by 末永
'*              : Rev 25.9.2  V2A9-1257 売上ポータルエラー (help-14140) by 堺
'************************************************************************
	'調査ログ出力対象企業CD (help-14140)
	Const STR_LOG_KIGYO_CODE_H14140_1 = "21517803"
	Const STR_LOG_KIGYO_CODE_H14140_2 = "26510783"

	Dim xIdx
	Dim xIdx2
	Dim xSql
	Dim xTempDate
	Dim xTempCnt
	Dim xTempTbl()
	'日付セルのインデックス
	Dim xCellIndex
	Dim xLbl
	Dim apintYosanLblFlg		'-- 予算達成のﾗﾍﾞﾙ表示ﾌﾗｸﾞ（0：月度、1：初期表示日付）
	
	'『M_環境設定_売上_基本設定』のデータ保持用配列
	Dim apSettingCnt
	Dim apSettingTbl()
	'引継値格納変数
	Dim apstrLogonKigyoCd		'ログオン企業CD
	Dim apstrLogonKigyoType		'ログオン企業種別
	Dim apstrLogonUserId		'ログオンユーザID
	Dim apstrSelKigyoCd			'選択企業CD
	Dim apstrTenpoIndexCsv		'対象店舗インデックスのCSV
	Dim apstrFcMode				'FCモード
	Dim apstrGatsudo			'対象月度
	Dim apstrStartDate			'カレンダー開始年月日
	Dim apstrEndDate			'カレンダー終了年月日
	Dim apintKessanDay			'決算日
	Dim apintGatsudoFlag		'月度フラグ
	Dim apintShiftMonth			'シフト月数
	Dim apintBunsekiKingaku		'分析金額
	Dim apblnFlagSmartFhone		'スマートフォンフラグ
	Dim apstrInitialDisplayDate	'-- 初期表示日付（売上基本マスタによる）
	Dim apintDefDispDateSetting	'-- 初期表示日付設定
	'予算差額
	Dim apblnExistsYosanSagaku
	Dim apcurYosanSagaku
	
	Dim xParameterList

	Dim apstrCommentList
	
	'カレンダ配列
	' 列0  : 曜日(1:日 ～ 7:土, 9:祝祭日)
	' 列1  : 日付(yyyy/mm/dd)
	' 列2  : 表示項目1
	' 列3  : 表示項目2
	' 列4  : 表示項目3
	' 列5  : 表示項目4
	' 列6  : 基準比率1
	' 列7  : 基準比率2
	' 列8  : 基準比率3
	' 列9  : 基準比率4
	' 列10 : 祝祭日フラグ(1:祝祭日)
	Dim apCalendar()
	
	'週平均データ配列
	' 列0 : 週インデックス(1～...)
	' 列1 : 表示項目1
	' 列2 : 表示項目2
	' 列3 : 表示項目3
	' 列4 : 表示項目4
	' 列5 : 基準比率1
	' 列6 : 基準比率2
	' 列7 : 基準比率3
	' 列8 : 基準比率4
	Dim apWeekAvg()
	Dim apWeekCount		'週数
	
	'曜日平均データ配列
	' 列0 : 曜日(1:日 ～ 7:土)
	' 列1 : 表示項目1
	' 列2 : 表示項目2
	' 列3 : 表示項目3
	' 列4 : 表示項目4
	' 列5 : 基準比率1
	' 列6 : 基準比率2
	' 列7 : 基準比率3
	' 列8 : 基準比率4
	Dim apWeekDayAvg()
	
	'月度平均データ配列
	' 列0 : 表示項目1
	' 列1 : 表示項目2
	' 列2 : 表示項目3
	' 列3 : 表示項目4
	' 列4 : 基準比率1
	' 列5 : 基準比率2
	' 列6 : 基準比率3
	' 列7 : 基準比率4
	Dim apGatsudoAvg()
	
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
	
	'--------------------------------------------------------
	' 引継値取得
	'--------------------------------------------------------
	apstrLogonKigyoCd   = Trim(CStr(Request("hidLogonKigyoCd")))
	apstrLogonKigyoType = Trim(CStr(Request("hidLogonKigyoType")))
	apstrLogonUserId    = Trim(CStr(Request("hidLogonUserId")))
	apstrSelKigyoCd     = Trim(CStr(Request("hidSelKigyoCd")))
	apstrTenpoIndexCsv  = Trim(CStr(Request("hidTenpoIndexCsv")))
	apstrFcMode         = Trim(CStr(Request("hidFcMode")))
	apstrGatsudo        = Trim(CStr(Request("hidGatsudo")))
	apintKessanDay      = CInt(Trim(CStr(Request("hidKessanDay"))))
	apintGatsudoFlag    = CInt(Trim(CStr(Request("hidGatsudoFlag"))))
	apintShiftMonth     = CInt(Trim(CStr(Request("hidShiftMonth"))))
	apintBunsekiKingaku = CInt(Trim(CStr(Request("hidBunsekiKingaku"))))
	apblnFlagSmartFhone = (Trim(CStr(Request("hidFlagSmartPhone"))) = "1")
	
	apstrInitialDisplayDate	= Trim(CStr(Request("hidDefaultDay")))
	apintDefDispDateSetting	= Trim(CStr(Request("hidDefDispDateSetting")))

	'日付の整形
	If apintShiftMonth <> 0 Then
		apstrGatsudo   = Format(DateAdd("m", apintShiftMonth, apstrGatsudo & "/01"), "yyyy/mm")
	End If
	'月度開始/終了日を取得
	Call csGetGetudoDate(apstrGatsudo, apintKessanDay, apintGatsudoFlag, apstrStartDate, apstrEndDate)
	xCellIndex = 0
	
	'--------------------------------------------------------
	' カレンダー配列作成
	'--------------------------------------------------------
	'最大マス数(7*6)のカレンダ配列を用意しておく
	Redim apCalendar(10, 41)
	For xIdx = 0 To UBound(apCalendar, 2)
		'曜日をセット
		apCalendar(0, xIdx) = CStr((xIdx Mod 7) + 1)
	Next
	'用意した配列に売上日をセット
	xIdx = WeekDay(apstrStartDate)-1
	xTempDate = apstrStartDate
	Do While (xTempDate <= apstrEndDate)
		apCalendar(1, xIdx) = xTempDate
		xTempDate = Format(DateAdd("d", 1, xTempDate), "yyyy/mm/dd")
		xIdx = xIdx + 1
	Loop
	'週数を求め、使用しない行の配列を削除
	If xIdx >= 36 Then
		'6週
		apWeekCount = 6
	ElseIf xIdx >= 29 Then
		'5週
		apWeekCount = 5
		Redim PreServe apCalendar(10, 34)
	Else
		'4週
		apWeekCount = 4
		Redim PreServe apCalendar(10, 27)
	End If
	
	Set xParameterList = New ParameterList
	'--------------------------------------------------------
	' 『M_環境設定_売上_基本設定』の設定値を取得
	'--------------------------------------------------------
	xSql = ""
	xSql = xSql & "SELECT 表示項目1"
	xSql = xSql & "     , 表示項目2"
	xSql = xSql & "     , 表示項目3"
	xSql = xSql & "     , 表示項目4"
	xSql = xSql & "     , 画像表示区分"
	xSql = xSql & "     , 基準1画像"
	xSql = xSql & "     , 基準2画像"
	xSql = xSql & "     , 基準3画像"
	xSql = xSql & "     , 基準4画像"
	xSql = xSql & "     , 基準1設定値"
	xSql = xSql & "     , IsNull(基準2設定値, 基準1設定値)"
	xSql = xSql & "     , IsNull(IsNull(基準3設定値, 基準2設定値), 基準1設定値)"
	Select Case apstrFcMode
		Case "1"
			xSql = xSql & "     , IsNull(遷移先URL_See, '')"
		Case "2"
			xSql = xSql & "     , IsNull(遷移先URL_Sor, '')"
		Case "3"
			xSql = xSql & "     , IsNull(遷移先URL_Svr, '')"
		Case Else
			xSql = xSql & "     , IsNull(遷移先URL, '')"
	End Select
	xSql = xSql & "     , [表示項目4(月度累計表示)]"
    xSql = xSql & "     , 祝日かつ祝前日取扱区分"
    xSql = xSql & "     , 祝日売上分析曜日区分"
    xSql = xSql & "     , 祝前日売上分析曜日区分"
    xSql = xSql & "     , 祝日かつ祝前日売上分析曜日区分"
	xSql = xSql & "  FROM M_環境設定_売上_基本設定"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       MNT_環境設定_ﾎﾟｰﾀﾙ_遷移"
	xSql = xSql & "    ON M_環境設定_売上_基本設定.機能ID = MNT_環境設定_ﾎﾟｰﾀﾙ_遷移.機能ID"
	xSql = xSql & "   AND MNT_環境設定_ﾎﾟｰﾀﾙ_遷移.ｼｽﾃﾑID = " & SYS_PORTAL_ID_URIAGE
	xSql = xSql & " WHERE 企業CD IN (0, " & apstrLogonKigyoCd & ")"
	xSql = xSql & " ORDER BY 企業CD DESC"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, apSettingCnt, apSettingTbl, True)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "(meisai_Ajax_Calendar.asp):" & err.Description & "【SQL】" & xSql, "Error", "taf000")	
			Response.End()
		Case SQL_DATA_NONE
			ReDim apSettingTbl(17, 0)
			apSettingTbl(0 , 0) = "3"
			apSettingTbl(1 , 0) = "0"
			apSettingTbl(2 , 0) = "0"
			apSettingTbl(3 , 0) = "0"
			apSettingTbl(4 , 0) = "4"
			apSettingTbl(5 , 0) = "uri_kijun1.gif"
			apSettingTbl(6 , 0) = "uri_kijun2.gif"
			apSettingTbl(7 , 0) = "uri_kijun3.gif"
			apSettingTbl(8 , 0) = "uri_kijun4.gif"
			apSettingTbl(9 , 0) = "100"
			apSettingTbl(10, 0) = "100"
			apSettingTbl(11, 0) = "50"
			apSettingTbl(12, 0) = ""
			apSettingTbl(13 , 0) = "0"
            apSettingTbl(14 , 0) = "1"
            apSettingTbl(15 , 0) = "0"
            apSettingTbl(16 , 0) = "0"
            apSettingTbl(17 , 0) = "0"
	End Select
	'遷移先URLが現在のデバイスで利用可能かどうかチェック
	If apSettingTbl(12, 0) <> "" Then
		xSql = ""
		xSql = xSql & "SELECT TOP 1 *"
		xSql = xSql & "  FROM M_ﾒﾆｭｰ定義"
		xSql = xSql & " WHERE LinkURL Like '%" & Replace(apSettingTbl(12, 0), "../", "") & "%'"
		If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
			xSql = xSql & "   AND ｽﾏｰﾄﾌｫﾝ起動区分 <> 9"
		ElseIf cfEqDeviceType(G_CON_DEVICE_TABLET) Then
			xSql = xSql & "   AND ﾀﾌﾞﾚｯﾄ起動区分 <> 9"
		Else
			xSql = xSql & "   AND PC起動区分 <> 9"
		End If
		'SQL実行
		Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, True)
			Case SQL_NG
				Call csOutputLogTxt(err.number, "(meisai_Ajax_Calendar.asp):" & err.Description & "【SQL】" & xSql, "Error", "taf000")	
				Response.End()
			Case SQL_DATA_NONE
				'現在のデバイスでは利用不可
				apSettingTbl(12, 0) = ""
			Case SQL_SUCCESS
		End Select
	End If
	
	xParameterList.Clear()

	'--------------------------------------------------------
	' コメント有無の取得
	'--------------------------------------------------------
	If InStr(apstrTenpoIndexCsv, ",") = 0 Then
		'--------------------------------------------------
		' DB接続
		'--------------------------------------------------
		If cfConnectDatabase = False Then
			Response.End
		End If
		xSql = ""
		xSql = xSql & " SELECT RIGHT(売上日,2)"
		xSql = xSql & " FROM A_日別ｺﾒﾝﾄF"
        xSql = xSql & " INNER JOIN (" & cfGetSelectedTenpoSubQuery_Param(apstrFcMode, apstrLogonKigyoCd, apstrLogonUserId, 0, "", 0, apstrTenpoIndexCsv, xParameterList)
        xSql = xSql & "       ) AS WK_店舗"
        xSql = xSql & "    ON WK_店舗.企業CD = A_日別ｺﾒﾝﾄF.企業CD"
        xSql = xSql & "   AND WK_店舗.店舗CD = A_日別ｺﾒﾝﾄF.店舗CD"
		If Trim(Session("wk_ComType")) = CON_TENPO Then
			xSql = xSql & " WHERE A_日別ｺﾒﾝﾄF.店舗CD = ?"
			Call xParameterList.AddNumeric(Session("wk_BrcCd"),4,0)   'ﾛｸﾞｲﾝ店舗CD
		Else
			xSql = xSql & " WHERE WK_店舗.表示順 = ?"
			Call xParameterList.AddNumeric(apstrTenpoIndexCsv,4,0)   '選択店舗CD
		End If
		xSql = xSql & " AND (ISNULL(本部ｺﾒﾝﾄ,'') <> '' OR ISNULL(店舗ｺﾒﾝﾄ,'') <> '')"
		xSql = xSql & " AND 売上日 BETWEEN ? AND ?"
		Call xParameterList.AddVarchar(apstrStartDate,10)	'ｶﾚﾝﾀﾞｰ開始年月日
		Call xParameterList.AddVarchar(apstrEndDate,10)		'ｶﾚﾝﾀﾞｰ終了年月日
		
		Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "(meisai_Ajax_Calendar.asp)","taf000", false)
		Case SQL_NG
			Response.End()			
		Case SQL_SUCCESS
			For xIdx = 0 To UBound(xTempTbl,2)
				If xIdx <> 0 Then
					apstrCommentList = apstrCommentList & ","
				End If
				apstrCommentList = apstrCommentList & xTempTbl(0,xIdx)
			Next
		End Select

		xParameterList.Clear()
		'--------------------------------------------------
		' DB接続解除
		'--------------------------------------------------
		Call cfCloseDatabase
	End If
	
	'--------------------------------------------------------
	' 祝日情報の取得
	'--------------------------------------------------------
	xSql = ""
	xSql = xSql & "SELECT 年月日,祝日祝前日区分"
	xSql = xSql & "  FROM Z_年月日"
	xSql = xSql & " WHERE 年月日 BETWEEN '" & apstrStartDate & "' AND '" & apstrEndDate & "'"
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       年月日"
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, True)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "(meisai_Ajax_Calendar.asp):" & err.Description & "【SQL】" & xSql, "Error", "taf000")	
			Response.End()
		Case SQL_SUCCESS
			'表示データをセット
			xIdx2 = 0
			For xIdx = 0 To UBound(apCalendar, 2)
				apCalendar(10, xIdx) = "0"
				If (apCalendar(1, xIdx) = Trim(CStr(xTempTbl(0, xIdx2)))) Then
                    '売上日が一致する場合は祝日祝前日区分をセットする
					apCalendar(10, xIdx) = Trim(CStr(xTempTbl(1, xIdx2)))
					'インデックスを進める
					If xIdx2 < UBound(xTempTbl, 2) Then
						xIdx2 = xIdx2 + 1
					End If
				End If
			Next
	End Select

	'--------------------------------------------------------
	' 日別のデータ取得
	'--------------------------------------------------------
	xSql = afGetSql_SelectUriageData(0, 0)
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, True)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "(meisai_Ajax_Calendar.asp):" & err.Description & "【SQL】" & xSql, "Error", "taf000")	
			Response.End()
		Case SQL_SUCCESS
			'表示データをセット
			xIdx2 = 0
			For xIdx = 0 To UBound(apCalendar, 2)
				'売上日が一致する場合はデータセット処理を行う
				If (apCalendar(1, xIdx) = Trim(CStr(xTempTbl(8, xIdx2)))) Then
					'表示項目値をセット
					apCalendar(2, xIdx) = Trim(CStr(xTempTbl(0, xIdx2)))	'表示項目1
					apCalendar(3, xIdx) = Trim(CStr(xTempTbl(1, xIdx2)))	'表示項目2
					apCalendar(4, xIdx) = Trim(CStr(xTempTbl(2, xIdx2)))	'表示項目3
					apCalendar(5, xIdx) = Trim(CStr(xTempTbl(3, xIdx2)))	'表示項目4
					apCalendar(6, xIdx) = Trim(CStr(xTempTbl(4, xIdx2)))	'基準比率1
					apCalendar(7, xIdx) = Trim(CStr(xTempTbl(5, xIdx2)))	'基準比率2
					apCalendar(8, xIdx) = Trim(CStr(xTempTbl(6, xIdx2)))	'基準比率3
					apCalendar(9, xIdx) = Trim(CStr(xTempTbl(7, xIdx2)))	'基準比率4
					'インデックスを進める
					If xIdx2 < UBound(xTempTbl, 2) Then
						xIdx2 = xIdx2 + 1
					End If
				End If
			Next
	End Select
	
	
	'--------------------------------------------------------
	' 週別のデータ取得
	'--------------------------------------------------------
	For xIdx = 1 To apWeekCount
		xSql = afGetSql_SelectUriageData(1, xIdx)
		Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, True)
			Case SQL_NG
				Call csOutputLogTxt(err.number, "(meisai_Ajax_Calendar.asp):" & err.Description & "【SQL】" & xSql, "Error", "taf000")	
				Response.End()
			Case SQL_DATA_NONE
				Redim Preserve apWeekAvg(8, xIdx-1)
				apWeekAvg(0, xIdx-1) = CStr(xIdx)
				apWeekAvg(1, xIdx-1) = ""
				apWeekAvg(2, xIdx-1) = ""
				apWeekAvg(3, xIdx-1) = ""
				apWeekAvg(4, xIdx-1) = ""
				apWeekAvg(5, xIdx-1) = ""
				apWeekAvg(6, xIdx-1) = ""
				apWeekAvg(7, xIdx-1) = ""
				apWeekAvg(8, xIdx-1) = ""
			Case SQL_SUCCESS
				Redim Preserve apWeekAvg(8, xIdx-1)
				apWeekAvg(0, xIdx-1) = CStr(xIdx)
				apWeekAvg(1, xIdx-1) = Trim(CStr(xTempTbl(0, 0)))
				apWeekAvg(2, xIdx-1) = Trim(CStr(xTempTbl(1, 0)))
				apWeekAvg(3, xIdx-1) = Trim(CStr(xTempTbl(2, 0)))
				apWeekAvg(4, xIdx-1) = Trim(CStr(xTempTbl(3, 0)))
				apWeekAvg(5, xIdx-1) = Trim(CStr(xTempTbl(4, 0)))
				apWeekAvg(6, xIdx-1) = Trim(CStr(xTempTbl(5, 0)))
				apWeekAvg(7, xIdx-1) = Trim(CStr(xTempTbl(6, 0)))
				apWeekAvg(8, xIdx-1) = Trim(CStr(xTempTbl(7, 0)))
		End Select
	Next

	
	'--------------------------------------------------------
	' 曜日別のデータ取得
	'--------------------------------------------------------
	Redim apWeekDayAvg(8, 6)
	For xIdx = 0 To 6
		xSql = afGetSql_SelectUriageData(2, xIdx+1)
		Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, True)
			Case SQL_NG
				Call csOutputLogTxt(err.number, "(meisai_Ajax_Calendar.asp):" & err.Description & "【SQL】" & xSql, "Error", "taf000")	
				Response.End()
			Case SQL_DATA_NONE
				apWeekDayAvg(0, xIdx) = CStr(xIdx+1)
				apWeekDayAvg(1, xIdx) = ""
				apWeekDayAvg(2, xIdx) = ""
				apWeekDayAvg(3, xIdx) = ""
				apWeekDayAvg(4, xIdx) = ""
				apWeekDayAvg(5, xIdx) = ""
				apWeekDayAvg(6, xIdx) = ""
				apWeekDayAvg(7, xIdx) = ""
				apWeekDayAvg(8, xIdx) = ""
			Case SQL_SUCCESS
				apWeekDayAvg(0, xIdx) = CStr(xIdx+1)
				apWeekDayAvg(1, xIdx) = Trim(CStr(xTempTbl(0, 0)))
				apWeekDayAvg(2, xIdx) = Trim(CStr(xTempTbl(1, 0)))
				apWeekDayAvg(3, xIdx) = Trim(CStr(xTempTbl(2, 0)))
				apWeekDayAvg(4, xIdx) = Trim(CStr(xTempTbl(3, 0)))
				apWeekDayAvg(5, xIdx) = Trim(CStr(xTempTbl(4, 0)))
				apWeekDayAvg(6, xIdx) = Trim(CStr(xTempTbl(5, 0)))
				apWeekDayAvg(7, xIdx) = Trim(CStr(xTempTbl(6, 0)))
				apWeekDayAvg(8, xIdx) = Trim(CStr(xTempTbl(7, 0)))
		End Select
	Next
	
	
	'--------------------------------------------------------
	' 月度別のデータ取得
	'--------------------------------------------------------
	Redim apGatsudoAvg(7, 0)
	xSql = afGetSql_SelectUriageData(3, 0)
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, True)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "(meisai_Ajax_Calendar.asp):" & err.Description & "【SQL】" & xSql, "Error", "taf000")	
			Response.End()
		Case SQL_DATA_NONE
			apGatsudoAvg(0, 0) = ""
			apGatsudoAvg(1, 0) = ""
			apGatsudoAvg(2, 0) = ""
			apGatsudoAvg(3, 0) = ""
			apGatsudoAvg(4, 0) = ""
			apGatsudoAvg(5, 0) = ""
			apGatsudoAvg(6, 0) = ""
			apGatsudoAvg(7, 0) = ""
		Case SQL_SUCCESS
			apGatsudoAvg(0, 0) = Trim(CStr(xTempTbl(0, 0)))
			apGatsudoAvg(1, 0) = Trim(CStr(xTempTbl(1, 0)))
			apGatsudoAvg(2, 0) = Trim(CStr(xTempTbl(2, 0)))
			apGatsudoAvg(3, 0) = Trim(CStr(xTempTbl(3, 0)))
			apGatsudoAvg(4, 0) = Trim(CStr(xTempTbl(4, 0)))
			apGatsudoAvg(5, 0) = Trim(CStr(xTempTbl(5, 0)))
			apGatsudoAvg(6, 0) = Trim(CStr(xTempTbl(6, 0)))
			apGatsudoAvg(7, 0) = Trim(CStr(xTempTbl(7, 0)))
	End Select

	
	'--------------------------------------------------------
	' 予算差額取得
	'--------------------------------------------------------
	Call asGetYosanSagaku()
	
	
	'--------------------------------------------------------
	' HTML作成
	'--------------------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
	
	If (apblnFlagSmartFhone = True) Then
		'▽▽▽▽▽ スマートフォンの場合 ▽▽▽▽▽
%>
<table class="tbl_border">
<%'****** 月度ヘッダ ******%>
<tr>
	<td colspan="4" id="idCalendarHeader" class="CalendarHeader">
		<img src="../taf000/images/arrow_left.gif" class="ShiftButtonPrev"  onclick="afLoadCalendar(<%= (apintShiftMonth-1)%>);" WIDTH="26" HEIGHT="25">
		<img src="../taf000/images/arrow_right.gif" class="ShiftButtonNext" onclick="afLoadCalendar(<%= (apintShiftMonth+1)%>);" WIDTH="26" HEIGHT="25">
		<select id="idCalendarHeaderY" class="CalendarHeaderSelect" onchange="afChangeCalendarHeader()">
			<% Call csMakeNumberList((Year(Now)-2), (Year(Now)+1), 4, Left(apstrGatsudo, 4), NULL) %>
		</select>年<select id="idCalendarHeaderM" class="CalendarHeaderSelect" onchange="afChangeCalendarHeader()">
			<% Call csMakeNumberList(1, 12, 2, Right(apstrGatsudo, 2), NULL) %>
		</select>月度
	</td>
</tr>
<%
'-- ■予算達成表示
If apblnExistsYosanSagaku = True Then
	if apintYosanLblFlg = 0 then
		xLbl = "月度"
	else
		if apintDefDispDateSetting = 0 then
			xLbl = "当日までの"
		else
			xLbl = "前日までの"
		end if
	end if	
%>
<tr>
	<td colspan="4" class="CalendarHeader">
		<%If apcurYosanSagaku >= 0 Then%>
		<span class="YosanTassei">(<%= xLbl %>予算達成！</span>
		<span class="YosanTassei">( + <%= FormatNumber(apcurYosanSagaku, 0)%></span>
		<span class="YosanTassei">円) )</span>
		<%Else%>
		<span class="YosanMitassei">(<%= xLbl %>予算達成まであと</span>
		<span class="YosanMitasseiMoney"><%= FormatNumber((-1*apcurYosanSagaku), 0)%></span>
		<span class="YosanMitassei">円！)</span>
		<%End If%>
	</td>
</tr>
<%End If%>
<%
'日別ブロックを出力
For xIdx = 0 To UBound(apCalendar, 2)
	If apCalendar(1, xIdx) <> "" Then
		If CInt(apCalendar(10, xIdx)) = 1 or CInt(apCalendar(10, xIdx)) = 3 Then
			Call asGetHtml_DayBlock(0, 9, apCalendar(1, xIdx), apCalendar(2, xIdx), apCalendar(3, xIdx), apCalendar(4, xIdx), apCalendar(5, xIdx), apCalendar(6, xIdx), apCalendar(7, xIdx), apCalendar(8, xIdx), apCalendar(9, xIdx), apCalendar(10, xIdx))
		Else
			Call asGetHtml_DayBlock(0, CInt(apCalendar(0, xIdx)), apCalendar(1, xIdx), apCalendar(2, xIdx), apCalendar(3, xIdx), apCalendar(4, xIdx), apCalendar(5, xIdx), apCalendar(6, xIdx), apCalendar(7, xIdx), apCalendar(8, xIdx), apCalendar(9, xIdx), apCalendar(10, xIdx))
		End If
	End If
Next
'月度累計ブロックを出力
Call asGetHtml_DayBlock(1, 0, "", apGatsudoAvg(0, 0), apGatsudoAvg(1, 0), apGatsudoAvg(2, 0), apGatsudoAvg(3, 0), apGatsudoAvg(4, 0), apGatsudoAvg(5, 0), apGatsudoAvg(6, 0), apGatsudoAvg(7, 0), "")

'■■Android不具合 コメント入力できない対応(iframeによる) iframeの高さ変更にて対応(始)
Dim xPortalIframeHeight
'年月部
xPortalIframeHeight = 30

'調査ログ 
If apstrLogonKigyoCd = STR_LOG_KIGYO_CODE_H14140_1 Or apstrLogonKigyoCd = STR_LOG_KIGYO_CODE_H14140_2 Then
	Call csOutputLogTxt(err.number,"調査用ログ:(meisai_Ajax_Calendar.asp):Session('PROCID')=" & Session("PROCID"), "Debug","taf000")
End IF

'ﾕｰｻﾞによる対応
select case CInt(Right(Session("PROCID"),1))
case 0,3	'本部、店舗、SVR (企業セレクトなし)
	If Trim(CStr(Session("wk_ComType"))) = "4" Then
	'店舗 (店舗セレクトなし)
		xPortalIframeHeight = xPortalIframeHeight -4
	else
	'本部、SVR (店舗セレクト)
		xPortalIframeHeight = xPortalIframeHeight + (29 * 2) + 3
	end if
case 1,2	'FCジー、ザー (企業セレクト)
	xPortalIframeHeight = xPortalIframeHeight + (29 * 2) + (41 * 2) + 1
end select

'予算部
If apblnExistsYosanSagaku = True Then
	xPortalIframeHeight = xPortalIframeHeight + 31
end if

'計算
xPortalIframeHeight = xPortalIframeHeight + (28 * (cint(datediff("d",apstrStartDate,apstrEndDate)) + 2) * 2 +6)

%>
</table>
<input type="hidden" id="idPortalIframeHeight" value="<%=xPortalIframeHeight%>">	<%'iframe用高さ(Android対応)%>

<%
'Javascript読み出し(高さ調整用)
call asMeisaiCalendarJavascript_ForSmartPhone

'■■Android不具合 コメント入力できない対応(iframeによる) iframeの高さ変更にて対応(終)

	Else
		'▽▽▽▽▽ PC、タブレットの場合 ▽▽▽▽▽
%>
<table class="tbl_radius tbl_border">
<colgroup>
	<col width="12.5%">
	<col width="12.5%">
	<col width="12.5%">
	<col width="12.5%">
	<col width="12.5%">
	<col width="12.5%">
	<col width="12.5%">
	<col width="12.5%">
</colgroup>
<%'****** 月度ヘッダ ******%>
<tr>
	<td colspan="8" id="idCalendarHeader">
		<img src="../taf000/images/arrow_left.gif" class="ShiftButtonPrev img_button" alt="前の月度へ" WIDTH="26" HEIGHT="25">
		<img src="../taf000/images/arrow_right.gif" class="ShiftButtonNext img_button" alt="次の月度へ" WIDTH="26" HEIGHT="25">
		<select id="idCalendarHeaderY" class="CalendarHeaderSelect" onchange="afChangeCalendarHeader()">
			<% Call csMakeNumberList((Year(Now)-2), (Year(Now)+1), 4, Left(apstrGatsudo, 4), NULL) %>
		</select>年<select id="idCalendarHeaderM" class="CalendarHeaderSelect" onchange="afChangeCalendarHeader()">
			<% Call csMakeNumberList(1, 12, 2, Right(apstrGatsudo, 2), NULL) %>
		</select>月度
		<%
		If apblnExistsYosanSagaku = True Then
			if apintYosanLblFlg = 0 then
				xLbl = "月度"
			else
				if apintDefDispDateSetting = 0 then
					xLbl = "当日までの"
				else
					xLbl = "前日までの"
				end if
			end if	
			If apcurYosanSagaku >= 0 Then%>
				<span class="YosanTassei">(<%= xLbl %>予算達成！</span>
				<span class="YosanTassei">( + <%= FormatNumber(apcurYosanSagaku, 0)%></span>
				<span class="YosanTassei">円) )</span>
			<%Else%>
				<span class="YosanMitassei">(<%= xLbl %>予算達成まであと</span>
				<span class="YosanMitasseiMoney"><%= FormatNumber((-1*apcurYosanSagaku), 0)%></span>
				<span class="YosanMitassei">円！)</span>
			<%End If%>
		<%End If%>
	</td>
</tr>
<input type="hidden" id="hidCalendarHeaderPrevShiftMonth" value="<%= (apintShiftMonth-1)%>">
<input type="hidden" id="hidCalendarHeaderNextShiftMonth" value="<%= (apintShiftMonth+1)%>">
<%'****** 曜日ヘッダ ******%>
<tr>
	<td class="CalendarHeaderWeek">日</td>
	<td class="CalendarHeaderWeek">月</td>
	<td class="CalendarHeaderWeek">火</td>
	<td class="CalendarHeaderWeek">水</td>
	<td class="CalendarHeaderWeek">木</td>
	<td class="CalendarHeaderWeek">金</td>
	<td class="CalendarHeaderWeek">土</td>
	<td class="CalendarHeaderWeek CalendarDayCellAvgLine">週平均</td>
</tr>
<%'****** 日別ブロック ******%>
<%
For xIdx = 0 To UBound(apCalendar, 2)
		
	'週開始判断 - 日曜の場合新たな週の開始
	If apCalendar(0, xIdx) = "1" Then
%>
<tr>
<%
	End If
	
	'日別ﾌﾞﾛｯｸの出力
	If CLng(apCalendar(10, xIdx)) = 1 Or CLng(apCalendar(10, xIdx)) = 3 Then
		Call asGetHtml_DayBlock(0, 9, apCalendar(1, xIdx), apCalendar(2, xIdx), apCalendar(3, xIdx), apCalendar(4, xIdx), apCalendar(5, xIdx), apCalendar(6, xIdx), apCalendar(7, xIdx), apCalendar(8, xIdx), apCalendar(9, xIdx), apCalendar(10, xIdx))
	Else
		Call asGetHtml_DayBlock(0, CInt(apCalendar(0, xIdx)), apCalendar(1, xIdx), apCalendar(2, xIdx), apCalendar(3, xIdx), apCalendar(4, xIdx), apCalendar(5, xIdx), apCalendar(6, xIdx), apCalendar(7, xIdx), apCalendar(8, xIdx), apCalendar(9, xIdx), apCalendar(10, xIdx))
	End If
	
	'週終了判断 - 土曜の場合週の終了
	If apCalendar(0, xIdx) = "7" Then
		'週平均ﾌﾞﾛｯｸの出力
		Call asGetHtml_DayBlock(1, 0, "", apWeekAvg(1, Fix(xIdx/7)), apWeekAvg(2, Fix(xIdx/7)), apWeekAvg(3, Fix(xIdx/7)), apWeekAvg(4, Fix(xIdx/7)), apWeekAvg(5, Fix(xIdx/7)), apWeekAvg(6, Fix(xIdx/7)), apWeekAvg(7, Fix(xIdx/7)), apWeekAvg(8, Fix(xIdx/7)), "")
%>
</tr>
<%
	End If
		
Next
%>
<%'****** 曜日平均ヘッダ ******%>   
<tr>
<%
    Call asGetHtml_YoubiAvgHeader(1)
    Call asGetHtml_YoubiAvgHeader(2)
    Call asGetHtml_YoubiAvgHeader(3)
    Call asGetHtml_YoubiAvgHeader(4)
    Call asGetHtml_YoubiAvgHeader(5)
    Call asGetHtml_YoubiAvgHeader(6)
    Call asGetHtml_YoubiAvgHeader(7)
%>
	<td class="CalendarHeaderWeekAvg CalendarDayCellAvgLine"><%= CInt(Right(apstrGatsudo, 2))%>月度累計</td>
</tr>
<%'****** 曜日平均ブロック ******%>
<tr>
	<%
	'曜日平均ブロックを出力
	For xIdx = 0 To 6
		Call asGetHtml_DayBlock(1, (xIdx+1), "", apWeekDayAvg(1, xIdx), apWeekDayAvg(2, xIdx), apWeekDayAvg(3, xIdx), apWeekDayAvg(4, xIdx), apWeekDayAvg(5, xIdx), apWeekDayAvg(6, xIdx), apWeekDayAvg(7, xIdx), apWeekDayAvg(8, xIdx), "")
	Next
	Call asGetHtml_DayBlock(1, 0, "", apGatsudoAvg(0, 0), apGatsudoAvg(1, 0), apGatsudoAvg(2, 0), apGatsudoAvg(3, 0), apGatsudoAvg(4, 0), apGatsudoAvg(5, 0), apGatsudoAvg(6, 0), apGatsudoAvg(7, 0),"")
	%>
</tr>
</table>

<%'カレンダーツールチップ(カレンダ内の数値を右クリックで表示)%>
<div id="idCalendarToolTip"></div>

	<%
	End If
	%>
	
<%
Function afGetSql_SelectUriageData(xintMode, xintCode)
'************************************************************************
'*  関数名		: Function afGetSql_SelectUriageData() 
'*  機能概要	: 売上データ取得用のSQLを生成する
'*  引数		: xintMode : モード(0:日別 1:週平均 2:曜日平均 3:月累計)
'*				: xintCode : コード(週平均モードの場合何週目か、曜日平均モードの場合曜日コード)
'*  戻り値		: SQL文字列
'*  備考		: 
'*  更新履歴	: Rev 11.5.6 新規作成 by 鈴木
'*  			: Rev 13.4.1 売上ﾎﾟｰﾀﾙ改修（予算達成表示、月度累計の予算比表示の選択機能追加） by 高木
'*				: Rev 18.8.6 No.18_035  売上カレンダーと売上比較分析の対象曜日に祝日項目の追加(s-831) by 松尾み
'*              : Rev 19.5.29 タイムアウト対応(help-4064) by 末永
'************************************************************************
	Dim xIdx
	Dim xSql
	Dim xstrStartDate
	Dim xstrEndDate
	
	'開始日、終了日を取得
	Select Case xintMode
		Case 1	'-- 週別データ
			For xIdx = ((xintCode-1)*7) To (((xintCode-1)*7)+6)
				If apCalendar(1, xIdx) <> "" Then
					If xstrStartDate = "" Then
						xstrStartDate = apCalendar(1, xIdx)
					Else
						xstrEndDate = apCalendar(1, xIdx)
					End If
				End If
			Next
			If xstrEndDate = "" Then
				xstrEndDate = xstrStartDate
			End If
		Case 3	'-- 月別データ
			xstrStartDate = apstrStartDate		'-- 開始日

			'-- ■設定による対象データの終了日制御
			'--	①表示項目4(月度累計表示)	：M_環境設定_売上_基本設定
			'--	②初期表示日付				：M_売上基本
			'--		①=0							⇒	月度終了日
			'--		①=1、表示の月度が②を含まない	⇒	月度終了日
			'--		①=1、表示の月度が②を含まない	⇒	初期表示日付
			apintYosanLblFlg = 0
			if apSettingTbl(13 , 0) = "0" then
				xstrEndDate = apstrEndDate
			else
				if apstrStartDate <= apstrInitialDisplayDate and apstrInitialDisplayDate <= apstrEndDate then
					xstrEndDate = apstrInitialDisplayDate
					apintYosanLblFlg = 1
				else
					xstrEndDate = apstrEndDate
				end if
			end if

		Case Else
			xstrStartDate = apstrStartDate
			xstrEndDate   = apstrEndDate
	End Select
	
	'SQL作成
	xSql = ""
	If xintMode = 0 Or xintMode = 3 Then
		xSql = xSql & "SELECT 表示項目1"
		xSql = xSql & "     , 表示項目2"
		xSql = xSql & "     , 表示項目3"
		xSql = xSql & "     , 表示項目4"
		xSql = xSql & "     , 基準比率1"
		xSql = xSql & "     , 基準比率2"
		xSql = xSql & "     , 基準比率3"
		xSql = xSql & "     , 基準比率4"
		xSql = xSql & "     , 売上日"
	Else
		xSql = xSql & "SELECT Round(表示項目1/実績日数, 0)"
		xSql = xSql & "     , Round(表示項目2/実績日数, 0)"
		If Trim(CStr(apSettingTbl(2, 0))) = "2" Then
			xSql = xSql & "     , Round(表示項目3/実績日数, 0)"
		Else
			xSql = xSql & "     , 表示項目3"
		End If
		xSql = xSql & "     , 表示項目4"
		xSql = xSql & "     , 基準比率1/実績日数"
		xSql = xSql & "     , 基準比率2/実績日数"
		If Trim(CStr(apSettingTbl(2, 0))) <> "2" Then
			xSql = xSql & "     , 基準比率3/実績日数"
		Else
			xSql = xSql & "     , 基準比率3"
		End If
		xSql = xSql & "     , 基準比率4"
	End If
	xSql = xSql & "  FROM ("
	'                      ▼▼▼▼▼▼▼▼ サブクエリ① ▼▼▼▼▼▼▼▼
	xSql = xSql & "SELECT 金額 AS 表示項目1"
	Select Case Trim(CStr(apSettingTbl(1, 0)))	'★表示項目2
		Case "1"	'組数
			xSql = xSql & "     , 組数 AS 表示項目2"
		Case Else	'客数
			xSql = xSql & "     , 客数 AS 表示項目2"
	End Select
	Select Case Trim(CStr(apSettingTbl(2, 0)))	'★表示項目3
		Case "1"	'組単価
			xSql = xSql & "     , Round((CASE WHEN 組数 <> 0 AND 実績日数 <> 0"
			xSql = xSql & "                   THEN 金額 / 組数"
			xSql = xSql & "                   ELSE 0"
			xSql = xSql & "               END ), 0)  AS 表示項目3"
		Case "2"	'客予算
			xSql = xSql & "     , 予算客数  AS 表示項目3"
		Case Else	'客単価
			xSql = xSql & "     , Round((CASE WHEN 客数 <> 0 AND 実績日数 <> 0"
			xSql = xSql & "                   THEN 金額 / 客数"
			xSql = xSql & "                   ELSE 0"
			xSql = xSql & "               END ), 0) AS 表示項目3"
	End Select
	Select Case Trim(CStr(apSettingTbl(3, 0)))	'★表示項目4
		Case "1"	'客数予算比
			xSql = xSql & "     , (CASE WHEN 予算客数 <> 0 AND 実績日数 <> 0"
			xSql = xSql & "             THEN 客数 / 予算客数"
			xSql = xSql & "             ELSE 0"
			xSql = xSql & "         END * 100) AS 表示項目4"
		Case Else	'予算比
			xSql = xSql & "     , (CASE WHEN 予算金額 <> 0 AND 実績日数 <> 0"
			xSql = xSql & "             THEN 金額 / 予算金額"
			xSql = xSql & "             ELSE 0"
			xSql = xSql & "         END * 100) AS 表示項目4"
	End Select
	xSql = xSql & "        , CASE WHEN 件数 >= 1 THEN 件数 ELSE 1 END AS 基準比率1"
	xSql = xSql & "        , CASE WHEN 件数 >= 1 THEN 件数 ELSE 1 END AS 基準比率2"
	If Trim(CStr(apSettingTbl(2, 0))) <> "2" Then
		xSql = xSql & "        , CASE WHEN 件数 >= 1 THEN 件数 ELSE 1 END AS 基準比率3"
	Else
		xSql = xSql & "        , 1 AS 基準比率3"
	End If
	xSql = xSql & "        , 1 AS 基準比率4"
	xSql = xSql & "        , 売上日"
	xSql = xSql & "        , 実績日数"
	xSql = xSql & "  FROM ("
	'                      ▽▽▽▽▽▽▽▽ サブクエリ② ▽▽▽▽▽▽▽▽
	Select Case xintMode
		Case 0		'日別の場合 ⇒ 売上日を取得

			xSql = xSql & "SELECT Sum(IsNull(A_日別売上予算F.客数, 0)) AS 予算客数"
			xSql = xSql & "     , Sum(IsNull(A_日別売上予算F.金額, 0)) AS 予算金額"
			Select Case Trim(CStr(apSettingTbl(0, 0)))	'★表示項目1
				Case "1"	'総売(税抜)
					xSql = xSql & "     , Sum(IsNull(A_日別売上F.総売上,0)) AS 金額"
				Case "2"	'純売(税込)
					xSql = xSql & "     , Sum(IsNull(A_日別売上F.純売上,0) + IsNull(A_日別売上F.消費税,0)) AS 金額"
				Case "3"	'純売(税抜)
					xSql = xSql & "     , Sum(IsNull(A_日別売上F.純売上,0)) AS 金額"
				Case Else	'総売(税込)
					xSql = xSql & "     , Sum(IsNull(A_日別売上F.総売上,0) + IsNull(A_日別売上F.消費税,0)) AS 金額"
			End Select
			xSql = xSql & "     , Sum(IsNull(A_日別売上F.客数,0)) AS 客数"
			xSql = xSql & "     , Sum(IsNull(A_日別売上F.組数,0)) AS 組数"
			xSql = xSql & "     , IsNull(A_日別売上F.売上日,A_日別売上予算F.売上日) AS 売上日"
			xSql = xSql & "     , 1 AS 実績日数"
			xSql = xSql & " 	,( "
			xSql = xSql & " 		SELECT 件数 FROM "
			xSql = xSql & " 		(	SELECT "
			xSql = xSql & " 				count( * ) AS 件数 "
			xSql = xSql & " 				,売上日 "
			xSql = xSql & " 			FROM " & cfGetJissekiDataSubQuery("A_日別売上F", xstrStartDate, xstrEndDate, apstrFcMode, apstrLogonKigyoCd, apstrLogonUserId, 0, apstrSelKigyoCd, apstrTenpoIndexCsv, "", True)
			xSql = xSql & "				WHERE A_日別売上F.売上日 BETWEEN '" & xstrStartDate & "' AND '" & xstrEndDate & "'"
			xSql = xSql & "				GROUP BY 売上日"
			xSql = xSql & "         ) WK_COUNT"
			xSql = xSql & " 		WHERE IsNull( A_日別売上F.売上日 , A_日別売上予算F.売上日 ) = WK_COUNT.売上日 "
			xSql = xSql & " 	) 件数				 "

			xSql = xSql & "  FROM " & cfGetJissekiDataSubQuery("A_日別売上F", xstrStartDate, xstrEndDate, apstrFcMode, apstrLogonKigyoCd, apstrLogonUserId, 0, apstrSelKigyoCd, apstrTenpoIndexCsv, "", True)
			xSql = xSql & "  FULL HASH JOIN"
			xSql = xSql & "       " & cfGetJissekiDataSubQuery("A_日別売上予算F", xstrStartDate, xstrEndDate, apstrFcMode, apstrLogonKigyoCd, apstrLogonUserId, 0, apstrSelKigyoCd, apstrTenpoIndexCsv, "", True)
			xSql = xSql & "    ON A_日別売上F.企業CD = A_日別売上予算F.企業CD"
			xSql = xSql & "   AND A_日別売上F.店舗CD = A_日別売上予算F.店舗CD"
			xSql = xSql & "   AND A_日別売上F.売上日 = A_日別売上予算F.売上日"
			xSql = xSql & " WHERE IsNull(A_日別売上F.売上日,A_日別売上予算F.売上日) BETWEEN '" & xstrStartDate & "' AND '" & xstrEndDate & "'"
			xSql = xSql & "   AND (A_日別売上F.売上日 IS NOT NULL OR (A_日別売上予算F.売上日 IS NOT NULL AND (A_日別売上予算F.金額<>0 OR A_日別売上予算F.客数<>0)))"
			xSql = xSql & "   AND IsNull(A_日別売上F.売上日,A_日別売上予算F.売上日) IN ("
			xSql = xSql & "       SELECT A_日別売上F.売上日"
			xSql = xSql & "         FROM " & cfGetJissekiDataSubQuery("A_日別売上F", xstrStartDate, xstrEndDate, apstrFcMode, apstrLogonKigyoCd, apstrLogonUserId, 0, apstrSelKigyoCd, apstrTenpoIndexCsv, "", True)
			xSql = xSql & "        WHERE A_日別売上F.売上日 BETWEEN '" & xstrStartDate & "' AND '" & xstrEndDate & "'"
			xSql = xSql & "       )"
			xSql = xSql & " GROUP BY"
			xSql = xSql & "       IsNull(A_日別売上F.売上日,A_日別売上予算F.売上日)"
			
		case 3	'月度累計の場合
			xSql = xSql & "SELECT Sum(WK_TBL1.予算客数) AS 予算客数"
			xSql = xSql & "     , Sum(WK_TBL1.予算金額) AS 予算金額"
			xSql = xSql & "     , Sum(WK_TBL1.金額) AS 金額"
			xSql = xSql & "     , Sum(WK_TBL1.客数) AS 客数"
			xSql = xSql & "     , Sum(WK_TBL1.組数) AS 組数"
			xSql = xSql & "     , '' AS 売上日"
			xSql = xSql & "     , 1 AS 実績日数"
			xSql = xSql & "     , Sum(WK_COUNT.件数) AS 件数"
			xSql = xSql & "  FROM (SELECT Sum(IsNull(A_日別売上予算F.客数, 0)) AS 予算客数"
			xSql = xSql & "             , Sum(IsNull(A_日別売上予算F.金額, 0)) AS 予算金額"
			Select Case Trim(CStr(apSettingTbl(0, 0)))	'★表示項目1
				Case "1"	'総売(税抜)
					xSql = xSql & "             , Sum(IsNull(A_日別売上F.総売上, 0)) AS 金額"
				Case "2"	'純売(税込)
					xSql = xSql & "             , Sum(IsNull(A_日別売上F.純売上, 0) + IsNull(A_日別売上F.消費税, 0)) AS 金額"
				Case "3"	'純売(税抜)
					xSql = xSql & "             , Sum(IsNull(A_日別売上F.純売上, 0)) AS 金額"
				Case Else	'総売(税込)
					xSql = xSql & "             , Sum(IsNull(A_日別売上F.総売上, 0) + IsNull(A_日別売上F.消費税, 0)) AS 金額"
			End Select
			xSql = xSql & "             , Sum(IsNull(A_日別売上F.客数, 0)) AS 客数"
			xSql = xSql & "             , Sum(IsNull(A_日別売上F.組数, 0)) AS 組数"
			xSql = xSql & "             , IsNull(A_日別売上F.売上日,A_日別売上予算F.売上日) AS 売上日"
			xSql = xSql & "          FROM " & cfGetJissekiDataSubQuery("A_日別売上F", xstrStartDate, xstrEndDate, apstrFcMode, apstrLogonKigyoCd, apstrLogonUserId, 0, apstrSelKigyoCd, apstrTenpoIndexCsv, "", True)
			xSql = xSql & "          FULL JOIN"
			xSql = xSql & "               " & cfGetJissekiDataSubQuery("A_日別売上予算F", xstrStartDate, xstrEndDate, apstrFcMode, apstrLogonKigyoCd, apstrLogonUserId, 0, apstrSelKigyoCd, apstrTenpoIndexCsv, "", True)
			xSql = xSql & "            ON A_日別売上F.企業CD = A_日別売上予算F.企業CD"
			xSql = xSql & "           AND A_日別売上F.店舗CD = A_日別売上予算F.店舗CD"
			xSql = xSql & "           AND A_日別売上F.売上日 = A_日別売上予算F.売上日"
			xSql = xSql & "         WHERE (A_日別売上F.売上日 BETWEEN '" & xstrStartDate & "' AND '" & xstrEndDate & "'"
			xSql = xSql & "            OR A_日別売上予算F.売上日 BETWEEN '" & xstrStartDate & "' AND '" & xstrEndDate & "')"
			xSql = xSql & "           AND (A_日別売上F.売上日 IS NOT NULL OR (A_日別売上予算F.売上日 IS NOT NULL AND (A_日別売上予算F.金額<>0 OR A_日別売上予算F.客数<>0)))"
			xSql = xSql & "         GROUP BY"
			xSql = xSql & "               IsNull(A_日別売上F.売上日,A_日別売上予算F.売上日)"
			xSql = xSql & "       ) WK_TBL1"
			xSql = xSql & "  LEFT JOIN ("
			xSql = xSql & "SELECT count(*) AS 件数"
			xSql = xSql & "     , 売上日"
			xSql = xSql & "  FROM " & cfGetJissekiDataSubQuery("A_日別売上F", xstrStartDate, xstrEndDate, apstrFcMode, apstrLogonKigyoCd, apstrLogonUserId, 0, apstrSelKigyoCd, apstrTenpoIndexCsv, "", True)
			xSql = xSql & " WHERE A_日別売上F.売上日 BETWEEN '" & xstrStartDate & "' AND '" & xstrEndDate & "'"
			xSql = xSql & " GROUP BY 売上日"
			xSql = xSql & "            ) WK_COUNT"
			xSql = xSql & "    ON WK_TBL1.売上日 = WK_COUNT.売上日"
			xSql = xSql & " WHERE EXISTS ("
			xSql = xSql & "       SELECT A_日別売上F.売上日"
			xSql = xSql & "         FROM " & cfGetJissekiDataSubQuery("A_日別売上F", xstrStartDate, xstrEndDate, apstrFcMode, apstrLogonKigyoCd, apstrLogonUserId, 0, apstrSelKigyoCd, apstrTenpoIndexCsv, "", True)
			xSql = xSql & "        WHERE A_日別売上F.売上日 BETWEEN '" & xstrStartDate & "' AND '" & xstrEndDate & "'"
			xSql = xSql & "              )"			
			
		Case Else	'週平均、曜日平均、月度累計の場合 ⇒ 実績存在日数を取得

			xSql = xSql & "SELECT Sum(予算客数) AS 予算客数"
			xSql = xSql & "     , Sum(予算金額) AS 予算金額"
			xSql = xSql & "     , Sum(金額) AS 金額"
			xSql = xSql & "     , Sum(客数) AS 客数"
			xSql = xSql & "     , Sum(組数) AS 組数"
			xSql = xSql & "     , '' AS 売上日"
			xSql = xSql & "     , Count(売上日) AS 実績日数"
			xSql = xSql & "     , Sum(件数) AS 件数"
			xSql = xSql & "  FROM (SELECT Sum(IsNull(A_日別売上予算F.客数, 0)) AS 予算客数"
			xSql = xSql & "             , Sum(IsNull(A_日別売上予算F.金額, 0)) AS 予算金額"
			Select Case Trim(CStr(apSettingTbl(0, 0)))	'★表示項目1
				Case "1"	'総売(税抜)
					xSql = xSql & "             , Sum(A_日別売上F.総売上) AS 金額"
				Case "2"	'純売(税込)
					xSql = xSql & "             , Sum(A_日別売上F.純売上 + A_日別売上F.消費税) AS 金額"
				Case "3"	'純売(税抜)
					xSql = xSql & "             , Sum(A_日別売上F.純売上) AS 金額"
				Case Else	'総売(税込)
					xSql = xSql & "             , Sum(A_日別売上F.総売上 + A_日別売上F.消費税) AS 金額"
			End Select
			xSql = xSql & "             , Sum(A_日別売上F.客数) AS 客数"
			xSql = xSql & "             , Sum(A_日別売上F.組数) AS 組数"
			xSql = xSql & "             , A_日別売上F.売上日"
			xSql = xSql & "             , Count(*) AS 件数"
			xSql = xSql & "          FROM " & cfGetJissekiDataSubQuery("A_日別売上F", xstrStartDate, xstrEndDate, apstrFcMode, apstrLogonKigyoCd, apstrLogonUserId, 0, apstrSelKigyoCd, apstrTenpoIndexCsv, "", True)
			xSql = xSql & "          LEFT JOIN"
			xSql = xSql & "               " & cfGetJissekiDataSubQuery("A_日別売上予算F", xstrStartDate, xstrEndDate, apstrFcMode, apstrLogonKigyoCd, apstrLogonUserId, 0, apstrSelKigyoCd, apstrTenpoIndexCsv, "", True)
			xSql = xSql & "            ON A_日別売上F.企業CD = A_日別売上予算F.企業CD"
			xSql = xSql & "           AND A_日別売上F.店舗CD = A_日別売上予算F.店舗CD"
			xSql = xSql & "           AND A_日別売上F.売上日 = A_日別売上予算F.売上日"
            
            xSql = xSql & "           INNER JOIN Z_年月日"
            xSql = xSql & "           ON A_日別売上F.売上日 = Z_年月日.年月日"

			xSql = xSql & "         WHERE A_日別売上F.売上日 BETWEEN '" & xstrStartDate & "' AND '" & xstrEndDate & "'"
			If xintMode = 2 Then
				xSql = xSql & "           AND  " 
                xSql = xSql & "           CASE Z_年月日.祝日祝前日区分 "
                xSql = xSql & "           WHEN 0 THEN Z_年月日.曜日区分" 
                xSql = xSql & "           WHEN 1 THEN " 
                '▼祝日・祝前日の分析曜日区分で抽出（0：考慮しない⇒該当日の曜日区分で抽出　0以外：設定有⇒設定した分析曜日区分で抽出）
                If CLng(apSettingTbl(15, 0)) = 0 Then   '★祝日売上分析曜日区分
                    xSql = xSql & "  Z_年月日.曜日区分" 
                Else
                    xSql = xSql & CLng(apSettingTbl(15, 0)) 
                End If
                xSql = xSql & "           WHEN 2 THEN " 
                If CLng(apSettingTbl(16, 0)) = 0 Then   '★祝前日売上分析曜日区分
                    xSql = xSql & "　Z_年月日.曜日区分" 
                Else
                    xSql = xSql & CLng(apSettingTbl(16, 0)) 
                End If
                xSql = xSql & "           WHEN 3 THEN " 
                If CLng(apSettingTbl(17, 0)) = 0 Then '★祝日かつ祝前日売上分析曜日区分
                    xSql = xSql & "　Z_年月日.曜日区分" 
                Else 
                    xSql = xSql & CLng(apSettingTbl(17, 0)) 
                End If
                xSql = xSql & "           END = " & xintCode			
			End If
			xSql = xSql & "         GROUP BY"
			xSql = xSql & "               A_日別売上F.売上日"
			xSql = xSql & "       ) WK_TBL1"

	End Select
	'                      △△△△△△△△ サブクエリ② △△△△△△△△
	xSql = xSql & "       ) WK_TBL2"
	xSql = xSql & "   WHERE 件数 > 0"
	'                      ▲▲▲▲▲▲▲▲ サブクエリ① ▲▲▲▲▲▲▲▲
	xSql = xSql & "       ) WK_TBL3"
	If xintMode = 0 Then
		xSql = xSql & " ORDER BY 売上日"
	End If
	
	'SQLを返却
	afGetSql_SelectUriageData = xSql
	
End Function
%>
	
<%
Sub asGetYosanSagaku()
'************************************************************************
'*  関数名		: Sub asGetYosanSagaku() 
'*  機能概要	: 実績と予算の差額を表示する
'*  引数		: 
'*  戻り値		: 差額(予算未達時はマイナス)
'*  備考		: 
'*  更新履歴	: Rev 11.5.6 新規作成 by 鈴木
'*  			: Rev 13.4.1 売上ﾎﾟｰﾀﾙ改修（予算達成表示、月度累計の予算比表示の選択機能追加） by 高木
'************************************************************************
	Dim xSql
	Dim xEndDate	'-- データ取得条件：売上日To
	
	apcurYosanSagaku = 0

	'-- ■設定による予算データの「対象日To」の制御
	if apintYosanLblFlg = 1 then
		xEndDate = apstrInitialDisplayDate	'-- 初期表示日付
	else	
		xEndDate = apstrEndDate				'-- 月度終了日
	end if
	
	'SQL作成
	xSql = ""
	Select Case apintBunsekiKingaku	'★分析金額
		Case 1	'総売(税抜)
			xSql = xSql & "SELECT Sum(IsNull(A_日別売上F.総売上, 0)) AS 金額"
		Case 2	'純売(税込)
			xSql = xSql & "SELECT Sum(IsNull(A_日別売上F.純売上, 0) + IsNull(A_日別売上F.消費税, 0)) AS 金額"
		Case 3	'純売(税抜)
			xSql = xSql & "SELECT Sum(IsNull(A_日別売上F.純売上, 0)) AS 金額"
		Case Else	'総売(税込)
			xSql = xSql & "SELECT Sum(IsNull(A_日別売上F.総売上, 0) + IsNull(A_日別売上F.消費税, 0)) AS 金額"
	End Select
	xSql = xSql & "     , COUNT(*) AS 件数"
	xSql = xSql & "  FROM " & cfGetJissekiDataSubQuery("A_日別売上F", apstrStartDate, xEndDate, apstrFcMode, apstrLogonKigyoCd, apstrLogonUserId, 0, apstrSelKigyoCd, apstrTenpoIndexCsv, "", True)
	xSql = xSql & " WHERE 売上日 BETWEEN '" & apstrStartDate & "' AND '" & xEndDate & "'"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, True)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "(meisai_Ajax_Calendar.asp):" & err.Description & "【SQL】" & xSql, "Error", "taf000")	
			Response.End()
		Case SQL_DATA_NONE
		Case SQL_SUCCESS
			If CCur(xTempTbl(1, 0)) > 0 Then
				apcurYosanSagaku = CCur(xTempTbl(0, 0))
			End If
	End Select
	
	'SQL作成
	xSql = ""
	xSql = xSql & "SELECT Sum(IsNull(A_日別売上予算F.金額, 0)) AS 予算金額"
	xSql = xSql & "     , COUNT(*) AS 件数"
	xSql = xSql & "  FROM " & cfGetJissekiDataSubQuery("A_日別売上予算F", apstrStartDate, xEndDate, apstrFcMode, apstrLogonKigyoCd, apstrLogonUserId, 0, apstrSelKigyoCd, apstrTenpoIndexCsv, "", True)
	xSql = xSql & " WHERE 売上日 BETWEEN '" & apstrStartDate & "' AND '" & xEndDate & "'"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, True)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "(meisai_Ajax_Calendar.asp):" & err.Description & "【SQL】" & xSql, "Error", "taf000")	
			Response.End()
		Case SQL_DATA_NONE
			apblnExistsYosanSagaku = False
		Case SQL_SUCCESS
			If CCur(xTempTbl(1, 0)) > 0 Then
				apblnExistsYosanSagaku = True
				apcurYosanSagaku = apcurYosanSagaku - CCur(xTempTbl(0, 0))
			Else
				apblnExistsYosanSagaku = False
			End If
	End Select
	
End Sub
%>

<%
Sub asGetHtml_DayBlock(xintAvgFlag, xintYoubi, xstrDate, xstrValue1, xstrValue2, xstrValue3, xstrValue4, xstrRate1, xstrRate2, xstrRate3, xstrRate4, xstrHoliday_BeforeHoliday_Kubun)
'************************************************************************
'*  関数名		: Sub asGetHtml_DayBlock() 
'*  機能概要	: カレンダ日付部のHTMLを出力する
'*  引数		: xintAvgFlag : 平均ﾌﾗｸﾞ(0:通常 1:平均ﾌﾞﾛｯｸ)
'*				: xintYoubi   : 曜日ｺｰﾄﾞ(0:平均 1:日 2:月 3:火 4:水 5:木 6:金 7:土 9:祝祭日)
'*				: xstrDate    : 日付(yyyy/mm/dd)
'*				: xstrValue1  : 表示1項目値
'*				: xstrValue2  : 表示2項目値
'*				: xstrValue3  : 表示3項目値
'*				: xstrValue4  : 表示4項目値
'*				: xstrRate1   : 比率1
'*				: xstrRate2   : 比率2
'*				: xstrRate3   : 比率3
'*				: xstrRate4   : 比率4
'*				: xstrHoliday_BeforeHoliday_Kubun: 祝日区分情報
'*  備考		: 
'*  更新履歴	: Rev 11.5.6 新規作成 by 鈴木
'*  更新履歴	: Rev 14.6.26 コメント入力アイコンを全日付に表示 by酒匂
'*				: Rev 18.8.6 No.18_035  売上カレンダーと売上比較分析の対象曜日に祝日項目の追加(s-831) by 松尾み
'************************************************************************
	Dim xstrClassName_Block
	Dim xstrClassName_Day
	Dim xstrClassName_Value1
	Dim xstrClassName_Value2
	Dim xstrClassName_Value3
	Dim xstrClassName_Value4
	Dim xcurKijyuValue
	Dim xstrImageFileName
	Dim xblnFlagAkamoji
	Dim xstrDay
	Dim xstrHoliday_BeforeHoliday_Kubun_Label

	'日付セルインデックスを進める
	xCellIndex = xCellIndex + 1
	
	'クラス名設定
	Select Case xintYoubi
		Case 1	'日曜
			xstrClassName_Block = "CalendarDayCell CalendarDayCellSunday"
			xstrClassName_Day   = "CalendarDayNumber CalendarDayNumberSunday"
		Case 7	'土曜
			xstrClassName_Block = "CalendarDayCell CalendarDayCellSaturday"
			xstrClassName_Day   = "CalendarDayNumber CalendarDayNumberSaturday"
		Case 9	'祝祭日
			xstrClassName_Block = "CalendarDayCell CalendarDayCellSunday"
			xstrClassName_Day   = "CalendarDayNumber CalendarDayNumberSunday"
		Case Else	'その他
			xstrClassName_Block = "CalendarDayCell"
			xstrClassName_Day   = "CalendarDayNumber"
	End Select
	If (xintAvgFlag = 0) And (xstrDate = "") Then
		xstrClassName_Block = "CalendarDayCell CalendarDayCellNone"
		xstrClassName_Day   = "CalendarDayNumber"
	End If
	If (xintAvgFlag = 1) And (xintYoubi = 0) Then
		xstrClassName_Block = xstrClassName_Block + " CalendarDayCellAvg CalendarDayCellAvgLine"
	End If
	xstrClassName_Value1 = "CalendarValueNormal"
	xstrClassName_Value2 = "CalendarValueNormal"
	xstrClassName_Value3 = "CalendarValueNormal"
	xstrClassName_Value4 = "CalendarValueNormal"
	
	'表示画像名取得(売上データが存在する場合のみ)
	If xstrValue1 <> "" Then
		'基準判断対象値をセット
		Select Case apSettingTbl(4 , 0)
			Case "1"
				xcurKijyuValue = CCur(FormatNumber((CCur(xstrValue1) / CCur(xstrRate1)), 2))
			Case "2"
				xcurKijyuValue = CCur(FormatNumber((CCur(xstrValue2) / CCur(xstrRate2)), 2))
			Case "3"
				xcurKijyuValue = CCur(FormatNumber((CCur(xstrValue3) / CCur(xstrRate3)), 2))
			Case "4"
				xcurKijyuValue = CCur(FormatNumber((CCur(xstrValue4) / CCur(xstrRate4)), 2))
		End Select
		'基準値と照らし合わせ
		xblnFlagAkamoji = False
		If xcurKijyuValue >= CCur(apSettingTbl(9, 0)) Then
			xstrImageFileName = apSettingTbl(5, 0)
		ElseIf xcurKijyuValue >= CCur(apSettingTbl(10, 0)) Then
			xstrImageFileName = apSettingTbl(6, 0)
		ElseIf xcurKijyuValue >= CCur(apSettingTbl(11, 0)) Then
			xstrImageFileName = apSettingTbl(7, 0)
			xblnFlagAkamoji = True
		Else
			xstrImageFileName = apSettingTbl(8, 0)
			xblnFlagAkamoji = True
		End If
		'赤文字クラスを設定
		If xblnFlagAkamoji = True Then
			Select Case apSettingTbl(4 , 0)
				Case "1"
					xstrClassName_Value1 = "CalendarValueRed"
				Case "2"
					xstrClassName_Value2 = "CalendarValueRed"
				Case "3"
					xstrClassName_Value3 = "CalendarValueRed"
				Case "4"
					xstrClassName_Value4 = "CalendarValueRed"
			End Select
		End If
	End If
	
	'日付文字列の取得
	If xstrDate = "" Then
		xstrDay = "&nbsp;"
	Else
		xstrDay = CStr(CInt(Right(apCalendar(1, xIdx), 2)))
	End If

    Select Case xstrHoliday_BeforeHoliday_Kubun
        Case "1"
            xstrHoliday_BeforeHoliday_Kubun_Label = "【祝】"
        Case "2"
            xstrHoliday_BeforeHoliday_Kubun_Label = "【祝前】"
        Case "3"
            If apSettingTbl(14, 0) = "1" Then
                xstrHoliday_BeforeHoliday_Kubun_Label = "【祝】"
            ElseIf apSettingTbl(14, 0) = "2" Then
                xstrHoliday_BeforeHoliday_Kubun_Label = "【祝前】"
            End If
        Case Else 
            xstrHoliday_BeforeHoliday_Kubun_Label = ""
    End Select
	
	If xstrValue1 <> "" Then
		'表示項目1の値を整形
		xstrValue1 = FormatNumber(Fix(CCur(xstrValue1)), 0)
		'表示項目2の値を整形
		Select Case Trim(CStr(apSettingTbl(1, 0)))
			Case "1"	'組数
				xstrValue2 = FormatNumber(Fix(CCur(xstrValue2)), 0) & "組"
			Case Else	'客数
				xstrValue2 = FormatNumber(Fix(CCur(xstrValue2)), 0) & "人"
		End Select
		'表示項目3の値を整形
		Select Case Trim(CStr(apSettingTbl(2, 0)))
			Case "1"	'組単価
				xstrValue3 = "@" & FormatNumber(Fix(CCur(xstrValue3)), 0)
			Case "2"	'客予算
				xstrValue3 = FormatNumber(Fix(CCur(xstrValue3)), 0) & "人"
			Case Else	'客単価
				xstrValue3 = "@" & FormatNumber(Fix(CCur(xstrValue3)), 0)
		End Select
		'表示項目4の値を整形
		Select Case Trim(CStr(apSettingTbl(3, 0)))
			Case "1"	'客数予算比
				xstrValue4 = FormatNumber(xstrValue4, 2) & "%"
			Case Else	'予算比
				xstrValue4 = FormatNumber(xstrValue4, 2) & "%"
		End Select
	End If
	
	If (apblnFlagSmartFhone = True) Then
%>
<tr>
	<%If (xstrDate <> "") Then%>
	<td rowspan="2" class="<%= xstrClassName_Block%>" style="width:30px;">
		<%If (xstrValue1 <> "") And (apSettingTbl(12, 0) <> "") And (InStr(apstrTenpoIndexCsv, ",") = 0) Then%>
		<span class="<%= xstrClassName_Day%> CalendarDayNumberLink" onclick="afMovePage('<%= apSettingTbl(12, 0)%>', '<%= xstrDate%>');"><%= xstrDay%></span>
		<%Else%>
		<span class="<%= xstrClassName_Day%>"><%= xstrDay%></span>
		<%End If%>
	</td>
	<td rowspan="2" class="<%= xstrClassName_Block%>" style="width:40px;">
		<span class="<%= xstrClassName_Day%>"><%= Left(WeekDayName(WeekDay(xstrDate)), 1)%></span><br>
        <span class=" CalendarDay_Holiday_BeforeHoliday_Kubun_Label"><% cwStr(xstrHoliday_BeforeHoliday_Kubun_Label) %></span>
	</td>
	<%Else%>
	<td rowspan="2" colspan="2" class="<%= xstrClassName_Block%>">
		<span class="<%= xstrClassName_Day%>"><%= CInt(Right(apstrGatsudo, 2))%>月度<br>累計</span>
	</td>
	<%End If%>
	<td rowspan="2" class="<%= xstrClassName_Block%>" style="width:40px;">
		<%If xstrImageFileName <> "" Then%>
		<img src="../taf000/images/<%= xstrImageFileName%>" class="CalendarKijyunImage">
		<%End If%>
	</td>
	<td class="<%= xstrClassName_Block%>">
		<%If xstrValue1 <> "" Then%>
		<span class="<%= xstrClassName_Value1%>"><%= xstrValue1%>円</span>&nbsp;&nbsp;<span class="<%= xstrClassName_Value4%>"><%= xstrValue4%></span>
		<%End If%>
	</td>
</tr>
<tr>
	<td class="<%= xstrClassName_Block%>">
		<table>
		<tr>
			<td style="width:20px; text-align:left;">
				<%If (xintAvgFlag = 0) And (InStr(apstrTenpoIndexCsv, ",") = 0) And Trim(xstrDate) <> "" Then 'And (xstrValue2 <> "") Then%>
					<% If Instr(apstrCommentList, Right(xstrDate,2)) = 0 Then%>
					<img src="../taf000/images/comment_not_exist.gif" class="CalendarCommentImage img_button" id="idCalendarCommentImage_<%= xCellIndex%>" onclick="afOpenCommentInputArea(<%= xCellIndex%>,'<%= xstrDate%>');" WIDTH="16" HEIGHT="15">
					<%Else%>
					<img src="../taf000/images/comment_exist.gif" class="CalendarCommentImage img_button" id="idCalendarCommentImage_<%= xCellIndex%>" onclick="afOpenCommentInputArea(<%= xCellIndex%>,'<%= xstrDate%>');" WIDTH="16" HEIGHT="15">				
					<%End If %>
				<%End If%>
			</td>
			<td style="width:*; text-align:center;">
				<%If xstrValue2 <> "" Then%>
				<span class="<%= xstrClassName_Value2%>"><%= xstrValue2%></span>/<span class="<%= xstrClassName_Value3%>"><%= xstrValue3%></span>
				<%End If%>
			</td>
			<td style="width:20px;">
			</td>
		</tr>
		</table>
	</td>
</tr>
<%
	Else
%>
<%If xstrValue1 <> "" Then%>
<td class="<%= xstrClassName_Block%>">
	<div style="position:relative; width:100%; height:100%">
		<%'基準画像 (機能リンク)%>
		<%If (xstrDate <> "") And (apSettingTbl(12, 0) <> "") Then%>
		<img src="../taf000/images/<%= xstrImageFileName%>" class="CalendarKijyunImage img_button CalendarLink" id="idCalendarLinkImage_<%= xCellIndex%>">
		<%Else%>
		<img src="../taf000/images/<%= xstrImageFileName%>" class="CalendarKijyunImage">
		<%End If%>
		<%'コメントアイコン%>
		<%If (xintAvgFlag = 0) And (InStr(apstrTenpoIndexCsv, ",") = 0) Then%>
			<% If Instr(apstrCommentList, Right(xstrDate,2)) = 0 Then%>
			<img src="../taf000/images/comment_not_exist.gif" class="CalendarCommentImage img_button" id="idCalendarCommentImage_<%= xCellIndex%>" WIDTH="16" HEIGHT="15">
			<% Else %>
			<img src="../taf000/images/comment_exist.gif" class="CalendarCommentImage img_button" id="idCalendarCommentImage_<%= xCellIndex%>" WIDTH="16" HEIGHT="15">
			<% End If %>
		<%End If%>
		<%'日付文字 (機能リンク)%>
        <span><% cwStr(xstrHoliday_BeforeHoliday_Kubun_Label) %></span>
		<%If (xstrDate <> "") And (apSettingTbl(12, 0) <> "") Then%>
		<span class="<%= xstrClassName_Day%> CalendarDayNumberLink CalendarLink" id="idCalendarLinkNumber_<%= xCellIndex%>"><%= xstrDay%></span>
		<%Else%>
		<span class="<%= xstrClassName_Day%>"><%= xstrDay%></span>
		<%End If%>
		<%'実績%>
		<br>
		<%If cfEqDeviceType(G_CON_DEVICE_PC) Then%>
		<div id="idCalendarCellInfo_<%= xCellIndex%>" onclick="afCalendarToolTipShow(<%= xCellIndex%>);" onmouseout="afCalendarToolTipHide();">
		<%Else%>
		<div id="idCalendarCellInfo_<%= xCellIndex%>">
		<%End If%>
		<span class="<%= xstrClassName_Value1%>"><%= xstrValue1%></span>
		<br><span class="<%= xstrClassName_Value2%>"><%= xstrValue2%></span>/<span class="<%= xstrClassName_Value3%>"><%= xstrValue3%></span>
		<br><span class="<%= xstrClassName_Value4%>"><%= xstrValue4%></span>
		<div>
	</div>
	<Input type="hidden" id="hidCalendarLinkUrl_<%= xCellIndex%>"  value="<%= apSettingTbl(12, 0)%>">
	<Input type="hidden" id="hidCalendarLinkDate_<%= xCellIndex%>" value="<%= xstrDate%>">
	<input type="hidden" id="hidCalenderLinkWeekDate_<%= xCellIndex %>" value="<%=xintYoubi %>">
</td>
<%Else%> 
<td class="<%= xstrClassName_Block%>">
	<div style="position:relative; width:100%; height:100%">
        <span><% cwStr(xstrHoliday_BeforeHoliday_Kubun_Label) %></span>
		<%'コメントアイコン%>
		<%If (xintAvgFlag = 0) And (InStr(apstrTenpoIndexCsv, ",") = 0) And Trim(xstrDate) <> "" Then%>
			<% If Instr(apstrCommentList, Right(xstrDate,2)) = 0 Then%>
			<img src="../taf000/images/comment_not_exist.gif" class="CalendarCommentImage img_button" id="idCalendarCommentImage_<%= xCellIndex%>" WIDTH="16" HEIGHT="15">
			<% Else %>
			<img src="../taf000/images/comment_exist.gif" class="CalendarCommentImage img_button" id="idCalendarCommentImage_<%= xCellIndex%>" WIDTH="16" HEIGHT="15">
			<% End If %>

		<%End If%>
	    <span class="<%= xstrClassName_Day%>"><%= xstrDay%></span>
	</div>
	<Input type="hidden" id="hidCalendarLinkDate_<%= xCellIndex%>" value="<%= xstrDate%>">
	<input type="hidden" id="hidCalenderLinkWeekDate_<%= xCellIndex %>" value="<%=xintYoubi %>">
</td>
<%End If%>
<%
	End If
	
End Sub
%>
<%
Sub asGetHtml_YoubiAvgHeader(ByVal xintYoubi)
'************************************************************************
'*  関数名		: Sub asGetHtml_YoubiAvgHeader() 
'*  機能概要	: カレンダ曜日平均ヘッダのHTMLを出力する
'*  引数		: xintYoubi   : 曜日ｺｰﾄﾞ(1:日 2:月 3:火 4:水 5:木 6:金 7:土) 
'*  戻り値		: 
'*  備考		: 
'*  更新履歴	: Rev 18.8.6 No.18_035  売上カレンダーと売上比較分析の対象曜日に祝日項目の追加(s-831) by 松尾み
'************************************************************************   
    Dim xstrYoubiLabel
    Dim xstrYoubiClass
    Dim xintShukujitsuSetteiLabelCount '0：該当曜日のみの平均（祝日、祝前日の平均設定無し） 1：該当曜日 + 「祝日」or「祝前日」の平均　2：該当曜日 + 「祝日」+「祝前日」の平均
    
    xstrYoubiLabel = ""
    xstrYoubiClass = ""
    xintShukujitsuSetteiLabelCount = 0

    Select Case xintYoubi
		Case 1	'日曜
			xstrYoubiLabel = "日曜"
            xstrYoubiClass = "CalendarHeaderWeekAvgSunday"
		Case 2	'月曜
			xstrYoubiLabel = "月曜"
		Case 3	'火曜
			xstrYoubiLabel = "火曜"
		Case 4	'水曜
			xstrYoubiLabel = "水曜"
        Case 5  '木曜
            xstrYoubiLabel = "木曜"
        Case 6  '金曜
            xstrYoubiLabel = "金曜"
        Case 7  '土曜
            xstrYoubiLabel = "土曜"
            xstrYoubiClass = "CalendarHeaderWeekAvgSaturday"
	End Select

    If xintYoubi = CLng(apSettingTbl(16, 0)) Then
        xstrYoubiLabel = xstrYoubiLabel + "・祝前日"
        xintShukujitsuSetteiLabelCount = xintShukujitsuSetteiLabelCount + 1
    End If
    If xintYoubi = Clng(apSettingTbl(15, 0)) Then
        xstrYoubiLabel = xstrYoubiLabel + "・祝日"
        xintShukujitsuSetteiLabelCount = xintShukujitsuSetteiLabelCount + 1
    End If 

    If xintShukujitsuSetteiLabelCount > 0 Then
        Select Case xintShukujitsuSetteiLabelCount
        Case 1
            xstrYoubiClass = xstrYoubiClass + " CalendarHeaderWeekAvg_Holiday_Or_BeforeHoliday"
        Case 2
            xstrYoubiClass = xstrYoubiClass + " CalendarHeaderWeekAvg_Holiday_And_BeforeHoliday"
        End Select
    End If
%>
<%If xintShukujitsuSetteiLabelCount > 0 Then%>
<td class="CalendarHeaderWeekAvg <% cwStr(xstrYoubiClass) %>"><% cwStr(xstrYoubiLabel) %><br>平均</td>
<%Else%>
<td class="CalendarHeaderWeekAvg <% cwStr(xstrYoubiClass) %>"><% cwStr(xstrYoubiLabel) %>平均</td>
<%End If%>
<% 
End Sub 
%>