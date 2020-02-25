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
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/common.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../common/multidevice.asp"-->
<!--#INCLUDE FILE="../tbf000/default_vbsfunction.asp"-->
<!--#INCLUDE FILE="../tbf000/default_const.asp"-->
<%
'************************************************************************
'*  ファイル名	: meisai_Ajax_Calendar.asp
'*  機能概要	: 勤怠ポータルのカレンダー表示を行う
'*  備考		:
'*  更新履歴	: Rev 12.9.4   新規作成　by 高木
'*				: Rev 14.10.14 includeの見直し　by 江崎
'*              : Rev 15.8.10  No15-035 店舗ごとに部署作成・時間表記対応 by 藤本
'*				: Rev 15.8.28 コメント入力改修 by 末永
'*              : Rev 18.7.5  No.17_001 勤怠大改修PJ_1次（s-682） by 吉村み
'*              : Rev 20.2.21 No.19_017  警告機能追加(s-939、s-1006) by 田中(瑞)
'************************************************************************
%>
<!-- Rev 18.7.5 meisai_Ajax_Calendar.asp -->
<%
    Const P_CON_JIKAN_HYOJI_10SHIN = 1      '時間表示方法(10進(99.99)表示)
    Const P_CON_JIKAN_HYOJI_60SHIN = 2      '時間表示方法(60進(00:00)表示)

	Dim xIdx
	Dim xIdx2
	Dim xSql
	Dim xTempDate
	Dim xTempCnt
	Dim xTempTbl()
	'日付セルのインデックス
	Dim xCellIndex

	Dim xString
	Dim xString2
	Dim xValue
	
	'『M_環境設定_勤怠_基本設定』のデータ保持用配列
	Dim apSettingCnt
	Dim apSettingTbl()
	'引継値格納変数
	Dim apstrLogonKigyoCd	'ログオン企業CD
	Dim apstrLogonKigyoType	'ログオン企業種別
	Dim apstrLogonUserId	'ログオンユーザID
	Dim apstrSelKigyoCd		'選択企業CD
	Dim apstrTenpoIndexCsv	'対象店舗インデックスのCSV
	Dim apstrFcMode			'FCモード
	Dim apstrGatsudo		'対象月度
	Dim apstrStartDate		'カレンダー開始年月日
	Dim apstrEndDate		'カレンダー終了年月日
	Dim apintKessanDay		'決算日
	Dim apintGatsudoFlag	'月度フラグ
	Dim apintShiftMonth		'シフト月数
	Dim apintBunsekiKingaku '分析金額
	Dim apblnFlagSmartFhone 'スマートフォンフラグ
	Dim apintJikanHyojiHouhou '時間表示方法
	
	Dim apstrPortal_SessionID
	Dim apstrDispItemNm1
	Dim apstrDispItemNm2
	Dim apstrKigyoCd
	Dim apstrSelKigyoCd_0
	Dim apstrSelTenpoCd_0
	
	Dim xParameterList

	Dim apstrCommentList
		
	'カレンダ配列
	' 列0  : 曜日(1:日 ～ 7:土, 9:祝祭日)
	' 列1  : 日付(yyyy/mm/dd)
	' 列2  : 表示項目1
	' 列3  : 表示項目2
	' 列4  : 表示項目3
	' 列5  : 表示項目4
	' 列6  : 祝祭日フラグ(1:祝祭日)
	Dim apCalendar()
	
	'週平均データ配列
	' 列0 : 週インデックス(1～...)
	' 列1 : 表示項目1
	' 列2 : 表示項目2
	' 列3 : 表示項目3
	' 列4 : 表示項目4
	Dim apWeekAvg()
	Dim apWeekCount		'週数
	
	'曜日平均データ配列
	' 列0 : 曜日(1:日 ～ 7:土)
	' 列1 : 表示項目1
	' 列2 : 表示項目2
	' 列3 : 表示項目3
	' 列4 : 表示項目4
	Dim apWeekDayAvg()
	
	'月度平均データ配列
	' 列0 : 表示項目1
	' 列1 : 表示項目2
	' 列2 : 表示項目3
	' 列3 : 表示項目4
	Dim apGatsudoAvg()
	
	'エラー・警告データ配列
	' 列0  : 日付(yyyy/mm/dd)
	' 列1  : ｴﾗｰ表示ﾌﾗｸﾞ（0：表示しない、1：表示する）
	' 列2  : 警告表示ﾌﾗｸﾞ（0：表示しない、1：表示する）
	Dim aparrErrorWaningTbl()
	Dim apstrWarningFlg			'-- 労働時間警告使用ﾌﾗｸﾞ

    Dim aplngKintaiUseKubun     '勤怠使用区分
	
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
    apintJikanHyojiHouhou = CInt(Trim(CStr(Request("hidJikanHyojiHouhou"))))
	'日付の整形
	If apintShiftMonth <> 0 Then
		apstrGatsudo   = Format(DateAdd("m", apintShiftMonth, apstrGatsudo & "/01"), "yyyy/mm")
	End If
	'月度開始/終了日を取得
	Call csGetGetudoDate(apstrGatsudo, apintKessanDay, apintGatsudoFlag, apstrStartDate, apstrEndDate)
	xCellIndex = 0
	

	apstrPortal_SessionID = Trim(CStr(Session("PROCID")))
	apstrKigyoCd = apstrSelKigyoCd
	if apstrKigyoCd = "0" then
		apstrKigyoCd = apstrLogonKigyoCd
	end if
	
	'-- 店舗選択時、企業CD・店舗CDを取得
	apstrSelKigyoCd_0 = 0
	apstrSelTenpoCd_0 = 0
	If (InStr(apstrTenpoIndexCsv, ",") = 0) Then
		if Not afGetKigyoCdFromTenpoIndex(apstrSelKigyoCd_0, apstrSelTenpoCd_0) then Response.End()
	end if
	
	'DB接続
	If cfConnectDatabase = False Then Response.End()
	
	'--------------------------------------------------------
	' カレンダー配列、エラー・警告データ配列作成
	'--------------------------------------------------------
	'最大マス数(7*6)のカレンダ配列を用意しておく
	Redim apCalendar(6, 41)
	Redim aparrErrorWaningTbl(2, 41)
	
	For xIdx = 0 To UBound(apCalendar, 2)
		'曜日をセット
		apCalendar(0, xIdx) = CStr((xIdx Mod 7) + 1)
	Next
	'用意した配列に売上日をセット
	xIdx = WeekDay(apstrStartDate)-1
	xTempDate = apstrStartDate
	Do While (xTempDate <= apstrEndDate)
		apCalendar(1, xIdx) = xTempDate
		aparrErrorWaningTbl(0, xIdx) = xTempDate
		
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
		Redim PreServe apCalendar(6, 34)
	Else
		'4週
		apWeekCount = 4
		Redim PreServe apCalendar(6, 27)
	End If
	
	Set xParameterList = New ParameterList
	
	'--------------------------------------------------------
	' 『M_環境設定_勤怠_基本設定』の設定値を取得
	'--------------------------------------------------------
	xSql = ""
	xSql = xSql & "SELECT 表示項目1"
	xSql = xSql & "     , 表示項目2"
	xSql = xSql & "     , 勤怠応援ｴﾗｰ画像"
	xSql = xSql & "     , 労働時間警告画像"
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
	xSql = xSql & "  FROM M_環境設定_勤怠_基本設定"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       MNT_環境設定_ﾎﾟｰﾀﾙ_遷移"
	xSql = xSql & "    ON M_環境設定_勤怠_基本設定.機能ID = MNT_環境設定_ﾎﾟｰﾀﾙ_遷移.機能ID"
	xSql = xSql & "   AND MNT_環境設定_ﾎﾟｰﾀﾙ_遷移.ｼｽﾃﾑID = " & SYS_PORTAL_ID_KINTAI
	xSql = xSql & " WHERE 企業CD IN (0, " & apstrLogonKigyoCd & ")"
	xSql = xSql & " ORDER BY 企業CD DESC"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, apSettingCnt, apSettingTbl, false)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "(meisai_Ajax_Calendar.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPortal_SessionID)	
			Response.End()
		Case SQL_DATA_NONE
			ReDim apSettingTbl(4, 0)
			apSettingTbl(0 , 0) = "1"
			apSettingTbl(1 , 0) = "2"
			apSettingTbl(2 , 0) = "error.gif"
			apSettingTbl(3 , 0) = "warning.gif"
			apSettingTbl(4 , 0) = ""
	End Select
	'遷移先URLが現在のデバイスで利用可能かどうかチェック
	If apSettingTbl(4, 0) <> "" Then
		xSql = ""
		xSql = xSql & "SELECT TOP 1 *"
		xSql = xSql & "  FROM M_ﾒﾆｭｰ定義"
		xSql = xSql & " WHERE LinkURL Like '%" & Replace(apSettingTbl(4, 0), "../", "") & "%'"
		If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
			xSql = xSql & "   AND ｽﾏｰﾄﾌｫﾝ起動区分 <> 9"
		ElseIf cfEqDeviceType(G_CON_DEVICE_TABLET) Then
			xSql = xSql & "   AND ﾀﾌﾞﾚｯﾄ起動区分 <> 9"
		Else
			xSql = xSql & "   AND PC起動区分 <> 9"
		End If
		'SQL実行
		Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, false)
			Case SQL_NG
				Call csOutputLogTxt(err.number, "(meisai_Ajax_Calendar.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPortal_SessionID)	
				Response.End()
			Case SQL_DATA_NONE
				'現在のデバイスでは利用不可
				apSettingTbl(4, 0) = ""
			Case SQL_SUCCESS
		End Select
	End If

	'-- 表示項目名取得
	for xIdx = 0 to 1
		xString	= ""
		xString2	= ""
	
		xSql = ""
		xSql = xSql & "SELECT"
		xSql = xSql & "     MNT_環境設定_勤怠_ｶﾚﾝﾀﾞｰ設定.表示項目名"
		xSql = xSql & " FROM"
		xSql = xSql & "		MNT_環境設定_勤怠_ｶﾚﾝﾀﾞｰ設定"
		xSql = xSql & "	WHERE"
		xSql = xSql & "		MNT_環境設定_勤怠_ｶﾚﾝﾀﾞｰ設定.項目ID = " & apSettingTbl(xIdx , 0)
		'SQL実行
		Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, false)
			Case SQL_NG
				Call csOutputLogTxt(err.number, "(meisai_Ajax_Calendar.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPortal_SessionID)	
				Response.End()
			Case SQL_DATA_NONE
				'-- ないはず
				xString = "不明"
			Case SQL_SUCCESS
				xString = xTempTbl(0, 0)
		End Select

		select case cint(apSettingTbl(xIdx , 0))
		case 7, 8, 9, 10, 11, 12
			select case cint(apSettingTbl(xIdx , 0))
			case 7, 8, 9
				xValue = 0
			case else
				xValue = 1
			end select
			
			xSql = ""
			xSql = xSql & "SELECT"
			xSql = xSql & "     M_部署上位.部署上位名称"
			xSql = xSql & " FROM"
			xSql = xSql & "		M_部署上位"
			xSql = xSql & "	WHERE"
			xSql = xSql & "			企業CD = " & apstrKigyoCd
			xSql = xSql & "		AND	部署上位CD = " & xValue
			'SQL実行
			Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, false)
				Case SQL_NG
					Call csOutputLogTxt(err.number, "(meisai_Ajax_Calendar.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPortal_SessionID)	
					Response.End()
				Case SQL_DATA_NONE
					if xValue = 0 then
						xString2 = "(ﾎｰﾙ)"
					else
						xString2 = "(ｷｯﾁﾝ)"
					end if
				Case SQL_SUCCESS
					xString2 = "(" & xTempTbl(0, 0) & ")"
			End Select
		end select

		if xIdx = 0 then
			apstrDispItemNm1 = xString & xString2
		else
			apstrDispItemNm2 = xString & xString2
		end if
	next
	
	'--------------------------------------------------------
	' コメント有無の取得
	'--------------------------------------------------------
	If InStr(apstrTenpoIndexCsv, ",") = 0 Then

		xSql = ""
		xSql = xSql & " SELECT RIGHT(売上日,2)"
		xSql = xSql & " FROM A_日別ｺﾒﾝﾄF"
        xSql = xSql & " INNER JOIN (" & cfGetSelectedTenpoSubQuery_Param(apstrFcMode, apstrLogonKigyoCd, apstrLogonUserId, 9, "", 0, apstrTenpoIndexCsv, xParameterList)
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
		
		Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "(meisai_Ajax_Calendar.asp)","tbf000", false)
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

	End If

	'--------------------------------------------------------
	' 祝祭日の取得
	'--------------------------------------------------------
	xSql = ""
	xSql = xSql & "SELECT 年月日"
	xSql = xSql & "  FROM M_祝祭日"
	xSql = xSql & " WHERE 年月日 BETWEEN '" & apstrStartDate & "' AND '" & apstrEndDate & "'"
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       年月日"
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, false)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "(meisai_Ajax_Calendar.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPortal_SessionID)	
			Response.End()
		Case SQL_SUCCESS
			'表示データをセット
			xIdx2 = 0
			For xIdx = 0 To UBound(apCalendar, 2)
				'年月日が一致する場合は祝祭日
				apCalendar(6, xIdx) = "0"
				If (apCalendar(1, xIdx) = Trim(CStr(xTempTbl(0, xIdx2)))) Then
					apCalendar(6, xIdx) = "1"
					'インデックスを進める
					If xIdx2 < UBound(xTempTbl, 2) Then
						xIdx2 = xIdx2 + 1
					End If
				End If
			Next
	End Select
	
	'--------------------------------------------------------
	' 勤怠使用区分取得
	'--------------------------------------------------------
    aplngKintaiUseKubun = P_CON_KINTAI_USE_KUBUN_BEFORE_2018
    If CLng(apstrSelKigyoCd_0) <> 0 Then
        '店舗が選択されている場合のみ、勤怠使用区分取得
        If Not afGetKintaiUseKubun(CLng(apstrSelKigyoCd_0), aplngKintaiUseKubun) Then
            Response.End()
        End If
    End If

	'--------------------------------------------------------
	' 日別のエラー・警告データ取得
	'--------------------------------------------------------
	If (InStr(apstrTenpoIndexCsv, ",") = 0) Then
		'-- 画像表示するかの設定取得
		apstrWarningFlg = 0

		xSql = ""
		xSql = xSql & "	SELECT TOP 1"
		xSql = xSql & "		労働時間警告使用ﾌﾗｸﾞ"
		xSql = xSql & "	FROM M_環境設定_勤怠_基本設定"
		xSql = xSql & " WHERE 企業CD IN (0, " & Trim(CStr(Session("wk_ComCd"))) & ")"
		xSql = xSql & " ORDER BY"
		xSql = xSql & "       企業CD DESC"
		Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, false)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "(meisai_Ajax_Calendar.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPortal_SessionID)	
			Response.End()
		Case SQL_DATA_NONE
			'-- 画像表示なし
		Case SQL_SUCCESS
			apstrWarningFlg = cstr(xTempTbl(0, 0))
		End Select

		'-- 画像表示データ取得
		xSql = afGetSql_SelectErrorWarningData(aplngKintaiUseKubun)
		Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, false)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "(meisai_Ajax_Calendar.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPortal_SessionID)	
			Response.End()
		Case SQL_SUCCESS
			'表示データをセット
			xIdx2 = 0
			For xIdx = 0 To UBound(aparrErrorWaningTbl, 2)
				'売上日が一致する場合はデータセット処理を行う
				If (aparrErrorWaningTbl(0, xIdx) = Trim(CStr(xTempTbl(0, xIdx2)))) Then
					'ｴﾗｰ・警告件数をセット
					aparrErrorWaningTbl(1, xIdx) = Trim(CStr(xTempTbl(1, xIdx2)))	'ｴﾗｰ件数
					aparrErrorWaningTbl(2, xIdx) = Trim(CStr(xTempTbl(2, xIdx2)))	'警告件数
					'インデックスを進める
					If xIdx2 < UBound(xTempTbl, 2) Then
						xIdx2 = xIdx2 + 1
					End If
				End If
			Next
		End Select

	End If


	'--------------------------------------------------------
	' 日別のデータ取得
	'--------------------------------------------------------
	xSql = afGetSql_SelectUriageData(0, 0, aplngKintaiUseKubun)
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, false)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "(meisai_Ajax_Calendar.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPortal_SessionID)	
			Response.End()
		Case SQL_SUCCESS
			'表示データをセット
			xIdx2 = 0
			For xIdx = 0 To UBound(apCalendar, 2)
				'売上日が一致する場合はデータセット処理を行う
				If (apCalendar(1, xIdx) = Trim(CStr(xTempTbl(4, xIdx2)))) Then
					'表示項目値をセット
					apCalendar(2, xIdx) = Trim(CStr(xTempTbl(0, xIdx2)))	'表示項目1
					apCalendar(3, xIdx) = Trim(CStr(xTempTbl(1, xIdx2)))	'表示項目2
					apCalendar(4, xIdx) = Trim(CStr(xTempTbl(2, xIdx2)))	'表示項目3
					apCalendar(5, xIdx) = Trim(CStr(xTempTbl(3, xIdx2)))	'表示項目4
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
		xSql = afGetSql_SelectUriageData(1, xIdx, aplngKintaiUseKubun)
		Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, false)
			Case SQL_NG
				Call csOutputLogTxt(err.number, "(meisai_Ajax_Calendar.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPortal_SessionID)	
				Response.End()
			Case SQL_DATA_NONE
				Redim Preserve apWeekAvg(4, xIdx-1)
				apWeekAvg(0, xIdx-1) = CStr(xIdx)
				apWeekAvg(1, xIdx-1) = ""
				apWeekAvg(2, xIdx-1) = ""
				apWeekAvg(3, xIdx-1) = ""
				apWeekAvg(4, xIdx-1) = ""
			Case SQL_SUCCESS
				Redim Preserve apWeekAvg(4, xIdx-1)
				apWeekAvg(0, xIdx-1) = CStr(xIdx)
				apWeekAvg(1, xIdx-1) = Trim(CStr(xTempTbl(0, 0)))
				apWeekAvg(2, xIdx-1) = Trim(CStr(xTempTbl(1, 0)))
				apWeekAvg(3, xIdx-1) = Trim(CStr(xTempTbl(2, 0)))
				apWeekAvg(4, xIdx-1) = Trim(CStr(xTempTbl(3, 0)))
		End Select
	Next
	
	
	'--------------------------------------------------------
	' 曜日別のデータ取得
	'--------------------------------------------------------
	Redim apWeekDayAvg(4, 6)
	For xIdx = 0 To 6
		xSql = afGetSql_SelectUriageData(2, xIdx+1, aplngKintaiUseKubun)
		Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, false)
			Case SQL_NG
				Call csOutputLogTxt(err.number, "(meisai_Ajax_Calendar.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPortal_SessionID)	
				Response.End()
			Case SQL_DATA_NONE
				apWeekDayAvg(0, xIdx) = CStr(xIdx+1)
				apWeekDayAvg(1, xIdx) = ""
				apWeekDayAvg(2, xIdx) = ""
				apWeekDayAvg(3, xIdx) = ""
				apWeekDayAvg(4, xIdx) = ""
			Case SQL_SUCCESS
				apWeekDayAvg(0, xIdx) = CStr(xIdx+1)
				apWeekDayAvg(1, xIdx) = Trim(CStr(xTempTbl(0, 0)))
				apWeekDayAvg(2, xIdx) = Trim(CStr(xTempTbl(1, 0)))
				apWeekDayAvg(3, xIdx) = Trim(CStr(xTempTbl(2, 0)))
				apWeekDayAvg(4, xIdx) = Trim(CStr(xTempTbl(3, 0)))
		End Select
	Next
	
	
	'--------------------------------------------------------
	' 月度別のデータ取得
	'--------------------------------------------------------
	Redim apGatsudoAvg(3, 0)
	xSql = afGetSql_SelectUriageData(3, 0, aplngKintaiUseKubun)
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, false)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "(meisai_Ajax_Calendar.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPortal_SessionID)	
			Response.End()
		Case SQL_DATA_NONE
			apGatsudoAvg(0, 0) = ""
			apGatsudoAvg(1, 0) = ""
			apGatsudoAvg(2, 0) = ""
			apGatsudoAvg(3, 0) = ""
		Case SQL_SUCCESS
			apGatsudoAvg(0, 0) = Trim(CStr(xTempTbl(0, 0)))
			apGatsudoAvg(1, 0) = Trim(CStr(xTempTbl(1, 0)))
			apGatsudoAvg(2, 0) = Trim(CStr(xTempTbl(2, 0)))
			apGatsudoAvg(3, 0) = Trim(CStr(xTempTbl(3, 0)))
	End Select
		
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
			<%
			'****** 月度ヘッダ ******
			%>
			<tr>
				<td colspan="4" id="idCalendarHeader" class="CalendarHeader">
					<img src="../tbf000/images/tb_arrow_left.gif" class="ShiftButtonPrev"  onclick="afLoadCalendar(<%= (apintShiftMonth-1)%>);" WIDTH="26" HEIGHT="25">
					<img src="../tbf000/images/tb_arrow_right.gif" class="ShiftButtonNext" onclick="afLoadCalendar(<%= (apintShiftMonth+1)%>);" WIDTH="26" HEIGHT="25">
					<select id="idCalendarHeaderY" class="CalendarHeaderSelect" onchange="afChangeCalendarHeader()">
						<% Call csMakeNumberList((Year(Now)-2), (Year(Now)+1), 4, Left(apstrGatsudo, 4), NULL) %>
					</select>年<select id="idCalendarHeaderM" class="CalendarHeaderSelect" onchange="afChangeCalendarHeader()">
						<% Call csMakeNumberList(1, 12, 2, Right(apstrGatsudo, 2), NULL) %>
					</select>月度
				</td>
			</tr>
			<%
			'日別ブロックを出力
			For xIdx = 0 To UBound(apCalendar, 2)
				If apCalendar(1, xIdx) <> "" Then
					If CInt(apCalendar(6, xIdx)) = 1 Then
						Call asGetHtml_DayBlock(0, 9, apCalendar(1, xIdx), apCalendar(2, xIdx), apCalendar(3, xIdx), apCalendar(4, xIdx), apCalendar(5, xIdx))
					Else
						Call asGetHtml_DayBlock(0, CInt(apCalendar(0, xIdx)), apCalendar(1, xIdx), apCalendar(2, xIdx), apCalendar(3, xIdx), apCalendar(4, xIdx), apCalendar(5, xIdx))
					End If
				End If
			Next
			'月度累計ブロックを出力
			Call asGetHtml_DayBlock(1, 0, "", apGatsudoAvg(0, 0), apGatsudoAvg(1, 0), apGatsudoAvg(2, 0), apGatsudoAvg(3, 0))
			
			'-- 表示項目説明欄
			If (InStr(apstrTenpoIndexCsv, ",") = 0) Then
				
Dim xClass
				'-- iPhone
				If cfEqDeviceType(G_CON_DEVICE_IPHONE) Then
					xClass = "CalendarItemDescription_for_iPhone"
				end if
				'-- AndroidPhone
				If cfEqDeviceType(G_CON_DEVICE_ANDROID_PHONE) Then
					xClass = "CalendarItemDescription_for_AndroidPhone"
				end if
			%>
				<table>
					<tr>
						<td>
							<span class="<%= xClass %>">上段：<%= apstrDispItemNm1 %></span>
						</td>
					</tr>
					<tr>
						<td>
							<span class="<%= xClass %>">下段：<%= apstrDispItemNm2 %></span>
						</td>
					</tr>
				</table>
			<%
			end if
			%>
		</table>
	<%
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
			<%
			'****** 月度ヘッダ ******
			%>
			<tr>
				<td colspan="8" id="idCalendarHeader">
					<img src="../tbf000/images/tb_arrow_left.gif" class="ShiftButtonPrev img_button" alt="前の月度へ" WIDTH="26" HEIGHT="25">
					<img src="../tbf000/images/tb_arrow_right.gif" class="ShiftButtonNext img_button" alt="次の月度へ" WIDTH="26" HEIGHT="25">
					<select id="idCalendarHeaderY" class="CalendarHeaderSelect" onchange="afChangeCalendarHeader()">
						<% Call csMakeNumberList((Year(Now)-2), (Year(Now)+1), 4, Left(apstrGatsudo, 4), NULL) %>
					</select>年<select id="idCalendarHeaderM" class="CalendarHeaderSelect" onchange="afChangeCalendarHeader()">
						<% Call csMakeNumberList(1, 12, 2, Right(apstrGatsudo, 2), NULL) %>
					</select>月度
				</td>
			</tr>
			<input type="hidden" id="hidCalendarHeaderPrevShiftMonth" value="<%= (apintShiftMonth-1)%>">
			<input type="hidden" id="hidCalendarHeaderNextShiftMonth" value="<%= (apintShiftMonth+1)%>">
			<%
			'****** 曜日ヘッダ ******
			%>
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
			<%
			'****** 日別ブロック ******
			For xIdx = 0 To UBound(apCalendar, 2)
					
				'週開始判断 - 日曜の場合新たな週の開始
				If apCalendar(0, xIdx) = "1" Then
				%>
					<tr>
				<%
				End If
				
				'日別ﾌﾞﾛｯｸの出力
				If CInt(apCalendar(6, xIdx)) = 1 Then
					Call asGetHtml_DayBlock(0, 9, apCalendar(1, xIdx), apCalendar(2, xIdx), apCalendar(3, xIdx), apCalendar(4, xIdx), apCalendar(5, xIdx))
				Else
					Call asGetHtml_DayBlock(0, CInt(apCalendar(0, xIdx)), apCalendar(1, xIdx), apCalendar(2, xIdx), apCalendar(3, xIdx), apCalendar(4, xIdx), apCalendar(5, xIdx))
				End If
				
				'週終了判断 - 土曜の場合週の終了
				If apCalendar(0, xIdx) = "7" Then
					'週平均ﾌﾞﾛｯｸの出力
					Call asGetHtml_DayBlock(1, 0, "", apWeekAvg(1, Fix(xIdx/7)), apWeekAvg(2, Fix(xIdx/7)), apWeekAvg(3, Fix(xIdx/7)), apWeekAvg(4, Fix(xIdx/7)))
					%>
						</tr>
					<%
				End If
					
			Next
			
			'****** 曜日平均ヘッダ ******
			%>
			<tr>
				<td class="CalendarHeaderWeekAvg CalendarHeaderWeekAvgSunday">日曜平均</td>
				<td class="CalendarHeaderWeekAvg">月曜平均</td>
				<td class="CalendarHeaderWeekAvg">火曜平均</td>
				<td class="CalendarHeaderWeekAvg">水曜平均</td>
				<td class="CalendarHeaderWeekAvg">木曜平均</td>
				<td class="CalendarHeaderWeekAvg">金曜平均</td>
				<td class="CalendarHeaderWeekAvg CalendarHeaderWeekAvgSaturday">土曜平均</td>
				<td class="CalendarHeaderWeekAvg CalendarDayCellAvgLine"><%= CInt(Right(apstrGatsudo, 2))%>月度累計</td>
			</tr>
			<%
			'****** 曜日平均ブロック ******
			%>
			<tr>
				<%
				'曜日平均ブロックを出力
				For xIdx = 0 To 6
					Call asGetHtml_DayBlock(1, (xIdx+1), "", apWeekDayAvg(1, xIdx), apWeekDayAvg(2, xIdx), apWeekDayAvg(3, xIdx), apWeekDayAvg(4, xIdx))
				Next
				'月度累計ブロックを出力
				Call asGetHtml_DayBlock(1, 0, "", apGatsudoAvg(0, 0), apGatsudoAvg(1, 0), apGatsudoAvg(2, 0), apGatsudoAvg(3, 0))
				%>
			</tr>
		</table>
		<%
		'-- 表示項目説明欄
		If (InStr(apstrTenpoIndexCsv, ",") = 0) Then
		%>
			<table>
				<tr>
					<td>
						上段：<%= apstrDispItemNm1 %>
					</td>
				</tr>
				<tr>
					<td>
						下段：<%= apstrDispItemNm2 %>
					</td>
				</tr>
			</table>
		<%
		end if
		
		'カレンダーツールチップ(カレンダ内の数値を右クリックで表示)
		%>
		<div id="idCalendarToolTip"></div>
		
		<input type="hidden" id="hidSelKigyoCd_0" name="hidSelKigyoCd_0" value="<%= apstrSelKigyoCd_0 %>">
		<input type="hidden" id="hidSelTenpoCd_0" name="hidSelTenpoCd_0" value="<%= apstrSelTenpoCd_0 %>">
	<%
	End If
	
		'DB接続解除
	Call cfCloseDatabase

	%>

<%
Function afGetKigyoCdFromTenpoIndex(rKigyoCD, rTenpoCD)
'************************************************************************
'*  関数名　　: Function afGetKigyoCdFromTenpoIndex()
'*  機能概要　: 店舗INDEXから企業CDの取得
'*  引数　　　: rKigyoCD	: 取得の企業CD
'*		　　　: rTenpoCD	: 取得の店舗CD
'*  戻り値　　: True:成功 / False:失敗
'*  備考　　　: 
'*  更新履歴	: Rev 12.9.4 新規作成 by 高木
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()
Dim xIdx

	afGetKigyoCdFromTenpoIndex = False
	
	xSql = ""
	xSql = xSql & "SELECT 企業CD"
	xSql = xSql & "      ,店舗CD"
	xSql = xSql & "  FROM (" & cfGetSelectedTenpoSubQuery(apstrFcMode, apstrLogonKigyoCd, apstrLogonUserId, 9, "", apstrSelKigyoCd, apstrTenpoIndexCsv)
	xSql = xSql & "       ) WK_選択店舗"
	'店舗CDﾃﾞｰﾀ取得
	Select Case cfMkArraySearchData(xSql, xCnt, xData, True)
	Case SQL_NG
	'ｴﾗｰ
		Call csOutputLogTxt(err.number, "afGetKigyoCdFromTenpoIndex(meisai_Ajax_Calendar.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))	
		Exit Function
	Case SQL_DATA_NONE
		Exit Function
	End Select
		
	rKigyoCD = xData(0,0)
	rTenpoCD = xData(1,0)
	
	afGetKigyoCdFromTenpoIndex = True

End Function
%>
	
<%
Function afGetSql_SelectErrorWarningData(vlngKintaiUseKubun)
'************************************************************************
'*  関数名		: Function afGetSql_SelectErrorWarningData() 
'*  機能概要	: 勤怠・応援エラーデータ、警告データ取得用のSQLを生成する
'*  引数		: vlngKintaiUseKubun : 勤怠使用区分
'*  戻り値		: SQL文字列
'*  備考		: 
'*  更新履歴	: Rev 12.9.4 新規作成　by 高木
'*              : Rev 18.7.5 No.17_001 勤怠大改修PJ_1次（s-682） by 吉村み
'*              : Rev 20.2.21 No.19_017  警告機能追加(s-939、s-1006) by 田中(瑞)
'************************************************************************
Dim xSql

	xSql = ""
	xSql = xSql & " SELECT"
	xSql = xSql & "     ISNULL(ｴﾗｰTBL.年月日, 警告TBL.年月日) 年月日"
	xSql = xSql & "     ,ISNULL(ｴﾗｰ件数, 0) ｴﾗｰ件数"
	xSql = xSql & "     ,ISNULL(警告件数, 0) 警告件数"
	'-- FROM
	xSql = xSql & " FROM"
	xSql = xSql & "     ("
	xSql = xSql & "         SELECT"
	xSql = xSql & "             企業CD"
	xSql = xSql & "             ,年月日"
	xSql = xSql & "             ,店舗CD"
	xSql = xSql & "             ,SUM(勤怠ｴﾗｰ件数) + SUM(勤怠応援者ｴﾗｰ件数) + SUM(応援元ｴﾗｰ件数) + SUM(応援先ｴﾗｰ件数) ｴﾗｰ件数"
	xSql = xSql & "         FROM"
	xSql = xSql & "             L_企業ｴﾗｰﾃﾞｰﾀ WITH(NOLOCK)"
	xSql = xSql & "         GROUP BY"
	xSql = xSql & "             企業CD"
	xSql = xSql & "             ,年月日"
	xSql = xSql & "             ,店舗CD"
	'-- JOIN
	xSql = xSql & "     ) ｴﾗｰTBL"
	xSql = xSql & " FULL OUTER JOIN"
	xSql = xSql & "     ("
	xSql = xSql & "         SELECT"
	xSql = xSql & "             ISNULL( TMP_警告状態_勤怠.企業CD , TMP_警告状態_ｼﾌﾄ.企業CD ) 企業CD"
	xSql = xSql & "             ,ISNULL( TMP_警告状態_勤怠.年月日 , TMP_警告状態_ｼﾌﾄ.年月日 ) 年月日"
	xSql = xSql & "             ,ISNULL( TMP_警告状態_勤怠.店舗CD , TMP_警告状態_ｼﾌﾄ.店舗CD ) 店舗CD"
	xSql = xSql & "             ,COUNT( TMP_警告状態_勤怠.警告CD ) + COUNT( TMP_警告状態_ｼﾌﾄ.警告CD ) 警告件数"

	If CStr(vlngKintaiUseKubun) = P_CON_KINTAI_USE_KUBUN_AFTER_2018 Then
	'勤怠使用区分：勤怠2018移行済みの場合
	xSql = xSql & "         FROM B_警告状態_勤怠実績 AS TMP_警告状態_勤怠 WITH(NOLOCK)" 
    Else
	xSql = xSql & "         FROM B_警告状態_勤怠 AS TMP_警告状態_勤怠 WITH(NOLOCK)"
	End If
	
	xSql = xSql & "         FULL OUTER JOIN"
	xSql = xSql & "				("
	xSql = xSql & "					SELECT * "

	If CStr(vlngKintaiUseKubun) = P_CON_KINTAI_USE_KUBUN_AFTER_2018 Then
	'勤怠使用区分：勤怠2018移行済みの場合
	xSql = xSql & "          FROM E_警告状態_シフト実績 WITH(NOLOCK)"
    Else
	xSql = xSql & "          FROM E_警告状態_シフト WITH(NOLOCK)"
	End If

	xSql = xSql & "				WHERE 年月日 >= '" & Left(cfSetDatetime(), 10) & "'"
	xSql = xSql & "             ) TMP_警告状態_ｼﾌﾄ"
	xSql = xSql & "         ON"
	xSql = xSql & "             TMP_警告状態_勤怠.企業CD = TMP_警告状態_ｼﾌﾄ.企業CD"
	xSql = xSql & "         AND TMP_警告状態_勤怠.年月日 = TMP_警告状態_ｼﾌﾄ.年月日"
	xSql = xSql & "         AND TMP_警告状態_勤怠.店舗CD = TMP_警告状態_ｼﾌﾄ.店舗CD"
	xSql = xSql & "         GROUP BY"
	xSql = xSql & "             ISNULL( TMP_警告状態_勤怠.企業CD , TMP_警告状態_ｼﾌﾄ.企業CD )"
	xSql = xSql & "             ,ISNULL( TMP_警告状態_勤怠.年月日 , TMP_警告状態_ｼﾌﾄ.年月日 )"
	xSql = xSql & "             ,ISNULL( TMP_警告状態_勤怠.店舗CD , TMP_警告状態_ｼﾌﾄ.店舗CD )"
	xSql = xSql & "     ) 警告TBL"
	xSql = xSql & " ON"
	xSql = xSql & "     ｴﾗｰTBL.企業CD = 警告TBL.企業CD"
	xSql = xSql & " AND ｴﾗｰTBL.年月日 = 警告TBL.年月日"
	xSql = xSql & " AND ｴﾗｰTBL.店舗CD = 警告TBL.店舗CD"
	'-- WHERE
	xSql = xSql & " WHERE"
	xSql = xSql & "         ISNULL(ｴﾗｰTBL.企業CD, 警告TBL.企業CD) = " & apstrSelKigyoCd_0
	xSql = xSql & "     AND ISNULL(ｴﾗｰTBL.年月日, 警告TBL.年月日) BETWEEN '" & apstrStartDate &"' AND '" & apstrEndDate & "'"
	xSql = xSql & "     AND ISNULL(ｴﾗｰTBL.店舗CD, 警告TBL.店舗CD) = " & apstrSelTenpoCd_0
	'-- ORDER BY
	xSql = xSql & " ORDER BY 年月日 "

	'SQLを返却
	afGetSql_SelectErrorWarningData = xSql

End Function
%>

<%
Function afGetSql_SelectUriageData(xintMode, xintCode, vlngKintaiUseKubun)
'************************************************************************
'*  関数名		: Function afGetSql_SelectUriageData() 
'*  機能概要	: 売上データ取得用のSQLを生成する
'*  引数		: xintMode           : モード(0:日別 1:週平均 2:曜日平均 3:月累計)
'*				: xintCode           : コード(週平均モードの場合何週目か、曜日平均モードの場合曜日コード)
'*				: vlngKintaiUseKubun : 勤怠使用区分
'*  戻り値		: SQL文字列
'*  備考		: 
'*  更新履歴	: Rev 12.9.4 新規作成　by 高木
'*              : Rev 18.7.5 No.17_001 勤怠大改修PJ_1次（s-682） by 吉村み
'************************************************************************
Dim xIdx
Dim xSql
Dim xstrStartDate
Dim xstrEndDate
	
Dim xStr
Dim xVal
Dim xItemID
Dim xDispItem1SQL
Dim xDispItem2SQL
	
	'開始日、終了日を取得
	Select Case xintMode
		Case 1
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

		xSql = xSql & "     , 年月日"
	Else
		xSql = xSql & "SELECT Round(表示項目1/実績日数, 2)"
		xSql = xSql & "     , Round(表示項目2/実績日数, 2)"
		xSql = xSql & "     , Round(表示項目3/実績日数, 2)"
		xSql = xSql & "     , Round(表示項目4/実績日数, 2)"
	End If
	xSql = xSql & "  FROM ("
	'                      ▼▼▼▼▼▼▼▼ サブクエリ① ▼▼▼▼▼▼▼▼
	xSql = xSql & "SELECT  表示項目1"
	xSql = xSql & "     , 表示項目2"
	xSql = xSql & "     , 表示項目3"
	xSql = xSql & "     , 表示項目4"
	xSql = xSql & "     , 年月日"
	xSql = xSql & "     , 実績日数"
	xSql = xSql & "  FROM ("
	'                      ▽▽▽▽▽▽▽▽ サブクエリ② ▽▽▽▽▽▽▽▽

	'■表示項目1、2のデータ取得SQL生成（項目IDにて）
	for xIdx = 1 to 2
		xStr	= ""
		xItemID = Cint(apSettingTbl(xIdx - 1 , 0))
		
		select case xItemID
		case 1, 7, 10

			xStr = xStr & " LEFT JOIN"
			xStr = xStr & "		(SELECT"
			xStr = xStr & "			SUM(人数) 表示項目" & (2 * xIdx - 1)
			xStr = xStr & "			,SUM(実労働時間) 表示項目" & (2 * xIdx)
			xStr = xStr & "			,年月日"
			xStr = xStr & "		FROM"
			xStr = xStr & "			" & cfGetJissekiDataSubQuery("B_日別実働時間F", apstrStartDate, apstrEndDate, apstrFcMode, apstrLogonKigyoCd, apstrLogonUserId, 9, apstrSelKigyoCd, apstrTenpoIndexCsv, "", false)
			xStr = xStr & "		WHERE"
			xStr = xStr & "				年月日 BETWEEN '" & xstrStartDate & "' AND '" & xstrEndDate & "'"
			select case xItemID
			case 7, 10
				'-- 部署上位CD条件追加
				select case xItemID
				case 7
					xVal = 0
				case else
					xVal = 1
				end select
				xStr = xStr & "		AND"
				xStr = xStr & "			(SELECT 部署上位CD FROM M_部署 WITH(NOLOCK)"
				xStr = xStr & "			 WHERE	B_日別実働時間F.企業CD = M_部署.企業CD"
				xStr = xStr & "				AND B_日別実働時間F.部署CD = M_部署.部署CD"
				xStr = xStr & "			) = " & xVal
			end select
			xStr = xStr & "     GROUP BY"
			xStr = xStr & "				年月日"
			xStr = xStr & "     ) Item" & xIdx
			xStr = xStr & "	ON	Z_年月日.年月日 = Item" & xIdx & ".年月日"
			xStr = xStr & "	AND	(表示項目" & (2 * xIdx - 1) & " > 0 or 表示項目" & (2 * xIdx) & " > 0)"

		case 3, 4
		
			xStr = xStr & " LEFT JOIN"
			xStr = xStr & "		(SELECT"
			xStr = xStr & "			COUNT(TMP_応援F.社員CD) 表示項目" & (2 * xIdx - 1)
			xStr = xStr & "			,SUM(TMP_応援F.実労働時間) 表示項目" & (2 * xIdx)
			xStr = xStr & "			,年月日"
			xStr = xStr & "		FROM"
			xStr = xStr & "			(SELECT"
			xStr = xStr & "				企業CD, 年月日, 社員CD, 店舗CD, SUM(実労働時間) 実労働時間"
            If CStr(vlngKintaiUseKubun) = P_CON_KINTAI_USE_KUBUN_AFTER_2018 Then
                '勤怠使用区分：勤怠2018移行済みの場合
                xStr = xStr & " FROM B_応援実績F AS TMP_応援F WITH(NOLOCK)"
            Else
                xStr = xStr & " FROM B_応援F AS TMP_応援F WITH(NOLOCK)"
            End If
			xStr = xStr & "			WHERE"
			xStr = xStr & "					TMP_応援F.企業CD = " & apstrSelKigyoCd_0
			xStr = xStr & "				AND	TMP_応援F.年月日 BETWEEN '" & xstrStartDate & "' AND '" & xstrEndDate & "'"
			select case xItemID
			case 3
				xStr = xStr & "			AND	TMP_応援F.店舗CD = " & apstrSelTenpoCd_0
				xVal = " <> "
			case else
				xStr = xStr & "			AND	TMP_応援F.店舗CD <> " & apstrSelTenpoCd_0
				xVal = " = "
			end select
			xStr = xStr & "				AND	TMP_応援F.実労働時間 > 0"
			xStr = xStr & "			GROUP BY"
			xStr = xStr & "					企業CD, 年月日, 社員CD, 店舗CD"
			
			xStr = xStr & "			) TMP_応援F"
			xStr = xStr & "		LEFT JOIN"
			xStr = xStr & "			M_社員 WITH(NOLOCK)"
			xStr = xStr & "		ON	TMP_応援F.企業CD = M_社員.企業CD"
			xStr = xStr & "		AND	TMP_応援F.社員CD = M_社員.社員CD"
			xStr = xStr & "		WHERE"
			xStr = xStr & "			(CASE WHEN M_社員.新店舗開始日 <= TMP_応援F.年月日 THEN M_社員.新店舗CD ELSE M_社員.店舗CD END)" & xVal & apstrSelTenpoCd_0
			xStr = xStr & "     GROUP BY"
			xStr = xStr & "				TMP_応援F.年月日"
			xStr = xStr & "     ) Item" & xIdx
			xStr = xStr & "	ON	Z_年月日.年月日 = Item" & xIdx & ".年月日"
			xStr = xStr & "	AND	(表示項目" & (2 * xIdx - 1) & " > 0 or 表示項目" & (2 * xIdx) & " > 0)"

		case 2, 8, 11

			xStr = xStr & " LEFT JOIN"
			xStr = xStr & " ("
			xStr = xStr & "     SELECT "
			select case xItemID
			case 8, 11
				xStr = xStr & "			ISNULL(Item1_2.実労働時間, 0) 表示項目" & (2 * xIdx - 1)
				xStr = xStr & "     	,CASE WHEN (Item1_2.実労働時間 IS NULL) THEN"
				xStr = xStr & "     	        0"
				xStr = xStr & "     	    ELSE"
				xStr = xStr & "     	        Item1_1.金額/Item1_2.実労働時間"
				xStr = xStr & "     	    END 表示項目" & (2 * xIdx)

			case else
				xStr = xStr & "     	CASE WHEN (Item1_2.実労働時間 IS NULL) THEN"
				xStr = xStr & "     	        0"
				xStr = xStr & "     	    ELSE"
				xStr = xStr & "     	        Item1_1.金額/Item1_2.実労働時間"
				xStr = xStr & "     	    END 表示項目" & (2 * xIdx - 1)

				xStr = xStr & "			,0 表示項目" & (2 * xIdx)
			end select
			xStr = xStr & "         , CASE WHEN Item1_1.年月日 IS NULL THEN Item1_2.年月日 ELSE Item1_1.年月日 END 年月日"
			xStr = xStr & "     FROM"
			xStr = xStr & "         (SELECT"
			xStr = xStr & "             CASE"
			xStr = xStr & "                 WHEN 分析金額 = 1 THEN SUM(総売上)"
			xStr = xStr & "                 WHEN 分析金額 = 2 THEN SUM(純売上 + 消費税)"
			xStr = xStr & "                 WHEN 分析金額 = 3 THEN SUM(純売上)"
			xStr = xStr & "                 ELSE SUM(総売上 + 消費税)"
			xStr = xStr & "             END 金額"
			Select Case xintMode
			Case 3
			'-- 月度
				xStr = xStr & "			,'" & apstrStartDate & "' 年月日"
			case else
				xStr = xStr & "			,売上日 年月日"
			end select
			xStr = xStr & "         FROM"
			xStr = xStr & "				" & cfGetJissekiDataSubQuery("A_日別売上F", apstrStartDate, apstrEndDate, apstrFcMode, apstrLogonKigyoCd, apstrLogonUserId, 9, apstrSelKigyoCd, apstrTenpoIndexCsv, "", false)
			xStr = xStr & "         LEFT JOIN"
			xStr = xStr & "             M_売上基本 WITH(NOLOCK)"
			xStr = xStr & "         ON	A_日別売上F.企業CD = M_売上基本.企業CD"
			xStr = xStr & "         WHERE"
			xStr = xStr & "                 A_日別売上F.売上日 BETWEEN '" & xstrStartDate & "' AND '" & xstrEndDate & "'"
			xStr = xStr & "         GROUP BY"
			Select Case xintMode
			Case 3
			'-- 月度
				xStr = xStr & "			分析金額"
			case else
				xStr = xStr & "         売上日, 分析金額"
			end select
			xStr = xStr & "         ) Item1_1"
			xStr = xStr & "     FULL OUTER JOIN"
			xStr = xStr & "         (SELECT"
			xStr = xStr & "             SUM ( 実労働時間 ) 実労働時間"
			Select Case xintMode
			Case 3
			'-- 月度
				xStr = xStr & "			,'" & apstrStartDate & "' 年月日"
			case else
				xStr = xStr & "         , 年月日"
			end select
			xStr = xStr & "         FROM"
			xStr = xStr & "				" & cfGetJissekiDataSubQuery("B_日別実働時間F", apstrStartDate, apstrEndDate, apstrFcMode, apstrLogonKigyoCd, apstrLogonUserId, 9, apstrSelKigyoCd, apstrTenpoIndexCsv, "", false)
			xStr = xStr & "         WHERE"
			xStr = xStr & "                 年月日 BETWEEN '" & xstrStartDate & "' AND '" & xstrEndDate & "'"
			xStr = xStr & "             AND  実労働時間 > 0"
			select case xItemID
			case 8, 11
				'-- 部署上位CD条件追加
				select case xItemID
				case 8
					xVal = 0
				case else
					xVal = 1
				end select
				xStr = xStr & "			AND"
				xStr = xStr & "				(SELECT 部署上位CD FROM M_部署 WITH(NOLOCK)"
				xStr = xStr & "				WHERE	B_日別実働時間F.企業CD = M_部署.企業CD"
				xStr = xStr & "					AND B_日別実働時間F.部署CD = M_部署.部署CD"
				xStr = xStr & "				) = " & xVal
			end select
			Select Case xintMode
			Case 3
				'-- 月度
			case else
				xStr = xStr & "     GROUP BY 年月日"
			end select
			xStr = xStr & "         ) Item1_2"
			xStr = xStr & "     ON	Item1_2.年月日 = Item1_1.年月日"
			xStr = xStr & "     ) Item" & xIdx
			xStr = xStr & "	ON	Z_年月日.年月日 = Item" & xIdx & ".年月日"

		case 5, 6, 9, 12

			xStr = xStr & " LEFT JOIN"
			xStr = xStr & " ("
			xStr = xStr & "     SELECT "
			select case xItemID
			case 6
				xStr = xStr & "			ISNULL(Item1_1.労働時間, 0) 表示項目" & (2 * xIdx - 1)
				xStr = xStr & "     	, CASE WHEN (Item1_2.実労働時間 IS NULL) THEN"
				xStr = xStr & "     	        0"
				xStr = xStr & "     	    ELSE"
				xStr = xStr & "     	        Item1_2.実労働時間 / Item1_1.労働時間 * 100"
				xStr = xStr & "     	    END 表示項目" & (2 * xIdx)
			case else
				xStr = xStr & "			ISNULL(Item1_1.労働時間, 0) 表示項目" & (2 * xIdx - 1)
				xStr = xStr & "			,ISNULL(Item1_2.実労働時間, 0) 表示項目" & (2 * xIdx)
			end select
			xStr = xStr & "         , CASE WHEN Item1_1.年月日 IS NULL THEN Item1_2.年月日 ELSE Item1_1.年月日 END 年月日"
			xStr = xStr & "     FROM"
			xStr = xStr & "         (SELECT"
			xStr = xStr & "             SUM ( 労働時間 ) 労働時間, 年月日"
			xStr = xStr & "         FROM"
			xStr = xStr & "             E_人員配置F WITH(NOLOCK)"
			xStr = xStr & "			INNER JOIN"
			xStr = xStr & "				(" & cfGetSelectedTenpoSubQuery(apstrFcMode, apstrLogonKigyoCd, apstrLogonUserId, 9, "", apstrSelKigyoCd, apstrTenpoIndexCsv)
			xStr = xStr & "				) WK_選択店舗"
			xStr = xStr & "			ON	E_人員配置F.企業CD = WK_選択店舗.企業CD"
			xStr = xStr & "			AND	E_人員配置F.店舗CD = WK_選択店舗.店舗CD"
			xStr = xStr & "         WHERE"
			xStr = xStr & "                 年月日 BETWEEN '" & xstrStartDate & "' AND '" & xstrEndDate & "'"
			xStr = xStr & "             AND  労働時間 > 0"
			select case xItemID
			case 9, 12
				'-- 部署上位CD条件追加
				select case xItemID
				case 9
					xVal = 0
				case else
					xVal = 1
				end select
				xStr = xStr & "			AND"
				xStr = xStr & "				(SELECT 部署上位CD FROM M_部署 WITH(NOLOCK)"
				xStr = xStr & "				WHERE	E_人員配置F.企業CD = M_部署.企業CD"
				xStr = xStr & "					AND E_人員配置F.部署CD = M_部署.部署CD"
				xStr = xStr & "				) = " & xVal
			end select
			xStr = xStr & "         GROUP BY 年月日"
			xStr = xStr & "         ) Item1_1"
			xStr = xStr & "     FULL OUTER JOIN"
			xStr = xStr & "         (SELECT"
			xStr = xStr & "             SUM ( 実労働時間 ) 実労働時間, 年月日"
			xStr = xStr & "         FROM"
			xStr = xStr & "				" & cfGetJissekiDataSubQuery("B_日別実働時間F", apstrStartDate, apstrEndDate, apstrFcMode, apstrLogonKigyoCd, apstrLogonUserId, 9, apstrSelKigyoCd, apstrTenpoIndexCsv, "", false)
			xStr = xStr & "         WHERE"
			xStr = xStr & "                 年月日 BETWEEN '" & xstrStartDate & "' AND '" & xstrEndDate & "'"
			xStr = xStr & "             AND  実労働時間 > 0"
			select case xItemID
			case 9, 12
				'-- 部署上位CD条件追加
				select case xItemID
				case 9
					xVal = 0
				case else
					xVal = 1
				end select
				xStr = xStr & "			AND"
				xStr = xStr & "				(SELECT 部署上位CD FROM M_部署 WITH(NOLOCK)"
				xStr = xStr & "				WHERE	B_日別実働時間F.企業CD = M_部署.企業CD"
				xStr = xStr & "					AND B_日別実働時間F.部署CD = M_部署.部署CD"
				xStr = xStr & "				) = " & xVal
			end select
			xStr = xStr & "         GROUP BY 年月日"
			xStr = xStr & "         ) Item1_2"
			xStr = xStr & "     ON	Item1_2.年月日 = Item1_1.年月日"
			xStr = xStr & "     ) Item" & xIdx
			xStr = xStr & "	ON	Z_年月日.年月日 = Item" & xIdx & ".年月日"

		case 13, 14

			xStr = xStr & " LEFT JOIN"
			xStr = xStr & " ("
			xStr = xStr & "     SELECT "
			xStr = xStr & "			ISNULL(Item1_1.人数, 0) 表示項目" & (2 * xIdx - 1)
			select case xItemID
			case 13
				xStr = xStr & "		,ISNULL(Item1_2.社員実労H, 0) 表示項目" & (2 * xIdx)
			case else
				xStr = xStr & "		,ISNULL(Item1_2.PA実労H, 0) 表示項目" & (2 * xIdx)
			end select
			xStr = xStr & "         , CASE WHEN Item1_1.年月日 IS NULL THEN Item1_2.年月日 ELSE Item1_1.年月日 END 年月日"
			xStr = xStr & "     FROM"
			'■人数
			xStr = xStr & "		("
			xStr = xStr & "			SELECT"
			xStr = xStr & "				SUM(人数) 人数, 年月日"
			xStr = xStr & "         FROM"
			xStr = xStr & "         ("
			xStr = xStr & "         SELECT"
			xStr = xStr & "             COUNT(TMP_勤怠F.社員CD) 人数, TMP_勤怠F.年月日"
            If CStr(vlngKintaiUseKubun) = P_CON_KINTAI_USE_KUBUN_AFTER_2018 Then
                '勤怠使用区分：勤怠2018移行済みの場合
                xStr = xStr & " FROM B_勤怠実績F AS TMP_勤怠F WITH(NOLOCK)"
            Else
                xStr = xStr & " FROM B_勤怠F AS TMP_勤怠F WITH(NOLOCK)"
            End If
			xStr = xStr & "			INNER JOIN"
			xStr = xStr & "				(" & cfGetSelectedTenpoSubQuery(apstrFcMode, apstrLogonKigyoCd, apstrLogonUserId, 9, "", apstrSelKigyoCd, apstrTenpoIndexCsv)
			xStr = xStr & "				) WK_選択店舗"
			xStr = xStr & "			ON	TMP_勤怠F.企業CD = WK_選択店舗.企業CD"
			xStr = xStr & "			AND	TMP_勤怠F.店舗CD = WK_選択店舗.店舗CD"
			xStr = xStr & "			LEFT JOIN"
			xStr = xStr & "			("
			xStr = xStr & "			    SELECT"
			xStr = xStr & "			        企業CD, 店舗CD, 年月日 , 社員CD, SUM( 実労働時間 ) 応援時間"
            If CStr(vlngKintaiUseKubun) = P_CON_KINTAI_USE_KUBUN_AFTER_2018 Then
                '勤怠使用区分：勤怠2018移行済みの場合
                xStr = xStr & " FROM B_応援実績F AS TMP_応援F WITH(NOLOCK)"
            Else
                xStr = xStr & " FROM B_応援F AS TMP_応援F WITH(NOLOCK)"
            End If
			xStr = xStr & "			    GROUP BY"
			xStr = xStr & "			        企業CD, 店舗CD, 年月日, 社員CD"
			xStr = xStr & "			) 応援F"
			xStr = xStr & "			ON"
			xStr = xStr & "			    TMP_勤怠F.企業CD = 応援F.企業CD"
			xStr = xStr & "			AND TMP_勤怠F.店舗CD <> 応援F.店舗CD"
			xStr = xStr & "			AND TMP_勤怠F.社員CD = 応援F.社員CD"
			xStr = xStr & "			AND TMP_勤怠F.年月日 = 応援F.年月日"
			xStr = xStr & "         WHERE"
			xStr = xStr & "					TMP_勤怠F.年月日 BETWEEN '" & xstrStartDate & "' AND '" & xstrEndDate & "'"
			xStr = xStr & "             AND	TMP_勤怠F.実労働時間 > 0"
			'-- 社員区分条件
			select case xItemID
			case 13
				xVal = "= 0"
			case else
				xVal = "> 0"
			end select
			xStr = xStr & "				AND"
			xStr = xStr & "					(SELECT 社員区分 FROM M_社員 WITH(NOLOCK)"
			xStr = xStr & "					WHERE	TMP_勤怠F.企業CD = M_社員.企業CD"
			xStr = xStr & "						AND TMP_勤怠F.社員CD = M_社員.社員CD"
			xStr = xStr & "					) " & xVal
			xStr = xStr & "				AND TMP_勤怠F.実労働時間 > ISNULL( 応援F.応援時間 , 0 )"
			xStr = xStr & "         GROUP BY TMP_勤怠F.年月日"
			xStr = xStr & "			UNION ALL"

			xStr = xStr & "         SELECT"
			xStr = xStr & "             COUNT(TMP_応援F.社員CD) 人数, TMP_応援F.年月日"
			xStr = xStr & "         FROM"
			xStr = xStr & "				(SELECT"
			xStr = xStr & "					企業CD, 年月日, 社員CD, 店舗CD, SUM(実労働時間) 実労働時間"
            If CStr(vlngKintaiUseKubun) = P_CON_KINTAI_USE_KUBUN_AFTER_2018 Then
                '勤怠使用区分：勤怠2018移行済みの場合
                xStr = xStr & " FROM B_応援実績F AS TMP_応援F WITH(NOLOCK)"
            Else
                xStr = xStr & " FROM B_応援F AS TMP_応援F WITH(NOLOCK)"
            End If
			xStr = xStr & "				GROUP BY"
			xStr = xStr & "					企業CD, 年月日, 社員CD, 店舗CD"
			xStr = xStr & "				) TMP_応援F"
			xStr = xStr & "			INNER JOIN"
			xStr = xStr & "				(" & cfGetSelectedTenpoSubQuery(apstrFcMode, apstrLogonKigyoCd, apstrLogonUserId, 9, "", apstrSelKigyoCd, apstrTenpoIndexCsv)
			xStr = xStr & "				) WK_選択店舗"
			xStr = xStr & "			ON	TMP_応援F.企業CD = WK_選択店舗.企業CD"
			xStr = xStr & "			AND	TMP_応援F.店舗CD = WK_選択店舗.店舗CD"
			xStr = xStr & "			LEFT JOIN"
			xStr = xStr & "				M_社員 WITH(NOLOCK)"
			xStr = xStr & "			ON	TMP_応援F.企業CD = M_社員.企業CD"
			xStr = xStr & "			AND	TMP_応援F.社員CD = M_社員.社員CD"
			xStr = xStr & "         WHERE"
			xStr = xStr & "                 TMP_応援F.年月日 BETWEEN '" & xstrStartDate & "' AND '" & xstrEndDate & "'"
			xStr = xStr & "             AND	TMP_応援F.実労働時間 > 0"
			xStr = xStr & "				AND	M_社員.社員区分 " & xVal
			'-- 応援INデータ条件
			xStr = xStr & "				AND (CASE WHEN M_社員.新店舗開始日 <= TMP_応援F.年月日 THEN M_社員.新店舗CD ELSE M_社員.店舗CD END) <> TMP_応援F.店舗CD"
			xStr = xStr & "         GROUP BY 年月日"
			xStr = xStr & "			) WK_TBL"
			xStr = xStr & "			GROUP BY 年月日"
			xStr = xStr & "		) Item1_1"

			'■労働時間
			xStr = xStr & "     FULL OUTER JOIN"
			xStr = xStr & "     ("
			xStr = xStr & "         SELECT"
			select case xItemID
			case 13
				xStr = xStr & "			SUM ( 社員実労H ) 社員実労H"
			case else
				xStr = xStr & "			SUM ( PA実労H ) PA実労H"
			end select
			xStr = xStr & "             , 年月日"
			xStr = xStr & "         FROM"
			xStr = xStr & "				" & cfGetJissekiDataSubQuery("B_日別実働時間F", apstrStartDate, apstrEndDate, apstrFcMode, apstrLogonKigyoCd, apstrLogonUserId, 9, apstrSelKigyoCd, apstrTenpoIndexCsv, "", false)
			xStr = xStr & "         WHERE"
			xStr = xStr & "                 年月日 BETWEEN '" & xstrStartDate & "' AND '" & xstrEndDate & "'"
			xStr = xStr & "             AND  実労働時間 > 0"
			select case xItemID
			case 13
				xStr = xStr & "			AND  社員実労H > 0"
			case else
				xStr = xStr & "			AND  PA実労H > 0"
			end select
			xStr = xStr & "         GROUP BY 年月日"
			xStr = xStr & "         ) Item1_2"
			xStr = xStr & "     ON	Item1_2.年月日 = Item1_1.年月日"
			xStr = xStr & "     ) Item" & xIdx
			xStr = xStr & "	ON	Z_年月日.年月日 = Item" & xIdx & ".年月日"
			
		case 15, 16

			xStr = xStr & " LEFT JOIN"
			xStr = xStr & " ("
			xStr = xStr & "     SELECT "
			select case xItemID
			case 15
				xStr = xStr & "			ISNULL(Item1_1.労働時間, 0) 表示項目" & (2 * xIdx - 1)
				xStr = xStr & "			,ISNULL(Item1_2.社員実労H, 0) 表示項目" & (2 * xIdx)
			case else
				xStr = xStr & "			ISNULL(Item1_1.労働時間, 0) 表示項目" & (2 * xIdx - 1)
				xStr = xStr & "			,ISNULL(Item1_2.PA実労H, 0) 表示項目" & (2 * xIdx)
			end select
			xStr = xStr & "         , CASE WHEN Item1_1.年月日 IS NULL THEN Item1_2.年月日 ELSE Item1_1.年月日 END 年月日"
			xStr = xStr & "     FROM"
			xStr = xStr & "         (SELECT"
			xStr = xStr & "             SUM ( 労働時間 ) 労働時間, 年月日"
			xStr = xStr & "         FROM"
			xStr = xStr & "             E_人員配置F WITH(NOLOCK)"
			xStr = xStr & "			INNER JOIN"
			xStr = xStr & "				(" & cfGetSelectedTenpoSubQuery(apstrFcMode, apstrLogonKigyoCd, apstrLogonUserId, 9, "", apstrSelKigyoCd, apstrTenpoIndexCsv)
			xStr = xStr & "				) WK_選択店舗"
			xStr = xStr & "			ON	E_人員配置F.企業CD = WK_選択店舗.企業CD"
			xStr = xStr & "			AND	E_人員配置F.店舗CD = WK_選択店舗.店舗CD"
			xStr = xStr & "         WHERE"
			xStr = xStr & "                 年月日 BETWEEN '" & xstrStartDate & "' AND '" & xstrEndDate & "'"
			xStr = xStr & "             AND  労働時間 > 0"
			'-- 社員区分条件
			select case xItemID
			case 15
				xVal = "= 0"
			case else
				xVal = "> 0"
			end select
			xStr = xStr & "				AND"
			xStr = xStr & "					(SELECT 社員区分 FROM M_社員 WITH(NOLOCK)"
			xStr = xStr & "					WHERE	E_人員配置F.企業CD = M_社員.企業CD"
			xStr = xStr & "						AND E_人員配置F.社員CD = M_社員.社員CD"
			xStr = xStr & "					) " & xVal

			xStr = xStr & "         GROUP BY 年月日"
			xStr = xStr & "         ) Item1_1"
			xStr = xStr & "     FULL OUTER JOIN"
			xStr = xStr & "         (SELECT"
			select case xItemID
			case 15
				xStr = xStr & "			SUM ( 社員実労H ) 社員実労H"
			case else
				xStr = xStr & "			SUM ( PA実労H ) PA実労H"
			end select
			xStr = xStr & "             , 年月日"
			xStr = xStr & "         FROM"
			xStr = xStr & "				" & cfGetJissekiDataSubQuery("B_日別実働時間F", apstrStartDate, apstrEndDate, apstrFcMode, apstrLogonKigyoCd, apstrLogonUserId, 9, apstrSelKigyoCd, apstrTenpoIndexCsv, "", false)
			xStr = xStr & "         WHERE"
			xStr = xStr & "                 年月日 BETWEEN '" & xstrStartDate & "' AND '" & xstrEndDate & "'"
			xStr = xStr & "             AND  実労働時間 > 0"
			select case xItemID
			case 15
				xStr = xStr & "			AND  社員実労H > 0"
			case else
				xStr = xStr & "			AND  PA実労H > 0"
			end select

			xStr = xStr & "         GROUP BY 年月日"
			xStr = xStr & "         ) Item1_2"
			xStr = xStr & "     ON	Item1_2.年月日 = Item1_1.年月日"
			xStr = xStr & "     ) Item" & xIdx
			xStr = xStr & "	ON	Z_年月日.年月日 = Item" & xIdx & ".年月日"

		end select
		
		if xIdx = 1 then
			xDispItem1SQL = xStr
		else
			xDispItem2SQL = xStr
		end if
	next		
	
	'-- SQL生成
	Select Case xintMode
		Case 0		'日別の場合 ⇒ 売上日を取得

			xSql = xSql & " SELECT"
			xSql = xSql & "		ISNULL(表示項目1, 0) 表示項目1, ISNULL(表示項目2, 0) 表示項目2"
			xSql = xSql & "		, ISNULL(表示項目3, 0) 表示項目3, ISNULL(表示項目4, 0) 表示項目4"
			xSql = xSql & "		, Z_年月日.年月日, 1 AS 実績日数"
			xSql = xSql & " FROM"
			xSql = xSql & "		(SELECT * FROM Z_年月日 WITH(NOLOCK) WHERE Z_年月日.年月日 BETWEEN '" & xstrStartDate & "' AND '" & xstrEndDate & "') Z_年月日"
			xSql = xSql & xDispItem1SQL
			xSql = xSql & xDispItem2SQL
			xSql = xSql & " WHERE"
			xSql = xSql & "		NOT (表示項目1 IS NULL AND 表示項目2 IS NULL AND 表示項目3 IS NULL AND 表示項目4 IS NULL)"
			
		Case Else	'週平均、曜日平均、月度累計の場合 ⇒ 実績存在日数を取得

			xSql = xSql & " SELECT"
			xSql = xSql & "		SUM(表示項目1) 表示項目1, SUM(表示項目2) 表示項目2"
			xSql = xSql & "		,SUM(表示項目3) 表示項目3, SUM(表示項目4) 表示項目4"

			xSql = xSql & "     , '' AS 年月日"
			If xintMode = 3 Then
				'月度累計の場合、日数で割ることはしない
				xSql = xSql & " , 1 AS 実績日数"
			Else
				xSql = xSql & " , Count(年月日) AS 実績日数"
			End If
			xSql = xSql & "     , Sum(件数) AS 件数"
			xSql = xSql & "  FROM"
			xSql = xSql & "		(SELECT"
			xSql = xSql & "			SUM(ISNULL(表示項目1, 0)) 表示項目1, SUM(ISNULL(表示項目2, 0)) 表示項目2"
			xSql = xSql & "			,SUM(ISNULL(表示項目3, 0)) 表示項目3, SUM(ISNULL(表示項目4, 0)) 表示項目4"
			xSql = xSql & "			, Z_年月日.年月日"
			xSql = xSql & "			, Count(*) AS 件数"
			xSql = xSql & "		FROM"
			xSql = xSql & "			(SELECT * FROM Z_年月日 WITH(NOLOCK) WHERE Z_年月日.年月日 BETWEEN '" & xstrStartDate & "' AND '" & xstrEndDate & "') Z_年月日"
			xSql = xSql & xDispItem1SQL
			xSql = xSql & xDispItem2SQL
			xSql = xSql & "		WHERE"
			xSql = xSql & "			NOT (表示項目1 IS NULL AND 表示項目2 IS NULL AND 表示項目3 IS NULL AND 表示項目4 IS NULL)"
			If xintMode = 2 Then
				xSql = xSql & "           AND DATEPART(w, Z_年月日.年月日) = " & xintCode
			End If
			xSql = xSql & "         GROUP BY"
			xSql = xSql & "               Z_年月日.年月日"
			xSql = xSql & "		) WK_TBL1"
			
	End Select
	xSql = xSql & "       ) WK_TBL2"
	If xintMode <> 0 Then
		xSql = xSql & " WHERE 件数 > 0"
	End If
	'                      ▲▲▲▲▲▲▲▲ サブクエリ① ▲▲▲▲▲▲▲▲
	xSql = xSql & "   ) WK_TBL3"
	If xintMode = 0 Then
		xSql = xSql & " ORDER BY 年月日"
	End If
	
	'SQLを返却
	afGetSql_SelectUriageData = xSql
	
End Function
%>

<%
Sub asGetHtml_DayBlock(xintAvgFlag, xintYoubi, xstrDate, xstrValue1, xstrValue2, xstrValue3, xstrValue4)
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
'*  備考		: 
'*  更新履歴	: Rev 12.9.4 新規作成　by 高木
'*              : Rev 18.7.5 No.17_001 勤怠大改修PJ_1次（s-682） by 吉村み
'************************************************************************
Dim xstrClassName_Block
Dim xstrClassName_Day
Dim xstrClassName_Value1
Dim xstrClassName_Value2
Dim xstrClassName_Value3
Dim xstrClassName_Value4
Dim xstrImg1FileName
Dim xstrImg2FileName
Dim xstrImgClassName
Dim xstrDay
	
Dim xDispItem1
Dim xDispItem2
Dim xString	
	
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
	
	'日付文字列の取得
	If xstrDate = "" Then
		xstrDay = "&nbsp;"
	Else
		xstrDay = CStr(CInt(Right(apCalendar(1, xIdx), 2)))
	End If
	
	If xstrValue1 <> "" Then
		xDispItem1 = ""
		xDispItem2 = ""
		
		'■表示値を整形
		'-- 表示項目1
		select case cint(apSettingTbl(0, 0))
		case 2
			xDispItem1 = cfIIf(xstrValue1 = "0", 0, FormatNumber(CCur(xstrValue1), 0))
		case 5, 9, 12, 15, 16
			xDispItem1 = xDispItem1 &       cfIIf(xstrValue1 = "0", 0, cfIIf(apintJikanHyojiHouhou=P_CON_JIKAN_HYOJI_10SHIN,FormatNumber(CCur(xstrValue1), 2),cfConvertDecimalToSexagesimal(xstrValue1)))
            xDispItem1 = xDispItem1 & "/" & cfIIf(xstrValue2 = "0", 0, cfIIf(apintJikanHyojiHouhou=P_CON_JIKAN_HYOJI_10SHIN,FormatNumber(CCur(xstrValue2), 2),cfConvertDecimalToSexagesimal(xstrValue2)))
		case 6
			xString = cfIIf( CLng(apSettingTbl(1, 0)) = 6 , "%" , "")
			xDispItem1 = xDispItem1 &       cfIIf(xstrValue1 = "0", 0, cfIIf(apintJikanHyojiHouhou=P_CON_JIKAN_HYOJI_10SHIN,FormatNumber(CCur(xstrValue1), 2),cfConvertDecimalToSexagesimal(xstrValue1)))
            xDispItem1 = xDispItem1 & "/" & cfIIf(xstrValue2 = "0", 0, FormatNumber(CCur(xstrValue2), 2)) & xString
		case 8, 11
			xString = cfIIf( CLng(apSettingTbl(1, 0)) = 6 , "%" , "")
			xDispItem1 = xDispItem1 &       cfIIf(xstrValue1 = "0", 0, cfIIf(apintJikanHyojiHouhou=P_CON_JIKAN_HYOJI_10SHIN,FormatNumber(CCur(xstrValue1), 2),cfConvertDecimalToSexagesimal(xstrValue1)))
            xDispItem1 = xDispItem1 & "/" & cfIIf(xstrValue2 = "0", 0, FormatNumber(CCur(xstrValue2), 0)) & xString
		case 1 , 3 , 4 ,  7 , 10 , 13 , 14
			xDispItem1 = xDispItem1 &       cfIIf(xstrValue1 = "0", 0, FormatNumber(Fix(CCur(xstrValue1)), 0))
            xDispItem1 = xDispItem1 & "/" & cfIIf(xstrValue2 = "0", 0, cfIIf(apintJikanHyojiHouhou=P_CON_JIKAN_HYOJI_10SHIN,FormatNumber(CCur(xstrValue2), 2),cfConvertDecimalToSexagesimal(xstrValue2)))
		case else
			xDispItem1 = xDispItem1 &       cfIIf(xstrValue1 = "0", 0, FormatNumber(Fix(CCur(xstrValue1)), 0))
            xDispItem1 = xDispItem1 & "/" & cfIIf(xstrValue2 = "0", 0, FormatNumber(CCur(xstrValue2), 2))
		end select
	
		'-- 表示項目2
		select case cint(apSettingTbl(1, 0))
		case 2
			xDispItem2 = cfIIf(xstrValue3 = "0", 0, FormatNumber(CCur(xstrValue3), 0))
		case 5, 9, 12, 15, 16
			xDispItem2 = xDispItem2 &       cfIIf(xstrValue3 = "0", 0, cfIIf(apintJikanHyojiHouhou=P_CON_JIKAN_HYOJI_10SHIN,FormatNumber(CCur(xstrValue3), 2),cfConvertDecimalToSexagesimal(xstrValue3)))
            xDispItem2 = xDispItem2 & "/" & cfIIf(xstrValue4 = "0", 0, cfIIf(apintJikanHyojiHouhou=P_CON_JIKAN_HYOJI_10SHIN,FormatNumber(CCur(xstrValue4), 2),cfConvertDecimalToSexagesimal(xstrValue4)))
		case 6
			xString = cfIIf( CLng(apSettingTbl(1, 0)) = 6 , "%" , "")
			xDispItem2 = xDispItem2 &       cfIIf(xstrValue3 = "0", 0, cfIIf(apintJikanHyojiHouhou=P_CON_JIKAN_HYOJI_10SHIN,FormatNumber(CCur(xstrValue3), 2),cfConvertDecimalToSexagesimal(xstrValue3)))
            xDispItem2 = xDispItem2 & "/" & cfIIf(xstrValue4 = "0", 0, FormatNumber(CCur(xstrValue4), 2)) & xString
		case 8, 11
			xString = cfIIf( CLng(apSettingTbl(1, 0)) = 6 , "%" , "")
			xDispItem2 = xDispItem2 &       cfIIf(xstrValue3 = "0", 0, cfIIf(apintJikanHyojiHouhou=P_CON_JIKAN_HYOJI_10SHIN,FormatNumber(CCur(xstrValue3), 2),cfConvertDecimalToSexagesimal(xstrValue3)))
            xDispItem2 = xDispItem2 & "/" & cfIIf(xstrValue4 = "0", 0, FormatNumber(CCur(xstrValue4), 0)) & xString
		case 1 , 3 , 4 ,  7 , 10 , 13 , 14
			xDispItem2 = xDispItem2 &       cfIIf(xstrValue3 = "0", 0, FormatNumber(Fix(CCur(xstrValue3)), 0))
            xDispItem2 = xDispItem2 & "/" & cfIIf(xstrValue4 = "0", 0, cfIIf(apintJikanHyojiHouhou=P_CON_JIKAN_HYOJI_10SHIN,FormatNumber(CCur(xstrValue4), 2),cfConvertDecimalToSexagesimal(xstrValue4)))
		case else
			xDispItem2 = xDispItem2 &       cfIIf(xstrValue3 = "0", 0, FormatNumber(Fix(CCur(xstrValue3)), 0))
            xDispItem2 = xDispItem2 & "/" & cfIIf(xstrValue4 = "0", 0, FormatNumber(CCur(xstrValue4), 2))
		end select
	End If

	'■画像表示制御
	xstrImg1FileName = apSettingTbl(2, 0)		'-- 勤怠・応援ｴﾗｰ
	xstrImg2FileName = apSettingTbl(3, 0)		'-- 労働時間警告
	
	If (apblnFlagSmartFhone = True) Then
	%>
		<tr>
			<%
			If (xstrDate <> "") Then
			%>
				<td rowspan="2" class="<%= xstrClassName_Block%>" style="width:30px;">
					<%
					'-- スマホ画面遷移なし
					%>
					<span class="<%= xstrClassName_Day%>"><%= xstrDay%></span>
				</td>
				<td rowspan="2" class="<%= xstrClassName_Block%>" style="width:30px;">
					<span class="<%= xstrClassName_Day%>"><%= Left(WeekDayName(WeekDay(xstrDate)), 1)%></span>
				</td>
			<%
			Else
			%>
				<td rowspan="2" colspan="2" class="<%= xstrClassName_Block%>">
					<span class="<%= xstrClassName_Day%>"><%= CInt(Right(apstrGatsudo, 2))%>月度<br>累計</span>
				</td>
			<%
			End If
			%>
			<td rowspan="2" class="<%= xstrClassName_Block%>" style="width:70px;">
				<%
				If (xstrDate <> "") And (InStr(apstrTenpoIndexCsv, ",") = 0) Then
				'画像（エラー、警告）表示

					if aparrErrorWaningTbl(1, xIdx) > 0 then
					'-- 勤怠・応援エラー画像表示
					%>
						<img src="../tbf000/images/<%= xstrImg1FileName%>" class="CalendarKijyunImage img_left">
					<%
					End If
						
					if apstrWarningFlg = "1" and aparrErrorWaningTbl(2, xIdx) > 0 then
					'-- 警告データ画像表示
						'-- 表示位置の設定
						if aparrErrorWaningTbl(1, xIdx) > 0 then
							xstrImgClassName = "CalendarKijyunImage2"
						else
							xstrImgClassName = "CalendarKijyunImage1"
						end if
						%>
						<img src="../tbf000/images/<%= xstrImg2FileName%>" class="CalendarKijyunImage img_left">
					<%
					End If
				End If
				%>
			</td>
			<td class="<%= xstrClassName_Block%>">
				<%
				If xstrValue1 <> "" and (InStr(apstrTenpoIndexCsv, ",") = 0) Then
				%>
					<span class="CalendarValueNormal"><%= xDispItem1%></span>
				<%
				End If
				%>
			</td>
		</tr>
		<tr>
			<td class="<%= xstrClassName_Block%>">
				<table>
				<tr>
					<td style="width:20px; text-align:left;">
						<%
						If (xstrDate <> "") and (InStr(apstrTenpoIndexCsv, ",") = 0) Then
						%>
							<% If Instr(apstrCommentList, Right(xstrDate,2)) = 0 Then%>
							<img src="../tbf000/images/comment_not_exist.gif" class="CalendarCommentImage img_button" id="idCalendarCommentImage_<%= xCellIndex%>" onclick="afOpenCommentInputArea(<%= xCellIndex%>,'<%= xstrDate%>');" WIDTH="16" HEIGHT="15">
							<%Else%>
							<img src="../tbf000/images/comment_exist.gif" class="CalendarCommentImage img_button" id="idCalendarCommentImage_<%= xCellIndex%>" onclick="afOpenCommentInputArea(<%= xCellIndex%>,'<%= xstrDate%>');" WIDTH="16" HEIGHT="15">				
							<%End If %>
						<%
						End If
						%>
					</td>
					<td style="width:*; text-align:center;">
						<%
						If xstrValue3 <> "" and (InStr(apstrTenpoIndexCsv, ",") = 0) Then
						%>
							<span class="CalendarValueNormal"><%= xDispItem2%></span>
						<%
						End If
						%>
					</td>
					<td style="width:20px;">
					</td>
				</tr>
				</table>
			</td>
		</tr>
	<%
	Else
		If xstrValue1 <> "" Then
		%>
			<td class="<%= xstrClassName_Block%>">
				<div style="position:relative; width:100%; height:100%">
					<%
					If (xstrDate <> "") And (InStr(apstrTenpoIndexCsv, ",") = 0) Then
					'画像（エラー、警告）表示

						if aparrErrorWaningTbl(1, xIdx) > 0 then
						'-- 勤怠・応援エラー画像表示
						%>
							<img src="../tbf000/images/<%= xstrImg1FileName%>" class="CalendarKijyunImage1">
						<%
						End If
						
						if apstrWarningFlg = "1" and aparrErrorWaningTbl(2, xIdx) > 0 then
						'-- 警告データ画像表示
							'-- 表示位置の設定
							if aparrErrorWaningTbl(1, xIdx) > 0 then
								xstrImgClassName = "CalendarKijyunImage2"
							else
								xstrImgClassName = "CalendarKijyunImage1"
							end if
							%>
							<img src="../tbf000/images/<%= xstrImg2FileName%>" class="<%= xstrImgClassName %>">
						<%
						End If
					End If
					
					'コメントアイコン
					If (xintAvgFlag = 0) And (InStr(apstrTenpoIndexCsv, ",") = 0) Then
					%>
						<% If Instr(apstrCommentList, Right(xstrDate,2)) = 0 Then%>
						<img src="../tbf000/images/comment_not_exist.gif" class="CalendarCommentImage img_button" id="idCalendarCommentImage_<%= xCellIndex%>" WIDTH="16" HEIGHT="15">
						<% Else %>
						<img src="../tbf000/images/comment_exist.gif" class="CalendarCommentImage img_button" id="idCalendarCommentImage_<%= xCellIndex%>" WIDTH="16" HEIGHT="15">
						<% End If %>
					<%
					End If
					
					'日付文字 (機能リンク)
					If (apSettingTbl(4, 0) <> "" And CStr(aplngKintaiUseKubun) = P_CON_KINTAI_USE_KUBUN_BEFORE_2018) Then
					%>
						<span class="<%= xstrClassName_Day%> CalendarDayNumberLink CalendarLink" id="idCalendarLinkNumber_<%= xCellIndex%>"><%= xstrDay%></span>
					<%
					Else
					%>
						<span class="<%= xstrClassName_Day%>"><%= xstrDay%></span>
					<%
					End If
					
					'実績
					%>
					<br>
					<%
					If cfEqDeviceType(G_CON_DEVICE_PC) Then
					%>
						<div id="idCalendarCellInfo_<%= xCellIndex%>" onclick="afCalendarToolTipShow(<%= xCellIndex%>);" onmouseout="afCalendarToolTipHide();">
					<%
					Else
					%>
						<div id="idCalendarCellInfo_<%= xCellIndex%>">
					<%
					End If

					If (InStr(apstrTenpoIndexCsv, ",") = 0) Then
					%>
						<br>
						<span class="CalendarValueNormal"><%= xDispItem1%></span>
						<br>
						<span class="CalendarValueNormal"><%= xDispItem2%></span>
					<%
					End If
					%>
					</div>
				</div>
				<Input type="hidden" id="hidCalendarLinkUrl_<%= xCellIndex%>"  value="<%= apSettingTbl(4, 0)%>">
				<Input type="hidden" id="hidCalendarLinkDate_<%= xCellIndex%>" value="<%= xstrDate%>">
				<input type="hidden" id="hidCalenderLinkWeekDate_<%= xCellIndex %>" value="<%=xintYoubi %>">
			</td>
		<%
		Else
		%>
			<td class="<%= xstrClassName_Block%>">
				<div style="position:relative; width:100%; height:100%">
					<%
					If (xstrDate <> "") And (InStr(apstrTenpoIndexCsv, ",") = 0) Then
					'画像（エラー、警告）表示

						if aparrErrorWaningTbl(1, xIdx) > 0 then
						'-- 勤怠・応援エラー画像表示
						%>
							<img src="../tbf000/images/<%= xstrImg1FileName%>" class="CalendarKijyunImage1">
						<%
						End If
						
						if apstrWarningFlg = "1" and aparrErrorWaningTbl(2, xIdx) > 0 then
						'-- 警告データ画像表示
							'-- 表示位置の設定
							if aparrErrorWaningTbl(1, xIdx) > 0 then
								xstrImgClassName = "CalendarKijyunImage2"
							else
								xstrImgClassName = "CalendarKijyunImage1"
							end if
							%>
							<img src="../tbf000/images/<%= xstrImg2FileName%>" class="<%= xstrImgClassName %>">
						<%
						End If
					End If
	
					'コメントアイコン
					If xstrDay <> "&nbsp;" and (xintAvgFlag = 0) And (InStr(apstrTenpoIndexCsv, ",") = 0) Then
					%>
						<% If Instr(apstrCommentList, Right(xstrDate,2)) = 0 Then%>
						<img src="../tbf000/images/comment_not_exist.gif" class="CalendarCommentImage img_button" id="idCalendarCommentImage_<%= xCellIndex%>" WIDTH="16" HEIGHT="15">
						<% Else %>
						<img src="../tbf000/images/comment_exist.gif" class="CalendarCommentImage img_button" id="idCalendarCommentImage_<%= xCellIndex%>" WIDTH="16" HEIGHT="15">
						<% End If %>
					<%
					End If

					'日付文字 (機能リンク)
					If (apSettingTbl(4, 0) <> "" And CStr(aplngKintaiUseKubun) = P_CON_KINTAI_USE_KUBUN_BEFORE_2018) Then
					%>
						<span class="<%= xstrClassName_Day%> CalendarDayNumberLink CalendarLink" id="idCalendarLinkNumber_<%= xCellIndex%>"><%= xstrDay%></span>
					<%
					Else
					%>
						<span class="<%= xstrClassName_Day%>"><%= xstrDay%></span>
					<%
					End If
					%>
				</div>
				<Input type="hidden" id="hidCalendarLinkUrl_<%= xCellIndex%>"  value="<%= apSettingTbl(4, 0)%>">
				<Input type="hidden" id="hidCalendarLinkDate_<%= xCellIndex%>" value="<%= xstrDate%>">
				<input type="hidden" id="hidCalenderLinkWeekDate_<%= xCellIndex %>" value="<%=xintYoubi %>">
			</td>
		<%
		End If
	End If
	
End Sub
%>