<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/include.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../common/multidevice.asp"-->
<%
'************************************************************************
'*  ファイル名	: meisai_Ajax_Calendar.asp
'*  機能概要	: 小口現金ポータルのカレンダー表示を行う
'*  備考		:
'*  更新履歴	: Rev 12.10.16 新規作成  by 井上
'*				: Rev 15.8.28 コメント入力改修 by 末永
'************************************************************************
%>
<!-- Rev 15.8.28 meisai_Ajax_Calendar.asp -->
<%

	Dim apintIdx
	Dim apintIdx2
	Dim apstrSql
	Dim apstrTempDate
	Dim apTempCnt
	Dim apTempTbl()
	
	'日付セルのインデックス
	Dim apintCellIndex

	'引継値格納変数
	Dim aplngLogonKigyoCd	'ログオン企業CD
	Dim apstrLogonKigyoType	'ログオン企業種別
	Dim apstrLogonUserId	'ログオンユーザID
	Dim aplngSelKigyoCd		'選択企業CD
	Dim apstrTenpoIndexCsv	'対象店舗インデックスのCSV
	
	Dim apstrFcMode			'FCモード
	Dim apstrKitenDay       '基点日
	Dim apstrGatsudo		'対象月度
	Dim apstrStartDate		'カレンダー開始年月日
	Dim apstrEndDate		'カレンダー終了年月日
	Dim apintShimeDay		'締日
	Dim apintGatsudoFlag	'月度フラグ
	Dim apintShiftMonth		'シフト月数
	Dim apblnFlagSmartFhone 'スマートフォンフラグ
	
	Dim apstrPortal_SessionID

	Dim xTempCnt
	Dim xTempTbl()
	Dim xParameterList

	Dim apstrCommentList
		
	'カレンダ配列
	' 列0  : 曜日(1:日 ～ 7:土, 9:祝祭日)
	' 列1  : 日付(yyyy/mm/dd)
	' 列2  : 仕入科目
	' 列3  : 経費科目
	' 列4  : 祝祭日フラグ(1:祝祭日)
	Dim apCalendar()
	
	'週合計データ配列
	' 列0 : 週インデックス(1～...)
	' 列1 : 仕入科目
	' 列2 : 経費科目
	Dim apWeekSum()
	Dim apWeekCount		'週数
	
	'曜日平均データ配列
	' 列0 : 曜日(1:日 ～ 7:土)
	' 列1 : 仕入科目
	' 列2 : 経費科目
	Dim apWeekDayAvg()
	
	'月度累計データ配列
	' 列0 : 仕入科目
	' 列1 : 経費科目
	Dim apGatsudoSum()
	
	Dim apstrClass
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
	'--------------------------------------------------------
	' 引継値取得
	'--------------------------------------------------------
	aplngLogonKigyoCd   = CLng(Trim(CStr(Request("hidLogonKigyoCd"))))
	apstrLogonKigyoType = Trim(CStr(Request("hidLogonKigyoType")))
	apstrLogonUserId    = Trim(CStr(Request("hidLogonUserId")))
	aplngSelKigyoCd     = CLng(Trim(CStr(Request("hidSelKigyoCd"))))
	apstrTenpoIndexCsv  = Trim(CStr(Request("hidTenpoIndexCsv")))
	apstrFcMode         = Trim(CStr(Request("hidFcMode")))

	apstrKitenDay       = Trim(CStr(Request("hidKitenDay")))
	apintShimeDay       = CInt(Trim(CStr(Request("hidShimeDay"))))
	apintGatsudoFlag    = CInt(Trim(CStr(Request("hidGatsudoFlag"))))
	apstrGatsudo        = Trim(CStr(Request("hidGatsudo")))
	apintShiftMonth     = CInt(Trim(CStr(Request("hidShiftMonth"))))
	apblnFlagSmartFhone = (Trim(CStr(Request("hidFlagSmartPhone"))) = "1")
	
	'日付の整形
	If apintShiftMonth <> 0 Then
		apstrGatsudo   = Format(DateAdd("m", apintShiftMonth, apstrGatsudo & "/01"), "yyyy/mm")
	End If
	'月度開始/終了日を取得
	Call csGetGetudoDate(apstrGatsudo, apintShimeDay, apintGatsudoFlag, apstrStartDate, apstrEndDate)

	apintCellIndex = 0
	
	apstrPortal_SessionID = Trim(CStr(Session("PROCID")))
		
	'DB接続
	If cfConnectDatabase = False Then Response.End()

	'--------------------------------------------------------
	' カレンダー配列作成
	'--------------------------------------------------------
	'最大マス数(7*6)のカレンダ配列を用意しておく
	Redim apCalendar(4, 41)
	
	For apintIdx = 0 To UBound(apCalendar, 2)
		'曜日をセット
		apCalendar(0, apintIdx) = CStr((apintIdx Mod 7) + 1)
	Next
	'用意した配列に売上日をセット
	apintIdx = WeekDay(apstrStartDate)-1
	apstrTempDate = apstrStartDate
	Do While (apstrTempDate <= apstrEndDate)
		apCalendar(1, apintIdx) = apstrTempDate
		
		apstrTempDate = Format(DateAdd("d", 1, apstrTempDate), "yyyy/mm/dd")
		apintIdx = apintIdx + 1
	Loop
	'週数を求め、使用しない行の配列を削除
	If apintIdx >= 36 Then
		'6週
		apWeekCount = 6
	ElseIf apintIdx >= 29 Then
		'5週
		apWeekCount = 5
		Redim PreServe apCalendar(4, 34)
	Else
		'4週
		apWeekCount = 4
		Redim PreServe apCalendar(4, 27)
	End If

	'--------------------------------------------------------
	' コメント有無の取得
	'--------------------------------------------------------
	If InStr(apstrTenpoIndexCsv, ",") = 0 Then

		Set xParameterList = New ParameterList
		apstrSql = ""
		apstrSql = apstrSql & " SELECT RIGHT(売上日,2)"
		apstrSql = apstrSql & " FROM A_日別ｺﾒﾝﾄF"
        apstrSql = apstrSql & " INNER JOIN (" & cfGetSelectedTenpoSubQuery_Param(apstrFcMode, aplngLogonKigyoCd, apstrLogonUserId, 9, "", 0, apstrTenpoIndexCsv, xParameterList)
        apstrSql = apstrSql & "       ) AS WK_店舗"
        apstrSql = apstrSql & "    ON WK_店舗.企業CD = A_日別ｺﾒﾝﾄF.企業CD"
        apstrSql = apstrSql & "   AND WK_店舗.店舗CD = A_日別ｺﾒﾝﾄF.店舗CD"
		If Trim(Session("wk_ComType")) = CON_TENPO Then
			apstrSql = apstrSql & " WHERE A_日別ｺﾒﾝﾄF.店舗CD = ?"
			Call xParameterList.AddNumeric(Session("wk_BrcCd"),4,0)   'ﾛｸﾞｲﾝ店舗CD
		Else
			apstrSql = apstrSql & " WHERE WK_店舗.表示順 = ?"
			Call xParameterList.AddNumeric(apstrTenpoIndexCsv,4,0)   '選択店舗CD
		End If
		apstrSql = apstrSql & " AND (ISNULL(本部ｺﾒﾝﾄ,'') <> '' OR ISNULL(店舗ｺﾒﾝﾄ,'') <> '')"
		apstrSql = apstrSql & " AND 売上日 BETWEEN ? AND ?"
		Call xParameterList.AddVarchar(apstrStartDate,10)	'ｶﾚﾝﾀﾞｰ開始年月日
		Call xParameterList.AddVarchar(apstrEndDate,10)		'ｶﾚﾝﾀﾞｰ終了年月日
		
		Select Case cfMkArraySearchData_Param(apstrSql, xParameterList, xTempCnt, xTempTbl, "(meisai_Ajax_Calendar.asp)","tff000", false)
		Case SQL_NG
			Response.End()			
		Case SQL_SUCCESS
			For apintIdx = 0 To UBound(xTempTbl,2)
				If apintIdx <> 0 Then
					apstrCommentList = apstrCommentList & ","
				End If
				apstrCommentList = apstrCommentList & xTempTbl(0,apintIdx)
			Next
		End Select

		xParameterList.Clear()

	End If

	'--------------------------------------------------------
	' 祝祭日の取得
	'--------------------------------------------------------
	apstrSql = ""
	apstrSql = apstrSql & "SELECT 年月日"
	apstrSql = apstrSql & "  FROM M_祝祭日 WITH(NOLOCK)"
	apstrSql = apstrSql & " WHERE 年月日 BETWEEN '" & apstrStartDate & "' AND '" & apstrEndDate & "'"
	apstrSql = apstrSql & " ORDER BY"
	apstrSql = apstrSql & "       年月日"
	Select Case cfMkArraySearchData(apstrSql, apTempCnt, apTempTbl, false)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "(meisai_Ajax_Calendar.asp):" & err.Description & "【SQL】" & apstrSql, "Error", apstrPortal_SessionID)	
			Response.End()
		Case SQL_SUCCESS
			'表示データをセット
			apintIdx2 = 0
			For apintIdx = 0 To UBound(apCalendar, 2)
				'年月日が一致する場合は祝祭日
				apCalendar(4, apintIdx) = "0"
				If (apCalendar(1, apintIdx) = Trim(CStr(apTempTbl(0, apintIdx2)))) Then
					apCalendar(4, apintIdx) = "1"
					'インデックスを進める
					If apintIdx2 < UBound(apTempTbl, 2) Then
						apintIdx2 = apintIdx2 + 1
					End If
				End If
			Next
	End Select

	'--------------------------------------------------------
	' 日別のデータ取得
	'--------------------------------------------------------
	apstrSql = afGetSql_SelectDenpyoKingaku(0, 0)
	
	Select Case cfMkArraySearchData(apstrSql, apTempCnt, apTempTbl, false)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "(meisai_Ajax_Calendar.asp):" & err.Description & "【SQL】" & apstrSql, "Error", apstrPortal_SessionID)	
			Response.End()
		Case SQL_SUCCESS
			'表示データをセット
			apintIdx2 = 0
			For apintIdx = 0 To UBound(apCalendar, 2)
				'売上日が一致する場合はデータセット処理を行う
				If (apCalendar(1, apintIdx) = Trim(CStr(apTempTbl(2, apintIdx2)))) Then
					'表示項目値をセット
					apCalendar(2, apintIdx) = Trim(CStr(apTempTbl(0, apintIdx2)))      '仕入科目
					apCalendar(3, apintIdx) = Trim(CStr(apTempTbl(1, apintIdx2)))      '経費科目
					'インデックスを進める
					If apintIdx2 < UBound(apTempTbl, 2) Then
						apintIdx2 = apintIdx2 + 1
					End If
				End If
			Next
	End Select
	
	'--------------------------------------------------------
	' 週別のデータ取得
	'--------------------------------------------------------
	For apintIdx = 1 To apWeekCount
		apstrSql = afGetSql_SelectDenpyoKingaku(1, apintIdx)
		Select Case cfMkArraySearchData(apstrSql, apTempCnt, apTempTbl, false)
			Case SQL_NG
				Call csOutputLogTxt(err.number, "(meisai_Ajax_Calendar.asp):" & err.Description & "【SQL】" & apstrSql, "Error", apstrPortal_SessionID)	
				Response.End()
			Case SQL_DATA_NONE
				Redim Preserve apWeekSum(2, apintIdx-1)
				apWeekSum(0, apintIdx-1) = CStr(apintIdx)
				apWeekSum(1, apintIdx-1) = ""
				apWeekSum(2, apintIdx-1) = ""
			Case SQL_SUCCESS
				Redim Preserve apWeekSum(2, apintIdx-1)
				apWeekSum(0, apintIdx-1) = CStr(apintIdx)
				apWeekSum(1, apintIdx-1) = Trim(CStr(apTempTbl(0, 0)))      '仕入科目
				apWeekSum(2, apintIdx-1) = Trim(CStr(apTempTbl(1, 0)))      '経費科目
		End Select
	Next

	'--------------------------------------------------------
	' 曜日別のデータ取得
	'--------------------------------------------------------
	Redim apWeekDayAvg(2, 6)
	For apintIdx = 0 To 6
		apstrSql = afGetSql_SelectDenpyoKingaku(2, apintIdx+1)
		Select Case cfMkArraySearchData(apstrSql, apTempCnt, apTempTbl, false)
			Case SQL_NG
				Call csOutputLogTxt(err.number, "(meisai_Ajax_Calendar.asp):" & err.Description & "【SQL】" & apstrSql, "Error", apstrPortal_SessionID)	
				Response.End()
			Case SQL_DATA_NONE
				apWeekDayAvg(0, apintIdx) = CStr(apintIdx+1)
				apWeekDayAvg(1, apintIdx) = ""
				apWeekDayAvg(2, apintIdx) = ""
			Case SQL_SUCCESS
				apWeekDayAvg(0, apintIdx) = CStr(apintIdx+1)
				apWeekDayAvg(1, apintIdx) = Trim(CStr(apTempTbl(0, 0)))      '仕入科目
				apWeekDayAvg(2, apintIdx) = Trim(CStr(apTempTbl(1, 0)))      '経費科目
		End Select
	Next
	
	'--------------------------------------------------------
	' 月度別のデータ取得
	'--------------------------------------------------------
	Redim apGatsudoSum(1, 0)
	apstrSql = afGetSql_SelectDenpyoKingaku(3, 0)
	Select Case cfMkArraySearchData(apstrSql, apTempCnt, apTempTbl, false)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "(meisai_Ajax_Calendar.asp):" & err.Description & "【SQL】" & apstrSql, "Error", apstrPortal_SessionID)	
			Response.End()
		Case SQL_DATA_NONE
			apGatsudoSum(0, 0) = ""
			apGatsudoSum(1, 0) = ""
		Case SQL_SUCCESS
			apGatsudoSum(0, 0) = Trim(CStr(apTempTbl(0, 0)))      '仕入科目
			apGatsudoSum(1, 0) = Trim(CStr(apTempTbl(1, 0)))      '経費科目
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
					<img src="images/tf_arrow_left.gif" class="ShiftButtonPrev" onclick="asjLoadCalendar(<%= (apintShiftMonth-1)%>);" WIDTH="26" HEIGHT="25">
					<img src="images/tf_arrow_right.gif" class="ShiftButtonNext" onclick="asjLoadCalendar(<%= (apintShiftMonth+1)%>);" WIDTH="26" HEIGHT="25">
					<select id="idCalendarHeaderY" class="CalendarHeaderSelect" onchange="asjChangeCalendarHeader()">
						<% Call csMakeNumberList((Year(Now)-2), (Year(Now)+1), 4, Left(apstrGatsudo, 4), NULL) %>
					</select>年<select id="idCalendarHeaderM" class="CalendarHeaderSelect" onchange="asjChangeCalendarHeader()">
						<% Call csMakeNumberList(1, 12, 2, Right(apstrGatsudo, 2), NULL) %>
					</select>月度
				</td>
			</tr>
			<%
			'日別ブロックを出力
			For apintIdx = 0 To UBound(apCalendar, 2)
				If apCalendar(1, apintIdx) <> "" Then
					If CInt(apCalendar(4, apintIdx)) = 1 Then
						Call asGetHtml_DayBlock(0, 9, apCalendar(1, apintIdx), apCalendar(2, apintIdx), apCalendar(3, apintIdx))
					Else
						Call asGetHtml_DayBlock(0, CInt(apCalendar(0, apintIdx)), apCalendar(1, apintIdx), apCalendar(2, apintIdx), apCalendar(3, apintIdx))
					End If
				End If
			Next
			'月度累計ブロックを出力
			Call asGetHtml_DayBlock(1, 0, "", apGatsudoSum(0, 0), apGatsudoSum(1, 0))
			
			'-- 表示項目説明欄
			'-- iPhone
			If cfEqDeviceType(G_CON_DEVICE_IPHONE) Then
				apstrClass = "CalendarItemDescription_for_iPhone"
			end if
			'-- AndroidPhone
			If cfEqDeviceType(G_CON_DEVICE_ANDROID_PHONE) Then
				apstrClass = "CalendarItemDescription_for_AndroidPhone"
			end if
			%>
			<table>
				<tr>
					<td>
						<span class="<%= apstrClass %>">上段：仕入科目での伝票金額</span>
					</td>
				</tr>
				<tr>
					<td>
						<span class="<%= apstrClass %>">下段：経費科目での伝票金額</span>
					</td>
				</tr>
			</table>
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
					<img src="images/tf_arrow_left.gif" class="ShiftButtonPrev img_button" alt="前の月度へ" WIDTH="26" HEIGHT="25">
					<img src="images/tf_arrow_right.gif" class="ShiftButtonNext img_button" alt="次の月度へ" WIDTH="26" HEIGHT="25">
					<select id="idCalendarHeaderY" class="CalendarHeaderSelect" onchange="asjChangeCalendarHeader()">
						<% Call csMakeNumberList((Year(Now)-2), (Year(Now)+1), 4, Left(apstrGatsudo, 4), NULL) %>
					</select>年<select id="idCalendarHeaderM" class="CalendarHeaderSelect" onchange="asjChangeCalendarHeader()">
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
				<td class="CalendarHeaderWeek CalendarDayCellAvgLine">週合計</td>
			</tr>
			<%
			'****** 日別ブロック ******
			For apintIdx = 0 To UBound(apCalendar, 2)
					
				'週開始判断 - 日曜の場合新たな週の開始
				If apCalendar(0, apintIdx) = "1" Then
				%>
					<tr>
				<%
				End If
				
				'日別ﾌﾞﾛｯｸの出力
				If CInt(apCalendar(4, apintIdx)) = 1 Then
					Call asGetHtml_DayBlock(0, 9, apCalendar(1, apintIdx), apCalendar(2, apintIdx), apCalendar(3, apintIdx))
				Else
					Call asGetHtml_DayBlock(0, CInt(apCalendar(0, apintIdx)), apCalendar(1, apintIdx), apCalendar(2, apintIdx), apCalendar(3, apintIdx))
				End If
				
				'週終了判断 - 土曜の場合週の終了
				If apCalendar(0, apintIdx) = "7" Then
					'週合計ﾌﾞﾛｯｸの出力
					Call asGetHtml_DayBlock(1, 0, "", apWeekSum(1, Fix(apintIdx/7)), apWeekSum(2, Fix(apintIdx/7)))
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
				For apintIdx = 0 To 6
					Call asGetHtml_DayBlock(1, (apintIdx+1), "", apWeekDayAvg(1, apintIdx), apWeekDayAvg(2, apintIdx))
				Next
				'月度累計ブロックを出力
				Call asGetHtml_DayBlock(1, 0, "", apGatsudoSum(0, 0), apGatsudoSum(1, 0))
				%>
			</tr>
		</table>
		<%
		'-- 表示項目説明欄
		%>
		<table>
			<tr>
				<td>
					上段：仕入科目での伝票金額
				</td>
			</tr>
			<tr>
				<td>
					下段：経費科目での伝票金額
				</td>
			</tr>
		</table>
		<%
		'カレンダーツールチップ(カレンダ内の数値をクリックで表示)
		%>
		<div id="idCalendarToolTip"></div>
	<%
	End If
	
		'DB接続解除
	Call cfCloseDatabase

	%>

<%
Function afGetSql_SelectDenpyoKingaku(xintMode, xintCode)
'************************************************************************
'*  関数名		: Function afGetSql_SelectDenpyoKingaku() 
'*  機能概要	: 伝票金額取得用のSQLを生成する
'*  引数		: xintMode : モード(0:日別 1:週合計 2:曜日平均 3:月度累計)
'*				: xintCode : コード(週合計モードの場合何週目か、曜日平均モードの場合曜日コード)
'*  戻り値		: SQL文字列
'*  備考		: 
'*  更新履歴	: Rev 12.10.16 新規作成  by 井上
'************************************************************************
Dim xIdx
Dim xSql
Dim xstrStartDate
Dim xstrEndDate
	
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
	If xintMode <> 2 Then
		xSql = xSql & "SELECT 仕入集計値"
		xSql = xSql & "     , 経費集計値"
		xSql = xSql & "     , 年月日"
	Else
		xSql = xSql & "SELECT Round(仕入集計値/実績日数, 2)"
		xSql = xSql & "     , Round(経費集計値/実績日数, 2)"
	End If
	xSql = xSql & "  FROM ("
	xSql = xSql & "SELECT  仕入集計値"
	xSql = xSql & "     , 経費集計値"
	xSql = xSql & "     , 年月日"
	xSql = xSql & "     , 実績日数"
	xSql = xSql & "  FROM ("

	Select Case xintMode
		Case 0		'日別の場合

			xSql = xSql & " SELECT"
			xSql = xSql & "		ISNULL(TBL_仕入.仕入集計値, 0) AS 仕入集計値, ISNULL(TBL_経費.経費集計値, 0) AS 経費集計値"
			xSql = xSql & "		, Z_年月日.年月日, 1 AS 実績日数"
			xSql = xSql & " FROM"
			xSql = xSql & "		(SELECT * FROM Z_年月日 WITH(NOLOCK) WHERE Z_年月日.年月日 BETWEEN '" & xstrStartDate & "' AND '" & xstrEndDate & "') Z_年月日"

		Case Else	'週合計、曜日平均、月度累計の場合 ⇒ 実績存在日数を取得

			xSql = xSql & " SELECT"
			xSql = xSql & "		SUM(ISNULL(仕入集計値, 0)) AS 仕入集計値, SUM(ISNULL(経費集計値, 0)) AS 経費集計値"
			xSql = xSql & "     , '' AS 年月日"
			If xintMode = 1 or xintMode = 3 Then
				'週合計、月度累計の場合、日数で割ることはしない
				xSql = xSql & " , 1 AS 実績日数"
			Else
				xSql = xSql & " , Count(年月日) AS 実績日数"
			End If
			xSql = xSql & "     , Sum(件数) AS 件数"
			xSql = xSql & "  FROM"
			xSql = xSql & "		(SELECT"
			xSql = xSql & "			SUM(ISNULL(TBL_仕入.仕入集計値, 0)) AS 仕入集計値, SUM(ISNULL(TBL_経費.経費集計値, 0)) AS 経費集計値"
			xSql = xSql & "			, Z_年月日.年月日"
			xSql = xSql & "			, Count(*) AS 件数"
			xSql = xSql & "		FROM"
			xSql = xSql & "			(SELECT * FROM Z_年月日 WITH(NOLOCK) WHERE Z_年月日.年月日 BETWEEN '" & xstrStartDate & "' AND '" & xstrEndDate & "') Z_年月日"
	End Select

	'仕入科目
	xSql = xSql & " LEFT JOIN"
	xSql = xSql & "		(SELECT"
	xSql = xSql & "			    SUM(ISNULL(F_小口現金出金F.金額,0)) AS 仕入集計値"
	xSql = xSql & "		       ,F_小口現金出金F.年月日"
	xSql = xSql & "		   FROM F_小口現金出金F WITH(NOLOCK)"
	xSql = xSql & "       INNER JOIN M_小口現金科目 WITH(NOLOCK)"
	xSql = xSql & "          ON F_小口現金出金F.企業CD = M_小口現金科目.企業CD"
	xSql = xSql & "         AND F_小口現金出金F.科目CD = M_小口現金科目.科目CD"
 	xSql = xSql & "       WHERE M_小口現金科目.経費区分=0"
	xSql = xSql & "         AND EXISTS (" & cfGetSelectedTenpoExistsSql(apstrFcMode, aplngLogonKigyoCd, apstrLogonUserId, 9, aplngSelKigyoCd, apstrTenpoIndexCsv, "F_小口現金出金F") & ")"
 	xSql = xSql & "         AND F_小口現金出金F.年月日 BETWEEN '" & xstrStartDate & "' AND '" & xstrEndDate & "'"
	xSql = xSql & "       GROUP BY F_小口現金出金F.年月日"
	xSql = xSql & "     ) TBL_仕入"
	xSql = xSql & "	ON	Z_年月日.年月日 = TBL_仕入.年月日"
	xSql = xSql & "	AND	TBL_仕入.仕入集計値 > 0"
	'経費科目
	xSql = xSql & " LEFT JOIN"
	xSql = xSql & "		(SELECT"
	xSql = xSql & "			    SUM(ISNULL(F_小口現金出金F.金額,0)) AS 経費集計値"
	xSql = xSql & "		       ,F_小口現金出金F.年月日"
	xSql = xSql & "		   FROM F_小口現金出金F WITH(NOLOCK)"
	xSql = xSql & "       INNER JOIN M_小口現金科目 WITH(NOLOCK)"
	xSql = xSql & "          ON F_小口現金出金F.企業CD = M_小口現金科目.企業CD"
	xSql = xSql & "         AND F_小口現金出金F.科目CD = M_小口現金科目.科目CD"
 	xSql = xSql & "       WHERE M_小口現金科目.経費区分=1"
	xSql = xSql & "         AND EXISTS (" & cfGetSelectedTenpoExistsSql(apstrFcMode, aplngLogonKigyoCd, apstrLogonUserId, 9, aplngSelKigyoCd, apstrTenpoIndexCsv, "F_小口現金出金F") & ")"
 	xSql = xSql & "         AND F_小口現金出金F.年月日 BETWEEN '" & xstrStartDate & "' AND '" & xstrEndDate & "'"
	xSql = xSql & "       GROUP BY F_小口現金出金F.年月日"
	xSql = xSql & "     ) TBL_経費"
	xSql = xSql & "	ON	Z_年月日.年月日 = TBL_経費.年月日"
	xSql = xSql & "	AND	TBL_経費.経費集計値 > 0"

	Select Case xintMode
		Case 0		'日別の場合

			xSql = xSql & " WHERE"
			xSql = xSql & "		NOT (TBL_仕入.仕入集計値 IS NULL AND TBL_経費.経費集計値 IS NULL)"

		Case Else	'週合計、曜日平均、月度累計の場合 ⇒ 実績存在日数を取得

			xSql = xSql & "		WHERE"
			xSql = xSql & "			NOT (TBL_仕入.仕入集計値 IS NULL AND TBL_経費.経費集計値 IS NULL )"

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
	xSql = xSql & "   ) WK_TBL3"
	If xintMode = 0 Then
		xSql = xSql & " ORDER BY 年月日"
	End If


	'SQLを返却
	afGetSql_SelectDenpyoKingaku = xSql
	
End Function
%>

<%
Sub asGetHtml_DayBlock(xintAvgFlag, xintYoubi, xstrDate, xstrValue1, xstrValue2)
'************************************************************************
'*  関数名		: Sub asGetHtml_DayBlock() 
'*  機能概要	: カレンダ日付部のHTMLを出力する
'*  引数		: xintAvgFlag : 平均ﾌﾗｸﾞ(0:通常 1:平均ﾌﾞﾛｯｸ)
'*				: xintYoubi   : 曜日ｺｰﾄﾞ(0:平均 1:日 2:月 3:火 4:水 5:木 6:金 7:土 9:祝祭日)
'*				: xstrDate    : 日付(yyyy/mm/dd)
'*				: xstrValue1  : 仕入科目
'*				: xstrValue2  : 経費科目
'*  備考		: 
'*  更新履歴	: Rev 12.10.16 新規作成  by 井上
'************************************************************************
Dim xstrClassName_Block
Dim xstrClassName_Day
Dim xstrDay
	
Dim xDispItem1
Dim xDispItem2
	
	'日付セルインデックスを進める
	apintCellIndex = apintCellIndex + 1
	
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
	
	'日付文字列の取得
	If xstrDate = "" Then
		xstrDay = "&nbsp;"
	Else
		xstrDay = CStr(CInt(Right(apCalendar(1, apintIdx), 2)))
	End If

	If xstrValue1 <> "" Then
		'■表示値を整形
		'-- 仕入科目
		xDispItem1 = cfIIf(xstrValue1 = "0", 0, FormatNumber(CCur(xstrValue1), 0))
		'-- 経費科目
		xDispItem2 = cfIIf(xstrValue2 = "0", 0, FormatNumber(CCur(xstrValue2), 0))
	Else
		xDispItem1 = "&nbsp;"
		xDispItem2 = "&nbsp;"
	End If
	
	If (apblnFlagSmartFhone = True) Then
	%>
		<tr><%
			If (xstrDate <> "") Then
			%>
				<td class="<%= xstrClassName_Block%>" style="width:30px;">
					<span class="<%= xstrClassName_Day%>"><%= xstrDay%></span>
				</td>
				<td class="<%= xstrClassName_Block%>" style="width:30px;">
					<span class="<%= xstrClassName_Day%>"><%= Left(WeekDayName(WeekDay(xstrDate)), 1)%></span>
				</td>
			<%
			Else
			%>
				<td colspan="2" class="<%= xstrClassName_Block%>">
					<span class="<%= xstrClassName_Day%>"><%= CInt(Right(apstrGatsudo, 2))%>月度<br>累計</span>
				</td>
			<%
			End If
			%>
			<td class="<%= xstrClassName_Block%>" style ="text-align:left;border-right:none">
				<table>
				<tr>
				<td style="height:28px;">
					<span class="CalendarValueNormal"><%= xDispItem1%></span>
				</td>
				</tr>	
				<tr>	
				<td style="height:28px;">
					<span class="CalendarValueNormal"><%= xDispItem2%></span>
				</td>
				</tr>	
				</table>
			</td>
			<td class="<%= xstrClassName_Block%>" style="width:20px; text-align:right;border-left:none">
				<%
				If xstrDay <> "&nbsp;" and InStr(apstrTenpoIndexCsv, ",") = 0 Then
				%>
					<% If Instr(apstrCommentList, Right(xstrDate,2)) = 0 Then%>
					<img src="../tff000/images/comment_not_exist.gif" class="CalendarCommentImage img_button" id="idCalendarCommentImage_<%= apintCellIndex%>" onclick="asjOpenCommentInputArea(<%= apintCellIndex%>,'<%= xstrDate%>');" WIDTH="16" HEIGHT="15">
					<%Else%>
					<img src="../tff000/images/comment_exist.gif" class="CalendarCommentImage img_button" id="idCalendarCommentImage_<%= apintCellIndex%>" onclick="asjOpenCommentInputArea(<%= apintCellIndex%>,'<%= xstrDate%>');" WIDTH="16" HEIGHT="15">				
					<%End If %>
				<%
				End If
				%>
			</td>
		</tr>
	<%
	Else
		If xstrValue1 <> "" Then
		%>
			<td class="<%= xstrClassName_Block%>">
				<div style="position:relative; width:100%; height:100%">
					<%
					'コメントアイコン
					If (xintAvgFlag = 0) And (InStr(apstrTenpoIndexCsv, ",") = 0) Then
					%>
						<% If Instr(apstrCommentList, Right(xstrDate,2)) = 0 Then%>
						<img src="../tff000/images/comment_not_exist.gif" class="CalendarCommentImage img_button" id="idCalendarCommentImage_<%= apintCellIndex%>" WIDTH="16" HEIGHT="15">
						<% Else %>
						<img src="../tff000/images/comment_exist.gif" class="CalendarCommentImage img_button" id="idCalendarCommentImage_<%= apintCellIndex%>" WIDTH="16" HEIGHT="15">
						<% End If %>
					<%
					End If
					
					'日付文字
					%>
					<span class="<%= xstrClassName_Day%>"><%= xstrDay%></span>
					<%
					
					'実績
					%>
					<br>
					<%
					If cfEqDeviceType(G_CON_DEVICE_PC) Then
					%>
						<div id="idCalendarCellInfo_<%= apintCellIndex%>" onclick="asjCalendarToolTipShow(<%= apintCellIndex%>);" onmouseout="asjCalendarToolTipHide();">
					<%
					Else
					%>
						<div id="idCalendarCellInfo_<%= apintCellIndex%>">
					<%
					End If
					%>
					<br>
						<div align="right"><span class="CalendarValueNormal"><%= xDispItem1%></span></div>
						<div align="right"><span class="CalendarValueNormal"><%= xDispItem2%></span></div>
					</div>
				</div>
				<input type="hidden" id="hidCalendarLinkDate_<%= apintCellIndex%>" value="<%= xstrDate%>">
				<input type="hidden" id="hidCalenderLinkWeekDate_<%= apintCellIndex %>" value="<%=xintYoubi %>">
			</td>
		<%
		Else
		%>
			<td class="<%= xstrClassName_Block%>">
				<div style="position:relative; width:100%; height:100%">
					<%
					'コメントアイコン
					If xstrDay <> "&nbsp;" and (xintAvgFlag = 0) And (InStr(apstrTenpoIndexCsv, ",") = 0) Then
					%>
						<% If Instr(apstrCommentList, Right(xstrDate,2)) = 0 Then%>
						<img src="../tff000/images/comment_not_exist.gif" class="CalendarCommentImage img_button" id="idCalendarCommentImage_<%= apintCellIndex%>" WIDTH="16" HEIGHT="15">
						<% Else %>
						<img src="../tff000/images/comment_exist.gif" class="CalendarCommentImage img_button" id="idCalendarCommentImage_<%= apintCellIndex%>" WIDTH="16" HEIGHT="15">
						<% End If %>
					<%
					End If

					'日付文字
					%>
					<span class="<%= xstrClassName_Day%>"><%= xstrDay%></span>
				</div>
				<input type="hidden" id="hidCalendarLinkDate_<%= apintCellIndex%>" value="<%= xstrDate%>">
				<input type="hidden" id="hidCalenderLinkWeekDate_<%= apintCellIndex %>" value="<%=xintYoubi %>">
			</td>
		<%
		End If
	End If
	
End Sub
%>