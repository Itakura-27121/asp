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
<!--#INCLUDE FILE="../../common_t/selectbox/common.asp"-->
<!--#INCLUDE FILE="../../common/multidevice.asp"-->
<%
'************************************************************************
'*  ファイル名	: meisai_Ajax_Graph.asp
'*  機能概要	: 売上ポータルのグラフ表示を行う
'*  備考		:
'*  更新履歴	: Rev 11.5.6 新規作成 by 鈴木
'************************************************************************
	Dim xIdx
	Dim xIdx2
	Dim xSql
	Dim xTempCnt
	Dim xTempTbl()
	Dim apcurGraphMaxValue		'グラフ最大値
	
	'引継値格納変数
	Dim apstrLogonKigyoCd		'ログオン企業CD
	Dim apstrLogonKigyoType		'ログオン企業種別
	Dim apstrLogonUserId		'ログオンユーザID
	Dim apstrSelKigyoCd			'選択企業CD
	Dim apstrTenpoIndexCsv		'対象店舗インデックスのCSV
	Dim apstrFcMode				'FCモード
	Dim apintDefaultYear		'初期表示年度
	Dim apstrDefaultMonth		'初期表示年月度
	Dim apstrNendoStartMonth	'年度開始月
	Dim apstrNendoEndMonth		'年度終了月
	Dim apintShiftMonth			'シフト月数
	Dim apintBunsekiKingaku		'分析金額
	
	'『M_環境設定_売上_基本設定』のデータ保持用配列
	Dim apSettingCnt
	Dim apSettingTbl()
	
	'月別売上データ
	' 列0 : 月度(yyyy/mm)
	' 列1 : 予算金額
	' 列2 : 実績金額
	' 列3 : 達成率
	Dim apGatsudoData()
	
	'年度データ
	' 列0 : 予算金額
	' 列1 : 実績金額
	Dim apNendoData()
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
	'--------------------------------------------------------
	' 引継値取得
	'--------------------------------------------------------
	apstrLogonKigyoCd    = Trim(CStr(Request("hidLogonKigyoCd")))
	apstrLogonKigyoType  = Trim(CStr(Request("hidLogonKigyoType")))
	apstrLogonUserId     = Trim(CStr(Request("hidLogonUserId")))
	apstrSelKigyoCd      = Trim(CStr(Request("hidSelKigyoCd")))
	apstrTenpoIndexCsv   = Trim(CStr(Request("hidTenpoIndexCsv")))
	apstrFcMode          = Trim(CStr(Request("hidFcMode")))
	apintDefaultYear     = CInt(Trim(CStr(Request("hidDefaultYear"))))
	apstrDefaultMonth    = Trim(CStr(Request("hidDefaultMonth")))
	apstrNendoStartMonth = Trim(CStr(Request("hidNendoStartMonth")))
	apintShiftMonth      = CInt(Trim(CStr(Request("hidShiftMonth"))))
	apintBunsekiKingaku  = CInt(Trim(CStr(Request("hidBunsekiKingaku"))))
	'日付の調整
	Dim xintDiffMonth
	Dim xintDiffYear
	If apintShiftMonth = 0 Then
		xintDiffMonth = DateDiff("m", apstrNendoStartMonth & "/01", apstrDefaultMonth & "/01")
	Else
		apstrDefaultMonth = Format(DateAdd("m", apintShiftMonth, apstrDefaultMonth & "/01"), "yyyy/mm")
		xintDiffMonth = DateDiff("m", apstrNendoStartMonth & "/01", apstrDefaultMonth & "/01")
	End If
	If xintDiffMonth < 0 Then
		'シフト後月度が初期表示年度開始日よりも前の場合
		xintDiffYear = Fix((xintDiffMonth+1) / 12) - 1
	Else
		xintDiffYear = Fix(xintDiffMonth / 12)
	End if
	If xintDiffYear <> 0 Then
		apintDefaultYear   = apintDefaultYear + xintDiffYear
		apstrNendoStartMonth = Format(DateAdd("yyyy", xintDiffYear, apstrNendoStartMonth & "/01"), "yyyy/mm")
	End If
	apstrNendoEndMonth = Format(DateAdd("m", 11, apstrNendoStartMonth & "/01"), "yyyy/mm")
	
	'--------------------------------------------------------
	' 『M_環境設定_売上_基本設定』の設定値を取得
	'--------------------------------------------------------
	xSql = ""
	xSql = xSql & "SELECT 表示項目1"
	xSql = xSql & "  FROM M_環境設定_売上_基本設定"
	xSql = xSql & " WHERE 企業CD IN (0, " & apstrLogonKigyoCd & ")"
	xSql = xSql & " ORDER BY 企業CD DESC"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, apSettingCnt, apSettingTbl, True)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "(meisai_Ajax_Graph.asp):" & err.Description & "【SQL】" & xSql, "Error", "taf000")	
			Response.End()
		Case SQL_DATA_NONE
			ReDim apSettingTbl(0, 0)
			apSettingTbl(0, 0) = "3"
	End Select
	
	'--------------------------------------------------------
	' 該当年度の月別売上データ取得
	'--------------------------------------------------------
	'金額が全て"0"の月度配列を作成
	Redim apGatsudoData(3, 11)
	For xIdx = 0 To 11
		apGatsudoData(0, xIdx) = Format(DateAdd("m", xIdx, apstrNendoStartMonth & "/01"), "yyyy/mm")
		apGatsudoData(1, xIdx) = "0"
		apGatsudoData(2, xIdx) = "0"
		apGatsudoData(3, xIdx) = "0"
	Next
	'月別売上データ取得用SQLを作成
	xSql = ""
	xSql = xSql & "SELECT IsNull(WK_実績.売上年月, WK_予算.売上年月) AS 売上年月"
	xSql = xSql & "     , IsNull(WK_予算.金額, 0) AS 予算金額"
	xSql = xSql & "     , IsNull(WK_実績.金額, 0) AS 実績金額"
	xSql = xSql & "  FROM (SELECT A_月別売上F.売上年月"
	Select Case apintBunsekiKingaku	'分析金額
		Case 0 '総売上(税込)
			xSql = xSql & "             , Sum(A_月別売上F.総売上 + A_月別売上F.消費税) AS 金額"
		Case 2 '純売上(税込)
			xSql = xSql & "             , Sum(A_月別売上F.純売上 + A_月別売上F.消費税) AS 金額"
		Case 3 '純売上(税抜)
			xSql = xSql & "             , Sum(A_月別売上F.純売上) AS 金額"
		Case Else '総売上(税抜)
			xSql = xSql & "             , Sum(A_月別売上F.総売上) AS 金額"
	End Select
	xSql = xSql & "          FROM " & cfGetJissekiDataSubQuery("A_月別売上F", apstrNendoStartMonth, apstrNendoEndMonth, apstrFcMode, apstrLogonKigyoCd, apstrLogonUserId, 0, apstrSelKigyoCd, apstrTenpoIndexCsv, "", True)
	xSql = xSql & "         WHERE A_月別売上F.売上年月 >= '" & apstrNendoStartMonth & "'"
	xSql = xSql & "           AND A_月別売上F.売上年月 <= '" & apstrNendoEndMonth & "'"
	xSql = xSql & "         GROUP BY"
	xSql = xSql & "               A_月別売上F.売上年月"
	xSql = xSql & "       ) WK_実績"
	xSql = xSql & "  FULL JOIN"
	xSql = xSql & "       (SELECT A_月別売上予算F.売上年月"
	xSql = xSql & "             , SUM(IsNull(A_月別売上予算F.金額, 0)) AS 金額"
	xSql = xSql & "          FROM " & cfGetJissekiDataSubQuery("A_月別売上予算F", apstrNendoStartMonth, apstrNendoEndMonth, apstrFcMode, apstrLogonKigyoCd, apstrLogonUserId, 0, apstrSelKigyoCd, apstrTenpoIndexCsv, "", True)
	xSql = xSql & "         WHERE A_月別売上予算F.売上年月 >= '" & apstrNendoStartMonth & "'"
	xSql = xSql & "           AND A_月別売上予算F.売上年月 <= '" & apstrNendoEndMonth & "'"
	xSql = xSql & "         GROUP BY"
	xSql = xSql & "               A_月別売上予算F.売上年月"
	xSql = xSql & "       ) WK_予算"
	xSql = xSql & "    ON WK_実績.売上年月 = WK_予算.売上年月"
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       売上年月"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, True)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "(meisai_Ajax_Graph.asp):" & err.Description & "【SQL】" & xSql, "Error", "taf000")	
			Response.End()
		Case SQL_SUCCESS
			xIdx2 = 0
			apcurGraphMaxValue = 0
			For xIdx = 0 To 11
				If apGatsudoData(0, xIdx) = xTempTbl(0, xIdx2) Then
					Dim xValueYosan
					Dim xValueJisseki
					xValueYosan   = CCur(xTempTbl(1, xIdx2))
					xValueJisseki = CCur(xTempTbl(2, xIdx2))
					apGatsudoData(1, xIdx) = CStr(xValueYosan)
					apGatsudoData(2, xIdx) = CStr(xValueJisseki)
					If xValueYosan <> 0 Then
						apGatsudoData(3, xIdx) = CStr(Fix(100 * (xValueJisseki / xValueYosan)))
						If xValueJisseki > 0 and CCur(Fix(100 * (xValueJisseki / xValueYosan))) < 1 Then
							apGatsudoData(3, xIdx) = "1"
						End If
					Else
						apGatsudoData(3, xIdx) = "0"
					End If
					'グラフ最大値判断
					If xValueYosan > apcurGraphMaxValue Then
						apcurGraphMaxValue = xValueYosan
					End If
					If xValueJisseki > apcurGraphMaxValue Then
						apcurGraphMaxValue = xValueJisseki
					End If
					'インデックスを進める
					xIdx2 = xIdx2 + 1
					If xIdx2 > UBound(xTempTbl, 2) Then
						xIdx = 11
					End If
				End If
			Next
	End Select
	
	'--------------------------------------------------------
	' 年度売上データ取得
	'--------------------------------------------------------
	xSql = ""
	xSql = xSql & "SELECT Sum(IsNull(WK_予算.金額, 0)) AS 予算金額"
	xSql = xSql & "     , Sum(IsNull(WK_実績.金額, 0)) AS 実績金額"
	xSql = xSql & "  FROM (SELECT A_月別売上F.売上年月"
	Select Case apintBunsekiKingaku	'分析金額
		Case 0 '総売上(税込)
			xSql = xSql & "             , Sum(A_月別売上F.総売上 + A_月別売上F.消費税) AS 金額"
		Case 2 '純売上(税込)
			xSql = xSql & "             , Sum(A_月別売上F.純売上 + A_月別売上F.消費税) AS 金額"
		Case 3 '純売上(税抜)
			xSql = xSql & "             , Sum(A_月別売上F.純売上) AS 金額"
		Case Else '総売上(税抜)
			xSql = xSql & "             , Sum(A_月別売上F.総売上) AS 金額"
	End select
	xSql = xSql & "          FROM " & cfGetJissekiDataSubQuery("A_月別売上F", apstrNendoStartMonth, apstrNendoEndMonth, apstrFcMode, apstrLogonKigyoCd, apstrLogonUserId, 0, apstrSelKigyoCd, apstrTenpoIndexCsv, "", True)
	xSql = xSql & "         WHERE A_月別売上F.売上年月 >= '" & apstrNendoStartMonth & "'"
	xSql = xSql & "           AND A_月別売上F.売上年月 <= '" & apstrNendoEndMonth & "'"
	xSql = xSql & "         GROUP BY"
	xSql = xSql & "               A_月別売上F.売上年月"
	xSql = xSql & "       ) WK_実績"
	xSql = xSql & "  FULL JOIN"
	xSql = xSql & "       (SELECT A_月別売上予算F.売上年月"
	xSql = xSql & "             , SUM(IsNull(A_月別売上予算F.金額, 0)) AS 金額"
	xSql = xSql & "          FROM " & cfGetJissekiDataSubQuery("A_月別売上予算F", apstrNendoStartMonth, apstrNendoEndMonth, apstrFcMode, apstrLogonKigyoCd, apstrLogonUserId, 0, apstrSelKigyoCd, apstrTenpoIndexCsv, "", True)
	xSql = xSql & "         WHERE A_月別売上予算F.売上年月 >= '" & apstrNendoStartMonth & "'"
	xSql = xSql & "           AND A_月別売上予算F.売上年月 <= '" & apstrNendoEndMonth & "'"
	xSql = xSql & "         GROUP BY"
	xSql = xSql & "               A_月別売上予算F.売上年月"
	xSql = xSql & "       ) WK_予算"
	xSql = xSql & "    ON WK_実績.売上年月 = WK_予算.売上年月"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, True)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "(meisai_Ajax_Graph.asp):" & err.Description & "【SQL】" & xSql, "Error", "taf000")	
			Response.End()
		Case SQL_DATA_NONE
			Redim apNendoData(1, 0)
			apNendoData(0, 0) = "0"
			apNendoData(1, 0) = "0"
		Case SQL_SUCCESS
			Redim apNendoData(1, 0)
			apNendoData(0, 0) = xTempTbl(0, 0)
			apNendoData(1, 0) = xTempTbl(1, 0)
	End Select
	
	
	'--------------------------------------------------------
	' HTML作成
	'--------------------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
%>

<div id="idGraphHeader">
	<%= apintDefaultYear%>年度売上
</div>

<div id="idGraphMain">
	
	<table style="width:100%;border:1px solid black;">
	<%'余白%>
	<tr style="height:5px;">
		<td colspan="12"></td>
	</tr>
	<%'縦棒グラフ%>
	<tr style="height:200px;">
		<%For xIdx = 0 To 11%>
		<td style="padding:0 0 0 0; height:200px;">
			<%
			If apcurGraphMaxValue <> 0 Then
				Call asCreateMontlyGraphHtml(CCur(apGatsudoData(1, xIdx)), CCur(apGatsudoData(2, xIdx)))
			End If
			%>
		</td>
		<%Next%>
	</tr>
	<%'月度表示%>
	<tr>
		<%For xIdx = 0 To 11%>
		<td class="GraphGatsudoCell"><%= CInt(Right(apGatsudoData(0, xIdx), 2))%>月</td>
		<%Next%>
	</tr>
	<%'月別達成率%>
	<tr>
		<%For xIdx = 0 To 11%>
		<td class="GraphRatePerMonthCell"><%= apGatsudoData(3, xIdx)%></td>
		<%Next%>
	</tr>
	<tr>
		<td colspan="12" class="GraphRatePerMonthCell" style="text-align:right;">(％)</td>
	</tr>
	<%'年度達成率(予算金額が"0"以外の場合のみ出力)%>
	<%If apNendoData(0, 0) <> "0" Then%>
	<tr style="height:30px;">
		<td colspan="12" style="padding:0 0 0 0;">
			<table style="width:100%">
			<tr style="height:20px;">
				<%If apNendoData(1, 0) = "0" Then%>
				<td style="width:100%" class="GraphYosanPerYearBar"></td>
				<%ElseIf CCur(apNendoData(0, 0)) > CCur(apNendoData(1, 0)) Then%>
				  <%IF CCur(apNendoData(1, 0)) > 0 and CCur(Fix(100 * (CCur(apNendoData(1, 0)) / CCur(apNendoData(0, 0))))) < 1 Then%>
				  <td style="width:1%" class="GraphJissekiPerYearBar"></td>
				  <%Else%>
				  <td style="width:<%= Fix(100 * (CCur(apNendoData(1, 0)) / CCur(apNendoData(0, 0))))%>%" class="GraphJissekiPerYearBar"></td>
				  <%End If%>
				  <td style="width:*" class="GraphYosanPerYearBar"></td>
				<%Else%>
				  <%IF CCur(apNendoData(0, 0)) > 0 and CCur(Fix(100 * (CCur(apNendoData(0, 0)) / CCur(apNendoData(1, 0))))) < 1 Then%>
				  <td style="width:1%" class="GraphYosanPerYearBar"></td>
				  <%Else%>
				  <td style="width:<%= Fix(100 * (CCur(apNendoData(0, 0)) / CCur(apNendoData(1, 0))))%>%" class="GraphYosanPerYearBar"></td>
				  <%End If%>
				  <td style="width:*" class="GraphJissekiPerYearBar"></td>
				<%End If%>
			</tr>
			</table>
			<div style="width:100%; line-height:20px; text-align:center; margin-top:-20px; vertical-align:middle; color:white;">
				<span style="font-weight:bold; font-size:14px;">年間予算：</span>
				<%= cfChgKingaku(apNendoData(0, 0))%>
				<span style="font-weight:bold; font-size:14px;">　達成率：</span>
				<%'小数第２位で切り上げ%>
				<%= Int(100 * (CCur(apNendoData(1, 0)) / CCur(apNendoData(0, 0))) * (-10)) * (-1) / 10%>％
			</div>
		</td>
	</tr>
	<%End If%>
	<%'注釈%>
	<tr style="height:30px;">
		<td colspan="12">
			<table style="margin-left:5px;">
			<tr style="height:10px;">
				<td class="GraphYosanPerYearBar" style="width:30px"></td>
				<td style="width:30px;">予算</td>
				<td class="GraphJissekiPerYearBar" style="width:30px"></td>
				<td style="width:30px;">実績</td>
			</tr>
			</table>
		</td>
	</tr>
	</table>
	
</div>



<%
Sub asCreateMontlyGraphHtml(xcurValue_Y, xcurValue_J)
	Dim xintGraphRate_Y	'グラフ高さの割合(予算)
	Dim xintGraphRate_J	'グラフ高さの割合(実績)
	xintGraphRate_Y = Fix(100 * (xcurValue_Y / apcurGraphMaxValue))
	xintGraphRate_J = Fix(100 * (xcurValue_J / apcurGraphMaxValue))
	If xcurValue_Y > 0 and CCur(xintGraphRate_Y) < 1 Then
		xintGraphRate_Y = 1
	End If
	If xcurValue_J > 0 and CCur(xintGraphRate_J) < 1 Then
		xintGraphRate_J = 1
	End If
%>
<table style="height:100%; width:100%">
<tr>
	<td style="width:10%;">
	</td>
	<td style="width:40%; padding:0 0 0 0;">
		<%If xcurValue_Y <> 0 Then%>
		<table style="height:100%; width:100%;">
			<tr style="height:*"><td></td></tr>
			<tr style="height:<%= xintGraphRate_Y%>%"><td class="GraphYosanPerMonthBar"></td></tr>
		</table>
		<%End If%>
	</td>
	<td style="width:40%; padding:0 0 0 0;">
		<%If xcurValue_J <> 0 Then%>
		<table style="height:100%; width:100%;">
			<tr style="height:*"><td></td></tr>
			<tr style="height:<%= xintGraphRate_J%>%"><td class="GraphJissekiPerMonthBar"></td></tr>
		</table>
		<%End If%>
	</td>
	<td style="width:10%;">
	</td>
</tr>
</table>
<%	
End Sub
%>
