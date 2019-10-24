<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="const.asp"-->
<%
'************************************************************************
'*  ファイル名　　: meisai.asp
'*  機能概要　　　: 明細画面を表示
'*  備考　　　　　: gef040からの移行(ﾌﾟﾛｸﾞﾗﾑ名のみ変更。仕様書はgef040のまま)
'*  　　　　　　　: →Rev 12.8.3 より新系プログラムに変更
'*  更新履歴　　　: Rev 11.9.26 新規作成 by 神田
'*  　　　　　　　: Rev 12.8.3  新勤怠4次対応 by 神田
'*				  : Rev 12.11.21 iOS6,Android4対応 by 高木
'*				  : Rev 12.12.13 年セレクトの範囲修正 by 神田
'************************************************************************
%>

<%
Response.Charset = "Shift_JIS"


	'メイン
	Call asMain
	
	'データベース切断
	Call cfCloseDatabase

	If apintErrCd <> 0 Then
	'エラー画面表示
		Select Case apstrPhase
			Case P_CON_PHASE_EXECUTE, P_CON_PHASE_RETRY
				'実行中
				Call asMakeErrorMessageHtml()
			Case Else
				'初期表示・処理結果
				Call asMakeErrorHtml()
		End Select
	End If


Sub asMain()


	'ｾｯｼｮﾝﾁｪｯｸ
	If Not(cfSessionCheck_t) Then
		Exit Sub
	End If
	
	'DB接続
	If Not(cfConnectDatabase) Then
		Exit Sub
	End If


	apintErrCd = 0
	'ｾｯｼｮﾝ値の取得
	aplngLogonKigyoCd = CLng(Trim(CStr(Session("wk_ComCD"))))
	aplngTenpoCd	  = CLng(Trim(CStr(Session("wk_BrcCD"))))
	apintTenpoKbn	  = 9
	apintFcMode       = CInt(Right(Session("PROCID"),1))
	apstrLogonUserId  = Session("LOGONID")
	
	'フェーズ決定
	apstrPhase = CStr(Trim(Request("processing")))

	'引継項目(検索部)
	apstrKensakuTenpoIdx = CStr(Trim(Request("selTenpo")))		'検索店舗CDのINDEX
	'引継項目(明細部)
	apstrKensakuTenpoCD  = CStr(Trim(Request("hidTenpoCode")))	'検索店舗CD
	apstrDateFrom        = CStr(Trim(Request("hidDateFrom")))	'対象日付From
	apstrDateTo          = CStr(Trim(Request("hidDateTo")))		'対象日付To

	'店舗CDを取得
	If apstrKensakuTenpoIdx <> "" Then
		If Not afGetTenpoCd() Then Exit Sub
	End If


	'◆◆データ取得・実行◆◆
	Select Case apstrPhase
		Case P_CON_PHASE_CHECK
		'入力チェック
			'E_人員配置Fの存在チェック
			If Not afCheckData() Then Exit Sub

		Case P_CON_PHASE_EXECUTE
		'人員配置処理実行
			'監視テーブルに登録
			If Not asCreateData() Then Exit Sub
			'監視テーブルデータ取得
			If Not afGetData() Then Exit Sub

		Case Else
		'初期表示・実行結果
			'監視テーブルデータ取得
			If Not afGetData() Then Exit Sub

	End Select


	'◆◆データ表示◆◆
	Select Case apstrPhase
		Case P_CON_PHASE_SEARCH
		'初期表示
			Call asMakeHTML_Meisai()

		Case P_CON_PHASE_EXECUTE, P_CON_PHASE_RETRY
		'実行中・処理結果
			Call asMakeHTML_Meisai_OnlyMessage()
	End Select


	'◆◆EXE実行◆◆
	Select Case apstrPhase
		Case P_CON_PHASE_EXECUTE
			'人員配置処理実行
			If Not afExecuteData() Then Exit Sub
		Case Else
	End Select


	'◆◆JavaScript関数作成◆◆
	Call asJavaScript_Meisai()

End Sub
%>

<%
Function afGetTenpoCd()
'************************************************************************
'*  関数名　　　: Function afGetTenpoCd()
'*  機能概要　　: 店舗INDEXから店舗CDを取得
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.8.3 新規作成 by 神田
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()
Dim xTenpoIdx
Dim xIdx
Dim xKigyoCd

	afGetTenpoCd = False

	xTenpoIdx = Replace(apstrKensakuTenpoIdx,"0,","")
	xKigyoCd  = aplngLogonKigyoCd
	
	xSql = ""
	xSql = xSql & "SELECT 企業CD"
	xSql = xSql & "      ,店舗CD"
	xSql = xSql & "  FROM (" & cfGetSelectedTenpoSubQuery(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, "", xKigyoCd, xTenpoIdx)
	xSql = xSql & "       ) WK_選択店舗"
	'店舗CDﾃﾞｰﾀ取得
	Select Case cfMkArraySearchData(xSql, xCnt, xData, False)
		Case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(err.number, "afGetTenpoCd(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			apintErrCd = P_CON_ERR_DB_ERROR
			Exit Function
		Case SQL_DATA_NONE
			apintErrCd = P_CON_ERR_DB_ERROR
			Exit Function
		Case SQL_SUCCESS
			apstrKensakuTenpoCD = xData(1,0)
	End Select

	afGetTenpoCd = True

End Function
%>

<%
Function afGetData()
'************************************************************************
'*  関数名　　　: Function afGetData()
'*  機能概要　　: データ取得
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.8.3 新規作成 by 神田
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()

	afGetData = False


	xSql = ""
	xSql = xSql & " SELECT 作成対象日付From "
	xSql = xSql & "      , 作成対象日付To "
	xSql = xSql & "      , 更新日付 "
	xSql = xSql & "      , 実行年月日 "
	xSql = xSql & "      , 実行部署CD "
	xSql = xSql & "      , 実行結果 "
	xSql = xSql & "      , ISNULL(ｺﾒﾝﾄ, '') AS ｺﾒﾝﾄ "
	xSql = xSql & "   FROM E_人員配置監視F "
	xSql = xSql & "  WHERE 企業CD = " & aplngLogonKigyoCd
	xSql = xSql & "    AND 店舗CD = " & apstrKensakuTenpoCD
	Select Case cfMkArraySearchData(xSql, xCnt, xData, False)
		Case SQL_SUCCESS
			apstrZenkaiFrom    = xData(0,0)
			apstrZenkaiTo      = xData(1,0)
			apstrZenkaiDate    = xData(2,0)
			apstrZenkaiLast    = xData(3,0)
			apstrZenkaiBusho   = xData(4,0)
			apstrZenkaiResult  = xData(5,0)
			apstrZenkaiComment = xData(6,0)
			'ﾃﾞｰﾀ有りﾌﾗｸﾞ
			apblnExecuteFlg    = True

		Case SQL_DATA_NONE
			apstrZenkaiFrom    = ""
			apstrZenkaiTo      = ""
			apstrZenkaiDate    = "未実行"
			apstrZenkaiLast    = ""
			apstrZenkaiResult  = 0
			apstrZenkaiBusho   = 0
			apstrZenkaiComment = ""
			'ﾃﾞｰﾀ無しﾌﾗｸﾞ
			apblnExecuteFlg    = False

		Case Else
			Call csOutputLogTxt(Err.number, "afGetData(meisai.asp):" & Err.Description & ":" & xSql, "Error", SESSION("PROCID"))
			apintErrCd = P_CON_ERR_DB_ERROR
			Exit Function
	End Select


	afGetData = True

End Function
%>

<%
Function afCheckData()
'************************************************************************
'*  関数名　　　: Function afCheckData()
'*  機能概要　　: E_人員配置Fの存在チェック
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.8.3 新規作成 by 神田
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()

	afCheckData = False


	xSql = ""
	xSql = xSql & " SELECT TOP 1 企業CD "
	xSql = xSql & "   FROM E_人員配置F "
	xSql = xSql & "  WHERE 企業CD = " & aplngLogonKigyoCd
	xSql = xSql & "    AND 店舗CD = " & apstrKensakuTenpoCD
	xSql = xSql & "    AND 年月日 >= '" & apstrDateFrom & "'"
	xSql = xSql & "    AND 年月日 <= '" & apstrDateTo & "'"
	Select Case cfMkArraySearchData(xSql, xCnt, xData, False)
		Case SQL_SUCCESS
		'データ有り
			apblnDataCheckFlg = True

		Case SQL_DATA_NONE
		'データ無し
			apblnDataCheckFlg = False

		Case Else
		'エラー
			Call csOutputLogTxt(Err.number, "afCheckData(meisai.asp):" & Err.Description & ":" & xSql, "Error", SESSION("PROCID"))
			apintErrCd = P_CON_ERR_DB_ERROR
			Exit Function
	End Select


	afCheckData = True

End Function
%>

<%
Function asCreateData()
'************************************************************************
'*  関数名　　　: Function asCreateData()
'*  機能概要　　: データ登録処理(E_人員配置監視Fに登録)
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.8.3 新規作成 by 神田
'************************************************************************
Dim xCommand	'引数
Dim wshShell	'オブジェクト
Dim xSql
Dim xDateTime

On Error Resume Next

	asCreateData = False


	' E_人員配置監視Fに処理開始を設定
	xSql = ""
	xSql = xSql & " DELETE FROM E_人員配置監視F "
	xSql = xSql & "  WHERE 企業CD = " & aplngLogonKigyoCd
	xSql = xSql & "    AND 店舗CD = " & apstrKensakuTenpoCD
	objConn.Execute xSql
	If Err <> 0 Then
		Call csOutputLogTxt(Err.number, "asCreateData(meisai.asp):" & Err.Description & ":" & xSql, "Error", SESSION("PROCID"))
		apintErrCd = P_CON_ERR_DB_ERROR
		Exit Function
	End If

	xDateTime = Format(now, "yyyy/mm/dd") & " " & Format(now, "hh:nn:ss")
	xSql = ""
	xSql = xSql & " INSERT INTO E_人員配置監視F "
	xSql = xSql & " ( 企業CD "
	xSql = xSql & " , 店舗CD "
	xSql = xSql & " , 作成対象日付From "
	xSql = xSql & " , 作成対象日付To "
	xSql = xSql & " , 実行結果 "
	xSql = xSql & " , ﾕｰｻﾞID "
	xSql = xSql & " , 更新日付 "
	xSql = xSql & " ) VALUES ( "
	xSql = xSql & aplngLogonKigyoCd
	xSql = xSql & ", "  & apstrKensakuTenpoCD
	xSql = xSql & ", '" & apstrDateFrom & "'"
	xSql = xSql & ", '" & apstrDateTo & "'"
	xSql = xSql & ", 1 "
	xSql = xSql & ", '" & Session("LogonID") & "'"
	xSql = xSql & ", '" & xDateTime & "'"
	xSql = xSql & " ) "
	objConn.Execute xSql
	If Err <> 0 Then
		Call csOutputLogTxt(Err.number, "asCreateData(meisai.asp):" & Err.Description & ":" & xSql, "Error", SESSION("PROCID"))
		apintErrCd = P_CON_ERR_DB_ERROR
		Exit Function
	End If


	asCreateData = True

End Function
%>

<%
Function afExecuteData()
'************************************************************************
'*  関数名　　　: Function afExecuteData()
'*  機能概要　　: データ作成処理実行(tep040.exeの実行)
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.8.3 新規作成 by 神田
'************************************************************************
Dim xCommand	'引数
Dim wshShell	'オブジェクト
Dim xSql
Dim xDateTime

On Error Resume Next

	afExecuteData = False


	' EXE引数文字列を作成
	xCommand = CStr(ASPIT_TYPE)
	xCommand = xCommand & Right("00000000" & CStr(aplngLogonKigyoCd), 8)
	xCommand = xCommand & Right("0000" & CStr(apstrKensakuTenpoCD), 4)
	xCommand = xCommand & CStr(apstrDateFrom)
	xCommand = xCommand & CStr(apstrDateTo)
	xCommand = xCommand & Right("        " & CStr(Session("LogonID")), 8)

	Set wshShell = Server.CreateObject("WScript.Shell")
	wshShell.Run SERVER_EXEPATH & "tep040.exe " & xCommand
	Set wshShell = Nothing


	afExecuteData = True

End Function
%>

<%
Sub asMakeHTML_Meisai()
'************************************************************************
'*  関数名　　　: Sub asMakeHTML_Meisai()
'*  機能概要　　: HTML文作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.8.3 新規作成 by 神田
'*				: Rev 12.11.21 iOS6,Android4対応 by 高木
'************************************************************************
%>

<br>

<form action="meisai.asp" method="POST" name="frmCreate" target="fraMeisai">

<input type="hidden" name="hidKensakuTenpoCode" value="<%=apstrKensakuTenpoCD%>">
<input type="hidden" name="hidSystemDate"	id="hidSystemDate"	value="<%= cfSetDatetime() %>">

<%'★★ 人員配置データ ★★%>
<table width="100%">
	<tr>
		<td class="cell_header cell_center" colspan=2>人　員　配　置</td>
	</tr>
	<tr>
		<td class="cell_header cell_left" width="120px">年月日</td>
		<td class="cell_field cell_left"><%Call asSetDate("From")%>&nbsp;～&nbsp;<%Call asSetDate("To")%>
		</td>
	</tr>
	<tr>
		<td class="cell_header cell_left" width="120px">進捗状況</td>
		<td class="cell_field cell_left" id="tdProcess"><%=afGetProcessText()%></td>
	</tr>
</table>

<br>

<%'★★ 前回作成データ ★★%>
<table width="100%">
	<tr>
		<td class="cell_header cell_center" colspan=2>前回作成データ</td>
	</tr>
	<tr>
		<td class="cell_header cell_left" width="120px">前回作成日時</td>
		<td class="cell_field cell_left" id="tdZenkaiCreate"><%=afMakeZenkaiCreateText()%></td>
	</tr>
<%	If CBool(apblnExecuteFlg) Then%>
	<tr>
		<td class="cell_header cell_left" width="120px">前回作成対象日付</td>
		<td class="cell_field cell_left" id="tdZenkaiTaisho"><%=afMakeZenkaiTaishoText%></td>
	</tr>
<%	End If%>
</table>

<div id="divMeisaiSub"></div>

</form>
<%
End Sub
%>

<%
Sub asMakeHTML_Meisai_OnlyMessage()
'************************************************************************
'*  関数名　　　: Sub asMakeHTML_Meisai_OnlyMessage()
'*  機能概要　　: HTML文作成(メッセージのみ)
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.8.3 新規作成 by 神田
'************************************************************************
Dim xProgressTxt		'進捗状況

	'進捗状況
	xProgressTxt = afGetProcessText()
%>
	<span><%=xProgressTxt%></span>
<%
End Sub
%>

<%
Sub asSetDate(vKubun)
'************************************************************************
'*  関数名　　　: Sub asSetDate()
'*  機能概要　　: 日付セット
'*  引数　　　　: vKubun : 区分["From"/"To"]
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.8.3 新規作成 by 神田
'************************************************************************
Dim xNowYear	'現在の年
Dim xNowMonth	'現在の月
Dim xNowDate	'現在の日
Dim xIdx		'ｶｳﾝﾀ
Dim xCalTitle	'カレンダータイトル
Dim xMonthNum	'月数
Dim xCalFnc		'カレンダー関数
Dim xYearStart	'年範囲Start
Dim xYearEnd	'年範囲End

	If vKubun = "From" Then
		xCalTitle = "年月日From"
		xMonthNum = 0
		xCalFnc   = "asGetYoubiFrom"
	Else
		xCalTitle = "年月日To"
		xMonthNum = 1
		xCalFnc   = "asGetYoubiTo"
	End If

	xYearStart = CInt(DatePart("yyyy",now))
	xYearEnd   = xYearStart + 1

	xNowYear  = CInt(DatePart("yyyy",DateAdd("d",-xMonthNum,DateAdd("m",xMonthNum,now))))
	xNowMonth = CInt(DatePart("m",DateAdd("d",-xMonthNum,DateAdd("m",xMonthNum,now))))
	xNowDate  = CInt(DatePart("d",DateAdd("d",-xMonthNum,DateAdd("m",xMonthNum,now))))
%>

<%'▽▽▽ 年 ▽▽▽%>
	<select id="idYear<%=vKubun%>" name="selYear<%=vKubun%>" onchange="asGetYoubi('<%=vKubun%>');">
<%		For xIdx = xYearStart To xYearEnd
			If xIdx = xNowYear Then%>
				<option selected value=<%=xIdx%>><%=xIdx%></option>
<%			Else %>
				<option value=<%=xIdx%>><%=xIdx%></option>
<%			End If
		Next %>
	</select>年

<%'▽▽▽ 月 ▽▽▽%>
	<select id="idMonth<%=vKubun%>" name="selMonth<%=vKubun%>" onchange="asGetYoubi('<%=vKubun%>');">
<%		For xIdx = 1 To 12
			If xIdx = xNowMonth Then%>
				<option selected value=<%=cfZeroFmt(xIdx,2)%>><%=xIdx%></option>
<%			Else %>
				<option value=<%=cfZeroFmt(xIdx,2)%>><%=xIdx%></option>
<%			End If
		Next %>
	</select>月

<%'▽▽▽ 日 ▽▽▽%>
	<select id="idDate<%=vKubun%>" name="selDate<%=vKubun%>" onchange="asGetYoubi('<%=vKubun%>');">
<%		For xIdx = 1 To 31
			If xIdx = xNowDate Then%>
				<option selected value=<%=cfZeroFmt(xIdx,2)%>><%=xIdx%></option>
<%			Else %>
				<option value=<%=cfZeroFmt(xIdx,2)%>><%=xIdx%></option>
<%			End If
		Next %>
	</select>日
	<font id="idYoubi<%=vKubun%>"></font>&nbsp;
	<%'カレンダー%>
	<img id="idCalender<%=vKubun%>" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します"
	 onclick="csSetCalender('idYear<%=vKubun%>', 'idMonth<%=vKubun%>', 'idDate<%=vKubun%>', '<%= xCalTitle%>', '', <%=xCalFnc%>, '<%=xNowYear%>', '<%=xNowYear + 1%>',100,80);">
<%
End Sub
%>

<%
Function afGetProcessText()
'************************************************************************
'*  関数名　　　: Function afGetProcessText()
'*  機能概要　　: 進捗状況のテキストを取得
'*  引数　　　　: 無し
'*  戻り値　　　: 進捗状況のテキスト
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.8.3 新規作成 by 神田
'************************************************************************
Dim xReturnText

	xReturnText = ""

	If CInt(apstrZenkaiResult)<>0 Then
		Select Case CInt(apstrZenkaiResult)
		'☆実行結果☆
			Case 99
				xReturnText = xReturnText & "<font color='red'>"
				If apstrZenkaiLast <> "" Then
					xReturnText = xReturnText & "サーバーが混雑していた為&nbsp;『"
					xReturnText = xReturnText & Format(apstrZenkaiLast,"yyyy年mm月dd日")
					xReturnText = xReturnText & "&nbsp;("
					xReturnText = xReturnText & WeekDayName(WeekDay(apstrZenkaiLast),true)
					xReturnText = xReturnText & ")』&nbsp;作成中に処理が中断しました。"
				Else
					xReturnText = xReturnText & "サーバーが混雑していた為作成できませんでした。"
				End If
				xReturnText = xReturnText & "時間をおいて再度実行してください。"
				xReturnText = xReturnText & "</font>"

			Case 2
				xReturnText = xReturnText & "<font color='red'>"
				If apstrZenkaiComment = "" Then
					xReturnText = xReturnText & "データ不足のため作成できませんでした。"
				Else
					xReturnText = xReturnText & apstrZenkaiComment
				End If
				xReturnText = xReturnText & "</font>"

		'☆実行中☆
			Case 1
				xReturnText = xReturnText & "<marquee><font color='blue'>"
				If CStr(apstrZenkaiBusho)="0" Then
					xReturnText = xReturnText & "～現在データ出力中～  処理終了までしばらくお待ち下さい。"
				Else
					xReturnText = xReturnText & "部署コード:" & apstrZenkaiBusho & " 日付:" & apstrZenkaiLast & " 実行中"
				End If
				xReturnText = xReturnText & "</font></marquee>"
		End Select
	Else
		Select Case apstrPhase
			Case P_CON_PHASE_SEARCH
			'初期表示
			Case P_CON_PHASE_EXECUTE
			'実行中
			Case P_CON_PHASE_RETRY
			'処理結果
				xReturnText = ""
				xReturnText = xReturnText & "<div style='margin-top:5px; margin-bottom:5px;'>"
				xReturnText = xReturnText & "人員配置が完了しました。"
				xReturnText = xReturnText & "<br>"
				xReturnText = xReturnText & "作成したシフトを確認する際はシフト表を、"
				xReturnText = xReturnText & "入力する際はシフト入力を使用してください。"
				xReturnText = xReturnText & "</div>"
		End Select
	End If

	afGetProcessText = xReturnText

End Function
%>

<%
Function afMakeZenkaiCreateText()
'************************************************************************
'*  関数名　　　: Function afMakeZenkaiCreateText()
'*  機能概要　　: 前回作成日時のテキストを取得
'*  引数　　　　: 無し
'*  戻り値　　　: 前回作成日時のテキスト
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.8.3 新規作成 by 神田
'************************************************************************
Dim xReturnText

	xReturnText = ""
	If CBool(apblnExecuteFlg) Then
		xReturnText = xReturnText & "&nbsp;"
		xReturnText = xReturnText & Format(apstrZenkaiDate,"yyyy年mm月dd日")
		xReturnText = xReturnText & "&nbsp;("
		xReturnText = xReturnText & WeekDayName(WeekDay(apstrZenkaiDate),true)
		xReturnText = xReturnText & ")&nbsp;"
		xReturnText = xReturnText & Format(apstrZenkaiDate,"hh時nn分ss秒")
	Else
		xReturnText = apstrZenkaiDate
	End If

	afMakeZenkaiCreateText = xReturnText

End Function
%>

<%
Function afMakeZenkaiTaishoText()
'************************************************************************
'*  関数名　　　: Function afMakeZenkaiTaishoText()
'*  機能概要　　: 前回作成対象日付のテキストを取得
'*  引数　　　　: 無し
'*  戻り値　　　: 前回作成対象日付のテキスト
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.8.3 新規作成 by 神田
'************************************************************************
Dim xReturnText

	xReturnText = ""
	xReturnText = xReturnText & "&nbsp;"
	xReturnText = xReturnText & Format(apstrZenkaiFrom,"yyyy年mm月dd日")
	xReturnText = xReturnText & "&nbsp;("
	xReturnText = xReturnText & WeekDayName(WeekDay(apstrZenkaiFrom),true)
	xReturnText = xReturnText & ")&nbsp;&nbsp;～&nbsp;&nbsp;"
	xReturnText = xReturnText & Format(apstrZenkaiTo,"yyyy年mm月dd日")
	xReturnText = xReturnText & "&nbsp;("
	xReturnText = xReturnText & WeekDayName(WeekDay(apstrZenkaiTo),true)
	xReturnText = xReturnText & ")"

	afMakeZenkaiTaishoText = xReturnText

End Function
%>