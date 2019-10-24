<%@ Language=VBScript %>
<% Option Explicit %>
<%Response.Charset = "Shift_JIS"%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include.asp"-->
<!--#INCLUDE FILE="../../common/cTime.asp"-->
<!--#INCLUDE FILE="common_vbs.asp"-->
<%
'************************************************************************
'*  ファイル名  : tanaoroshibiCheck.asp
'*  機能概要    : 棚卸日チェック画面
'*  備考        :
'*  更新履歴    : Rev 12.10.22 新規作成 by tamura
'*              : Rev 14.2.14  棚卸未実施、未検品/使用数ﾏｲﾅｽチェック機能追加 by tamura
'*              : Rev 14.7.2   確認処理の追加対応 by 吉村
'************************************************************************
	Dim apstrResultCode		'結果コード文字列
	Dim apstrResultMsg		'結果メッセージ
	Dim apblnFromFlg		'実績参照期間Fromが棚卸実施日であるか
	Dim apblnToFlg			'実績参照期間Toが棚卸実施日であるか
	Dim apblnExistData		'前回データが存在するか
	Dim xTenpoCd			'表示順から抽出した店舗CD
	Dim apstrSelDayFrom
	Dim apstrSelDayTo
	
	apstrResultCode = "FAILED"
	apstrResultMsg = ""
	apblnFromFlg = False
	apblnToFlg = False
	apblnExistData = False
	
	'--- セッションチェック
	If Not(cfSessionCheck_t) Then
		Response.End()
	End If
	
	
	'メイン
	Call asMain()
	
	' 返却データ作成
	Call asCreateJSON()
	
Sub asMain()
'************************************************************************
'*  関数名      : Sub asMain() 
'*  機能概要    : 棚卸日チェック画面メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 12.10.22 新規作成 by tamura
'*              : Rev 14.7.2   確認処理の追加対応 by 吉村
'************************************************************************
	
	'Request値を取得
	apstrKitenbi   = Request("hidKitenbi")
	aplngKigyoCd   = Request("hidKigyo")
	aplngTenpoCd   = Request("selTenpo")
	If Request("selBumon") = "" Or Request("selBumon") = "NOSELECT" Then
		aplngBumonCd   = 0
	Else
		aplngBumonCd   = right(Request("selBumon"),4)
	End If
	
	apstrSelDayFrom = right("0000" & Trim(Request("selYearFrom")),4) & "/" & right("00" & Trim(Request("selMonthFrom")),2) & "/" & right("00" & Trim(Request("selDayFrom")),2)
	apstrSelDayTo = right("0000" & Trim(Request("selYearTo")),4) & "/" & right("00" & Trim(Request("selMonthTo")),2) & "/" & right("00" & Trim(Request("selDayTo")),2)
	
	'DB接続
	If Not(cfConnectDatabase()) Then
		apstrResultMsg = MSG_ERR001
		Exit Sub
	End If
	
	'選択店舗のValue値変換
	If Not afGetSelectedTenpoValueFeedBack(aplngTenpoCd,xTenpoCd) Then
		apstrResultMsg = MSG_ERR001
		Call cfCloseDatabase()
		Exit Sub
	End If
	
	'M_発注支援基本設定の存在チェック
	If Not afIsExistHacchuShienKihonSettei_ByTenpo(xTenpoCd) Then
		apstrResultMsg = "発注支援基本設定データが登録されていません。<br>食材管理設定画面で登録してください。"
		Call cfCloseDatabase()
		Exit Sub
	End If
	
	'実績参照期間Fromが棚卸実施日であるか
	If Not afCheckTanaoroshibi(apstrSelDayFrom,apblnFromFlg) Then
		apstrResultMsg = MSG_ERR001
		Call cfCloseDatabase()
		Exit Sub
	End If
	'実績参照期間Toが棚卸実施日であるか
	If Not afCheckTanaoroshibi(apstrSelDayTo,apblnToFlg) Then
		apstrResultMsg = MSG_ERR001
		Call cfCloseDatabase()
		Exit Sub
	End If
	
	
	If CInt(Trim(CStr(Request("hidPhase")))) = 1 Then
		If afExistHacchuKeisanShiteiJyokenF() Then
			'前回データが存在する
			apblnExistData = true
		End If
	End If
		
	'DB接続解除
	Call cfCloseDatabase()
	
	apstrResultCode = "FINISHED"
	
End Sub


Function afIsExistHacchuShienKihonSettei_ByTenpo(ByVal vTenpoCd)
'************************************************************************
'*  関数名      : Function afIsExistHacchuShienKihonSettei_ByTenpo()
'*  機能概要    : M_発注支援基本設定の存在チェック
'*  引数        : ByVal vTenpoCd : 店舗CD
'*  戻り値      : True 存在する False 存在しない
'*  備考        : 
'*  更新履歴    : Rev 14.7.2   M_発注支援基本設定のマスタチェック追加 by 吉村
'************************************************************************
	Dim xSql
	Dim xCnt
	Dim xTemp()
	
	afIsExistHacchuShienKihonSettei_ByTenpo = False
	
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " [店舗CD]"
	xSql = xSql & " FROM [M_発注支援基本設定] WITH(NOLOCK)"
	xSql = xSql & " WHERE [企業CD] = " & aplngKigyoCd
	xSql = xSql & " AND [店舗CD] IN (0, " & vTenpoCd & ")"
	
	'検索データの取得
	Select Case cfMkArraySearchData(xSql,xCnt,xTemp,False)
	Case SQL_NG
	'エラー時
		Call csOutputLogTxt(err.number, "afIsExistHacchuShienKihonSettei_ByTenpo(tanaoroshibiCheck.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
		Exit Function
	Case SQL_DATA_NONE
		Exit Function
	End Select
	
	afIsExistHacchuShienKihonSettei_ByTenpo = True
	
End Function


Function afCheckTanaoroshibi(vSelDay,rFlg)
'************************************************************************
'*  関数名　　: Function afCheckTanaoroshibi() 
'*  機能概要　: 指定日付が棚卸日か判断
'*  引数　　　: vSelDay：選択日 rFlg：存在フラグ False 存在しない true 存在する
'*  戻り値　　: True:処理成功 / False:処理失敗
'*  備考　　　: 
'*  更新履歴　: Rev 12.10.22  新規作成 by tamura
'************************************************************************
Dim xSql
Dim xCnt
Dim xTemp()
	
	afCheckTanaoroshibi = False
	
	xSql = ""
	xSql = xSql & " SELECT top 1 年月日 "
	xSql = xSql & " FROM G_棚卸F "
	xSql = xSql & "  WHERE 企業CD = " & CLng(aplngKigyoCd)
	xSql = xSql & "    AND 店舗CD = " & CLng(xTenpoCd)
	If clng(aplngBumonCd) <> 0 Then
		xSql = xSql & "    AND 部門CD = " & clng(aplngBumonCd)
	End If
	xSql = xSql & "    AND 年月日 = '" & vSelDay & "'"
	'検索データの取得
	Select Case cfMkArraySearchData(xSql,xCnt,xTemp,False)
		Case SQL_NG
		'エラー時
			Call csOutputLogTxt(err.number, "afCheckTanaoroshibi(common.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			'Call asMake_MessageHtml_Height(MSG_ERR001, "250px")
			call asErrorDisp(99)
			Exit Function
		Case SQL_DATA_NONE
			rFlg = False
		Case SQL_SUCCESS
			rFlg = true
	End Select
	
	afCheckTanaoroshibi = True
	
End Function


Function afExistHacchuKeisanShiteiJyokenF()
'************************************************************************
'*  関数名      : Function afExistHacchuKeisanShiteiJyokenF() 
'*  機能概要    : H_発注量計算指定条件F 存在チェック
'*  引数        : 無し
'*  戻り値      : True:存在する、False:存在しない
'*  備考        : 
'*  更新履歴    : Rev 14.7.2   新規追加 by 吉村
'************************************************************************
	Dim xSql
	Dim apstrCalculationFrom
	Dim apstrCalculationTo
	Dim xReferenceFromDate
	Dim xReferenceFrom
	
	afExistHacchuKeisanShiteiJyokenF = False
	
	apintYearCalculationFrom = Trim(Cint(Request("selYearCalculationFrom")))
	apintMonthCalculationFrom = Trim(Cint(Request("selMonthCalculationFrom")))
	apintDayCalculationFrom = Trim(Cint(Request("selDayCalculationFrom")))
	apintYearCalculationTo = Trim(Cint(Request("selYearCalculationTo")))
	apintMonthCalculationTo = Trim(Cint(Request("selMonthCalculationTo")))
	apintDayCalculationTo = Trim(Cint(Request("selDayCalculationTo")))
	apstrCalculationFrom = right("0000" & apintYearCalculationFrom,4) & "/" & right("00" & apintMonthCalculationFrom,2) & "/" & right("00" & apintDayCalculationFrom,2)
	apstrCalculationTo = right("0000" & apintYearCalculationTo,4) & "/" & right("00" & apintMonthCalculationTo,2) & "/" & right("00" & apintDayCalculationTo,2)
	
	'参照期間は、画面指定日付に +1する
	xReferenceFromDate = DateAdd("d", 1, apstrSelDayFrom)
	xReferenceFrom = right("0000" & Year(xReferenceFromDate),4) & "/" & right("00" & Month(xReferenceFromDate),2) &  "/" & right("00" & Day(xReferenceFromDate),2)
	
	xSql = "SELECT TOP 1"
	xSql = xSql & " *"
	xSql = xSql & " FROM [H_発注量計算食材F] WITH(NOLOCK)"
	xSql = xSql & " WHERE EXISTS "
	xSql = xSql & "(SELECT * FROM [H_発注量計算指定条件F] WITH(NOLOCK)"
	xSql = xSql & " WHERE [H_発注量計算指定条件F].[ID] = [H_発注量計算食材F].[条件ID]"
	xSql = xSql & " AND [H_発注量計算指定条件F].[企業CD] = " & CLng(aplngKigyoCd)
	xSql = xSql & " AND [H_発注量計算指定条件F].[店舗CD] = " & CLng(xTenpoCd)
	If clng(aplngBumonCd) <> 0 Then
		xSql = xSql & " AND [H_発注量計算指定条件F].[部門CD] = " & clng(aplngBumonCd)
	End If
	xSql = xSql & " AND [H_発注量計算指定条件F].[参照期間FROM] = '" & xReferenceFrom & "'"
	xSql = xSql & " AND [H_発注量計算指定条件F].[参照期間TO] = '" & apstrSelDayTo & "'"
	xSql = xSql & " AND [H_発注量計算指定条件F].[予測期間FROM] = '" & apstrCalculationFrom & "'"
	xSql = xSql & " AND [H_発注量計算指定条件F].[予測期間TO] = '" & apstrCalculationTo & "'"
	xSql = xSql & ")"
	'Call csOutputLogTxt(err.number, "afExistHacchuKeisanShiteiJyokenF(tanaoroshibiCheck.asp):" & err.Description & "【SQL】" & xSql, "Debug",SESSION("PROCID"))
	
On Error Resume Next
	
	objRS.Open xSql,objConn,3
	If err<>0 Then
		Exit Function
	End If
	If Not objRS.EOF Then
		afExistHacchuKeisanShiteiJyokenF = True
	End If
	objRS.Close
	
End Function


Sub asCreateJSON()
'************************************************************************
'*  関数名      : Sub asCreateJSON()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.7.2   確認処理の追加対応 by 吉村
'************************************************************************
	Const PREFIX = "<div><table width='65%' height='250px'><tr><td width='90%' height='250px' align='center' valign='middle'><span class='forMessage'>"
	Const SUFFIX = "</span></td></tr></table></div>"
	If apstrResultCode = "FINISHED" Then
		If apblnFromFlg Then
			If apblnToFlg Then
				apstrResultCode = "SUCCESSFUL"
			Else
				apstrResultCode = "NGDATE_TO"
			End If
		Else
			apstrResultCode = "NGDATE_FROM"
		End If
	Else
		apstrResultMsg = PREFIX & apstrResultMsg & SUFFIX
	End If
	
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
%>
{
 "strResultCode" : "<% = apstrResultCode %>"
,"strResultMsg"  : "<% = apstrResultMsg %>"
,"blnExistData"  : <% = cfIIf(apblnExistData, "true", "false") %>
,"hidPhase"      : <%=request("hidPhase")%>
,"intConfirmFlg" : <%=request("intConfirmFlg")%>
}
<%
End Sub
%>
