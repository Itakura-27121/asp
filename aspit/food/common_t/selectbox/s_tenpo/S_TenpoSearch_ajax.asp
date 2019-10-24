<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../common_t/include.asp"-->
<!--#INCLUDE FILE="../../../common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../common.asp"-->
<%
'************************************************************************
'*  ファイル名　　: S_TenpoSearch_ajax.asp
'*  機能概要　　　: 店舗選択の検索処理を行う
'*  備考　　　　　:
'*  更新履歴　　　: Rev 11.11.22 新規作成 by 神田
'************************************************************************
Dim objBASP
Dim xIdx
Dim xSql

Dim xMode			'(0:M_企業仕入先から取得)
Dim xLogonShiireCd	'ﾛｸﾞｵﾝ仕入先CD
Dim xLogonEigyoCd	'ﾛｸﾞｵﾝ営業所CD
DIm xSelKigyoCd		'選択企業CD
Dim xCodeFrom		'検索条件 - 店舗CD From
Dim xCodeTo			'検索条件 - 店舗CD To
Dim xName			'検索条件 - 店舗名称
Dim xSelectedVal	'画面情報 - 選択店舗のValue値
Dim xResult
Dim xTempTbl()
Dim xDispMaxCnt
Dim xKensakuHoukou
Dim xStartNum
Dim xSearchSTenpoCount	'検索結果企業件数


	Call asMain()


Sub asMain()

On Error Resume Next

	'ｾｯｼｮﾝﾁｪｯｸ
	If Not(cfSessionCheck_t_Select) Then
		Exit Sub
	End If

	'POSTされた値を取得
	Set objBASP = Server.CreateObject("BASP21")

	xMode          = Trim(CStr(Request("Mode")))
	xLogonShiireCd = Trim(CStr(Request("LogonShiireCd")))
	xLogonEigyoCd  = Trim(CStr(Request("LogonEigyoCd")))
	xSelKigyoCd    = Trim(CStr(Request("SelKigyoCd")))
	xCodeFrom      = Trim(CStr(Request("CodeFrom")))
	xCodeTo        = Trim(CStr(Request("CodeTo")))
	xName          = objBASP.Base64(Trim(CStr(Request("Name"))), 5)
	xDispMaxCnt    = CInt(Trim(CStr(Request("DispMaxCnt"))))
	xKensakuHoukou = CInt(Trim(CStr(Request("KensakuHoukou"))))
	xStartNum      = CInt(Trim(CStr(Request("StartNum"))))
	xSelectedVal   = "," & Trim(CStr(Request("SelectedVal"))) & ","
	If xCodeFrom = "" Then
		xCodeFrom = "0"
	End If
	If xCodeTo = "" Then
		xCodeTo = "99999999"
	End If
	Set objBASP = Nothing


	'抽出SQL作成
	xSql = ""
	Select Case CStr(xMode)
	Case "0"
		'●●M_企業仕入先から取得●●

	Case "1"
		'●●M_仕入先営業所設定から取得●●※閉店店舗対応
		xSql = xSql & " SELECT M_店舗仕入先選択.企業CD"
		xSql = xSql & "       ,M_店舗仕入先選択.店舗CD"
		xSql = xSql & "       ,M_店舗.店舗名称"
		xSql = xSql & "  FROM M_店舗仕入先選択"
		xSql = xSql & "   LEFT JOIN M_仕入先営業所設定"
		xSql = xSql & "     ON M_仕入先営業所設定.企業CD = M_店舗仕入先選択.企業CD"
		xSql = xSql & "    AND M_仕入先営業所設定.仕入先CD = M_店舗仕入先選択.仕入先CD"
		xSql = xSql & "    AND M_仕入先営業所設定.店舗CD = M_店舗仕入先選択.店舗CD"
		xSql = xSql & "   LEFT JOIN M_企業"
		xSql = xSql & "     ON M_企業.企業CD = M_店舗仕入先選択.企業CD"
		xSql = xSql & "  INNER JOIN M_店舗"
		xSql = xSql & "     ON M_店舗.企業CD = M_店舗仕入先選択.企業CD"
		xSql = xSql & "    AND M_店舗.店舗CD = M_店舗仕入先選択.店舗CD"
		xSql = xSql & "   LEFT JOIN M_店舗詳細"
		xSql = xSql & "     ON M_店舗仕入先選択.企業CD = M_店舗詳細.企業CD"
		xSql = xSql & "    AND M_店舗仕入先選択.店舗CD = M_店舗詳細.店舗CD"
		xSql = xSql & "   LEFT JOIN M_企業修正"
		xSql = xSql & "     ON M_店舗仕入先選択.企業CD = M_企業修正.企業CD"
		xSql = xSql & "  WHERE M_店舗仕入先選択.仕入先CD = " & xLogonShiireCd
		xSql = xSql & "    AND M_店舗仕入先選択.企業CD = " & xSelKigyoCd
		xSql = xSql & "    AND M_店舗仕入先選択.店舗CD >= " & xCodeFrom
		xSql = xSql & "    AND M_店舗仕入先選択.店舗CD <= " & xCodeTo
		If xName <> "" Then
			xSql = xSql & "   AND 店舗名称 LIKE '%" & xName & "%'"
		End If
		If Cstr(xLogonEigyoCd) = "0" Then
			xSql = xSql & "   AND M_仕入先営業所設定.営業所CD IS NULL"
		Else
			xSql = xSql & "   AND M_仕入先営業所設定.営業所CD = " & xLogonEigyoCd
		End If
		xSql = xSql & "    AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
		xSql = xSql & "              THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
		xSql = xSql & "              ELSE '9999/99/99' END) >= '" & Format(Now(), "yyyy/mm/dd") & "'"
		xSql = xSql & " ORDER BY M_店舗仕入先選択.企業CD,M_店舗仕入先選択.店舗CD"
	End Select
	'SQL実行
	xResult = cfMkSearchTbl(xSql, xKensakuHoukou, xDispMaxCnt, xStartNum, xSearchSTenpoCount, xTempTbl, True)

	'結果出力
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
	Select Case xResult
		Case SQL_DATA_NONE
			Call asCreateMessageHtml(0)
		Case SQL_DATA_DEL
			Call asCreateMessageHtml(1)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "(S_TenpoSearch_ajax.asp):" & err.Description & "【SQL】" & xSql, "Error", "STenpoSelect")
			Call asCreateMessageHtml(2)
		Case Else
			'HTML作成
			Call asCreateMeisaiHtml()
	End Select

End Sub
%>

<%
Sub asCreateMeisaiHtml()
'************************************************************************
'*  関数名　　: Sub asCreateMeisaiHtml()
'*  機能概要　: 明細HTMLを出力
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 11.11.22 新規作成 by 神田
'************************************************************************
Dim xIdx
Dim xCurrentPage
Dim xMaxPage
	
	' 現在ページ
	xCurrentPage = CInt(xStartNum)/CInt(xDispMaxCnt) + 1
	' 総ページ数
	xMaxPage = (xSearchSTenpoCount + xDispMaxCnt - 1) \ xDispMaxCnt
	
%>

<%'次へ、前へボタン%>
<table align="center" width="100%" style="margin-top:10px;">
<tr>
	<td align="center" width="50%">
		<%If (xResult = BUTTON_BOTH) Or (xResult = BUTTON_BACK) Then%>
		<img src="<% = G_CON_IMG_BTN_SUB_PREV_DATA%>" class="img_button" onclick="cfExecuteSTenpoSearch(2, <%= xStartNum%>);">
		<%ElseIf (xResult = BUTTON_NEXT) Then%>
		<%'disabledな前へボタン表示が必要な場合ここに配置%>
		<%End If%>
	</td>
	<td align="center" width="50%">
		<%If (xResult = BUTTON_BOTH) Or (xResult = BUTTON_NEXT) Then%>
		<img src="<% = G_CON_IMG_BTN_SUB_NEXT_DATA%>" class="img_button" onclick="cfExecuteSTenpoSearch(1, <%= xStartNum%>);">
		<%ElseIf (xResult = BUTTON_BACK) Then%>
		<%'disabledな次へボタン表示が必要な場合ここに配置%>
		<%End If%>
	</td>
<tr>
<table>

<%'明細部%>
<table id="idSTenpoSearchArea_MeisaiTable" style="width:100%; margin-bottom:10px;">
<tr>
	<td class="common_search_cell_header" style="text-align:center;" colspan="2">
		件数：<strong><%= xSearchSTenpoCount%></strong>件（
		<select size="1" onchange="cfExecuteSTenpoSearch(1, (<% =xDispMaxCnt %> * (this.value - 2)));">
			<%For xIdx = 1 To xMaxPage%>
			<option value="<%= xIdx%>" <%If xIdx = xCurrentPage Then Response.Write("selected") End If%>><%= xIdx%></option>
			<%Next%>
		</select>
		 / <%= xMaxPage%>ページ）
	</td>
</tr>
<tr>
	<td class="common_search_cell_header" width="20%">コード</td>
	<td class="common_search_cell_header" width="*">名称</td>
</tr>
<%For xIdx = 0 To UBound(xTempTbl, 2)%>
<tr>
	<td class="common_search_cell_field" style="text-align:right;" nowrap>
		<span class="forLinkText" onclick="cfOnClickSelectedSTenpoLink(<%= xTempTbl(1, xIdx)%>);">
			<%= xTempTbl(1, xIdx)%>
		</span>
	</td>
	<td class="common_search_cell_field">
		<span class="forLinkText" onclick="cfOnClickSelectedSTenpoLink(<%= xTempTbl(1, xIdx)%>);">
			<%= xTempTbl(2, xIdx)%>
		</span>
	</td>
</tr>
<%Next%>
</table>
<%
End Sub
%>

<%
Sub asCreateMessageHtml(xMsgCode)
'************************************************************************
'*  関数名　　: Sub asCreateMessageHtml()
'*  機能概要　: メッセージ表示HTMLを出力
'*  引数　　　: xMsgCode : メッセージコード
'*  備考　　　: 
'*  更新履歴　: Rev 11.11.22 新規作成 by 神田
'************************************************************************
Dim xMsg
	
	Select Case xMsgCode
		Case 0
			xMsg = "検索データはありませんでした"
		Case 1
			xMsg = "ユーザによりデータが削除されています<br>検索をやり直してください"
		Case 2
			xMsg = "処理がタイムアウトになりました。<br>時間をおいて再度実行してください"
	End Select
%>
<br>
<table align="center" width="100%">
<tr>
	<td class="forMessage" align="center"><font color="red"><%= xMsg%><font></td>
</tr>
</table>
<br>
<%
End Sub
%>
