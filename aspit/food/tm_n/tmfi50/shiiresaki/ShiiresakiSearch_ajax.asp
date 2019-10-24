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
'*  ファイル名	: ShiiresakiSearch_Ajax.asp
'*  版数		: 001
'*  機能概要	: 仕入先選択の検索処理を行う
'*  備考		: 
'*  更新履歴	: Rev 12.11.7 新規作成 By 井上
'************************************************************************
	Dim objBASP
	Dim xIdx
	Dim xSql
	Dim xstrMode			'動作モード(0:通常、1:ｼﾞｰ、2:ｻﾞｰ、3:SVR)
	Dim xstrLogonKigyoCd	'ﾛｸﾞｵﾝ企業CD
	Dim xstrKitenDay		'基点日
	Dim xstrCodeFrom		'検索条件 - 仕入先CD From
	Dim xstrCodeTo			'検索条件 - 仕入先CD To
	Dim xstrName			'検索条件 - 仕入先名称
	Dim xstrSetteiTani      '画面情報 - 設定単位
	Dim xstrSelTenpoCd      '画面情報 - 選択店舗CD
	Dim xResult
	Dim xTempTbl()
	Dim xintDispMaxCnt
	Dim xintKensakuHoukou
	Dim xintStartNum
	Dim xSearchShiiresakiCount	'検索結果仕入先件数


	Call asMain()


Sub asMain()

On Error Resume Next


	'ｾｯｼｮﾝﾁｪｯｸ
	If Not(cfSessionCheck_t_Select) Then
		Exit Sub
	End If

	'POSTされた値を取得
	Set objBASP = Server.CreateObject("BASP21")
	xstrMode          = Trim(CStr(Request("Mode")))
	xstrLogonKigyoCd  = Trim(CStr(Request("LogonKigyoCd")))
	xstrKitenDay      = Trim(CStr(Request("KintnDay")))
	xstrCodeFrom      = Trim(CStr(Request("CodeFrom")))
	xstrCodeTo        = Trim(CStr(Request("CodeTo")))
	xstrName          = objBASP.Base64(Trim(CStr(Request("Name"))), 5)
	xintDispMaxCnt    = CInt(Trim(CStr(Request("DispMaxCnt"))))
	xintKensakuHoukou = CInt(Trim(CStr(Request("KensakuHoukou"))))
	xintStartNum      = CInt(Trim(CStr(Request("StartNum"))))
	xstrSetteiTani    = Trim(CStr(Request("hidSetteiTani")))
	xstrSelTenpoCd    = Trim(CStr(Request("hidSelTenpoCd")))

	If xstrCodeFrom = "" Then
		xstrCodeFrom = "0"
	End If
	If xstrCodeTo = "" Then
		xstrCodeTo = "99999999"
	End If
	Set objBASP = Nothing

	'抽出SQL作成
	xSql = ""
	xSql = xSql & "SELECT M_企業仕入先.企業CD"
	xSql = xSql & "     , M_企業仕入先.仕入先CD"
	xSql = xSql & "     , M_企業仕入先.仕入先略称"
	xSql = xSql & "  FROM M_企業仕入先 WITH(NOLOCK)"
	If xstrSetteiTani <> "3" Then
		xSql = xSql & " INNER JOIN"
		xSql = xSql & "       (SELECT 表示企業CD"
		xSql = xSql & "             , MIN(表示順) AS 表示順"
		xSql = xSql & "          FROM " & cfGetTargetMasterTableName(xstrMode) & " WITH(NOLOCK)"
		xSql = xSql & "         WHERE ﾛｸﾞｵﾝ企業CD = " & xstrLogonKigyoCd
		xSql = xSql & "           AND 表示切替日 >= '" & xstrKitenDay & "'"
		xSql = xSql & "         GROUP BY 表示企業CD"
		xSql = xSql & "       ) WK_企業"
		xSql = xSql & "    ON M_企業仕入先.企業CD = WK_企業.表示企業CD"
	Else
		xSql = xSql & "  INNER JOIN"
		xSql = xSql & "	       (SELECT M_店舗仕入先選択.企業CD,M_店舗仕入先選択.仕入先CD,M_店舗仕入先選択.優先順位,M_店舗仕入先選択.取引終了日"
		xSql = xSql & "	          FROM M_店舗仕入先選択 WITH(NOLOCK)"
		xSql = xSql & "	         INNER JOIN"
		xSql = xSql & "	               (SELECT 表示企業CD,表示店舗CD"
		xSql = xSql & "	                  FROM " & cfGetTargetMasterTableName(xstrMode) & " WITH(NOLOCK)"
		xSql = xSql & "                  WHERE ﾛｸﾞｵﾝ企業CD = " & xstrLogonKigyoCd
		xSql = xSql & "                    AND 表示順 = " & xstrSelTenpoCd
		xSql = xSql & "                    AND 表示切替日 >= '" & xstrKitenDay & "'"
		xSql = xSql & "	               ) WK_企業"
		xSql = xSql & "	            ON M_店舗仕入先選択.企業CD = WK_企業.表示企業CD"
		xSql = xSql & "            AND M_店舗仕入先選択.店舗CD = WK_企業.表示店舗CD"
		xSql = xSql & "        ) WK_仕入先"
		xSql = xSql & "     ON M_企業仕入先.企業CD = WK_仕入先.企業CD"
		xSql = xSql & "    AND M_企業仕入先.仕入先CD = WK_仕入先.仕入先CD"
	End If
	xSql = xSql & " WHERE M_企業仕入先.仕入先CD >= " & xstrCodeFrom
	xSql = xSql & "   AND M_企業仕入先.仕入先CD <= " & xstrCodeTo
	If xstrName <> "" Then
		xSql = xSql & "   AND M_企業仕入先.仕入先略称 Like '%" & xstrName & "%'"
	End If
	If xstrSetteiTani <> "3" Then
		xSql = xSql & " ORDER BY M_企業仕入先.仕入先CD"
	Else
		xSql = xSql & "   AND WK_仕入先.取引終了日 >= '" & xstrKitenDay & "'"
		xSql = xSql & " ORDER BY WK_仕入先.優先順位"
	End If
	
	'SQL実行
	xResult = cfMkSearchTbl(xSql, xintKensakuHoukou, xintDispMaxCnt, xintStartNum, xSearchShiiresakiCount, xTempTbl, True)
	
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
			Call csOutputLogTxt(err.number, "(ShiiresakiSearch_ajax.asp):" & err.Description & "【SQL】" & xSql, "Error", "tmfi50")	
			Call asCreateMessageHtml(2)
		Case Else
			Call asCreateMeisaiHtml()
	End Select

End Sub
%>

<%
Sub asCreateMeisaiHtml()
'************************************************************************
'*  関数名		: Sub asCreateMeisaiHtml()
'*  版数		: 001
'*  機能概要	: 明細HTMLを出力
'*  引数		: 無し
'*  戻り値		: 無し
'*  備考		:
'*  更新履歴	: Rev 12.11.7 新規作成 By 井上
'************************************************************************
	Dim xIdx
	Dim xCurrentPage
	Dim xMaxPage

	' 現在ページ
	xCurrentPage = CInt(xintStartNum)/CInt(xintDispMaxCnt) + 1
	' 総ページ数
	xMaxPage = (xSearchShiiresakiCount + xintDispMaxCnt - 1) \ xintDispMaxCnt
	
%>

<%'次へ、前へボタン%>
<table align="center" width="100%" style="margin-top:10px;">
<tr>
	<td align="center" width="50%">
		<%If (xResult = BUTTON_BOTH) Or (xResult = BUTTON_BACK) Then%>
		<img src="<% = G_CON_IMG_BTN_SUB_PREV_DATA%>" class="img_button" onclick="cfExecuteShiiresakiSearch(2, <%= xintStartNum%>);">
		<%ElseIf (xResult = BUTTON_NEXT) Then%>
		<%'disabledな前へボタン表示が必要な場合ここに配置%>
		<%End If%>
	</td>
	<td align="center" width="50%">
		<%If (xResult = BUTTON_BOTH) Or (xResult = BUTTON_NEXT) Then%>
		<img src="<% = G_CON_IMG_BTN_SUB_NEXT_DATA%>" class="img_button" onclick="cfExecuteShiiresakiSearch(1, <%= xintStartNum%>);">
		<%ElseIf (xResult = BUTTON_BACK) Then%>
		<%'disabledな次へボタン表示が必要な場合ここに配置%>
		<%End If%>
	</td>
<tr>
<table>

<%'明細部%>
<table id="idShiiresakiSearchArea_MeisaiTable" style="width:100%; margin-bottom:10px;">
<tr>
	<td class="common_search_cell_header" style="text-align:center;" colspan="2">
		件数：<strong><%= xSearchShiiresakiCount%></strong>件（
		<select size="1" onchange="cfExecuteShiiresakiSearch(1, (<% =xintDispMaxCnt %> * (this.value - 2)));">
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
	<td class="common_search_cell_field" style="text-align:right;">
		<span class="forLinkText" 
			onclick="cfOnClickSelectedShiiresakiLink('<%= Right("00000000" & xTempTbl(0, xIdx), 8) & Right("0000000" & xTempTbl(1, xIdx), 8)%>');">
			<%= xTempTbl(1, xIdx)%>
		</span>
	</td>
	<td class="common_search_cell_field">
		<span class="forLinkText" 
			onclick="cfOnClickSelectedShiiresakiLink('<%= Right("00000000" & xTempTbl(0, xIdx), 8) & Right("0000000" & xTempTbl(1, xIdx), 8)%>');">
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
'*  関数名		: Sub asCreateMessageHtml()
'*  版数		: 001
'*  機能概要	: メッセージ表示HTMLを出力
'*  引数		: xMsgCode ： メッセージコード
'*  備考		:
'*  更新履歴	: Rev 12.11.7 新規作成 By 井上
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
