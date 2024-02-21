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
'*  ファイル名　　: S_KigyoSearch_ajax.asp
'*  機能概要　　　: 企業選択の検索処理を行う
'*  備考　　　　　:
'*  更新履歴　　　: Rev 11.11.16 新規作成 by 神田
'*  更新履歴　　　: Rev 11.11.29 複数選択対応 by 田坂
'*  更新履歴　　　: Rev 12.6.15  閉店店舗対応を追加 by 神田
'*                : Rev 23.4.26  V2A9-488 トーホー様買掛システム（1次フェーズ）（s-1190） by 吉村
'*                : Rev 23.12.19 V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 廣瀬
'************************************************************************
Dim objBASP
Dim xIdx
Dim xSql

Dim xMode			    '(0:M_企業仕入先から取得)
Dim xblnFlagMultiple    'マルチ選択フラグ
Dim xLogonShiireCd	    'ﾛｸﾞｵﾝ企業CD
Dim xLogonEigyoCd	    'ﾛｸﾞｵﾝ営業所CDまたは、選択営業所CD
Dim xCodeFrom		    '検索条件 - 企業CD From
Dim xCodeTo			    '検索条件 - 企業CD To
Dim xName			    '検索条件 - 企業名称
Dim xSelectedVal	    '画面情報 - 選択企業のValue値
Dim xResult
Dim xTempTbl()
Dim xDispMaxCnt
Dim xKensakuHoukou
Dim xStartNum
Dim xSearchSKigyoCount	'検索結果企業件数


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
	xCodeFrom      = Trim(CStr(Request("CodeFrom")))
	xCodeTo        = Trim(CStr(Request("CodeTo")))
	xName          = objBASP.Base64(Trim(CStr(Request("Name"))), 5)
	xDispMaxCnt    = CInt(Trim(CStr(Request("DispMaxCnt"))))
	xKensakuHoukou = CInt(Trim(CStr(Request("KensakuHoukou"))))
	xStartNum      = CInt(Trim(CStr(Request("StartNum"))))
	xblnFlagMultiple  = (Trim(CStr(Request("FlagMultiple"))) = "true")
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
		xSql = xSql & " SELECT M_企業仕入先.企業CD"
		xSql = xSql & "       ,M_企業.企業略称"
		xSql = xSql & "   FROM M_企業,M_企業仕入先"
		xSql = xSql & "  WHERE M_企業.企業CD = M_企業仕入先.企業CD"
		xSql = xSql & "    AND M_企業仕入先.仕入先CD = " & xLogonShiireCd
		xSql = xSql & "    AND M_企業仕入先.企業CD >= " & xCodeFrom
		xSql = xSql & "    AND M_企業仕入先.企業CD <= " & xCodeTo
		If Cstr(xName) <> "" Then
			xSql = xSql & "    AND 企業略称 LIKE '%" & xName & "%'"
		End If
	Case "1"
		'●●M_仕入先営業所設定から取得●●
		xSql = xSql & "SELECT M_店舗仕入先選択.企業CD"
		xSql = xSql & "      ,M_企業.企業略称"
		xSql = xSql & "  FROM M_店舗仕入先選択"
		xSql = xSql & "  LEFT JOIN M_仕入先営業所設定"
		xSql = xSql & "    ON M_仕入先営業所設定.企業CD = M_店舗仕入先選択.企業CD"
		xSql = xSql & "   AND M_仕入先営業所設定.仕入先CD = M_店舗仕入先選択.仕入先CD"
		xSql = xSql & "   AND M_仕入先営業所設定.店舗CD = M_店舗仕入先選択.店舗CD"
		xSql = xSql & "  LEFT JOIN M_企業"
		xSql = xSql & "    ON M_企業.企業CD = M_店舗仕入先選択.企業CD"
		xSql = xSql & "  LEFT JOIN M_店舗詳細 "
		xSql = xSql & "    ON M_店舗仕入先選択.企業CD = M_店舗詳細.企業CD "
		xSql = xSql & "   AND M_店舗仕入先選択.店舗CD = M_店舗詳細.店舗CD "
		xSql = xSql & "  LEFT JOIN M_企業修正 "
		xSql = xSql & "    ON M_店舗仕入先選択.企業CD = M_企業修正.企業CD "
		xSql = xSql & "  LEFT JOIN M_企業仕入先 "
		xSql = xSql & "    ON M_店舗仕入先選択.企業CD = M_企業仕入先.企業CD "
		xSql = xSql & "   AND M_店舗仕入先選択.仕入先CD = M_企業仕入先.仕入先CD "
		xSql = xSql & "  LEFT JOIN M_仕入先 "
		xSql = xSql & "    ON M_店舗仕入先選択.仕入先CD = M_仕入先.仕入先CD "
		'WHERE
		xSql = xSql & " WHERE M_店舗仕入先選択.仕入先CD = " & xLogonShiireCd
		xSql = xSql & "   AND M_店舗仕入先選択.企業CD >= " & xCodeFrom
		xSql = xSql & "   AND M_店舗仕入先選択.企業CD <= " & xCodeTo
		If xName <> "" Then
			xSql = xSql & "   AND 企業略称 LIKE '%" & xName & "%'"
		End If
		If Session("Wk_BrcCd") > 0 Then
			'営業所ありユーザの場合
			If CStr(xLogonEigyoCd) = Session("Wk_BrcCd") Or CStr(xLogonEigyoCd) = G_CON_S_ALL_EIGYOSHO Then
				'ログオン営業所と同じ営業所または全ての営業所を指定
				xSql = xSql & " AND ([M_企業仕入先].[ﾄｰﾎｰ発注グループ利用フラグ] = 1 OR [M_仕入先営業所設定].[営業所CD] = " & Session("Wk_BrcCd") & ")"
			Else
				'ログオン営業所と異なる営業所または営業所未設定を指定
				xSql = xSql & " AND ([M_企業仕入先].[ﾄｰﾎｰ発注グループ利用フラグ] = 1)"
			End If
		Else
			'営業所なしユーザの場合
			If CStr(xLogonEigyoCd) = "0" Or CStr(xLogonEigyoCd) = G_CON_S_ALL_EIGYOSHO Then
				'営業所未設定または全ての営業所を指定
				xSql = xSql & " AND ([M_企業仕入先].[ﾄｰﾎｰ発注グループ利用フラグ] = 1 OR [M_仕入先営業所設定].[営業所CD] IS NULL)"
			Else
				'営業所指定あり
				xSql = xSql & " AND ([M_企業仕入先].[ﾄｰﾎｰ発注グループ利用フラグ] = 1 OR ([M_仕入先].[営業所無しユーザ全営業所操作フラグ] = 1 AND [M_仕入先営業所設定].[営業所CD] = " & xLogonEigyoCd & "))"
			End If
		End If
		xSql = xSql & " AND (CASE WHEN M_店舗詳細.ASPITﾃﾞｰﾀ終了日付 <> '9999/99/99' "
		xSql = xSql & "           THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.ASPITデータ終了日付),111) "
		xSql = xSql & "           ELSE '9999/99/99' "
		xSql = xSql & "      END "
		xSql = xSql & "     ) >= '" & Format(Now(), "yyyy/mm/dd") & "'"
		' 参照可能店舗が存在しない企業を省く
		xSql = xSql & " AND NOT EXISTS"
		xSql = xSql & " (SELECT * FROM [M_仕入先ユーザ参照不可店舗] WITH(NOLOCK)"
		xSql = xSql & "   WHERE [M_仕入先ユーザ参照不可店舗].[参照不可企業CD] = [M_店舗仕入先選択].[企業CD]"
		xSql = xSql & "     AND [M_仕入先ユーザ参照不可店舗].[参照不可店舗CD] IN (0, [M_店舗仕入先選択].[店舗CD])"
		xSql = xSql & "     AND [M_仕入先ユーザ参照不可店舗].[企業CD] = " & Session("Wk_ComCd")
		xSql = xSql & "     AND [M_仕入先ユーザ参照不可店舗].[ﾕｰｻﾞID] = '" & Session("LogonId") & "'"
		xSql = xSql & " )"
		xSql = xSql & " GROUP BY M_店舗仕入先選択.企業CD,企業略称"
		xSql = xSql & " ORDER BY M_店舗仕入先選択.企業CD"
	End Select
	'SQL実行
	xResult = cfMkSearchTbl(xSql, xKensakuHoukou, xDispMaxCnt, xStartNum, xSearchSKigyoCount, xTempTbl, True)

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
			Call csOutputLogTxt(err.number, "(S_KigyoSearch_ajax.asp):" & err.Description & "【SQL】" & xSql, "Error", "SKigyoSelect")
			Call asCreateMessageHtml(2)
		Case Else
			'HTML作成
			If xblnFlagMultiple Then
				'店舗セレクトボックスが複数選択の場合
				Call asCreateMultipleMeisaiHtml()
			Else
				Call asCreateMeisaiHtml()
			End If
	End Select

End Sub

Sub asCreateMeisaiHtml()
'************************************************************************
'*  関数名　　: Sub asCreateMeisaiHtml()
'*  機能概要　: 明細HTMLを出力
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 11.11.16 新規作成 by 神田
'************************************************************************
Dim xIdx
Dim xCurrentPage
Dim xMaxPage
	
	' 現在ページ
	xCurrentPage = CInt(xStartNum)/CInt(xDispMaxCnt) + 1
	' 総ページ数
	xMaxPage = (xSearchSKigyoCount + xDispMaxCnt - 1) \ xDispMaxCnt
	
%>

<%'次へ、前へボタン%>
<table align="center" width="100%" style="margin-top:10px;">
<tr>
	<td align="center" width="50%">
		<%If (xResult = BUTTON_BOTH) Or (xResult = BUTTON_BACK) Then%>
		<img src="<% = G_CON_IMG_BTN_SUB_PREV_DATA%>" class="img_button" onclick="cfExecuteSKigyoSearch(2, <%= xStartNum%>);">
		<%ElseIf (xResult = BUTTON_NEXT) Then%>
		<%'disabledな前へボタン表示が必要な場合ここに配置%>
		<%End If%>
	</td>
	<td align="center" width="50%">
		<%If (xResult = BUTTON_BOTH) Or (xResult = BUTTON_NEXT) Then%>
		<img src="<% = G_CON_IMG_BTN_SUB_NEXT_DATA%>" class="img_button" onclick="cfExecuteSKigyoSearch(1, <%= xStartNum%>);">
		<%ElseIf (xResult = BUTTON_BACK) Then%>
		<%'disabledな次へボタン表示が必要な場合ここに配置%>
		<%End If%>
	</td>
<tr>
<table>

<%'明細部%>
<table id="idSKigyoSearchArea_MeisaiTable" style="width:100%; margin-bottom:10px;">
<tr>
	<td class="common_search_cell_header" style="text-align:center;" colspan="2">
		件数：<strong><%= xSearchSKigyoCount%></strong>件（
		<select size="1" onchange="cfExecuteSKigyoSearch(1, (<% =xDispMaxCnt %> * (this.value - 2)));">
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
		<span class="forLinkText" onclick="cfOnClickSelectedSKigyoLink(<%= xTempTbl(0, xIdx)%>);">
			<%= xTempTbl(0, xIdx)%>
		</span>
	</td>
	<td class="common_search_cell_field">
		<span class="forLinkText" onclick="cfOnClickSelectedSKigyoLink(<%= xTempTbl(0, xIdx)%>);">
			<%= xTempTbl(1, xIdx)%>
		</span>
	</td>
</tr>
<%Next%>
</table>
<%
End Sub

Sub asCreateMultipleMeisaiHtml()
'************************************************************************
'*  関数名　　: Sub asCreateMultipleMeisaiHtml()
'*  機能概要　: 明細HTMLを出力
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 11.11.29 新規作成 by 田坂
'************************************************************************
Dim xIdx
Dim xCurrentPage
Dim xMaxPage
	
	' 現在ページ
	xCurrentPage = CInt(xStartNum)/CInt(xDispMaxCnt) + 1
	' 総ページ数
	xMaxPage = (xSearchSKigyoCount + xDispMaxCnt - 1) \ xDispMaxCnt
	
%>

<%'次へ、前へボタン%>
<table align="center" width="100%" style="margin-top:10px;">
<tr>
	<td align="center" width="50%">
		<%If (xResult = BUTTON_BOTH) Or (xResult = BUTTON_BACK) Then%>
		<img src="<% = G_CON_IMG_BTN_SUB_PREV_DATA%>" class="img_button" onclick="cfExecuteSKigyoSearch(2, <%= xStartNum%>);">
		<%ElseIf (xResult = BUTTON_NEXT) Then%>
		<%'disabledな前へボタン表示が必要な場合ここに配置%>
		<%End If%>
	</td>
	<td align="center" width="50%">
		<%If (xResult = BUTTON_BOTH) Or (xResult = BUTTON_NEXT) Then%>
		<img src="<% = G_CON_IMG_BTN_SUB_NEXT_DATA%>" class="img_button" onclick="cfExecuteSKigyoSearch(1, <%= xStartNum%>);">
		<%ElseIf (xResult = BUTTON_BACK) Then%>
		<%'disabledな次へボタン表示が必要な場合ここに配置%>
		<%End If%>
	</td>
<tr>
<table>

<%'全選択、選択解除ボタン%>
<table width="100%" style="margin-top:10px;">
<tr>
	<td align="left">
		<img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL%>" class="img_button" onclick="cfSKigyoMultiSelectCheckBox_AllCheck();">
		<img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL_CANCEL%>" class="img_button" onclick="cfSKigyoMultiSelectCheckBox_AllCheckOff();">
	</td>
<tr>
<table>

<%'明細部%>
<table id="idSKigyoSearchArea_MeisaiTable" style="width:100%; margin-bottom:10px;">
<tr>
	<td class="common_search_cell_header" style="text-align:center;" colspan="3">
		件数：<strong><%= xSearchSKigyoCount%></strong>件（
		<select size="1" onchange="cfExecuteSKigyoSearch(1, (<% =xDispMaxCnt %> * (this.value - 2)));">
			<%For xIdx = 1 To xMaxPage%>
			<option value="<%= xIdx%>" <%If xIdx = xCurrentPage Then Response.Write("selected") End If%>><%= xIdx%></option>
			<%Next%>
		</select>
		 / <%= xMaxPage%>ページ）
	</td>
</tr>
<tr>
	<td class="common_search_cell_header" width="5%"></td>
	<td class="common_search_cell_header" width="15%">コード</td>
	<td class="common_search_cell_header" width="*">名称</td>
</tr>
<%For xIdx = 0 To UBound(xTempTbl, 2)%>
<tr>
	<td class="common_search_cell_field">
		<%If InStr(xSelectedVal, "," & xTempTbl(0, xIdx) & ",") <> 0 Then%>
		<input type="checkbox" value="<%= xTempTbl(0, xIdx)%>" onclick="cfOnChangeSKigyoMultiSelectCheckBox(this);" checked>
		<%Else%>
		<input type="checkbox" value="<%= xTempTbl(0, xIdx)%>" onclick="cfOnChangeSKigyoMultiSelectCheckBox(this);">
		<%End If%>
	</td>
	<td class="common_search_cell_field" style="text-align:right;" nowrap>
			<%= xTempTbl(0, xIdx)%>
	</td>
	<td class="common_search_cell_field">
			<%= xTempTbl(1, xIdx)%>
	</td>
</tr>
<%Next%>
</table>
<%
End Sub

Sub asCreateMessageHtml(xMsgCode)
'************************************************************************
'*  関数名　　: Sub asCreateMessageHtml()
'*  機能概要　: メッセージ表示HTMLを出力
'*  引数　　　: xMsgCode : メッセージコード
'*  備考　　　: 
'*  更新履歴　: Rev 11.11.16 新規作成 by 神田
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
