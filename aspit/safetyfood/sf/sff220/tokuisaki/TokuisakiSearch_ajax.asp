<%@ Language=VBScript %>
<% Option Explicit %>
<!-- TokuisakiSearch_ajax.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox/include.asp"-->
<!--#INCLUDE FILE="../../common/common_vbs_sf.asp"-->
<%
'************************************************************************
'*	ファイル名		: TokuisakiSearch_ajax.asp
'*	機能概要		: 得意先検索画面の検索処理を行う
'*	備考			:
'*  更新履歴		: Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'*              : Rev 17.10.5  No.17_050 セッションチェックを cfSessionCheck_sf_Select() に置き換え by 松尾
'************************************************************************
Dim agintDispMaxCnt			'表示件数
Dim agintStartNum			'レコードナンバー
Dim agSearchTokuisakiTbl()	'検索結果得意先リスト
Dim agSearchTokuisakiCnt	'検索結果得意先件数
Dim agSearchResult
Dim agSearchTokuisakiDebugMode
	agSearchTokuisakiDebugMode = False
	agSearchTokuisakiDebugMode = (Request.ServerVariables("SERVER_NAME") = "cos100")	'自マシンだけデバッグモード
	
	Call asMain()
	
Sub asMain()
'************************************************************************
'*	関数名			: Sub asMain
'*	機能概要		: 得意先検索画面の検索メイン処理
'*	引数			: なし
'*	備考			:
'*  更新履歴		: Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'*              : Rev 17.10.5  No.17_050 セッションチェックを cfSessionCheck_sf_Select() に置き換え by 松尾
'************************************************************************
Dim xstrShiiresakiCd	'仕入先CD
Dim xstrKaikeiTani		'会計単位
Dim xstrKijunDate		'基準日
Dim xstrRyohantenCd		'検索条件 - 量販店CD
Dim xblnNothingOnly		'検索条件 - 設定なしのみ
Dim xstrCodeFrom		'検索条件 - 得意先CD From
Dim xstrCodeTo			'検索条件 - 得意先CD To
Dim xstrName			'検索条件 - 名称
Dim xstrAddress			'検索条件 - 住所
Dim xstrTel				'検索条件 - 電話番号
Dim xintKensakuHoukou
Dim xOwnerKigyoCd
Dim objBASP

On Error Resume Next
	
	'ｾｯｼｮﾝﾁｪｯｸ
	If Not(cfSessionCheck_sf_Select) Then
		Exit Sub
	End If
	
	'POSTされた値を取得
	Set objBASP = Server.CreateObject("BASP21")
	xstrShiiresakiCd  = Trim(CStr(Request("strShiiresakiCd")))
	xstrKaikeiTani    = Trim(CStr(Request("strKaikeiTani")))
	xstrKijunDate     = Trim(CStr(Request("strKijunDate")))
	xstrRyohantenCd   = cfNullToDefault(Trim(CStr(Request("RyohantenCd"))), "")
	xblnNothingOnly   = (Trim(CStr(Request("NothingOnly"))) = "1")
	xstrCodeFrom      = cfNullToDefault(Trim(CStr(Request("CodeFrom"))), "")
	xstrCodeTo        = cfNullToDefault(Trim(CStr(Request("CodeTo"))), "")
	xstrName          = cfNullToDefault(objBASP.Base64(Trim(CStr(Request("Name"))), 5), "")
	xstrAddress       = cfNullToDefault(objBASP.Base64(Trim(CStr(Request("Address"))), 5), "")
	xstrTel           = Replace(cfNullToDefault(objBASP.Base64(Trim(CStr(Request("Tel"))), 5), ""), "-", "")
	xintKensakuHoukou = cfTryCInt(Trim(CStr(Request("KensakuHoukou"))), 0)
	agintDispMaxCnt   = cfTryCInt(Trim(CStr(Request("DispMaxCnt"))), 10)
	agintStartNum     = cfTryCInt(Trim(CStr(Request("StartNum"))), 0)
	Set objBASP = Nothing
	
	If Not(cfConnectDatabaseSecond) Then
		Call csOutputLogTxt(err.number, "(RyohantenSearch_ajax.asp):" & err.Description & "【SQL】" & xStr, "Error", "RyohantenSearch")
		Call asCreateMessageHtml(2)
		Exit Sub
	End If
	
	'SQL作成
	xStr = "SELECT"
	xStr = xStr & " [得意先コード]"
	xStr = xStr & ",[検索用得意先名漢字名] AS 得意先名称"
	xStr = xStr & " FROM [UM_K得意先マスタ]"
	xStr = xStr & " WHERE [仕入先CD] = " & xstrShiiresakiCd
	xStr = xStr & " AND [会計単位] = '" & xstrKaikeiTani & "'"
	If xblnNothingOnly Then
		xStr = xStr & " AND ISNULL(CASE"
		xStr = xStr & " WHEN [新 適用開始日] <= '" & xstrKijunDate & "' THEN [新 量販店コード（指定企業コード）]"
		xStr = xStr & " WHEN ([旧 適用開始日] <= '" & xstrKijunDate & "' AND [新 適用開始日] > '" & xstrKijunDate & "') THEN [旧 量販店コード（指定企業コード）]"
		xStr = xStr & " ELSE ''"
		xStr = xStr & " END, '') = ''"
	Else
		If xstrRyohantenCd <> "" Then
			xStr = xStr & " AND (CASE"
			xStr = xStr & " WHEN [新 適用開始日] <= '" & xstrKijunDate & "' THEN [新 量販店コード（指定企業コード）]"
			xStr = xStr & " WHEN ([旧 適用開始日] <= '" & xstrKijunDate & "' AND [新 適用開始日] > '" & xstrKijunDate & "') THEN [旧 量販店コード（指定企業コード）]"
			xStr = xStr & " ELSE ''"
			xStr = xStr & " END) = '" & xstrRyohantenCd & "'"
		End If
	End If
	If xstrCodeFrom <> "" Then
		xStr = xStr & " AND [得意先コード] >= '" & xstrCodeFrom & "'"
	End If
	If xstrCodeTo <> "" Then
		xStr = xStr & " AND [得意先コード] <= '" & xstrCodeTo & "'"
	End If
	If xstrName <> "" Then
		xStr = xStr & " AND ([検索用得意先名カナ名] like '%" & xstrName & "%'"
		xStr = xStr & " OR [検索用得意先名漢字名] like '%" & xstrName & "%')"
	End If
	If xstrAddress <> "" Then
		xStr = xStr & " AND [住所漢字] like '%" & xstrAddress & "%'"
	End If
	If xstrTel <> "" Then
		xStr = xStr & " AND Replace([電話番号], '-', '') = '" & xstrTel & "'"
	End If
	If agSearchTokuisakiDebugMode Then
		Call csOutputLogTxt(err.number, "(TokuisakiSearch_ajax.asp):" & err.Description & "【SQL】" & xStr, "Debug", "TokuisakiSearch")
	End If
	
	'SQL実行
	agSearchResult = cfMkSearchTbl(xStr, xintKensakuHoukou, agintDispMaxCnt, agintStartNum, agSearchTokuisakiCnt, agSearchTokuisakiTbl, False)
	
	'結果出力
	Select Case agSearchResult
		Case SQL_DATA_NONE
			Call asCreateMessageHtml(0)
		Case SQL_DATA_DEL
			Call asCreateMessageHtml(1)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "(TokuisakiSearch_ajax.asp):" & err.Description & "【SQL】" & xStr, "Error", "TokuisakiSearch")
			Call asCreateMessageHtml(2)
		Case Else
			Call asCreateMeisaiHtml()
	End Select
	
	Call cfCloseDatabase

End Sub

Sub asCreateMeisaiHtml()
'************************************************************************
'*	関数名			: Sub asCreateMeisaiHtml()
'*	機能概要		: 明細HTMLを出力
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev 12.3.12 企業識別なし版新規作成 by 吉村
'************************************************************************
Dim xIdx
Dim xCurrentPage
Dim xMaxPage
	
	' 現在ページ
	xCurrentPage = CInt(agintStartNum)/CInt(agintDispMaxCnt) + 1
	' 総ページ数
	xMaxPage = (agSearchTokuisakiCnt + agintDispMaxCnt - 1) \ agintDispMaxCnt
	
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
%>

<%'次へ、前へボタン%>
<table align="center" width="100%" style="margin-top:10px;">
<tr>
	<td align="center" width="50%">
		<%If (agSearchResult = BUTTON_BOTH) Or (agSearchResult = BUTTON_BACK) Then%>
		<img src="<% = G_CON_IMG_BTN_SUB_PREV_DATA%>" class="img_button" onclick="afExecuteTokuisakiSearch(2, <%= agintStartNum%>);">
		<%ElseIf (agSearchResult = BUTTON_NEXT) Then%>
		<%'disabledな前へボタン表示が必要な場合ここに配置%>
		<%End If%>
	</td>
	<td align="center" width="50%">
		<%If (agSearchResult = BUTTON_BOTH) Or (agSearchResult = BUTTON_NEXT) Then%>
		<img src="<% = G_CON_IMG_BTN_SUB_NEXT_DATA%>" class="img_button" onclick="afExecuteTokuisakiSearch(1, <%= agintStartNum%>);">
		<%ElseIf (agSearchResult = BUTTON_BACK) Then%>
		<%'disabledな次へボタン表示が必要な場合ここに配置%>
		<%End If%>
	</td>
<tr>
<table>

<%'明細部%>
<table id="idTokuisakiSearchArea_MeisaiTable" style="width:100%; margin-bottom:10px;">
<tr>
	<td class="common_search_cell_header" style="text-align:center;" colspan="2">
		件数：<strong><%= agSearchTokuisakiCnt%></strong>件（
		<select size="1" onchange="afExecuteTokuisakiSearch(1, (<% =agintDispMaxCnt %> * (this.value - 2)));">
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
<%For xIdx = 0 To UBound(agSearchTokuisakiTbl, 2)%>
<tr>
	<td class="common_search_cell_field" style="text-align:right;">
		<span class="forLinkText" onclick="afOnClickSelectedTokuisakiLink('<%= agSearchTokuisakiTbl(0, xIdx)%>', '<%= agSearchTokuisakiTbl(1, xIdx)%>');">
			<%= agSearchTokuisakiTbl(0, xIdx)%>
		</span>
	</td>
	<td class="common_search_cell_field">
		<span class="forLinkText" onclick="afOnClickSelectedTokuisakiLink('<%= agSearchTokuisakiTbl(0, xIdx)%>', '<%= agSearchTokuisakiTbl(1, xIdx)%>');">
			<%= agSearchTokuisakiTbl(1, xIdx)%>
		</span>
	</td>
</tr>
<%Next%>
</table>
<%
End Sub

Sub asCreateMessageHtml(xMsgCode)
'************************************************************************
'*	関数名			: Sub asCreateMessageHtml()
'*	機能概要		: メッセージ表示HTMLを出力
'*	引数			: xMsgCode ： メッセージコード
'*	備考			:
'*	更新履歴		: Rev 12.3.12 企業識別なし版新規作成 by 吉村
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
	
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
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
