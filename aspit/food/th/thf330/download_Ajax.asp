<%@ Language=VBScript %>
<% Option Explicit %>
<!-- download_Ajax.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include.asp"-->
<%
'************************************************************************
'*  ファイル名  : download_Ajax.asp
'*  機能概要    : ダウンロードの処理状況を読み込む
'*  備考        :
'*  更新履歴    : Rev 11.11.14 新規作成 by 高木
'*              : Rev 21.12.28 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'************************************************************************
	Dim xSql
	Dim objBASP
	Dim xTempCnt
	Dim xTempTbl()
	Dim xstrSessionId
	Dim xstrCreateDate
	
	'引継値取得
	Set objBASP = Server.CreateObject("BASP21")
	xstrSessionId  = Trim(CStr(Request("hidSessionId")))
	xstrCreateDate = objBASP.Base64(Trim(CStr(Request("hidCreateDate"))), 5)
	Set objBASP = Nothing
	
	'表示店舗リスト取得
	xSql = ""
	xSql = xSql & "SELECT 処理率"
	xSql = xSql & "     , ﾌｧｲﾙ名"
	xSql = xSql & "     , 保存先ﾊﾟｽ"
	xSql = xSql & "  FROM WT_処理状況2"
	xSql = xSql & " WHERE SESSIONID = '" & xstrSessionId & "'"
	xSql = xSql & "   AND 作成日時 = '" & xstrCreateDate & "'"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, True)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "(download_Ajax.asp):" & err.Description & "【SQL】" & xSql, "Error", Session("PROCID"))	
			Response.End()
		Case SQL_DATA_NONE
			'ありえないけど一応
			Call csOutputLogTxt(0, "(download_Ajax.asp):処理状況ワークが削除された【SQL】" & xSql, "Error", Session("PROCID"))	
			Response.End()
	End Select
	
	'HTML作成
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"

%>
<table class="tbl_radius tbl_border" style="width:100%">
<tr>
	<td class="cell_header" style="width:20%">
		進捗状況
	</td>
	<td class="cell_field"  style="width:*">
<%
	Select Case CLng(Trim(CStr(xTempTbl(0, 0))))
		Case 0		'処理中
%>
		<span style="color:blue;"><marquee scrollamount="10">～現在データ出力中～　処理終了までしばらくお待ち下さい</marquee></span>
<%
		Case 998	'対象データ無し
%>
		<span style="color:blue;">対象データは存在しませんでした</span>
<%
		Case 999	'エラー
%>
		<span style="color:red;"><%= MSG_ERR001%></span>
<%
		Case 100	'処理成功
%>
		<span style="color:red;">ダウンロードファイルの抽出が完了しました。<br>下のリンクを右クリックして「<% = cfGetSaveCommandName() %>」を選択して下さい。 </span>
	</td>
</tr>
<tr>
	<td class="cell_header">
		ﾀﾞｳﾝﾛｰﾄﾞﾌｧｲﾙ
	</td>
	<td class="cell_field">
		<a href="/tempcab/<%= Split(Trim(CStr(xTempTbl(2, 0))), "\")(2)%>/<%= Trim(CStr(xTempTbl(1, 0)))%>">
		<%= Trim(CStr(xTempTbl(1, 0)))%>
		</a>
<%
	End Select
%>
	</td>
</tr>
</table>