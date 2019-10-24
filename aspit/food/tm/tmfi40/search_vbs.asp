<%@ Language=VBScript %>
<% Option Explicit %>
<!-- search_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include.asp"-->
<!--#INCLUDE FILE="../tmfi40/common_vbs.asp"-->
<!--#INCLUDE FILE="../../common/multidevice.asp"-->
<%
'************************************************************************
'*	ファイル名		: search_vbs.asp
'*	機能概要		: 集計分類検索画面の検索処理
'*	備考			:
'*	更新履歴		: Rev 12.9.5  新規作成 by 佐藤
'************************************************************************
Dim apSearchMaster_Houkou		'検索方向
Dim apSearchMaster_DispMaxCnt	'表示件数
Dim apSearchMaster_RcdNumber	'レコードナンバー
Dim apSearchMasterCnt		'集計分類件数
Dim apSearchMasterTbl()			'集計分類データ
Dim apSearchMaster_Result
	
	'セッションチェック
	If Not(cfSessionCheck_t) Then
	Else
		xStr = afGetSearchMasterSql()
		
		'SQL実行
		apSearchMaster_Result = cfMkSearchTbl(xStr, _
											apSearchMaster_Houkou, _
											apSearchMaster_DispMaxCnt, _
											apSearchMaster_RcdNumber, _
											apSearchMasterCnt, _
											apSearchMasterTbl, _
											True)
		Select Case apSearchMaster_Result
		Case SQL_DATA_NONE
			Call asSearchMaster_MessageHtml(MSG_INF007)
		Case SQL_DATA_DEL
			Call asSearchMaster_MessageHtml(MSG_ERR002)
		Case SQL_NG
			apstrDetail = "afGetSearchMaster(search_vbs.asp):" & err.Description & "【SQL】" & xStr
			Call csOutputLogTxt(err.number, apstrDetail, "Error", SESSION("PROCID"))
			Call asSearchMaster_MessageHtml(MSG_ERR001)
		Case Else
	
			'--- 集計分類検索画面の検索結果用のASPファイルをインクルード
%>
			<!--#INCLUDE FILE="list.asp"-->
<%
		End Select
	End If

Function afGetSearchMasterSql()
'************************************************************************
'*	関数名			: Function afGetSearchMasterSql
'*	機能概要		: 集計分類検索SQLを取得
'*	引数			: なし
'*  戻り値			: 集計分類検索SQL
'*	備考			:
'*	更新履歴		: Rev 12.9.5  新規作成 by 佐藤
'************************************************************************
Dim xKigyoCd
Dim xCodeFrom
Dim xCodeTo
Dim xCodeType
Dim xName
Dim xNameType
Dim objBASP
    
    'ｻｰﾊﾞとﾛｰｶﾙで、以下の記述を使い分け(上がｻｰﾊﾞ、下がﾛｰｶﾙ)
    'xName						= objBASP.Base64(Trim(CStr(Request("Name"))), 5)
	'xName						= Trim(CStr(Request("Name")))
    Set objBASP = Server.CreateObject("BASP21")
	
	'POSTされた値を取得
	xKigyoCd                    = Trim(CStr(Request("KigyoCd")))
	xCodeFrom					= Trim(CStr(Request("CodeFrom")))
	xCodeTo						= Trim(CStr(Request("CodeTo")))
	xCodeType					= Trim(CStr(Request("CodeType")))
	xName						= objBASP.Base64(Trim(CStr(Request("Name"))), 5)
	xNameType					= Trim(CStr(Request("NameType")))
	apSearchMaster_DispMaxCnt	= Trim(CStr(Request("DispMaxCnt")))
	apSearchMaster_Houkou		= Trim(CStr(Request("Houkou")))
	apSearchMaster_RcdNumber	= Trim(CStr(Request("RcdNumber")))
	
	'SQL文作成
	xStr = ""
	xStr = xStr & " SELECT"
	xStr = xStr & "		企業CD,"
	xStr = xStr & "		集計分類CD,"
	xStr = xStr & "		集計分類名称"
	xStr = xStr & "	FROM M_集計分類"
	
	'--- WHERE
	xStr = xStr & "	WHERE 企業CD = " & xKigyoCd
	
	'-- 集計分類CD
	If xCodeType = "0" And xCodeFrom <> "" then
		'-- 値指定
	    xStr = xStr & "	AND 集計分類CD = " & xCodeFrom
	ElseIf xCodeType = "1" then
		'-- 範囲指定
	    If xCodeFrom <> "" then
	        xStr = xStr & "	AND 集計分類CD >= " & xCodeFrom
	    End if
	    If xCodeTo <> "" then
	        xStr = xStr & "	AND 集計分類CD <= " & xCodeTo
	    End if
	End if
	
	'--- 集計分類名称
	If xNameType = "0" And xName <> "" then
	    xStr = xStr & "	AND 集計分類名称 LIKE '%" & xName & "%'"
	ElseIf xNameType = "1" And xName <> "" then
	    xStr = xStr & "	AND 集計分類名称 = '" & xName & "'"
    ElseIf xNameType = "2" And xName <> "" then
	    xStr = xStr & "	AND 集計分類名称 LIKE '" & xName & "%'"
	ElseIf xNameType = "3" And xName <> "" then
	    xStr = xStr & "	AND 集計分類名称 LIKE '%" & xName & "'"
	End if
	
	asOutputDebugModeSqlLogTxt("afGetSearchMasterSql(search_vbs.asp)"+SESSION("PROCID")+":")
	
	afGetSearchMasterSql = xStr
	
End Function


Sub asSearchMaster_MessageHtml(xstrMessage)
'************************************************************************
'*	関数名			: Sub asSearchMaster_MessageHtml
'*	機能概要		: 検索結果メッセージHTMLを出力
'*	引数			: xstrMessage：メッセージ
'*	備考			:
'*	更新履歴		: Rev 12.9.5  新規作成 by 佐藤
'************************************************************************
%>
<div id="divSearchResult">
	<table width="100%">
	<tr height="80px">
		<td width="100%" align="center" valign="middle">
			<span style="color: red; font-weight: bold;"><% = xstrMessage %></span>
		</td>
	</tr>
	</table>
</div>
<%
End Sub
%>
