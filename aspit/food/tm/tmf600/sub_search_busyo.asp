<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include_core.asp"-->
<!--#INCLUDE FILE="0common_vbscript.asp"-->
<!--#INCLUDE FILE="../../common/multidevice.asp"-->
<%
'************************************************************************
'*	ファイル名		: sub_search_busyo.asp
'*	機能概要		: 部署検索画面の検索処理
'*	備考			:
'*	更新履歴		: 2012/04/05 Rev 12.4.5  新規作成 by 小川
'*                  : Rev 15.8.17  №15_035 店舗ごとに部署作成・時間表記対応 by 藤本
'************************************************************************
Dim apSearchBusyo_Houkou		'検索方向
Dim apSearchBusyo_DispMaxCnt	'表示件数
Dim apSearchBusyo_RcdNumber		'レコードナンバー
Dim apSearchBusyo_BusyoCnt		'部署件数
Dim apSearchBusyo_BusyoTbl()	'部署データ
Dim apSearchBusyo_Result
	
	'セッションチェック
	If Not(cfSessionCheck_t) Then
	Else
		xStr = afGetSearchBusyoSql()
		
		'SQL実行
		apSearchBusyo_Result = cfMkSearchTbl(xStr, _
											apSearchBusyo_Houkou, _
											apSearchBusyo_DispMaxCnt, _
											apSearchBusyo_RcdNumber, _
											apSearchBusyo_BusyoCnt, _
											apSearchBusyo_BusyoTbl, _
											True)
		Select Case apSearchBusyo_Result
		Case SQL_DATA_NONE
			Call asSearchBusyo_MessageHtml("検索データはありませんでした")
		Case SQL_DATA_DEL
			Call asSearchBusyo_MessageHtml("ユーザによりデータが削除されています<br>検索をやり直してください")
		Case SQL_NG
			agstrDetail = "afGetSearchBusyo(sub_search_Busyo.asp):" & err.Description & "【SQL】" & xStr
			Call csOutputLogTxt(err.number, agstrDetail, "Error", SESSION("PROCID"))
			Call asSearchBusyo_MessageHtml("処理がタイムアウトになりました。<br>時間をおいて再度実行してください")
		Case Else
			'部署検索画面の検索結果用のASPファイルをインクルード
%>
	<!--#INCLUDE FILE="list.asp"-->
<%
		End Select
	End If

Function afGetSearchBusyoSql()
'************************************************************************
'*	関数名			: Function afGetSearchBusyoSql
'*	機能概要		: 部署検索SQLを取得
'*	引数			: なし
'*  戻り値			: 部署検索SQL
'*	備考			:
'*	更新履歴		: 2012/04/05 Rev 12.4.5  新規作成 by 小川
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
	apSearchBusyo_DispMaxCnt	= Trim(CStr(Request("DispMaxCnt")))
	apSearchBusyo_Houkou		= Trim(CStr(Request("Houkou")))
	apSearchBusyo_RcdNumber		= Trim(CStr(Request("RcdNumber")))
	
	'SQL文作成
	xStr = "SELECT"
	xStr = xStr & "  企業CD,"
	xStr = xStr & "  部署上位CD,"
	xStr = xStr & "  部署CD,"
	xStr = xStr & "  部署名称,"
	xStr = xStr & "  標準生産性,"
	xStr = xStr & "  標準接客数,"
	xStr = xStr & "  調整時間,"
	xStr = xStr & "  調整方向 "
	xStr = xStr & "FROM M_部署"
	xStr = xStr & " WHERE 企業CD = " & xKigyoCd
	
	
	'部署CD
	'値指定
	If xCodeType = "0" And xCodeFrom <> "" then
	    xStr = xStr & "   AND 部署CD = " & xCodeFrom
	    
	'範囲指定
	ElseIf xCodeType = "1" then
	    
	    If xCodeFrom <> "" then
	        xStr = xStr & "   AND 部署CD >= " & xCodeFrom
	    End if
	    
	    If xCodeTo <> "" then
	        xStr = xStr & "   AND 部署CD <= " & xCodeTo
	    End if
	End if
	
	
	'部署名称
	If xNameType = "0" And xName <> "" then
	    xStr = xStr & "   AND 部署名称 LIKE '%" & xName & "%'"
	
	ElseIf xNameType = "1" And xName <> "" then
	    xStr = xStr & "   AND 部署名称 = '" & xName & "'"
    
    ElseIf xNameType = "2" And xName <> "" then
	    xStr = xStr & "   AND 部署名称 LIKE '" & xName & "%'"
	
	ElseIf xNameType = "3" And xName <> "" then
	    xStr = xStr & "   AND 部署名称 LIKE '%" & xName & "'"
	End if
	
	asOutputDebugModeSqlLogTxt("afGetSearchBusyoSql(sub_search_busyo.asp)"+SESSION("PROCID")+":")
	afGetSearchBusyoSql = xStr
	
End Function


Sub asSearchBusyo_MessageHtml(xstrMessage)
'************************************************************************
'*	関数名			: Sub asSearchBusyo_MessageHtml
'*	機能概要		: 検索結果メッセージHTMLを出力
'*	引数			: xstrMessage：メッセージ
'*	備考			:
'*	更新履歴		: 2012/04/05 Rev 12.4.5  新規作成 by 小川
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
