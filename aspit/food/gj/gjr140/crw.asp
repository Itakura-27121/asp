<%@ Language=VBScript %>
<% Option Explicit %>
<%
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<% 
'************************************************************************
'*  ファイル名  : crw.asp
'*  機能概要    : 明細画面を表示
'*  備考        :
'*  更新履歴    : 2004/04/16 Rev 4.4.16 新規作成 by 山村
'*              : 2009/04/22 Rev 9.4.22 単価、単位、金額表示追加 by M.Iiduka
'*              : 2010/03/17 Rev 10.3.17 SVF化対応 by 大庭
'*              : Rev 22.1.5   No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'************************************************************************
	Dim aglngKigyoCd
	Dim agstrDate
	Dim agstrDateOrder
	Dim aglngGyosyaCd
	Dim aglngEigyosyoCD
	Dim apDateSql(1)
	Dim agResWKTime
	
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = REFER_STYLESHEET %>">
<script Language="JavaScript">
<!--

history.forward();
	
function ajButtonOn()
{
	parent.fraCommand.document.preview.removeAttribute("disabled");
	parent.fraCommand.document.preview.src="../images/preview.gif";
} 

//-->
</script>
</head>
<%
	'主処理
	Call asMain
%>

<%
Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: メイン
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/03/17 Rev 10.3.17 SVF化対応 by 大庭
'************************************************************************

on error resume next
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub

	'データベース接続
	If Not cfConnectDatabase() Then Exit Sub

	'操作監視履歴作成処理－検索実行時にログ作成
	agResWKTime = cfSetDatetime()
	'操作監視履歴作成処理
	If PG_KANSHI="ON" Then
		Call cfSrchWriteLog(False, agResWKTime)
	End If

'☆☆☆　Satus表示　☆☆☆☆
	apcntStatus=20
	call csSetPGSTATUS_H()
'☆☆☆　Satus表示　☆☆☆☆

	'営業所CDセット
    aglngEigyosyoCD = Session("wk_BrcCD")
    '業者CDセット　
    aglngGyosyaCd = Session("wk_ComCD")
	'企業CD
	aglngKigyoCd = request("selKigyo")

	if Request("rdoDate")<>"2" then
	    '納品日
	    agstrDate = format(request("hidNen") & "/" &  request("hidTuki") & "/" & request("hidHi"),"yyyy/mm/dd")
	    apDateSql(0) = " AND 納品日 ='" & agstrDate & "' "
	end if
	if Request("rdoDate")<>"1" then
	    '発注日
	    agstrDateOrder = format(request("OrderNen") & "/" &  request("OrderTuki") & "/" & request("OrderHi"),"yyyy/mm/dd")
	    apDateSql(1) = " AND 発注日 ='" & agstrDateOrder & "' "
	end if
	
	
	'SVJ_店別仕分リスト作成
	if Request("rdoDisp")="1" then
		'----------食材別-----------
		if afWkIns_Syoku = false then
			exit sub
		end if
	
	else
		'----------店舗別-----------
		if afWkIns_Tenpo = false then
			exit sub
		end if	
	end if
	
	'帳票出力（SVF使用）
	Call afReportHTML
	
End Sub
%>


<%
function afWkIns_Syoku()
'************************************************************************
'*  関数名　　: Sub afWkIns_Syoku() 
'*  版数　　　: 001
'*  機能概要　: SVJ_店別仕分リスト作成(食材別)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/03/17 Rev 10.3.17 SVF化対応 by 大庭
'************************************************************************
	Dim xSql
	Dim xIdx

on error resume next

	afWkIns_Syoku = false 


'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(4)
'☆☆☆　Satus表示　☆☆☆☆

	xSql = "INSERT INTO SVJ_店別仕分リスト"
	xSql = xSql & "(SESSIONID,作成日時,仕入先CD,仕入先名称,営業所CD,営業所名称,納品日,発注日"
	xSql = xSql & ",企業CD,企業名称,店舗CD,店舗名称,電話番号,FAX番号,行数"
	xSql = xSql & ",企業食材CD,企業食材名称,発注単位,発注単価,発注数量計,発注金額計"
	for xIdx = 1 to 11
		xSql = xSql & ",仕分店舗CD" & xIdx & ",仕分店舗名ｶﾅ" & xIdx 
		xSql = xSql & ",発注数量" & xIdx & ",発注金額" & xIdx 
	next
	xSql = xSql & ",表示フラグ )"

	xSql = xSql & " SELECT '" & session.SessionID  & "' as SESSIONID"
	xSql = xSql & ",'" & agResWKTime & "' as 作成日時"

	xSql = xSql & ",WK_発注書F.仕入先CD,仕入先名称,WK_発注書F.営業所CD,営業所名称,納品日,発注日"
	xSql = xSql & ",WK_発注書F.企業CD,企業名称,WK_発注書F.店舗CD,店舗名称,M_店舗.電話番号,M_店舗.FAX番号,行数"
	xSql = xSql & ",企業食材CD,企業食材名称,発注単位,発注単価,発注数量計,発注金額計"
	for xIdx = 1 to 11
		xSql = xSql & ",仕分店舗CD" & xIdx & ",仕分店舗名" & xIdx 
		xSql = xSql & ",発注数量" & xIdx & ",発注金額" & xIdx 
	next
	xSql = xSql & ",'" & trim(Request("rdoDispJudge")) & "' as 表示フラグ "

	xSql = xSql & " FROM (SELECT * FROM H_ﾄｰﾎｰ発注書F "
	xSql = xSql & "			WHERE 仕入先CD=" & aglngGyosyaCd
	xSql = xSql & "			AND 営業所CD=" & aglngEigyosyoCD & apDateSql(0) & apDateSql(1)
	if aglngKigyoCd<>"NOSELECT" then
		xSql = xSql & "		AND 企業CD=" & aglngKigyoCd
	end if
	xSql = xSql & " ) as WK_発注書F"
	xSql = xSql & " LEFT JOIN M_企業 ON WK_発注書F.企業CD=M_企業.企業CD"
	xSql = xSql & " LEFT JOIN M_店舗 ON WK_発注書F.企業CD=M_店舗.企業CD AND WK_発注書F.店舗CD=M_店舗.店舗CD"
	xSql = xSql & " LEFT JOIN M_仕入先 ON WK_発注書F.仕入先CD=M_仕入先.仕入先CD"
	xSql = xSql & " LEFT JOIN M_仕入先営業所 ON WK_発注書F.仕入先CD=M_仕入先営業所.仕入先CD AND WK_発注書F.営業所CD=M_仕入先営業所.営業所CD"

	objConn.execute xSql
	if err<>0 then
		call csOutputLogTxt(err.number, "afWkIns_Syoku(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gjr140")
		call afErr_Html(SQL_NG)
		exit function
	end if
		
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(4)
'☆☆☆　Satus表示　☆☆☆☆
		
	'正常終了
	afWkIns_Syoku = true

End function
%>
<%
function afWkIns_Tenpo()
'************************************************************************
'*  関数名　　: Sub afWkIns_Tenpo() 
'*  版数　　　: 001
'*  機能概要　: SVJ_店別仕分リスト作成(店舗別)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/03/17 Rev 10.3.17 SVF化対応 by 大庭
'************************************************************************
	Dim xSql
	Dim xIdx

on error resume next

	afWkIns_Tenpo = false 


'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(4)
'☆☆☆　Satus表示　☆☆☆☆


	xSql = "INSERT INTO SVJ_店別仕分リスト"
	xSql = xSql & "(SESSIONID,作成日時,仕入先CD,仕入先名称,営業所CD,営業所名称,納品日,発注日"
	xSql = xSql & ",企業CD,企業名称,店舗CD,店舗名称,電話番号,FAX番号,行数"
	xSql = xSql & ",企業食材CD,企業食材名称,発注単位,発注単価"
	xSql = xSql & ",仕分店舗CD1,仕分店舗名1,仕分店舗名ｶﾅ1" 
	xSql = xSql & ",発注数量1,発注金額1" 
	xSql = xSql & ",表示フラグ )"

	xSql = xSql & " SELECT '" & session.SessionID  & "' as SESSIONID"
	xSql = xSql & ",'" & agResWKTime & "' as 作成日時"

	xSql = xSql & ",WK_発注書F.仕入先CD,仕入先名称,WK_発注書F.営業所CD,営業所名称,納品日,発注日"
	xSql = xSql & ",WK_発注書F.企業CD,企業名称,WK_発注書F.店舗CD,店舗名称,M_店舗.電話番号,M_店舗.FAX番号,0 as 行数"
	xSql = xSql & ",企業食材CD,企業食材名称,発注単位,発注単価"
	xSql = xSql & ",仕分店舗CD,仕分店舗名,仕分店舗名ｶﾅ" 
	xSql = xSql & ",発注数量,発注金額" 
	xSql = xSql & ",'" & trim(Request("rdoDispJudge")) & "' as 表示フラグ "

	xSql = xSql & " FROM (SELECT * FROM H_店舗仕分F"	
	xSql = xSql & "			WHERE 仕入先CD=" & aglngGyosyaCd
	xSql = xSql & "			AND 営業所CD=" & aglngEigyosyoCD & apDateSql(0) & apDateSql(1)

	if aglngKigyoCd<>"NOSELECT" then
		xSql = xSql & "		AND 企業CD=" & aglngKigyoCd
	end if
	
	xSql = xSql & " ) as WK_発注書F"
	xSql = xSql & " LEFT JOIN M_企業 ON WK_発注書F.企業CD=M_企業.企業CD"
	xSql = xSql & " LEFT JOIN M_店舗 ON WK_発注書F.企業CD=M_店舗.企業CD AND WK_発注書F.店舗CD=M_店舗.店舗CD"
	xSql = xSql & " LEFT JOIN M_仕入先 ON WK_発注書F.仕入先CD=M_仕入先.仕入先CD"
	xSql = xSql & " LEFT JOIN M_仕入先営業所 ON WK_発注書F.仕入先CD=M_仕入先営業所.仕入先CD AND WK_発注書F.営業所CD=M_仕入先営業所.営業所CD"

	objConn.execute xSql
	if err<>0 then
		call csOutputLogTxt(err.number, "afWkIns_Tenpo(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gjr140")
		call afErr_Html(SQL_NG)
		exit function
	end if
		
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(4)
'☆☆☆　Satus表示　☆☆☆☆
		
	'正常終了
	afWkIns_Tenpo = true

End function
%>

<%
Function afReportHTML()
'************************************************************************
'*  関数名　　: Function afReportHTML() 
'*  版数　　　: 001
'*  機能概要　: 帳票表示HTMLの作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/03/17 Rev 10.3.17 SVF化対応 by 大庭
'************************************************************************
	Dim xSql
	Dim xobjSvf		'帳票エンジン

On Error Resume Next
	
	afReportHTML = False

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(4)
'☆☆☆　Satus表示　☆☆☆☆

	xSql = "SELECT * ,"
	select case Request("rdoDisp")
	case "1"	'----------食材別-----------
		xSql = xSql & "convert(char,仕入先CD)+convert(char,営業所CD)+convert(char,企業CD)+convert(char,店舗CD)+納品日+発注日 as 改ページキー"
	
	case "2"	'----------店舗別-----------	
		xSql = xSql & "convert(char,仕入先CD)+convert(char,営業所CD)+convert(char,企業CD)+convert(char,店舗CD)+納品日+発注日 as 改ページキー"
	
	case "3"	'----------店舗別（改ページ有）-----------	
		xSql = xSql & "convert(char,仕入先CD)+convert(char,営業所CD)+convert(char,企業CD)+convert(char,店舗CD)+納品日+発注日+convert(char,仕分店舗CD1) as 改ページキー"
	end select	
	
	xSql = xSql & " FROM SVJ_店別仕分リスト "
	xSql = xSql & " WHERE SESSIONID ='" & session.SessionID & "' AND 作成日時 ='" & agResWKTime & "' "
	if Request("rdoDisp")="1" then
		'----------食材別-----------
		xSql = xSql & "ORDER BY 発注日,納品日,企業CD,店舗CD,企業食材CD,行数 "
	else
		'----------店舗別-----------
		xSql = xSql & "ORDER BY 発注日,納品日,企業CD,店舗CD,仕分店舗CD1,企業食材CD "
	end if
	
	'帳票データの存在チェック
	Select Case csIsReportDataExist(xSql, false)
		Case SQL_NG
			'SQLエラー
			call afErr_Html(SQL_NG)
			Exit Function
		Case SQL_DATA_NONE
			'データ無し
			call afErr_Html(SQL_DATA_NONE)
			Exit Function
	End Select
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(4)
'☆☆☆　Satus表示　☆☆☆☆	
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	if Request("rdoDisp")="1" then
		'----------食材別-----------
		xobjSvf.pLayoutFileName = "gjr140_1.xml"
	else
		'----------店舗別-----------
		xobjSvf.pLayoutFileName = "gjr140_2.xml"
	end if	
	'データ抽出SQL
	xobjSvf.pSql = xSql
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	
	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing


	'操作監視履歴(検索終了)
	If PG_KANSHI="ON" Then
		Call cfSrchWriteEndLog(False, agResWKTime)
	End If
	
'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆

%>
<script language="javascript">
<!--
	ajButtonOn();
//-->
</script>
<%
	
	'帳票表示HTMLの生成
	If bRunSuccess Then
		Call SendActiveXHTML_PDF(False, "parent.fraCommand.ajDateChk();")
	Else
		Call SendRunReportError()
	End If
	Call CloseAndCleanup()
	
	'正常終了
	afReportHTML = True

End Function
%>

<%
Function afErr_Html(pErr)
'************************************************************************
'*  関数名　　: Function afErr_Html() 
'*  版数　　　: 001
'*  機能概要　: エラーのHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/04/16 Rev 4.4.16 新規作成 by 山村
'************************************************************************
	Dim xMsg
	
	Select Case pErr
		Case SQL_NG
			xMsg = "処理がタイムアウトになりました。時間をおいて再度実行してください"
		Case SQL_DATA_NONE
			xMsg = "検索データはありませんでした"
	End Select
	
	'操作監視履歴(検索終了)
	If PG_KANSHI="ON" Then
		Call cfSrchWriteEndLog(False, agResWKTime)
	End If
	
'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆
	
%>
<body onload="ajButtonOn();">
<table width="100%" height="100%" BORDER="0" CELLSPACING="0" CELLPADDING="0">
<tr>
	<td NOWRAP align="center" valign="center">
		<font color="red"><strong><%=xMsg%></strong></font>
	</td>
</tr>
</table>
</body>
</html>
<%
End Function
%>

