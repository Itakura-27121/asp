<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: メイン画面を表示
'*  備考　　　　　:
'*  更新履歴　　	 : 2006/02/16 Ver 001 版数を001とする  by 山村
'*                : Rev 22.1.7 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 横尾
'************************************************************************
'変数
Dim apSonekiMData()
'定数
Const CON_LAST=1
Const CON_MARUME=0
Const CON_NITIJI=1

	'メイン
	call asMain
	
sub asMain()
	'セッションチェック
	if not cfSessionChk then exit sub
	
	'データベース接続
	if Not(cfConnectDatabase) then exit sub

	select case Request("hidPhase") 
	case "1"
	'更新&新規登録
		call asDataTouroku()
		exit sub
	case else
	'初期表示
		select case afDataGet
		case SQL_SUCCESS
		case SQL_DATA_NONE
		'初期値ｾｯﾄ
			redim apSonekiMData(CON_LAST,0)
			apSonekiMData(CON_MARUME,0) = 0		'丸め区分
			apSonekiMData(CON_NITIJI,0) = 0		'日次区分
		case SQL_NG
		'エラー
			call asDisplayMsg(99)
			exit sub
		end select
		'HTML作成
		call asMakeHTML
	end select

End sub

%>

<%
function afDataGet()
'************************************************************************
'*  関数名　　: afDataGet() 
'*  版数　　　: 6.2.16
'*  機能概要　: 損益基本マスタ取得
'*  引数　　　: 無し
'*  戻り値　　: SQL_SUCCESS:データ取得,SQL_DATA_NONE:データ無し,SQL_NG:エラー
'*  備考　　　:
'*  更新履歴　: 2006/02/16 Rev 6.2.16 新規作成  by 山村
'************************************************************************
Dim xTemp
Dim xSql
Dim xResult

	'SQL文作成
	xSql = "SELECT 丸め区分,日次区分"
	xSql = xSql & " FROM M_損益基本"
	xSql = xSql & " WHERE 企業CD = " & Session("wk_ComCD")
	'データ取得
	xResult = cfMkArraySearchData(xSql,xTemp,apSonekiMData,false)
	
	afDataGet=xResult
	
end function
%>

<%
Sub asMakeHTML()
'************************************************************************
'*  関数名　　: Sub asMakeHTML() 
'*  版数　　　: 1.0.0
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/02/16 Rev 6.2.16 新規作成  by 山村
'************************************************************************
Dim xCheck(1,2)

	xCheck(CON_MARUME,apSonekiMData(CON_MARUME,0))="checked" 
	xCheck(CON_NITIJI,apSonekiMData(CON_NITIJI,0))="checked" 
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
//-->
</script>
</head>

<body >
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr><td>
		<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai" onsubmit="return false">
		<table WIDTH="350px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<tr height="26px">
			<td width="80px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">丸め区分</font></td>
			<td bgcolor="<% = MASTER_TABLE_FIELD %>">
				<input type="radio" name="radMarume" value="0" <%=xCheck(CON_MARUME,0)%>>四捨五入
				<input type="radio" name="radMarume" value="1" <%=xCheck(CON_MARUME,1)%>>切上げ
				<input type="radio" name="radMarume" value="2" <%=xCheck(CON_MARUME,2)%>>切捨て</td></tr>
		<tr height="26px">
			<td width="80px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">日次区分</font></td>
			<td bgcolor="<% = MASTER_TABLE_FIELD %>">
				<input type="radio" name="radNitiji" value="0" <%=xCheck(CON_NITIJI,0)%>>月次
				<input type="radio" name="radNitiji" value="1" <%=xCheck(CON_NITIJI,1)%>>週次
				<input type="radio" name="radNitiji" value="2" <%=xCheck(CON_NITIJI,2)%>>日次
				<input type="hidden" name="hidPhase" value="1"></td></tr>
		</table>
		</form></td></tr>
	</table>
	
</body>
</html>

<%
End sub
%>

<%
sub asDataTouroku()
'************************************************************************
'*  関数名　　: asDataTouroku() 
'*  版数　　　: 1.0.0
'*  機能概要　: 損益基本マスタ登録
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/02/16 Rev 6.2.16 新規作成  by 山村
'************************************************************************
Dim xMsgCd

on error resume next

	'SQL文作成
	xStr = "SELECT 企業CD"
	xStr = xStr & " FROM M_損益基本"
	xStr = xStr & " WHERE 企業CD = " & Session("wk_ComCD")
	objRS.Open xStr,objConn
	
	if objRS.EOF then
	'新規登録
		xStr = "INSERT INTO M_損益基本 ("
		xStr = xStr & "企業CD,丸め区分,日次区分,ﾕｰｻﾞID,更新日付"
		xStr = xStr & ") VALUES ("
		xStr = xStr & " " & Session("wk_ComCD") 
		xStr = xStr & "," & Request("radMarume") 
		xStr = xStr & "," & Request("radNitiji") 
		xStr = xStr & ",'" & Session("LogonID") & "'"
		xStr = xStr & ",'" & cfSetDateTime() & "')"
		xMsgCd = 1
	else
	'更新
		xStr = "UPDATE M_損益基本 SET "
		xStr = xStr & " 丸め区分 = " & Request("radMarume") 
		xStr = xStr & ",日次区分 = " & Request("radNitiji") 
		xStr = xStr & ",ﾕｰｻﾞID = '" & Session("LogonID")  & "'"
		xStr = xStr & ",更新日付 = '" & cfSetDatetime()  & "'"
		xStr = xStr & " WHERE 企業CD = " & Session("wk_ComCD")	
		xMsgCd = 2
	end if
	
	objConn.execute xStr

	if err<>0 then
	'ﾒｯｾｰｼﾞ表示
		CALL csInsLog(1,xStr,0,err.number,err.description,false)
		xMsgCd=99
	else
		CALL csInsLog(1,xStr,0,0,"",false)
	end if

	'データベース接続解除
	call cfCloseDatabase
	
	call asDisplayMsg(xMsgCd)

end sub
%>

<%
Sub asDisplayMsg(pMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 1.0.0
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/02/16 Rev 6.2.16 新規作成  by 山村
'************************************************************************
Dim apstrMsg

	select case pMsgCd
	case 1
		apstrMsg = "登録が終了しました"
	case 2
		apstrMsg = "更新が終了しました"
	case 99
		apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	end select	
	
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
<script Language="JavaScript">
<!--
    history.forward();
    //ボタンが有効か否かの判定
    function afIsEnabled(obj) {
        return obj.hasAttribute ? (obj.hasAttribute("disabled") == false) : (obj.disabled == false);
    }

	parent.fraCommand.imgKoushin.src="../images/koushin_disable.gif";
	parent.fraCommand.imgKoushin.setAttribute("disabled", true);
//-->
</script>
</head>
<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center">
			<font color="red"><b><%=apstrMsg%></b></font></td></tr>
	</table>
</body>
	
</html>
<% 

End sub
%>