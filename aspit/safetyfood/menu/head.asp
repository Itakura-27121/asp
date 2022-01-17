<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../food/common/include.asp"-->
<!--#INCLUDE FILE="../../food/common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名  : head.asp
'*  機能概要    : 初期画面を表示
'*  備考        : FDB専用メニュー画面
'*  更新履歴    : 2008/11/04 Rev 8.11.04 新規作成  by 土井
'*              : Rev 22.1.17  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
%>
<html>
<head>
<style type="text/css">
<!-- td,th {font-size:9pt;} 
	 body { 
	 background-image: url("images/head.gif");
	 background-repeat: no-repeat;
	 background-position-x: center 
	 }
-->
</style>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="ss_menu.css">
</head>
<script language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();


var subWinPw
function asjSubWinOpen(xMsgFlg)
{
	var url
	var option

	url = 'subwin_pw.asp?hidMsgFlg=' + xMsgFlg 
	option = 'width=520,height=220,top=240,left=320,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=no'

	subWinPw = window.open(url,'subWindow',option);
}
function asjSubWinClose()
{
	if (subWinPw!=null){
		subWinPw.close();
	}
}
//-->

</script>
<%
	Dim LogonName		'ﾛｸﾞｲﾝﾕｰｻﾞ表示用
	Dim apstrOnload		'onloadイベント
	Dim apstrPwMsg		'パスワード期限警告表示用
	
	call asMain

sub asMain

	SESSION("PROCID") = "MENU"
	
	if Request("hidKigyoType") <> "" then
		Session("KigyoType") = Request("hidKigyoType")
		Session("WK_ComCD") = Request("hidComCd")
		Session("WK_ComName") = Request("hidComName")
	end if
	
	'ヘッダーコメント設定
	LogonName = "<font color='dimgray'>" &  Session("LogonName") 
	LogonName = LogonName & "</font>" 
	LogonName = "<font color='dimgray'>ようこそ</font>&nbsp;&nbsp;" & LogonName & "<font color='dimgray'>&nbsp;様　（企業名：" & Session("WK_ComName") & "）</font>"

	'パスワード有効期限チェック
	if not afPwCheck() then
		exit sub
	end if
	
	'HTML作成
	call asEditHtml
		
end sub

function afPwCheck
'************************************************************************
'*  関数名　　: function afPwCheck() 
'*  版数　　　: 001
'*  機能概要　: パスワードの有効期限チェック
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/11/04 Rev 8.11.04 新規作成  by 土井 
'************************************************************************
Dim xSql
Dim xSysDate
Dim xTemp
Dim xKengenTbl()
Dim xKoushinDate
Dim xDate
Dim xKigen
Dim xKeikoku

	afPwCheck = false
	
on error resume next

	'M_ﾕｰｻﾞ権限よりﾃﾞｰﾀ取得
	xSql = "SELECT M_ﾕｰｻﾞ権限.ﾊﾟｽﾜｰﾄﾞ期限,M_ﾕｰｻﾞ権限.ﾊﾟｽﾜｰﾄﾞ期限警告"
	xSql = xSql & " FROM M_ﾕｰｻﾞ権限"
	xSql = xSql & " WHERE M_ﾕｰｻﾞ権限.企業CD = " & Session("ComCD") 
	xSql = xSql & " AND M_ﾕｰｻﾞ権限.ﾕｰｻﾞID = '" &  Session("LogonID") & "'"
	xSql = xSql & " AND M_ﾕｰｻﾞ権限.ﾊﾟｽﾜｰﾄﾞ区分 = 0 "
	
	select case  cfMkArraySearchData(xSql,xTemp,xKengenTbl,true)
	case SQL_SUCCESS
		xKigen = cint(xKengenTbl(0,0))
		xKeikoku = cint(xKengenTbl(1,0))
	case SQL_DATA_NONE 'データ無し
		afPwCheck = true
		apstrPwMsg = ""
		exit function
	case SQL_NG		   '異常終了
		call asDisplayMsg(99)
		call csOutputLogTxt(err.number, "afPwCheck(hed_p.asp):" & err.Description & "【SQL】" & xSql, "Error","menu")
		exit function
	end select
	
	'M_FDBﾕｰｻﾞの更新日付を取得
	xSql = "SELECT 更新日付 FROM M_FDBﾕｰｻﾞ"
	xSql = xSql & " WHERE 企業CD = " & Session("ComCd") 
	xSql = xSql & " AND ﾕｰｻﾞID = '" &  Session("LogonID") & "'"
	
	select case  cfGetSearchData(xSql,xKoushinDate,true)
	case SQL_DATA_NONE 'データ無し
		call asDisplayMsg(1)
		exit function		
	case SQL_NG		   '異常終了
		call csOutputLogTxt(err.number, "afPwCheck(hed_p.asp):" & err.Description & "【SQL】" & xSql, "Error","menu")
		call asDisplayMsg(99)
		exit function	
	end select
	
	'システム日付取得
	xSysDate = left(cfSetDatetime(),10)	
	
	if xKoushinDate = "" or isnull(xKoushinDate) then
		xDate = 0
	else	
		xDate = DateDiff("d", xSysDate, format(dateadd("d",xKigen,left(xKoushinDate,10)),"yyyy/mm/dd"))
	end if
	if xDate <= 0 then
	'有効期限切れ
		apstrOnload = "asjSubWinOpen(1);"
		apstrPwMsg = "パスワードの有効期限が過ぎています。パスワードを変更してください。"
 	else
		apstrOnload = ""
		'期限切れ警告
		if xDate <= xKeikoku then
			apstrPwMsg = xDate & "日後にパスワードの有効期限が切れます。" 
		else
			apstrPwMsg = ""
		end if
	end if

	afPwCheck = true

end function

sub asEditHTML()
'************************************************************************
'*  関数名　　: asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 画面表示
'*  引数　　　: なし
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/11/04 Rev 8.11.04 新規作成  by 土井 
'************************************************************************
%>
<body  bgcolor="white" onload="<%=apstrOnload%>" onunload="asjSubWinClose();">
	<table align="center" width="980px" height="80px" >
	<tr>
		<td width="19%">
		</td>
		<td valign="center" align="left" width="80%">
			<br></br>
			<b><font style="font-size:11pt; font-family:HGPｺﾞｼｯｸE;font-style:italic;" id="LogonName"><%=LogonName%></b></font>
		</td>
	</tr>
	<tr>
		<td width="15%">
		</td>
		<td valign="center" align="left" width="80%">
			<b><font color="black" id=PwMsg><%=apstrPwMsg%></b></font>
		</td>
	</tr>

	<form name="frmSearch" method="post" target="_parent" action="default.asp">
			<input type="hidden" name="hidComCD">
			<input type="hidden" name="hidComName">
			<input type="hidden" name="hidLogonCD">
			<input type="hidden" name="hidLogonName">
			<input type="hidden" name="hidMenuType">
	</form>

	</table>
</body>
</html>
<%end sub
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/11/04 Rev 8.11.04 新規作成  by 土井
'************************************************************************
Dim apstrMsg	'ﾒｯｾｰｼﾞ

	select case apintMsgCd
	case 0
		apstrMsg = ""
	case 1
		apstrMsg = "ユーザマスタにデータがありません(管理者に問い合わせてください)"
	case 99
		apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	end select	
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="ss_menu.css">
</head>
<body bgcolor="white" >
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center">
			<center>
			<font color="red"><strong><%=apstrMsg%></strong></font></center></td></tr>
	</table>
</body>
	
</html>
<% 
End sub
%>

