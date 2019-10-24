<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../common/include.asp"-->
<!--#INCLUDE FILE="../common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名　  : hed_p.asp
'*  版数　　　　　: 004
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　: PocketFoods様専用メニュー画面
'*  更新履歴　　　: 2007/08/31 Rev 7.8.31 新規作成  by 大庭
'************************************************************************
%>
<html>
<head>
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
	option = 'width=450,height=220,top=240,left=320,'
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
	Dim ComName			'ﾛｸﾞｲﾝﾕｰｻﾞ表示用
	Dim apstrOnload		'onloadイベント
	Dim apstrPwMsg		'パスワード期限警告表示用
	
	call asMain

sub asMain

	SESSION("PROCID") = "MENU"
	
	'ヘッダーコメント設定
	ComName = "<font color='red'>" &  Session("WK_ComName") 
	if cint(Session("WK_BrcCD"))<>0 then
		ComName = ComName & "   " & Session("WK_BrcName")
	end if
	ComName = ComName & "</font>" 
	ComName = "<font color=blue>ようこそ</font>&nbsp;" & ComName & "<font color=blue>&nbsp;さん</font>"

'9.9.9 DELETE パスワードチェックはポータルで行う
'	'パスワード有効期限チェック
'	if not afPwCheck() then
'		exit sub
'	end if
	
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
'*  更新履歴　: 2007/08/31 Rev 7.8.31 新規作成  by 大庭 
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
	xSql = "select M_ﾕｰｻﾞ権限.ﾊﾟｽﾜｰﾄﾞ期限,M_ﾕｰｻﾞ権限.ﾊﾟｽﾜｰﾄﾞ期限警告"
	xSql = xSql & " from M_ﾕｰｻﾞ権限"
	xSql = xSql & " where M_ﾕｰｻﾞ権限.企業CD = " & Session("WK_ComCd") 
	xSql = xSql & " and M_ﾕｰｻﾞ権限.ﾕｰｻﾞID = '" &  Session("LogonID") & "'"
	xSql = xSql & " and M_ﾕｰｻﾞ権限.ﾊﾟｽﾜｰﾄﾞ区分 = 0 "
	
	select case  cfMkArraySearchData(xSql,xTemp,xKengenTbl,true)
	case SQL_SUCCESS
		xKigen = cint(xKengenTbl(0,0))
		xKeikoku = cint(xKengenTbl(1,0))
	case SQL_DATA_NONE 'データ無し
		xKigen = 60
		xKeikoku = 7
	case SQL_NG		   '異常終了
		call asDisplayMsg(99)
		call csOutputLogTxt(err.number, "afPwCheck(hed_p.asp):" & err.Description & "【SQL】" & xSql, "Error","menu")
		exit function
	end select
	
'M_ユーザの更新日付を取得
	xSql = "select 更新日付 from M_ユーザ"
	xSql = xSql & " where 企業CD = " & Session("WK_ComCd") 
	xSql = xSql & " and ﾕｰｻﾞID = '" &  Session("LogonID") & "'"
	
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
'*  更新履歴　: 2007/08/31 Rev 7.8.31 新規作成  by 大庭 
'************************************************************************
%>
<body  bgcolor="#FFFFFF" onload="<%=apstrOnload%>" onunload="asjSubWinClose();">
	<table width="100%" height="100%" >
	<tr width="100%" height="45px" bgcolor="red" >
		<td width="100%" align="center" valign="middle" colspan ="4">
			<strong><font color="white"  style="font-size:20pt" style='FONT-FAMILY:HG創英角ﾎﾟｯﾌﾟ体,ＭＳ Ｐゴシック;'>
				Ｐｉｚｚａ　Ｐｏｃｋｅｔｓ
			</font></strong>
		</td>
	</tr>
	<tr width="100%" >
		<td width="130px" height="85px" rowspan="2">
			<img src="images/hed_p_okonomi.jpg" WIDTH="130px" HEIGHT="100%">
		</td>
		<td width="130px" height="85px" rowspan="2">
			<img src="images/hed_p_pizza.jpg" WIDTH="130px" HEIGHT="100%">
		</td>	
		<td valign="center" align="center" width="1500px">
			<br>
			<b><font style="font-size:12pt"><%=ComName%></b></font>
		</td>
		<td width="85px" height="85px"  rowspan="2">
			<img src="images/hed_p_logo.gif" WIDTH="74px" HEIGHT="80px">
		</td>
	</tr>
	<tr>
		<td valign="center" align="center" width="1500px">
			<br>
			<b><font color="red"><%=apstrPwMsg%></b></font>
		</td>		
	</tr>
	 <form name="frmSearch" method="post" target="_parent" action="default.asp">
			<input type="hidden" name="hidComCD">
			<input type="hidden" name="hidComName">
			<input type="hidden" name="hidBrcCD">
			<input type="hidden" name="hidBrcName">
			<input type="hidden" name="hidMenuType"></form>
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
'*  更新履歴　: 2007/08/31 Rev 7.8.31 新規作成  by 大庭
'************************************************************************
Dim apstrMsg	'ﾒｯｾｰｼﾞ

	select case apintMsgCd
	case 0
		apstrMsg = "ユーザ権限マスタにデータがありません(管理者に問い合わせてください)"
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
<body bgcolor=PaleGoldenrod >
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

