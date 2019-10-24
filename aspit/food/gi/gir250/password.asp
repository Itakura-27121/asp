<%@ Language=VBScript %>
<% Option Explicit %><%
'************************************************************************
'*  ファイル名　  : password.asp
'*  版数　　　　　: 001
'*  機能概要　　　: パスワード画面を表示
'*  備考　　　　　:
'*  更新履歴　	 : 2007/10/31 Ver 001 版数を001とする  by 弥富
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>パスワード確認</title>
<link rel="StyleSheet" type="text/css" href="<% = GI_STYLESHEET %>">
	<script language="javascript">
	<!--
	//ブラウザの戻るボタンを無効化
		history.forward();
		
	-->
	</script>
</HEAD>

<script language=javascript>
var Win;
var xSyuturyoku;
var xChangepage;
var xSyuturyokutani;
var xSort;


//クッキー保存
function asjSetCookie()
{
	csSetCookie("RdoSort",xSyuturyoku);
	csSetCookie("RdoAsort",xSort);
	csSetCookie("RdoUnit",xSyuturyokutani);
	csSetCookie("RdoPage",xChangepage);
}

</script>

<%

Dim apkousinflg
Dim aplngKigyoCd
Dim apNewPasswd
Dim apUserID
Dim agPasswdTbl()
Dim agPasswdCnt
Dim agingPhase

Dim agPwFlg

Dim agintError
Dim apPasswordTbl()

Dim ComName			'ﾛｸﾞｲﾝﾕｰｻﾞ表示用
Dim apstrPwMsg		'パスワード期限警告表示用
Dim apstrNowPw		'現在のパスワード

Dim apkirikaeflag	'画面切り替えフラグ


apkirikaeflag = request("kirikaeflag")
	
if apkirikaeflag = 1 Then

	call asHenkoumain()
	
elseif apkirikaeflag = 2 Then

	call asKousinMain
	
else

	call asMain
	
end if

sub asMain
'************************************************************
'ファイル名	 ：sub asmain
'版数		 ：001
'機能概要	 ：メイン処理
'戻り値		 ：無し
'備考　　　　 :
'更新履歴　	 : 2002/01/07 Ver 001 版数を001とする  by 宮城
'*************************************************************
	aplngKigyoCd = Session("wk_ComCD")

	SESSION("PROCID") = "gir250"
	
	if not cfSessionChk then exit sub
	
	select case cint(request("hidPhase"))

	case 0
		'初回表示時
		if (afPwCheck(0)=false) then
			call asDisplayMsg(99)
			exit sub
		end if

		'HTML作成
		call asEditHTML()
	
	case 1
		'プレビュー押下時
		if (afPwCheck(1)=false) then
			call asDisplayMsg(99)
			exit sub
		end if	

	end select

end sub

function afPwCheck(vflg)
'************************************************************************
'*  関数名　　: function afPwCheck() 
'*  版数　　　: 001
'*  機能概要　: パスワードデータを取得する
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/10/31 Ver 1.0.1  by 弥富
'************************************************************************
Dim xSql
Dim xSysDate
Dim xCnt
Dim xKengenTbl()
Dim xKoushinDate
Dim xDate
Dim xKigen
Dim xKeikoku
Dim xPwFlag

	afPwCheck = false
	
on error resume next

'M_ﾕｰｻﾞ権限よりﾃﾞｰﾀ取得
	xSql = "SELECT 企業CD, ﾕｰｻﾞID, ﾊﾟｽﾜｰﾄﾞ期限, ﾊﾟｽﾜｰﾄﾞ期限警告, ﾊﾟｽﾜｰﾄﾞ, 更新日付"
	xSql = xSql & " FROM M_ﾕｰｻﾞ権限"
	xSql = xSql & " WHERE M_ﾕｰｻﾞ権限.企業CD = " & Session("WK_ComCd")
	xSql = xSql & " AND M_ﾕｰｻﾞ権限.ﾕｰｻﾞID = '" &  Session("LogonID") & "'"
	xSql = xSql & " AND M_ﾕｰｻﾞ権限.ﾊﾟｽﾜｰﾄﾞ区分 = 1 "
	
	select case  cfMkArraySearchData(xSql,xCnt,xKengenTbl,true)
	case SQL_SUCCESS
		xKigen = cint(xKengenTbl(2,0))
		xKeikoku = cint(xKengenTbl(3,0))
		apstrNowPw = xKengenTbl(4,0)
		xKoushinDate = xKengenTbl(5,0)
		agPwFlg = "0"
	case SQL_DATA_NONE 'データ無し
		xCnt = 0
	case SQL_NG		   '異常終了
		agintError = SQL_NG
		call csOutputLogTxt(err.number, "afPwCheck(password.asp):" & err.Description & "【SQL】" & apstrSql, "Error", SESSION("PROCID"))
		exit function
	end select
	
'システム日付取得
	xSysDate = left(cfSetDatetime(),10)	
	
	'初回表示時
	select case vflg
	
	case 0
	
		if xCnt = 0 Then
			apstrPwMsg = "パスワードが設定されていません。パスワードを設定してください。"
			agPwFlg = "1"
		else
			if xKoushinDate = "" or isnull(xKoushinDate) then
				xDate = 0
			else	
				xDate = DateDiff("d", xSysDate, format(dateadd("d",xKigen,left(xKoushinDate,10)),"yyyy/mm/dd"))
			end if
			if xDate <= 0 then
			'有効期限切れ
				apstrPwMsg = "パスワードの有効期限が過ぎています。パスワードを変更してください。"
				agPwFlg = "1"
			else
				'期限切れ警告
				if xDate <= xKeikoku then
					apstrPwMsg = xDate & "日後にパスワードの有効期限が切れます。" 
				else
					apstrPwMsg = ""
				end if
				agPwFlg = "0"
			end if
		end if
	
	case 1
	'プレビュー押下時パスワードチェック
		agPwFlg = request("hidPwFlg")
		
		if xCnt = 0 Then
			apstrPwMsg = "パスワードが設定されていません。パスワードを設定してください。"
			'再入力、HTML作成
			call asEditHTML()
		else
			if apstrNowPw <> request("txtPassword") then
				apstrPwMsg = "入力したパスワードが間違っています。再度入力してください。"
				
				'再入力、HTML作成
				call asEditHTML()
			else
				'プレビュー
				call asPreview()
			end if
		end if
	
	case 2
	'バスワード変更ボタン押下時、パスワードチェック
		agPwFlg = request("hidPwFlg")
	
		if xCnt = 0 Then
		
			'変更画面、HTML作成
			call asHtmlPsChg
			
		else
			if apstrNowPw <> request("txtPassword") then
				apstrPwMsg = "入力したパスワードが間違っています。再度入力してください。"
				
				'再入力、HTML作成
				call asEditHTML()
			else
			
				'変更画面、HTML作成
				call asHtmlPsChg
			end if
		end if
	
	
	end select


	afPwCheck = true

end function
%>

<%
sub asEditHTML()
'************************************************************************
'*  関数名　　: asEditHTML()
'*  版数　　　: 001
'*  機能概要　: 画面表示
'*  引数　　　: なし
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/10/31 Rev 7.10.31 新規作成  by 弥富
'************************************************************************
dim xstrDisable 

if agPwFlg = "0" then
	xstrDisable = ""
else
	xstrDisable = "disabled"
end if

%>
<BODY  onload="frmPassWd.txtPassword.focus();" onunload="asjPreviwfalse();">
<form name="frmPassWd" action="password.asp" method="post" target="_self" onsubmit="return false">
<table width="100%" ALIGN="center"><tr><td>
	<table  width="60%" ALIGN="center" CELLSPACING="1" CELLPADDING="1">
	<tr height="30">
		<td width="60%" nowrap height="23px">
			<font color="red"><b><%=apstrPwMsg%></b></font>
		</td>
	</tr>
	<tr>
	<table width="75%"  ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1">
		<td width="20%"  nowrap bgcolor=<% = GI_TABLE_TITLE %> nowrap>
			<font ALIGN="left" color="white">&nbsp;パスワード</font>
		</td>
		<td width="60%" bgcolor=<% = GI_TABLE_FIELD %> nowrap>
			<input type="password" style="width:100%;" name="txtPassword" maxlength=16>
		</td>
	</table>
	</tr>
</td></tr></table>
<table  width="90%" ALIGN="center" VALIGN="bottom" height="50">
	<tr align="center"><td width="50%">
		<input type="button" name="btnPreview" value="プレビュー" <% = xstrDisable %> onclick=" asjClkPreview();" style="width:110px;">	
	</td>
	<td width="50%">	
		<input type="button" name="btnSubmit" value="パスワード変更" onclick="asjClkPwChang()" style="width:110px;">	
	</td></tr></table>
</td></tr></table>
	<input type="hidden" name="hidPhase">
	<input type="hidden" name="kirikaeflag">
	<input type="hidden" name="hidPwFlg" value="<%=agPwFlg%>">
</form>
</BODY>
</HTML>
<%
end sub
%>

<script language=javascript>

//パスワード変更ボタンクリック時
function asjClkPwChang(){
	frmPassWd.kirikaeflag.value=1;
	onunload="";
	frmPassWd.submit();
}

//プレビューボタンクリック時
function asjClkPreview(){

	frmPassWd.kirikaeflag.value=0
	frmPassWd.hidPhase.value = 1
	onunload="";
	frmPassWd.submit()
}
</script>

<%
	call csGetCookie	'クッキー取得関数の呼び出し
	call csSetCookie	'クッキー取得関数の呼び出し
%>

<%

Sub asHenkoumain
'************************************************************************
'*  関数名　　: asHenkoumain() 
'*  版数　　　: 001
'*  機能概要　: パスワード変更処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/10/31 Rev 7.10.31 新規作成  by 弥富 
'************************************************************************
apkousinflg = request("hidFlg")
if not cfSessionChk then exit sub

	aplngKigyoCD = Session("wk_ComCD") 
	
	'現パスワードチェック→変更画面
	if (afPwCheck(2)=false) then
		call asDisplayMsg(99)
		exit sub
	end if	

end Sub
%>
<script language="javascript">

//パスワード設定ボタンクリック時
function asjChgPw(){
	if(frmPassWdChg.txtPwNew.value != frmPassWdChg.txtPwNewRe.value ){
		alert("パスワードが一致しません。再度入力してください。")
		frmPassWdChg.txtPwNew.value = "";
		frmPassWdChg.txtPwNewRe.value = "";
		frmPassWdChg.txtPwNew.focus();
		return false;
	}

    var xPwNew = new String(frmPassWdChg.txtPwNew.value)
    var xlen = xPwNew.length
    var xresult = xPwNew.search(/[^0-9a-zA-Z]/)

    if (xresult >= 0) {
        alert("使用できない文字が含まれています。\nパスワードは半角英数6～16文字で入力して下さい。")
        frmPassWdChg.txtPwNew.value = "";
		frmPassWdChg.txtPwNewRe.value = "";
		frmPassWdChg.txtPwNew.focus();
        return false;
    } 
    if (frmPassWdChg.txtPwNew.value.length<6){
		alert("ﾊﾟｽﾜｰﾄﾞは6文字以上で設定してください");
		return false;}
		
	frmPassWdChg.kirikaeflag.value=2;
	onunload="";
	frmPassWdChg.submit();

}
//戻るボタンクリック時
function csjBack()
{
	var subWin
	var url;
	var option;

	frmPassWdChg.hidPhase.value=0
	frmPassWdChg.kirikaeflag.value=0;
	onunload="";
	frmPassWdChg.submit();
}

//プレビュー表示
function asjPreview(){
	xSyuturyoku = window.opener.parent.fraMeisai.document.frmMeisai.selSort.value;
	xSort = window.opener.parent.fraMeisai.document.frmMeisai.selAsort.value;
	xSyuturyokutani = window.opener.parent.fraMeisai.document.frmMeisai.selUnit.value;
	xChangepage = window.opener.parent.fraMeisai.document.frmMeisai.selPage.value;

	asjSetCookie();
	window.opener.parent.fraMeisai.document.frmMeisai.action = "crw.asp?hidPage=" + csGetCookie("hidPage") + "&hidDate=" + csGetCookie("hidDate") + "&hidTime=" + csGetCookie("hidTime") + "&hidSort=" + xSort + "&hidSyuturyoku=" + xSyuturyoku;
	window.opener.parent.fraMeisai.document.frmMeisai.target = "RptFrame";
	Win = window.open("","RptFrame","toolbar=no,menubar=no,scrollbars=no,status=no,location=no,resizable=yes");
	window.opener.parent.fraMeisai.document.frmMeisai.submit();
	top.window.close();
	return true;
}

-->
</script>

<%
sub asHtmlPsChg
%>

<BODY bgcolor=PaleGoldenrod onload="frmPassWdChg.txtPwNew.focus();" onunload="asjPreviwfalse();">
<form name="frmPassWdChg" action="password.asp" method="post" target="_self" onsubmit="return false">
<table valign="middle" width="80%" ALIGN="center" ><tr><td>
<table valign="middle" width="80%"  ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1">
	<tr>
		<td  bgcolor=<% = GI_TABLE_TITLE %> width="20%" nowrap>
			<font color="white">&nbsp;新パスワード</font>
		</td>
		<td bgcolor=<% = GI_TABLE_FIELD %> nowrap>
			<input type="password" style="width:100%;" name="txtPwNew" maxlength=16>
		</td>
	</tr>
	<tr>
		<td  bgcolor=<% = GI_TABLE_TITLE %> width="20%" nowrap>
			<font color="white">&nbsp;新パスワード（確認）</font>
		</td>
		<td bgcolor=<% = GI_TABLE_FIELD %> nowrap>
			<input type="password" style="width:100%;" name="txtPwNewRe" maxlength=16>
		</td>
	</tr>
</td></tr></table>
<table valign="baseline" width="90%"  ALIGN="center" height="50">
	<tr align="center"><td width="50%">
		<input type="button" name="btnClose" value="戻る" onclick="csjBack();" style="width:110px;">	
	</td>
	<td width="50%">	
		<input type="button" name="btnSubmit" value="パスワード設定" style="width:110px;"
		 onclick="asjChgPw();">	
	</td></tr></table>
</td></tr></table>
	<input type="hidden" name="hidPhase">
	<input type="hidden" name="kirikaeflag">
</form>
</BODY>
</HTML>

<%
end sub
%>

<script language="javascript">

-->
</script>

<%

sub asKousinMain
'************************************************************************
'*  関数名　　: asKousinMain() 
'*  版数　　　: 001
'*  機能概要　: パスワード更新処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/10/31 Rev 7.10.31 新規作成  by 弥富 
'************************************************************************

apNewPasswd = request("txtPwNew")
apUserID = Session("LogonID")

	if not cfSessionChk then exit sub

	'ﾃﾞｰﾀﾍﾞｰｽ接続
	if not cfConnectDatabase() then 
		exit sub
	end If
	objConn.BeginTrans

call asUpdPw

end sub

sub asUpdPw()
'************************************************************************
'*  関数名　　: asUpdPw() 
'*  版数　　　: 001
'*  機能概要　: パスワード変更処理
'*  引数　　　: なし
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/10/31 Rev 7.10.31 新規作成  by 弥富 
'************************************************************************
Dim xSql
Dim xSysDate
Dim xCnt
Dim xPwNow
Dim xkousinFlg

on error resume next

	xkousinFlg =0
	xSysDate = cfSetDatetime

'現ﾊﾟｽﾜｰﾄﾞをM_ﾕｰｻﾞより取得
'M_ﾕｰｻﾞ権限よりﾃﾞｰﾀ取得
	xSql = ""
	xSql = "SELECT 企業CD, ﾕｰｻﾞID, ﾊﾟｽﾜｰﾄﾞ期限, ﾊﾟｽﾜｰﾄﾞ期限警告, ﾊﾟｽﾜｰﾄﾞ, 更新日付"
	xSql = xSql & " FROM M_ﾕｰｻﾞ権限"
	xSql = xSql & " WHERE M_ﾕｰｻﾞ権限.企業CD = " & Session("WK_ComCd")
	xSql = xSql & " AND M_ﾕｰｻﾞ権限.ﾕｰｻﾞID = '" &  Session("LogonID") & "'"
	xSql = xSql & " AND M_ﾕｰｻﾞ権限.ﾊﾟｽﾜｰﾄﾞ区分 =1 "
	
	select case  cfMkArraySearchData(xSql,agPasswdCnt,agPasswdTbl,false)
	case SQL_DATA_NONE 'データ無し
		xkousinFlg =1
	case SQL_NG		   '異常終了
		call csOutputLogTxt(err.number, "asUpdPw(subwin_pw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		call asDisplayMsg(99)
		exit sub
	end select

	if xkousinFlg =1 Then
		'M_ﾕｰｻﾞ権限にデータ無し→データ追加
		xSql = ""
		xSql = "INSERT INTO M_ﾕｰｻﾞ権限 ("
		xSql = xSql & " 企業CD, ﾕｰｻﾞID, 権限区分, ﾊﾟｽﾜｰﾄﾞ区分,ﾊﾟｽﾜｰﾄﾞ, 更新日付) VALUES ( "
		xSql = xSql &   Session("WK_ComCd") & ",'" & Session("LogonID") & "',"
		xSql = xSql & " 0, 1,'" & apNewPasswd & "' , '" & xSysDate & "')"
	else
		'M_ﾕｰｻﾞ権限更新
		xSql = ""
		xSql = "UPDATE M_ﾕｰｻﾞ権限 SET "
		xSql = xSql & " ﾊﾟｽﾜｰﾄﾞ ='" & apNewPasswd & "',"
		xSql = xSql & " 更新日付 ='" & xSysDate & "'"
		xSql = xSql & " WHERE 企業CD = " & Session("WK_ComCd") 
		xSql = xSql & " AND ﾕｰｻﾞID = '" &  trim(Session("LogonID")) & "'"
		xSql = xSql & " AND ﾊﾟｽﾜｰﾄﾞ区分 =1"
	end if
	objConn.execute xSql,xCnt
	if ERR.NUMBER = 0 then
		if xCnt <> 0 then
			call csInsLog(0,xSql,xCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		end if
	else
		'ｴﾗｰﾛｸﾞ
		call csInsLog(0,xSql,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		objConn.RollbackTrans
		call csOutputLogTxt(err.number, "asUpdPw(password.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		'データベース接続解除
		call cfCloseDatabase
		call asDisplayMsg(99)
		exit sub
	end if
	
	'ｺﾐｯﾄ
	objConn.CommitTrans	
	'データベース接続解除
	call cfCloseDatabase
	'プレビュー
	call asPreview()

end sub
%>

<%Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/11/14 Rev 7.11.14 新規作成  by 弥富
'************************************************************************
Dim apstrMsg	'ﾒｯｾｰｼﾞ

	select case apintMsgCd
	case 0
		apstrMsg = "パスワードを変更しました"
	case 99
		apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	end select	

%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GI_STYLESHEET %>">
</head>
<body bgcolor=PaleGoldenrod onunload="asjPreviwfalse();">
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="70%" width="100%">
	<tr align="center" height="50%" valign="bottom">
		<td NOWRAP align="center">
			<center>
			<font color="red"><strong><%=apstrMsg%></strong></font></center>
		</td>
	</tr>
		<tr align="center">
		<td NOWRAP align="center">
			<input type="button" name="btnClose" value="閉じる" onclick="top.window.close();" style="width:100px;">	
		</td>
	</tr>
	</table>
<form name="frmBack" action=subwin_pw.asp method="post" target="_self" onsubmit="return false">	
	<input type="hidden" name="hidPhase">
</form>	
</body>
	
</html>
<% 
End sub
%>

<%Sub asPreview()
'************************************************************************
'*  関数名　　: asPreview() 
'*  版数　　　: 001
'*  機能概要　: プレビュー表示
'*  引数　　　: なし
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/11/14 Rev 7.11.14 新規作成  by 弥富
'************************************************************************
%>

<html>
<head>
<body onload="asjPreview();asjPreviwfalse();" >	
</body>
</head>
</html>

<% 
End sub
%>

<script language="javascript">
<!--
function asjPreviwfalse()
{
	if (window.opener.parent.fraCommand != "undefined"){
		window.opener.parent.fraCommand.imgKensaku.disabled=false;
		window.opener.parent.fraCommand.imgKensaku.src="../images/preview.gif";
	}
}
-->
</script>