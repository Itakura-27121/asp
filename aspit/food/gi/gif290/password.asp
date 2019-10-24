<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名　  : password.asp
'*  版数　　　　　: 001
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴　	 : 2007/12/10 Ver 001 版数を001とする  by 山村
'************************************************************************
%>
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
<% call csFuncChkSyokuzaiCd %>
//-->
</script>
</HEAD>

<%
Dim aplngKigyoCd	'ﾛｸﾞｲﾝ企業CD
Dim apblnPW			'ﾊﾟｽﾜｰﾄﾞ有無ﾌﾗｸﾞ
Dim apstrPwMsg		'パスワード期限警告表示用

	call asMain
	
sub asMain
'************************************************************
'*  関数名　　: asMain()
'*  版数　　　: 001
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: なし
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/12/10 Rev 7.12.10 新規作成  by 山村
'*************************************************************

	aplngKigyoCd = Session("wk_ComCD")

	'セッションチェック
	if not cfSessionChk then exit sub

	'データベース接続
	if not(cfConnectDatabase) then
		exit sub
	end if
	
	if Not(afPwCheck(Request("hidPhase"))) then 
		call cfCloseDatabase	'DB接続解除
		exit sub
	end if
	
	select case Request("hidPhase")
	case "1","3"
	'ﾊﾟｽﾜｰﾄﾞ確認
		if apstrPwMsg="" then
			call asSubmitDL
		else
			call asEditHTML()
		end if
	case "2"
	'新ﾊﾟｽﾜｰﾄﾞ設定
		if apstrPwMsg="" then
			call asChgPasswordHTML
		else
			call asEditHTML()
		end if
	case else
	'ﾊﾟｽﾜｰﾄﾞ入力画面
		call asEditHTML()
	end select
	call cfCloseDatabase	'DB接続解除
	
end sub

function afPwCheck(vFlg)
'************************************************************************
'*  関数名　　: function afPwCheck() 
'*  版数　　　: 001
'*  機能概要　: パスワードデータを取得する
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/12/10 Rev 7.12.10 新規作成  by 山村
'************************************************************************
Dim xSql
Dim xSysDate
Dim xTemp
Dim xKengenTbl()
Dim xKoushinDate
Dim xDate
Dim xKigen
Dim xKeikoku
Dim xPwFlag
Dim xNowPw

	afPwCheck = false
	
on error resume next

'M_ﾕｰｻﾞ権限よりﾃﾞｰﾀ取得
	xSql = "SELECT 企業CD,ﾕｰｻﾞID, ﾊﾟｽﾜｰﾄﾞ期限,ﾊﾟｽﾜｰﾄﾞ期限警告,ﾊﾟｽﾜｰﾄﾞ,更新日付"
	xSql = xSql & " FROM M_ﾕｰｻﾞ権限"
	xSql = xSql & " WHERE M_ﾕｰｻﾞ権限.企業CD = " & aplngKigyoCd
	xSql = xSql & " AND M_ﾕｰｻﾞ権限.ﾕｰｻﾞID = '" &  Session("LogonID") & "'"
	xSql = xSql & " AND M_ﾕｰｻﾞ権限.ﾊﾟｽﾜｰﾄﾞ区分 = 1 "
		
	apstrPwMsg = ""
	select case  cfMkArraySearchData(xSql,xTemp,xKengenTbl,false)
	case SQL_SUCCESS
		xKigen = cint(xKengenTbl(2,0))
		xKeikoku = cint(xKengenTbl(3,0))
		xNowPw = xKengenTbl(4,0)
		xKoushinDate = xKengenTbl(5,0)
		apblnPW=true
	case SQL_DATA_NONE 'データ無し
		apblnPW = false
	case SQL_NG		   '異常終了
		call asDisplayMsg()
		exit function
	end select
	
	select case cint(vFlg)
	case 0
	'期限チェック
		if Not(apblnPW) then
			apstrPwMsg = "パスワードが設定されていません。パスワードを設定してください。"
			afPwCheck=true
			exit function
		end if
		xSysDate = Format(now,"yyyy/mm/dd")	
		xDate = DateDiff("d", xSysDate, format(dateadd("d",xKigen,left(xKoushinDate,10)),"yyyy/mm/dd"))
		if xDate <= 0 then
		'有効期限切れ
			apstrPwMsg = "パスワードの有効期限が過ぎています。パスワードを変更してください。"
			apblnPW=false
		else
			'期限切れ警告
			if xDate <= xKeikoku then
				apstrPwMsg = xDate & "日後にパスワードの有効期限が切れます。" 
			end if
		end if
	case 1,2
		xSysDate = Format(now,"yyyy/mm/dd")	
		xDate = DateDiff("d", xSysDate, format(dateadd("d",xKigen,left(xKoushinDate,10)),"yyyy/mm/dd"))
		if xDate <= 0 then
		'有効期限切れ
			'apstrPwMsg = "パスワードの有効期限が過ぎています。パスワードを変更してください。<br>"
			apblnPW=false
		end if
		if xNowPw<>Request("txtPassword") then
			apstrPwMsg="入力したパスワードが間違っています。再度入力してください。"
		end if
	case 3
		'ﾊﾟｽﾜｰﾄﾞ変更
		if Not(apblnPW) then 
			xSql = "INSERT INTO M_ﾕｰｻﾞ権限"
			xSql = xSql & " (企業CD,ﾕｰｻﾞID,権限区分,ﾊﾟｽﾜｰﾄﾞ区分,ﾊﾟｽﾜｰﾄﾞ,更新日付)"
			xSql = xSql & " VALUES ("
			xSql = xSql & aplngKigyoCd
			xSql = xSql & ",'" & Session("LogonID") & "'"
			xSql = xSql & ",0,1"
			xSql = xSql & ",'" & Request("txtNewPassword") & "'"
			xSql = xSql & ",'" & cfSetDatetime & "')"
		else
			xSql = "UPDATE M_ﾕｰｻﾞ権限 SET"
			xSql = xSql & " ﾊﾟｽﾜｰﾄﾞ='" & Request("txtNewPassword") & "'"
			xSql = xSql & ",更新日付='" & cfSetDatetime & "'"
			xSql = xSql & " WHERE M_ﾕｰｻﾞ権限.企業CD = " & aplngKigyoCd
			xSql = xSql & " AND M_ﾕｰｻﾞ権限.ﾕｰｻﾞID = '" &  Session("LogonID") & "'"
			xSql = xSql & " AND M_ﾕｰｻﾞ権限.ﾊﾟｽﾜｰﾄﾞ区分 = 1 "
		end if
			
		objConn.execute xSql
		if err<>0 then
			Call csOutputLogTxt(Err.Number,"afPwCheck(password.asp):" & Err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			call asDispHTML(99)
			exit function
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
'*  更新履歴　: 2007/12/10 Rev 7.12.10 新規作成  by 山村
'************************************************************************
Dim xDisable

	if Not(apblnPW) then
		xDisable="disabled"
	end if
	
%>
<BODY marginheight="0" marginwidth="0" topmargin="0" leftmargin="0" onload="frmPassWd.txtPassword.focus();" onunload="ajDisable();">

	<form name="frmPassWd" action="javascript:void(0)" method="post" target="_self">
	<table width="70%" ALIGN="center" CELLSPACING="1" CELLPADDING="1">
	<tr height="20px">
		<td width="60%" nowrap height="20px">
			<font color="red"><b><%=apstrPwMsg%></b></font></td></tr>
	</table>
	<table width="80%"  ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1">
	<tr height="25px">
		<td width="20%"  nowrap bgcolor=<% = GI_TABLE_TITLE %> nowrap><font ALIGN="left" color="white">パスワード</font></td>
		<td width="60%" bgcolor=<% = GI_TABLE_FIELD %> nowrap>
			<input type="password" style="width:100%;" name="txtPassword" maxlength="16"></td></tr>
	</table>
	<br>
	<center>
		<input type="button" name="btnPreview" value="ダウンロード" onclick="ajDownLoad();" style="width:110px;height=25px;" <%=xDisable%>>　　　　　　　　
		<input type="button" name="btnSubmit" value="パスワード変更" onclick="ajChgPass()" style="width:110px;height=25px;">	
	</center>
		<input type="hidden" name="hidPhase" value="1">
	</form>
	
</BODY>
<script language=javascript>
<!--
function ajDownLoad(){
	if (csFuncChkSyokuzaiCd(frmPassWd.txtPassword,"ﾊﾟｽﾜｰﾄﾞ",true)==false){return false;}	
	frmPassWd.hidPhase.value="1";
	frmPassWd.action="password.asp"
	onunload="";
	frmPassWd.submit();
}

function ajChgPass(){
	if (csFuncChkSyokuzaiCd(frmPassWd.txtPassword,"ﾊﾟｽﾜｰﾄﾞ",true)==false){return false;}
	frmPassWd.hidPhase.value="2";
	frmPassWd.action="password.asp"
	onunload="";
	frmPassWd.submit();
}
		
function ajDisable(){
	parent.opener.parent.fraMeisai.frmMeisai.btnDL.disabled=false;
	if (parent.opener.parent.fraMeisai.frmMeisai.hidPatternID.value!=0){
		if (parent.opener.parent.fraMeisai.frmMeisai.btnUser!=null){
		parent.opener.parent.fraMeisai.frmMeisai.btnUser.disabled=false;}
	}
}
	
//-->
</script>
</HTML>
<%
end sub
%>

<%
sub asChgPasswordHTML()
'************************************************************************
'*  関数名　　: asChgPasswordHTML()
'*  版数　　　: 001
'*  機能概要　: ﾊﾟｽﾜｰﾄﾞ変更画面
'*  引数　　　: なし
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/12/10 Rev 7.12.10 新規作成  by 山村
'************************************************************************

%>
<BODY marginheight="0" marginwidth="0" topmargin="0" leftmargin="0" onload="frmPassWd.txtNewPassword.focus();" onunload="ajDisable();">

	<form name="frmPassWd" action="password.asp" method="post" target="_self">
	<table width="70%" ALIGN="center" CELLSPACING="1" CELLPADDING="1">
	<tr height="20px">
		<td width="60%" nowrap height="20px">
			<b><font color="red" id="idPw"><%=apstrPwMsg%></font></b></td></tr>
	</table>
	<table width="80%"  ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1">
	<tr height="25px">
		<td width="20%"  nowrap bgcolor=<% = GI_TABLE_TITLE %> nowrap><font ALIGN="left" color="white">新パスワード</font></td>
		<td width="60%" bgcolor=<% = GI_TABLE_FIELD %> nowrap>
			<input type="password" style="width:100%;" name="txtNewPassword" maxlength="16"></td></tr>
	<tr height="25px">
		<td width="20%"  nowrap bgcolor=<% = GI_TABLE_TITLE %> nowrap><font ALIGN="left" color="white">新パスワード(確認)</font></td>
		<td width="60%" bgcolor=<% = GI_TABLE_FIELD %> nowrap>
			<input type="password" style="width:100%;" name="txtNewPassword_K" maxlength="16"></td></tr>
	</table>
	<br>
	<center>
		<input type="button" name="btnPreview" value="戻る" onclick="ajBack();" style="width:110px;height=25px;">　　　　　　　　
		<input type="button" name="btnSubmit" value="変更後ﾀﾞｳﾝﾛｰﾄﾞ" onclick="ajDownLoad();" style="width:110px;height=25px;">	
	</center>
		<input type="hidden" name="hidPhase">
	</form>
</BODY>
<script language=javascript>
<!--
function ajDownLoad(){
	if (frmPassWd.txtNewPassword.value!=frmPassWd.txtNewPassword_K.value){
		idPw.innerText="パスワードが一致しません。再度入力してください。";
		frmPassWd.txtNewPassword.value="";
		frmPassWd.txtNewPassword_K.value="";
		frmPassWd.txtNewPassword.focus();
		return false;}
	if (csFuncChkSyokuzaiCd(frmPassWd.txtNewPassword,"新ﾊﾟｽﾜｰﾄﾞ",false)==false){return false;}
	if (frmPassWd.txtNewPassword.value.length<6){
		alert("ﾊﾟｽﾜｰﾄﾞは6文字以上で設定してください");
		return false;}
	frmPassWd.hidPhase.value="3";
	onunload="";
	frmPassWd.submit();
}

function ajBack(){
	frmPassWd.hidPhase.value="0";
	onunload="";
	frmPassWd.submit();
}		

function ajDisable(){
	parent.opener.parent.fraMeisai.frmMeisai.btnDL.disabled=false;
	if (parent.opener.parent.fraMeisai.frmMeisai.hidPatternID.value!=0){
		if (parent.opener.parent.fraMeisai.frmMeisai.btnUser!=null){
		parent.opener.parent.fraMeisai.frmMeisai.btnUser.disabled=false;}
	}
}
//-->
</script>
</HTML>
<%
end sub
%>

<%
sub asSubmitDL()
'************************************************************************
'*  関数名　　: asSubmitDL()
'*  版数　　　: 001
'*  機能概要　: DL処理
'*  引数　　　: なし
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/12/10 Rev 7.12.10 新規作成  by 山村
'************************************************************************

%>
<BODY onload="parent.opener.parent.fraSearch.ajDLSubmit();"></BODY>
</HTML>
<%
end sub
%>

<%
Sub asDisplayMsg()
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/12/10 Rev 7.12.10 新規作成  by 山村
'************************************************************************
Dim xMsg	'ﾒｯｾｰｼﾞ

	xMsg = "データベースエラー(管理者に問い合わせてください)"
%>
<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center">
			<center>
			<font color="red"><strong><%=xMsg%></strong></font></center></td></tr>
	</table>
</body>
	
</html>
<% 
End sub
%>

