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
'*  ファイル名　  : subwin_pw.asp
'*  版数　　　　　: 004
'*  機能概要　　　: ﾊﾟｽﾜｰﾄﾞ期限切れｻﾌﾞｳｨﾝﾄﾞｳを表示
'*  備考　　　　　: PocketFoods様専用メニュー画面
'*  更新履歴　　　: 2007/08/31 Rev 7.8.31 新規作成  by 大庭
'************************************************************************
Dim apPhase

	call asMain

sub asMain

	'セッションチェック
	if not cfSessionChk then exit sub
	
	apPhase = request("hidPhase")

	if apPhase <> 1 then
		'初期画面表示		
		call asEditHtml()
	else
		'ﾃﾞｰﾀﾍﾞｰｽ接続
		if not cfConnectDatabase() then 
			Call asDispHtml(99)
			exit sub
		end If
		objConn.BeginTrans
		'ﾊﾟｽﾜｰﾄﾞ変更処理
		call asUpdPw()
	end if
	
end sub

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
Dim xMsg
	if request("hidMsgFlg") = 1 then 
		xMsg = "パスワードの有効期限が過ぎています。パスワードを変更してください。" 
	else
		xMsg = "パスワードを変更してください。"
	end if
%>
<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>パスワード変更</title>
<link rel="StyleSheet" type="text/css" href="ss_menu.css">
</HEAD>
<script language="JavaScript">
<!--
function asjChgPw(){
	if(frmPassWd.txtPwNow.value==""){
		alert("現在のパスワードを入力してください")
		frmPassWd.txtPwNow.focus();
		return false;
	}
	if(frmPassWd.txtPwNew.value==""){
		alert("新しいパスワードを入力してください")
		frmPassWd.txtPwNew.focus();
		return false;
	}
	if(frmPassWd.txtPwNewRe.value==""){
		alert("確認の為､新しいパスワードを再度入力してください")
		frmPassWd.txtPwNewRe.focus();
		return false;
	}
	if(frmPassWd.txtPwNew.value != frmPassWd.txtPwNewRe.value ){
		alert("パスワードが一致しません。再度入力してください。")
		frmPassWd.txtPwNew.value = "";
		frmPassWd.txtPwNewRe.value = "";
		frmPassWd.txtPwNew.focus();
		return false;
	}

    var xPwNew = new String(frmPassWd.txtPwNew.value)
    var xlen = xPwNew.length
    var xresult = xPwNew.search(/[^0-9a-zA-Z]/)

    if (xresult >= 0) {
        alert("使用できない文字が含まれています。\nパスワードは半角英数6～8文字で入力して下さい。")
        frmPassWd.txtPwNew.value = "";
		frmPassWd.txtPwNewRe.value = "";
		frmPassWd.txtPwNew.focus();
        return false;
    } else {
        if ((xlen < 6) || (xlen > 8)) {
            alert("パスワードは半角英数6～8文字で入力して下さい。")
        	frmPassWd.txtPwNew.value = "";
			frmPassWd.txtPwNewRe.value = "";
			frmPassWd.txtPwNew.focus();
            return false;
        }
    }   
	frmPassWd.hidPhase.value = "1";
	frmPassWd.submit();
}
//-->
</script>

<BODY onload="frmPassWd.txtPwNow.focus();" bgcolor=PaleGoldenrod>
<form name="frmPassWd" action=subwin_pw.asp method="post" target="_self">
<table width="100%" ALIGN="center" ><tr><td>
<table  width="100%" ><tr><td>
	<font color="red"><b><%=xMsg%></b></font>
</table></td></tr>
<table  width="100%"  ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1">
	<tr height="30">
		<td  bgcolor="green" width="35%" nowrap>
			<font color="white">&nbsp;USER</font>
		</td>
		<td bgcolor=LightCyan nowrap>
			&nbsp;<% = Session("LogonID") %>
		</td>
	</tr>
	<tr>
		<td  bgcolor="green" width="30%" nowrap>
			<font color="white">&nbsp;現パスワード</font>
		</td>
		<td bgcolor=LightCyan nowrap>
			<input type="password" style="width:100%;" name="txtPwNow" maxlength=8>
		</td>
	</tr>
	<tr>
		<td  bgcolor="green" width="30%" nowrap>
			<font color="white">&nbsp;新パスワード</font>
		</td>
		<td bgcolor=LightCyan nowrap>
			<input type="password" style="width:100%;" name="txtPwNew" maxlength=8>
		</td>
	</tr>
	<tr>
		<td  bgcolor="green" width="30%" nowrap>
			<font color="white">&nbsp;新パスワード（確認）</font>
		</td>
		<td bgcolor=LightCyan nowrap>
			<input type="password" style="width:100%;" name="txtPwNewRe" maxlength=8>
		</td>
	</tr>
</td></tr></table>
<table  width="90%"  ALIGN="center" height="50">
	<tr align="center"><td width="50%">
		<input type="button" name="btnClose" value="閉じる" onclick="top.window.close();" style="width:110px;">	
	</td>
	<td width="50%">	
		<input type="button" name="btnSubmit" value="パスワード設定" style="width:110px;"
		 onclick="asjChgPw();">	
	</td></tr></table>
</td></tr></table>
	<input type="hidden" name="hidPhase">
</form>
</BODY>
</HTML>
<%end sub%>
<%
sub asUpdPw()
'************************************************************************
'*  関数名　　: asUpdPw() 
'*  版数　　　: 001
'*  機能概要　: パスワード変更処理
'*  引数　　　: なし
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/08/31 Rev 7.8.31 新規作成  by 大庭 
'************************************************************************
Dim xSql
Dim xSysDate
Dim xCnt
Dim xPwNow

on error resume next

	xSysDate = cfSetDatetime

'現ﾊﾟｽﾜｰﾄﾞをM_ﾕｰｻﾞより取得
	xSql = "select ﾊﾟｽﾜｰﾄﾞ from M_ユーザ "
	xSql = xSql & " where 企業CD = " & Session("WK_ComCd") 
	xSql = xSql & " and ﾕｰｻﾞID = '" &  trim(Session("LogonID")) & "'"
	
	select case  cfGetSearchData(xSql,xPwNow,false)
	case SQL_DATA_NONE 'データ無し
		call asDisplayMsg(1)
		exit sub		
	case SQL_NG		   '異常終了
		call csOutputLogTxt(err.number, "asUpdPw(subwin_pw.asp):" & err.Description & "【SQL】" & xSql, "Error","menu")
		call asDisplayMsg(99)
		exit sub	
	end select

'現ﾊﾟｽﾜｰﾄﾞ入力チェック
	if trim(xPwNow) <> trim(request("txtPwNow")) then
		call asDisplayMsg(1)		
		exit sub
	end if
	
'M_ﾕｰｻﾞ更新
	xSql = "update M_ユーザ set "
	xSql = xSql & " ﾊﾟｽﾜｰﾄﾞ='" & request("txtPwNew") & "', "
	xSql = xSql & " 更新日付 ='" & xSysDate & "'"
	xSql = xSql & " where 企業CD = " & Session("WK_ComCd") 
	xSql = xSql & " and ﾕｰｻﾞID = '" &  trim(Session("LogonID")) & "'"

	objConn.execute xSql,xCnt
	if ERR.NUMBER = 0 then
		call csInsLog(0,xSql,xCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	else
		'ｴﾗｰﾛｸﾞ
		call csInsLog(0,xSql,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		objConn.RollbackTrans
		call csOutputLogTxt(err.number, "asUpdPw(subwin_pw.asp):" & err.Description & "【SQL】" & xSql, "Error","menu")
		'データベース接続解除
		call cfCloseDatabase
		call asDisplayMsg(99)
		exit sub
	end if

'M_ﾕｰｻﾞ権限更新
	xSql = "update M_ﾕｰｻﾞ権限 set "
	xSql = xSql & " 更新日付 ='" & xSysDate & "'"
	xSql = xSql & " where 企業CD = " & Session("WK_ComCd") 
	xSql = xSql & " and ﾕｰｻﾞID = '" &  trim(Session("LogonID")) & "'"
	xSql = xSql & " and ﾊﾟｽﾜｰﾄﾞ区分 = 0" 

	objConn.execute xSql,xCnt
	if ERR.NUMBER = 0 then
		if xCnt <> 0 then
			call csInsLog(0,xSql,xCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		end if
	else
		'ｴﾗｰﾛｸﾞ
		call csInsLog(0,xSql,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		objConn.RollbackTrans
		call csOutputLogTxt(err.number, "asUpdPw(subwin_pw.asp):" & err.Description & "【SQL】" & xSql, "Error","menu")
		'データベース接続解除
		call cfCloseDatabase
		call asDisplayMsg(99)
		exit sub
	end if
	
'M_ﾕｰｻﾞ権限にデータ無し→データ追加
	if xCnt = 0 then 
		xSql = "insert into M_ﾕｰｻﾞ権限 ("
		xSql = xSql & " 企業CD, ﾕｰｻﾞID, 権限区分,ﾊﾟｽﾜｰﾄﾞ区分,更新日付) values ( "
		xSql = xSql &   Session("WK_ComCd") & ",'" & Session("LogonID") & "',"
		xSql = xSql & " 0, 0, '" & xSysDate & "')"
	
		objConn.execute xSql,xCnt
		if ERR.NUMBER = 0 then
			call csInsLog(0,xSql,xCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		else
			'ｴﾗｰﾛｸﾞ
			call csInsLog(0,xSql,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "asUpdPw(subwin_pw.asp):" & err.Description & "【SQL】" & xSql, "Error","menu")
			'データベース接続解除
			call cfCloseDatabase
			call asDisplayMsg(99)
			exit sub
		end if
	
	end if
	
	'ｺﾐｯﾄ
	objConn.CommitTrans	
	'データベース接続解除
	call cfCloseDatabase
	'完了HTML
	call asDisplayMsg(0)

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
'*  更新履歴　: 2007/08/31 Rev 7.8.31 新規作成  by 大庭
'************************************************************************
Dim apstrMsg	'ﾒｯｾｰｼﾞ

	select case apintMsgCd
	case 0
		apstrMsg = "パスワードを変更しました"
	case 1
		apstrMsg = "現パスワードが間違っています。再度変更を行ってください。"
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
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="70%" width="100%">
	<tr align="center" height="50%" valign="bottom">
		<td NOWRAP align="center">
			<center>
			<font color="red"><strong><%=apstrMsg%></strong></font></center>
		</td>
	</tr>
		<tr align="center">
		<td NOWRAP align="center">
		<%if apintMsgCd = 1 then%>
			<input type="button" name="btnBack" value="戻る" onclick="frmBack.hidPhase.value=0;frmBack.submit();" style="width:100px;">	
		<% else%>
			<input type="button" name="btnClose" value="閉じる" onclick="top.window.close();" style="width:100px;">	
		<% end if %>
		</td>
	</tr>
	</table>
<form name="frmBack" action=subwin_pw.asp method="post" target="_self">	
	<input type="hidden" name="hidPhase">
</form>	
</body>
	
</html>
<% 
End sub
%>