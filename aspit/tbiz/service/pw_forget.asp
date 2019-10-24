<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../food/common/include.asp"-->
<!--#INCLUDE FILE="../../food/common/putlog.asp"-->
<!--#INCLUDE FILE="../../TBiz/common/const.asp"-->
<!--#INCLUDE FILE="../../TBiz/common/quaritycommon.asp"-->
<%
'************************************************************************
'*  ファイル名　  : pw_forget.asp
'*  版数　　　　　: 001
'*  機能概要　　　: パスワード再発行サブウィンドウ
'*  備考　　　　　:
'*  更新履歴	  : 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<meta http-equiv="Pragma" content="no-cache"> 
<meta http-equiv="Cache-Control" content="no-cache"> 
<meta http-equiv="Expires" content="0"> 
<link rel="StyleSheet" type="text/css" href="../common/ss_tbiz.css">
<title>株式会社トーホービジネスサービス：品質管理代行サービス　パスワード再発行</title>
<script Language="JavaScript">
<!--
history.forward();
-->
</script>
</head>
<%
	Dim apintPhase
	Dim apstrErrMsg
	Dim apstrPassword

	call Main

sub Main()

	'データベース接続
	Session("DB_CONNECTSTRING_MSSQL") = DB_CONNECTSTRING_MSSQL
	call cfConnectDatabase
	
	select case trim(request("hidPhase"))
	case ""
		'HTML作成
		apstrErrMsg= ""
		call asEditHtml
	case "1"

		'顧客CD、メールアドレスチェック
		if afCheckCustomer() = false then
			call asEditHtml	
		else
		
			'仮パスワード生成
			apstrPassword = csCreatePassword(5)	
		
			'パスワード変更
			if afChangePassword() = false then
				exit sub
			end if
			
			'メール送信
			if afSendMail() = false then
				exit sub				
			end if	
			'成功
			call asEditResultHtml("登録済メールアドレスに仮パスワードを送信しました")
		end if
				
	end select	
	

	'データベース接続解除
	call cfCloseDatabase	

end sub
%>
<%
function afCheckCustomer()
'************************************************************************
'*  関数名　　: afCheckCustomer() 
'*  機能概要　: 顧客CD、メールアドレスチェック
'*  引数　　　: なし
'*  戻り値　　: true 成功； false 失敗
'*  備考　　　:
'*  更新履歴　: 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'************************************************************************
Dim xSql
Dim xCnt
Dim xTemp()

	afCheckCustomer = false
	
	'チェック
	xSql = "select 顧客CD from M_品質管理顧客 "
	xSql = xSql & " where 顧客CD=" & request("txtCustomerCd")
	xSql = xSql & "   and ﾒｰﾙｱﾄﾞﾚｽ='" & request("txtMail") & "'"
	
	Select Case cfMkArraySearchData(xSql,xCnt,xTemp,false)
	case SQL_NG
	'ｴﾗｰ
		call csOutputLogTxt(err.number, "afCheckCustomer(pw_forget.asp):" & err.Description & "【SQL】" & xSql, "Error","TBiz_service")	
		apstrErrMsg = "システムエラー（管理者にお問い合わせください）"
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		apstrErrMsg = "お客様番号、またはメールアドレスが間違っています。"
		exit function
	case SQL_SUCCESS
	end select
	
	afCheckCustomer = true

end function
%>
<%
function afChangePassword()
'************************************************************************
'*  関数名　　: afChangePassword() 
'*  機能概要　: ﾊﾟｽﾜｰﾄﾞ更新
'*  引数　　　: なし
'*  戻り値　　: true 成功； false 失敗
'*  備考　　　:
'*  更新履歴　: 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'************************************************************************
Dim xSql

	afChangePassword = false
	
	on error resume next 
	
	'ﾊﾟｽﾜｰﾄﾞ更新
	xSql = "update M_品質管理顧客 set "
	xSql = xSql & " ﾊﾟｽﾜｰﾄﾞ='" & apstrPassword & "'"
	xSql = xSql & ",更新日付='" & cfSetDateTime() & "'"
	xSql = xSql & " where 顧客CD='" & request("txtCustomerCd") & "'"
	 
	objConn.EXECUTE xSql

	if err <> 0 then
		call csOutputLogTxt(err.number, "afChangePassword(pa_change.asp):" & err.Description & "【SQL】" & xSql, "Error","TBiz_service")	
		call asEditResultHtml("システムエラー（管理者にお問い合わせください）")
		exit function	
	end if
	
	afChangePassword = true

end function
%>
<%
function afSendMail()
'************************************************************************
'*  関数名　　: afSendMail() 
'*  機能概要　: メール送信
'*  引数　　　: なし
'*  戻り値　　: true 成功； false 失敗
'*  備考　　　:
'*  更新履歴　: 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'************************************************************************
Dim xResult
Dim objBASP
Dim xBody
Dim xSubject
Dim xSignature
Dim xSql
Dim xIdx
Dim xCnt
Dim xTemp()

	afSendMail = false 

on error resume next 	
	
	Set objBASP = Server.CreateObject("BASP21")
	
	'★品質管理マスタより情報取得
	xSql = "select ﾊﾟｽﾜｰﾄﾞ再発行Subject,ﾊﾟｽﾜｰﾄﾞ再発行署名 from M_品質管理 "
	xSql = xSql & "where Rec_Key=1 "

	Select Case cfMkArraySearchData(xSql,xCnt,xTemp,false)
	case SQL_NG
		call asEditResultHtml("システムエラー（管理者にお問い合わせください）")
		call csOutputLogTxt(err.number, "afInsertInquiry(mailSend.asp):" & err.Description & "【SQL】" & xSql, "Error","TBiz_inquiry")	
		exit function 
	case SQL_DATA_NONE
		call asEditResultHtml("品質管理マスタが登録されていません（管理者にお問い合わせください）")
		exit function 
	case SQL_SUCCESS
		xSubject=xTemp(0,0)
		xSignature = xTemp(1,0)
	end select
	
	'★本文作成
	xBody = agMailHeader
	xBody = xBody & vbCrlf
	xBody = xBody & request("txtMail") & " 様" & vbCrlf
	xBody = xBody & vbCrlf
	xBody = xBody & "この度は、品質管理代行サービスをご利用いただき"
	xBody = xBody & "誠にありがとうございます。"
	xBody = xBody & vbCrlf
	xBody = xBody & "パスワードの再発行依頼をいただきましたので"
	xBody = xBody & "ご連絡いたします。"
	xBody = xBody & vbCrlf
	xBody = xBody & "お客様番号  [" & request("txtCustomerCd") & "]" & vbCrlf
	xBody = xBody & "仮パスワード[" & apstrPassword & "]" & vbCrlf
	xBody = xBody & vbCrlf
	xBody = xBody & "----------------------------------------------" & vbCrlf
	xBody = xBody & "パスワードはご自由に変更してください。" & vbCrlf
	xBody = xBody & "  ⇒パスワード変更はこちら →  " & GCON_PWCHANGE_URL & vbCrlf
	xBody = xBody & "----------------------------------------------" & vbCrlf
	xBody = xBody & "※お客様番号、パスワードをご入力頂くことにより" & vbCrlf
	xBody = xBody & "簡単にお申し込みができます。" & vbCrlf
	xBody = xBody & vbCrlf & vbCrlf & vbCrlf
	xBody = xBody & replace(xSignature,"$",vbCrlf) & vbCrlf & vbCrlf  '署名
	xBody = xBody & agMailFooter

	'★お客様へメール送信
	xResult = objBASP.SendMail(GCON_SERVER, request("txtMail") & vbTab & "reply-to" & vbTab & GCON_REPLYTO, _
							   GCON_FROMMAIL, xSubject, xBody,"")
	xResult = objBASP.Result
	
	if xResult < 0 then
		call asEditResultHtml("メールの送信に失敗しました。お手数ですが、再度送信してください。")
		exit function 
	end if
	
	set objBASP=nothing
	
	afSendMail = true

end function
%>
<%
sub asEditHtml()
'************************************************************************
'*  関数名　　: asEditHtml() 
'*  機能概要　: 画面表示
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'************************************************************************
%>
<body class="subWin">
<form action="pw_forget.asp" method="POST" name="frmPassword" target="_self" onsubmit="return false">
<table width="90%">
	<tr>
		<td><img src="../image/indexRed.gif" width="10px" height="20px"></td>
		<td class="fontTitle">パスワード再発行</td>
	</tr>
	<tr height="40px" valign="bottom" align="left">
		<td></td>
		<td class="fontComment">お客さま番号と前回使用されたメールアドレスを入力してください。<br>
		<hr width="100%" color="darkgray" style="border-style : dotted;">
		</td>
	</tr>	
</table>

<table width="90%" class="tblBase" align="center">
	<tr class="tblBase">
		<td class="tdHeadBlue" width="180px">お客様番号</td>
		<td class="tdFieldWhite">
			<input type="text" style="width=120px;height=25px" name="txtCustomerCd" value="<%=request("txtCustomerCd")%>" maxlength="8">
		</td>
	</tr>	
	<tr class="tblBase">
		<td class="tdHeadBlue" width="180px">登録済メールアドレス</td>
		<td class="tdFieldWhite">
			<input type="text" style="width=100%;height=25px" name="txtMail" value="<%=request("txtMail")%>" maxlength="50">	
		</td>
	</tr>
</table>

<table width="90%" height="25px" align="center">
	<tr>
		<td class="fontSubTitleRed"><%=apstrErrMsg%></td>		
	</tr>		
</table>

<table width="90%" align="center">
	<tr>
		<td></td>
		<td align="right">
			<a onclick="window.close()" style="cursor: pointer"
			onMouseOver="asjMouseEvent(imgCancel,'btnCancelOn')" onMouseOut="asjMouseEvent(imgCancel,'btnCancel')">
				<img id="imgCancel" src="../image/btnCancel.gif" WIDTH="100" HEIGHT="25">	
			</a>
		</td>
		<td width="120px" align="right">
			<a onclick="afjClkChange()" style="cursor: pointer"
			onMouseOver="asjMouseEvent(imgChange,'btnChangeOn')" onMouseOut="asjMouseEvent(imgChange,'btnChange')">
				<img id="imgChange" src="../image/btnChange.gif" WIDTH="100" HEIGHT="25">	
			</a>
		</td>		
	</tr>		
</table>
<input type="hidden" name="hidPhase" value="1">
</form>
<script Language="JavaScript">
<!--

//変更ボタン押下
function afjClkChange(){
	
	if (csFuncIsBlank(frmPassword.txtCustomerCd,"お客様番号")==false){return false};
	if (afChkNumber(frmPassword.txtCustomerCd,8)==false){return false};
	if (csFuncIsBlank(frmPassword.txtMail,"登録済メールアドレス")==false){return false};
	
	frmPassword.submit();
}
//数値チェック
function afChkNumber(vTextBox,vKeta){

	if (csFuncToHankaku(vTextBox)==false){return false;}
	var xTempNum = vTextBox.value; 
	vTextBox.value = cfChgStrToNum(vTextBox.value);
	if (vTextBox.value == 'null'){
		vTextBox.value = xTempNum;
		alert("正しい値を入力して下さい");
		vTextBox.focus();
		return false;
	}
	if (csFuncIsNumeric2(vTextBox,vKeta,0)==false){return false};	
	return true;
}

//コマンドボタン動作処理
function asjMouseEvent(vImg,vNm){
	vImg.src="../image/" + vNm + ".gif"
}
<% 
call csFuncIsBlank 
call csFuncChkLength
call csFuncToHankaku
call csFuncIsNumeric2

%>

//-->
</script>
<%'JAVA SCRIPT
call cfChgStrToNum
call cfFormatNumber
%>

</body>
</html>
<%
end sub
%>
<%
sub asEditResultHtml(byval vMsg)
'************************************************************************
'*  関数名　　: asEditResultHtml() 
'*  機能概要　: エラー画面表示
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'************************************************************************
%>
<%if trim(request("hidOpenFlg"))="1" then   'default_pw.aspより遷移時は、背景白%>
<body>
<%else%>
<body class="subWin">
<%end if%>
<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" valign="middle" height="100%" width="100%">
<tr align="center" height="25%"><td NOWRAP align="center"></td></tr>
<tr align="center"><td NOWRAP align="center">
	<center>
	<font color="red"><strong><%=vMsg%><br></strong></font>
	</center>
</td></tr>
<tr align="center"><td NOWRAP align="center">
<%if trim(request("hidOpenFlg"))<>"1" then   'default_pw.aspより遷移時は、閉じるボタン非表示%>
	<input type="button" value="閉じる" onclick="parent.close()">
<%end if%>	
</td></tr>
<tr align="center" height="25%"><td NOWRAP align="center"></td></tr>
</table>
</body>
</html>
<%
end sub
%>