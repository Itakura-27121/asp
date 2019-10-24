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
'*  ファイル名　  : inquiry/sendMail.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 問い合わせ画面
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
<title>株式会社トーホービジネスサービス：品質管理代行サービス　お問い合わせ</title>
</head>
<%
	Dim apstrCompanyNm
	Dim apstrTelNo
	Dim apstrMail
	Dim apstrKen()
	Dim apintKenCnt
	Dim apstrErrorMsg
		
	call Main

sub Main()

	
	if trim(request("hidPhase")) = "" then
	'メール送信

		'データベース接続
		Session("DB_CONNECTSTRING_MSSQL") = DB_CONNECTSTRING_MSSQL
		call cfConnectDatabase
	
		'問い合わせデータ登録
		if afInsertInquiry()  then
		
			'メール送信
			call afSendMail()
		
		end if
		
		'結果画面表示のため強制的にSUBMIT（リロードによる再処理防止のため）
		call asJumpHtml()

		'データベース接続解除
		call cfCloseDatabase	
	
	else
	'結果表示
		if trim(request("hidError"))="" then
			'HTML作成
			call asEditHtml
		else
			'HTML作成
			call asEditErrorHtml(request("hidError"))	
		end if	
	end if

end sub
%>
	
<%
function afInsertInquiry()
'************************************************************************
'*  関数名　　: afInsertInquiry() 
'*  機能概要　: 問い合わせデータ登録
'*  引数　　　: なし
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'************************************************************************
Dim xSql
Dim xCnt
Dim xTemp()

	on error resume next 

	afInsertInquiry = false
	
	'CD取得
	xSql="select isnull(max(管理CD),0) + 1 from BZ_品質管理問合せ "

	Select Case cfMkArraySearchData(xSql,xCnt,xTemp,false)
	case SQL_NG
		apstrErrorMsg ="システムエラー（管理者にお問い合わせください）"
		call csOutputLogTxt(err.number, "afInsertInquiry(sendMail.asp):" & err.Description & "【SQL】" & xSql, "Error","TBiz_inquiry")	
		exit function 
	case SQL_SUCCESS
	case SQL_DATA_NONE
	end select	
		
	'FAQ分類
	xSql = "INSERT INTO BZ_品質管理問合せ"
	xSql = xSql & "(管理CD,名前,ﾒｰﾙｱﾄﾞﾚｽ,会社名,電話番号,郵便番号,都道府県,住所1,"
	xSql = xSql & "住所2,ﾀｲﾄﾙ,内容,備考,ﾕｰｻﾞID,更新日付) VALUES ( "
	xSql = xSql & xTemp(0,0) & ",'" & request("txtName") & "','" & request("txtMail") & "','" & request("txtCompanyNm") & "',"
	xSql = xSql & "'" & request("txtTel") & "','" & request("txtZipCd1") & "-" & request("txtZipCd2") & "',"
	xSql = xSql & "'" & request("selKen") & "','" & request("txtAddress1") & "','" & request("txtAddress2") & "',"
	xSql = xSql & "'" & request("txtTitle") & "','" & request("txtContent") & "','" & request("txtBiko") & "',"	
	xSql = xSql & "'','" &  cfSetDateTime() & "')"

	objConn.EXECUTE xSql
	
	if err <> 0 then
		apstrErrorMsg ="システムエラー（管理者にお問い合わせください）"
		call csOutputLogTxt(err.number, "afInsertInquiry(sendMail.asp):" & err.Description & "【SQL】" & xSql, "Error","TBiz_inquiry")	
		exit function 
	end if
	
	afInsertInquiry = true

end function
%>
<%
function afSendMail()
'************************************************************************
'*  関数名　　: afSendMail() 
'*  機能概要　: メール送信
'*  引数　　　: なし
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'************************************************************************
Dim xResult
Dim objBASP
Dim xBody
Dim xSubjectToho
Dim xSubjectCustomer
Dim xSignature
Dim xSql
Dim xBodyToho
Dim xBodyCustomer
Dim xIdx
Dim xMailToho
Dim xCnt
Dim xTemp()

	afSendMail = false 
	
	Set objBASP = Server.CreateObject("BASP21")
	
	'★品質管理マスタより情報取得
	xSql = "select 担当問合せSubject,顧客問合せSubject,顧客問合せ署名 from M_品質管理 "
	xSql = xSql & "where Rec_Key=1 "

	Select Case cfMkArraySearchData(xSql,xCnt,xTemp,false)
	case SQL_NG
		apstrErrorMsg ="システムエラー（管理者にお問い合わせください）"
		call csOutputLogTxt(err.number, "afSendMail(sendMail.asp):" & err.Description & "【SQL】" & xSql, "Error","TBiz_inquiry")	
		exit function 
	case SQL_DATA_NONE
		apstrErrorMsg ="品質管理マスタが登録されていません（管理者にお問い合わせください）"
		exit function 
	case SQL_SUCCESS
		xSubjectToho=xTemp(0,0)
		xSubjectCustomer=xTemp(1,0)
		xSignature=xTemp(2,0)
	end select
	
	'★メールアドレス取得
	xSql = "select ﾒｰﾙｱﾄﾞﾚｽ from M_品質管理担当者ﾒｰﾙ "
	xSql = xSql & "where 分類CD in (1,3)"

	Select Case cfMkArraySearchData(xSql,xCnt,xTemp,false)
	case SQL_NG
		apstrErrorMsg ="システムエラー（管理者にお問い合わせください）"
		call csOutputLogTxt(err.number, "afSendMail(sendMail.asp):" & err.Description & "【SQL】" & xSql, "Error","TBiz_inquiry")	
		exit function 
	case SQL_DATA_NONE
		apstrErrorMsg ="担当者メールマスタが登録されていません（管理者にお問い合わせください）"
		exit function 
	case SQL_SUCCESS
		'TBIZ担当者アドレス（複数指定可能）
		for xIdx = 0 to ubound(xTemp,2)
			xMailToho = xMailToho & xTemp(0,xIdx) & vbTab
		next
	end select
	
	'★本文作成（共通部）
	xBody = "▼お問い合わせ内容" & vbCrlf
	xBody = xBody & vbCrlf
	xBody = xBody & "[お名前]  " & request("txtName") & vbCrlf
	xBody = xBody & "[メールアドレス]  " & request("txtMail") & vbCrlf
	xBody = xBody & "[会社名]  " & request("txtCompanyNm") & vbCrlf
	xBody = xBody & "[電話番号]  " & request("txtTel") & vbCrlf
	xBody = xBody & "[郵便番号]  " & request("txtZipCd1") & "-" & request("txtZipCd2") & vbCrlf
	xBody = xBody & "[ご住所]  " & request("selKen") & request("txtAddress1") & request("txtAddress2") & vbCrlf
	xBody = xBody & vbCrlf
	xBody = xBody & "[ご質問のタイトル]	" & vbCrlf
	xBody = xBody & request("txtTitle") & vbCrlf
	xBody = xBody & vbCrlf
	xBody = xBody & "[内容]" & vbCrlf
	xBody = xBody & request("txtContent") & vbCrlf
	xBody = xBody & vbCrlf
	xBody = xBody & "[備考]" & vbCrlf
	xBody = xBody & request("txtBiko") & vbCrlf
	
	'★TOHO本文
	xBodyToho = "品質管理代行サービス ご担当者様" & vbCrlf & vbCrlf
	xBodyToho = xBodyToho & "以下の通り、お問い合わせを受け付けました。" & vbCrlf & vbCrlf
	xBodyToho = xBodyToho & xBody   '共通本文
	
	'★TOHOへメール送信
	xResult = objBASP.SendMail(GCON_SERVER, xMailToho & "reply-to" & vbTab & GCON_REPLYTO, _
							   GCON_FROMMAIL, xSubjectToho, xBodyToho,"")
	xResult = objBASP.Result
	
	if xResult < 0 then
		apstrErrorMsg ="メールの送信に失敗しました。お手数ですが、再度送信してください。"
		exit function 
	end if
	
	'★お客様本文
	xBodyCustomer = agMailHeader
	xBodyCustomer = xBodyCustomer & vbCrlf
	xBodyCustomer = xBodyCustomer & request("txtCompanyNm") & " " & request("txtName") & "様" & vbCrlf
	xBodyCustomer = xBodyCustomer & vbCrlf
	xBodyCustomer = xBodyCustomer & "この度は、品質管理代行サービスサイトをご利用いただき" & vbCrlf
	xBodyCustomer = xBodyCustomer & "誠にありがとうございます。" & vbCrlf
	xBodyCustomer = xBodyCustomer & vbCrlf
	xBodyCustomer = xBodyCustomer & "以下の通り、お問い合わせを受け付けましたのでご確認ください。" & vbCrlf
	xBodyCustomer = xBodyCustomer & vbCrlf
	xBodyCustomer = xBodyCustomer & vbCrlf
	xBodyCustomer = xBodyCustomer & xBody & vbCrlf & vbCrlf  '共通本文
	xBodyCustomer = xBodyCustomer & replace(xSignature,"$",vbCrlf) & vbCrlf & vbCrlf  '署名
	xBodyCustomer = xBodyCustomer & agMailFooter

	'★お客様へメール送信
	xResult = objBASP.SendMail(GCON_SERVER, request("txtMail") & vbTab & "reply-to" & vbTab & GCON_REPLYTO, _
							   GCON_FROMMAIL, xSubjectCustomer, xBodyCustomer,"")
	xResult = objBASP.Result
	
	if xResult < 0 then
		apstrErrorMsg ="メールの送信に失敗しました。お手数ですが、再度送信してください。"
		exit function 
	end if
	
	set objBASP=nothing
	
	afSendMail = true

end function
%>
<%
function afGetMaster()
'************************************************************************
'*  関数名　　: afGetMaster() 
'*  機能概要　: マスタより問い合わせ先取得
'*  引数　　　: なし
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'************************************************************************
Dim xSql
Dim xCnt
Dim xTemp()
	afGetMaster = false
		
	'FAQ分類
	xSql = "select 電話問合せ先_企業名,電話問合せ先,個人情報URL "
	xSql = xSql & "from M_品質管理 "
	xSql = xSql & "where Rec_Key=1 "

	Select Case cfMkArraySearchData(xSql,xCnt,xTemp,false)
	case SQL_NG
	'ｴﾗｰ
		call csOutputLogTxt(err.number, "afGetMaster(sendMail.asp):" & err.Description & "【SQL】" & xSql, "Error","TBiz_inquiry")	
		apstrErrorMsg ="システムエラー（管理者にお問い合わせください）"
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		apstrErrorMsg = "品質管理マスタが登録されていません（管理者にお問い合わせください）"
		exit function
	case SQL_SUCCESS
		apstrCompanyNm=xTemp(0,0)
		apstrTelNo=xTemp(1,0)
		apstrMail=xTemp(2,0)
	end select
	
	afGetMaster = true

end function
%>

<%
sub asJumpHtml()
'************************************************************************
'*  関数名　　: asJumpHtml() 
'*  機能概要　: HTML作成(リロードによる再処理防止のため、画面を強制的に飛ばす）
'*  引数　　　: なし
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'************************************************************************

%>
<body onload="frmJump.submit()">
<form action="sendMail.asp" method="POST" name="frmJump" target="_self" onsubmit="return false">
	<input type="hidden" name="hidPhase" value="1">
	<input type="hidden" name="hidError" value="<%=apstrErrorMsg%>">
</body>
</html>
<%
end sub
%>
<%
sub asEditHtml()
'************************************************************************
'*  関数名　　: asEditHtml() 
'*  機能概要　: 画面表示
'*  引数　　　: なし
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'************************************************************************
%>
<body>

<table align="center" height="100%">
	<tr height="100px" align="center">
		<td align="center" class="fontSuccess">
			＊＊&nbsp;&nbsp;お問い合わせありがとうございました&nbsp;&nbsp;＊＊
			<br><br>
			＊＊&nbsp;&nbsp;後日担当の者よりご連絡いたします&nbsp;&nbsp;＊＊
			<br><br><br>
			<input type="button" value="閉じる" onclick="top.close()" style="100px">
		</td>		
	</tr>	
</table>
</body>
</html>
<%
end sub
%>
<%
sub asEditErrorHtml(byval vMsg)
'************************************************************************
'*  関数名　　: asEditErrorHtml() 
'*  機能概要　: エラー画面表示
'*  引数　　　: なし
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'************************************************************************
%>
<body>
<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
<tr align="center"><td NOWRAP align="center">
<center>
<font color="red"><strong><%=request("hidError")%><br></strong></font>
</center>
<br><br>
<input type="button" value="閉じる" onclick="top.close()" id=button1 name=button1>
</td></tr></table>
</body>
</html>
<%
end sub
%>