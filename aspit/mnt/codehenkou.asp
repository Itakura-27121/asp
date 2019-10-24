<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../food/common/include.asp"-->
<!--#INCLUDE FILE="../food/common/putlog.asp"-->
<!--#INCLUDE FILE="../portal/common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : codehenkou.asp
'*  機能概要　　　: 管理者企業コード変更画面を表示
'*  備考　　　　　: 
'*  更新履歴　　  : 2009/04/16 Rev 9.4.16 新規作成  by 土井
'*  更新履歴　　  : 2009/09/01 テーブル追加  by Seike
'*　　　　　　　　: 2011/05/19 Rev 11.5.13 iPad/iPhoneにて管理者ｺｰﾄﾞ登録不可の不具合修正 by 池松
'*                : Rev 18.7.23  No.18_014 ポータル機能強化 ポータルURLを定数に置換 by 鈴木
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = PORTAL_STYLESHEET %>">
<title>会員情報（ＡＳＰＩＴ管理者用）</title>
</head>

<%
Dim agstrKanriData()	'管理者コード用テーブル
Dim agstrErrUser		'エラーユーザ
Dim agintUserCnt		'管理者ユーザ数
Dim agintErrUserCnt		'エラーユーザ数
Dim agKigyoDataFlg		'企業ｺｰﾄﾞ存在:1

	call asMain()

    'データベース接続解除
	call cfCloseDatabase
	
Sub asMain()

	'セッションチェック
	If Not cfPortalSessionChk Then Exit Sub
	
	'データベース接続
	if not cfConnectDatabase then 
		call csOutputLogTxt(err.number, "asMain(codehenkou.asp):データベース接続エラー " &  err.Description, "Error","MNT")
		call asErrorHTML(99)
		exit sub
	end if
	
	select case Request("hidPhase")
		case "update"
			'管理者コード重複チェック
			agKigyoDataFlg = 0
			if afCodeChk then
				'管理者企業ｺｰﾄﾞ変更
				if not afUpdKigyoCD then exit sub
				'管理者へﾒｰﾙ送信
				if not afSendMail then exit sub
			end if
			'結果画面表示
			call asKekkaHTML()
		case else
			'管理者情報取得
			if not afGetKanriData then exit sub
			'変更画面表示
			call asEditHTML()
	end select
	
End Sub
%>

<%
Function afGetKanriData()
'************************************************************************
'*  関数名　　: Function afGetKanriData() 
'*  版数　　　: 001
'*  機能概要　: 管理者企業コード取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/04/16 Ver 001 版数を001とする  by 土井
'************************************************************************
Dim xSql	'SQL文
Dim xCnt	'COUNT
	
	afGetKanriData = false
	
	xSql = " SELECT 管理者企業CD,更新日付 FROM M_利用者区分 WHERE 利用者区分=" & cint(CON_ASPIT)
	select case cfMkArraySearchData(xSql,xCnt,agstrKanriData,false)
	case SQL_NG
	'エラー
		Call csOutputLogTxt(err.number, "afGetKanriData(codehenkou.asp):" & err.Description & "【SQL】" & xSql, "Error","MNT")
		call asErrorHTML(99)
		exit function
	case SQL_DATA_NONE
	'データ無し
		call asErrorHTML(3)
		exit function
	end select

	afGetKanriData = true

End Function
%>

<%
Function afCodeChk()
'************************************************************************
'*  関数名　　: Function afCodeChk() 
'*  版数　　　: 001
'*  機能概要　: 管理者企業コード重複チェック
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/04/16 Ver 001 版数を001とする  by 土井
'************************************************************************
Dim xSql	'SQL文
Dim xIdx	'Index
Dim xData()	'データテーブル
Dim xCnt	'COUNT

	if clng(Request("hidNewCD")) = clng(Request("hidOldCD")) then
		afCodeChk = true
		exit function
	end if

	afCodeChk = false

	'企業マスタチェック
	xSql = "SELECT 企業CD FROM M_企業 WHERE 企業CD=" & clng(Request("hidNewCD"))
	select case cfMkArraySearchData(xSql,xCnt,xData,false)
		case SQL_NG
		'エラー
			Call csOutputLogTxt(err.number, "afCodeChk(codehenkou.asp):" & err.Description & "【SQL】" & xSql, "Error","MNT")
			call asErrorHTML(99)
			exit function
		case SQL_SUCCESS
		'データ有り
			agKigyoDataFlg = 1
			exit function
	end select
	
	'仕入先マスタチェック
	xSql = "SELECT 仕入先CD FROM M_仕入先 WHERE 仕入先CD=" & clng(Request("hidNewCD"))
	select case cfMkArraySearchData(xSql,xCnt,xData,false)
		case SQL_NG
		'エラー
			Call csOutputLogTxt(err.number, "afCodeChk(codehenkou.asp):" & err.Description & "【SQL】" & xSql, "Error","MNT")
			call asErrorHTML(99)
			exit function
		case SQL_SUCCESS
		'データ有り
			agKigyoDataFlg = 1
			exit function
	end select
	
	'メーカーマスタチェック
	xSql = "SELECT ASPITﾒｰｶｰCD FROM M_ﾒｰｶｰ WHERE ASPITﾒｰｶｰCD=" & clng(Request("hidNewCD"))
	select case cfMkArraySearchData(xSql,xCnt,xData,false)
	case SQL_NG
	'エラー
		Call csOutputLogTxt(err.number, "afCodeChk(codehenkou.asp):" & err.Description & "【SQL】" & xSql, "Error","MNT")
		call asErrorHTML(99)
		exit function
	case SQL_SUCCESS
	'データ有り
		agKigyoDataFlg = 1
		exit function
	end select
	
	afCodeChk = true
	
End Function
%>

<%
Function afUpdKigyoCD()
'************************************************************************
'*  関数名　　: Function afUpdKigyoCD() 
'*  版数　　　: 001
'*  機能概要　: 管理者企業コード変更
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/04/16 Ver 001 版数を001とする  by 土井
'*          　: 2009/09/01 Rev 9.9.1 テーブル追加   by Seike
'************************************************************************
Dim xSql
Dim xIdx
Dim xData()
Dim xCnt
	
	afUpdKigyoCD = false
			
	on error resume next
	
	'ﾄﾗﾝｻﾞｸｼｮﾝ処理
	objConn.BeginTrans
	
	'M_ﾒﾆｭｰ管理を更新
	xSql = "SELECT ﾕｰｻﾞID FROM M_ユーザ "
	xSql = xSql & "WHERE 企業CD=(select 管理者企業CD FROM M_利用者区分 Where 利用者区分 = 1)"
	xSql = xSql & " UNION "
	xSql = xSql & "SELECT ﾕｰｻﾞID FROM M_利用停止ﾕｰｻﾞ "
	xSql = xSql & "WHERE 企業CD=(select 管理者企業CD FROM M_利用者区分 Where 利用者区分 = 1)"
	
	select case cfMkArraySearchData(xSql,xCnt,xData,false)
	case SQL_NG
	'エラー
		objConn.RollbackTrans
		Call csOutputLogTxt(err.number, "afGetKanriData(codehenkou.asp):" & err.Description & "【SQL】" & xSql, "Error","MNT")
		call asErrorHTML(99)
		exit function
	case SQL_DATA_NONE
	'データ無し
	case SQL_SUCCESS
	'データ有り(ﾕｰｻﾞ分、ﾒﾆｭｰ管理を更新)
		for xIdx = 0 to ubound(xData,2)
			xSql = "UPDATE M_ﾒﾆｭｰ管理 SET 企業CD=" & clng(Request("hidNewCD"))
			xSql = xSql & ", 更新日付 = '" & Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss") & "' "
			xSql = xSql & "WHERE 企業CD=(select 管理者企業CD FROM M_利用者区分 Where 利用者区分 = 1)"
			xSql = xSql & " AND ﾕｰｻﾞID='" & xData(0,xIdx) & "'"
			objConn.execute xSql
			if err<>0 then
				objConn.RollbackTrans
				Call csOutputLogTxt(err.number, "afUpdKigyoCD(codehenkou.asp):" & err.Description & "【SQL】" & xSql, "Error","MNT")
				call asErrorHTML(13)
				exit function
			end if
		next
	end select

	'M_ユーザへ更新
	xSql = "UPDATE M_ユーザ SET 企業CD=" & clng(Request("hidNewCD"))
	xSql = xSql & ", 更新日付 = '" & Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss") & "' "
	xSql = xSql & "WHERE 企業CD=(select 管理者企業CD FROM M_利用者区分 Where 利用者区分 = 1)"
	objConn.execute xSql
	if err<>0 then
		objConn.RollbackTrans
		Call csOutputLogTxt(err.number, "afUpdKigyoCD(codehenkou.asp):" & err.Description & "【SQL】" & xSql, "Error","MNT")
		call asErrorHTML(13)
		exit function
	end if
	'M_利用停止ﾕｰｻﾞへ更新
	xSql = "UPDATE M_利用停止ﾕｰｻﾞ SET 企業CD=" & clng(Request("hidNewCD"))
	xSql = xSql & ", 更新日付 = '" & Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss") & "' "
	xSql = xSql & "WHERE 企業CD=(select 管理者企業CD FROM M_利用者区分 Where 利用者区分 = 1)"
	objConn.execute xSql
	if err<>0 then
		objConn.RollbackTrans
		Call csOutputLogTxt(err.number, "afUpdKigyoCD(codehenkou.asp):" & err.Description & "【SQL】" & xSql, "Error","MNT")
		call asErrorHTML(13)
		exit function
	end if
	
	'Rev9.9.1 add
	'M_ﾏｲﾒﾆｭｰ設定へ更新
	xSql = "UPDATE M_ﾏｲﾒﾆｭｰ設定 SET 企業CD=" & clng(Request("hidNewCD"))
	xSql = xSql & ", 更新日付 = '" & Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss") & "' "
	xSql = xSql & "WHERE 企業CD=(select 管理者企業CD FROM M_利用者区分 Where 利用者区分 = 1)"
	objConn.execute xSql
	if err<>0 then
		objConn.RollbackTrans
		Call csOutputLogTxt(err.number, "afUpdKigyoCD(codehenkou.asp):" & err.Description & "【SQL】" & xSql, "Error","MNT")
		call asErrorHTML(13)
		exit function
	end if
	'M_PDAﾒﾆｭｰ管理へ更新
	xSql = "UPDATE M_PDAﾒﾆｭｰ管理 SET 企業CD=" & clng(Request("hidNewCD"))
	xSql = xSql & ", 更新日付 = '" & Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss") & "' "
	xSql = xSql & "WHERE 企業CD=(select 管理者企業CD FROM M_利用者区分 Where 利用者区分 = 1)"
	objConn.execute xSql
	if err<>0 then
		objConn.RollbackTrans
		Call csOutputLogTxt(err.number, "afUpdKigyoCD(codehenkou.asp):" & err.Description & "【SQL】" & xSql, "Error","MNT")
		call asErrorHTML(13)
		exit function
	end if
	'by Seike
	
	'M_利用者区分を更新	
	xSql = "UPDATE M_利用者区分 SET 管理者企業CD=" & clng(Request("hidNewCD"))
	xSql = xSql & ", 更新日付 = '" & Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss") & "' "
	xSql = xSql & ", ﾕｰｻﾞID = '" & SESSION("LogonID") & "' "
	xSql = xSql & " Where 利用者区分 = 1"
	objConn.execute xSql
	if err<>0 then
		objConn.RollbackTrans
		Call csOutputLogTxt(err.number, "afUpdKigyoCD(codehenkou.asp):" & err.Description & "【SQL】" & xSql, "Error","MNT")
		call asErrorHTML(13)
		exit function
	end if

	'ｺﾐｯﾄ処理
	objConn.CommitTrans
	
	'ｾｯｼｮﾝ値を変更
	SESSION("ComCD") = clng(Request("hidNewCD"))
	
	afUpdKigyoCD = true

End Function
%>
	
<%
Function afSendMail()
'************************************************************************
'*  関数名　　: Function afSendMail() 
'*  版数　　　: 001
'*  機能概要　: 管理者へメールを送信
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/04/16 Ver 001 版数を001とする  by 土井
'************************************************************************
Dim xSql
Dim xCnt
Dim xIdx
Dim xUser()
Dim objBASP
Dim xSubject
Dim xBody
Dim xSignature
Dim xResult
Dim xFrom_Mail
Dim xRply_To

	afSendMail = false

	'修正者情報取得
	xSql = "SELECT 企業名称,ﾒｰﾙｱﾄﾞﾚｽ FROM M_ユーザ WHERE ﾕｰｻﾞID='" & SESSION("LogonID") & "' AND 企業CD=" & SESSION("ComCD")	
	select case cfMkArraySearchData(xSql,xCnt,xUser,false)
	case SQL_NG
	'エラー
		Call csOutputLogTxt(err.number, "afSendMail(codehenkou.asp):" & err.Description & "【SQL】" & xSql, "Error","MNT")
		call asErrorHTML(99)
		exit function
	case SQL_DATA_NONE
	'データ無し
		xFrom_Mail = "ASPIT管理者"
		xRply_To = "ASPIT管理者"
	case SQL_SUCCESS
	'データ有り
		xFrom_Mail = xUser(0,0)& "<" & xUser(1,0) & ">"
		xRply_To = xUser(0,0)& "<" & xUser(1,0) & ">"
	end select
			
	'対象管理ユーザ情報取得
	xSql = "SELECT ﾕｰｻﾞID,企業名称,ﾕｰｻﾞ名,ﾒｰﾙｱﾄﾞﾚｽ FROM M_ユーザ WHERE 利用者区分=" & cint(CON_ASPIT)	
	select case cfMkArraySearchData(xSql,agintUserCnt,xUser,false)
	case SQL_NG
	'エラー
		Call csOutputLogTxt(err.number, "afSendMail(codehenkou.asp):" & err.Description & "【SQL】" & xSql, "Error","MNT")
		call asErrorHTML(99)
		exit function
	case SQL_DATA_NONE
	'データ無し
		afSendMail = true
		exit function
	end select

	'該当者へメール送信
	Set objBASP = Server.CreateObject("BASP21")
	agintErrUserCnt = 0
	xSubject = "【ASPIT】管理者企業コード変更のお知らせ"
	xSignature = ""
	for xIdx = 0 to ubound(xUser,2)
		'ﾒｰﾙ本文
		xBody = ""
		xBody = xBody & "**********************************************************************" & vbCrlf
        xBody = xBody & "  このメールは、ASPITポータル画面よりASPIT管理者様へ自動で送信されて" & vbCrlf
        xBody = xBody & "  います。" & vbCrlf
        xBody = xBody & "**********************************************************************" & vbCrlf
		xBody = xBody & vbCrlf
		xBody = xBody & xUser(1,xIdx) & "　様" & vbCrlf
		xBody = xBody & "(会員コード)：" & xUser(0,xIdx) & vbCrlf
		xBody = xBody & "(ユーザ名)　：" & xUser(2,xIdx) & vbCrlf
		xBody = xBody & vbCrlf
		xBody = xBody & "ASPITログオン時の管理者企業コードを以下のとおり変更しました。" & vbCrlf
		xBody = xBody & vbCrlf
		xBody = xBody & "【旧企業コード】：" & clng(Request("hidOldCD")) & " " & vbCrlf
		xBody = xBody & vbCrlf
		xBody = xBody & "【新企業コード】：" & clng(Request("hidNewCD")) & " " & vbCrlf
		xBody = xBody & vbCrlf
		xBody = xBody & vbCrlf
		xBody = xBody & "※旧企業コードでは既にログオンできませんのでご注意ください。" & vbCrlf & vbCrlf
		xBody = xBody & vbCrlf
		xBody = xBody & vbCrlf
		'xBody = xBody & replace(xSignature,"$",vbCrlf) & vbCrlf & vbCrlf  '署名
		xBody = xBody & "**********************************************************************" & vbCrlf
        xBody = xBody & "　このメールは、ASPITポータル画面よりASPIT管理者様へ自動で送信されて" & vbCrlf
        xBody = xBody & "　います。" & vbCrlf
        xBody = xBody & "　このメールに心当たりのない場合やご不明な点がある場合は、お手数ですが" & vbCrlf
        xBody = xBody & "  " & xRply_To & " までご連絡ください。" & vbCrlf
        xBody = xBody & "**********************************************************************" & vbCrlf

		'送信処理
		xResult = objBASP.SendMail(MAIL_SV_ADDRESS, xUser(3,xIdx) & vbTab & "reply-to" & vbTab & xRply_To, xFrom_Mail, xSubject, xBody,"")
		xResult = objBASP.Result
		'送信失敗の場合は、送信者情報を格納
		if xResult < 0 then
			if agintErrUserCnt = 0 then
				agstrErrUser = xUser(0,xIdx) & "$" & xUser(2,xIdx) & "$" & xUser(3,xIdx)
			else
				agstrErrUser = agstrErrUser & "," & xUser(0,xIdx) & "$" & xUser(2,xIdx) & "$" & xUser(3,xIdx)
			end if
			agintErrUserCnt = agintErrUserCnt + 1
		end if
	next
	
	set objBASP=nothing
	
	afSendMail = true

End Function
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 変更画面表示
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/04/16 Ver 001	版数を001とする  by 土井
'*          　: 2009/09/01 Rev9.9.1	テーブル追加	 by Seike
'*　　　　　　: 2011/05/19 Rev 11.5.13 iPad/iPhoneにて管理者ｺｰﾄﾞ登録不可の不具合修正 by 池松
'************************************************************************
%>
<script language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

function afChkData()
{
	// moto = newCD.value
	moto = document.frmInputChk.newCD.value
	
	moto = new String(moto)
	len = moto.length
	result = moto.search(/[^0-9]/)

	//新企業コード入力チェック
	if (len < 1 || len > 8) {
		alert('企業コードは半角数字8桁以内で入力してください。')
		// newCD.focus()
		document.frmInputChk.newCD.focus();
		return false;
	}
	if (result >= 0) {
		alert('企業コードは半角数字8桁以内で入力してください。')
		// newCD.focus()
		document.frmInputChk.newCD.focus();
		return false;
	}
	
    flag = confirm("企業コードを変更してもよろしいですか？");
    if (flag == false){
        return false;
    }

	// document.frmUpdate.hidNewCD.value = newCD.value
	document.frmUpdate.hidNewCD.value = document.frmInputChk.newCD.value;
	return true;	
}

//-->
</script>
<body style="margin:0px;">
	<%'■ヘッダー部■%>
	<table cellspacing="0" cellpadding="0" border="0" width="750">
		<tr>
			<td colspan="2">
				<img Src="../image/header/mnt-sp.gif" WIDTH="776" HEIGHT="55">
			</td>
		</tr>
		<tr>
			<td width="100%" colspan="2">
				&nbsp;
			</td>
		</tr>
		<tr>
			<form action="../../<%= PORTAL_TOP_URL%>" method="post" name="frmDefault" target="_parent">
				<td width="50%" align="left">	
					<input type="image" src="../Image/button/top-go.gif" alt="TOPへ戻る" WIDTH="85" id="image1" name="image1">
				</td>
			</form>
			<td align="right" width="50%">
				&nbsp;
			</td>
		</tr>
		<tr>
			<td width="100%" colspan="2">
				&nbsp;
			</td>
		</tr>
		<tr>
			<form action="default.asp" method="post" name="frmBack" target="_parent">
				<td align="left" width="50%">
					<input type="image" src="../image/button/back.gif" name="back" alt="一覧へ戻る" value="戻る" WIDTH="85">
				</td>
				<!-- 検索条件 -->
				<input type="hidden" name="hidEigyoTanto" value="<%=Request("hidEigyoTanto")%>">
				<input type="hidden" name="hidKeyword" value="<%=Request("hidKeyword")%>">
				<input type="hidden" name="hidHyojiTaisyo" value="<%=Request("hidHyojiTaisyo")%>">
				<input type="hidden" name="hidSSentaku" value="<%=Request("hidSSentaku")%>">
				<input type="hidden" name="hidKensakuJoken" value="<%=Request("hidKensakuJoken")%>">
				<input type="hidden" name="hidSuperUser" value="<%=Request("hidSuperUser")%>">
				<input type="hidden" name="hidSQL1" value="<%=Request("hidSQL1")%>">
				<input type="hidden" name="hidSQL2" value="<%=Request("hidSQL2")%>">
				<!--Rev9.9.1-->
				<input type="hidden" name="hidHyozikensu" value="<%=Request("hidHyozikensu")%>">
				<input type="hidden" name="hidKensakuHoho" value="<%=Request("hidKensakuHoho")%>">
				<input type="hidden" name="hidSGkigyo" value="<%=Request("hidSGkigyo")%>">
				<input type="hidden" name="hidSTorihiki" value="<%=Request("hidSTorihiki")%>">
				<input type="hidden" name="hidSMeka" value="<%=Request("hidSMeka")%>">
				<input type="hidden" name="hidSTenpo" value="<%=Request("hidSTenpo")%>">
				<input type="hidden" name="hidSEigyo" value="<%=Request("hidSEigyo")%>">
				<input type="hidden" name="hidSUser" value="<%=Request("hidSUser")%>">
				<!--by Seike-->
			</form>
			<td width="50%" align="right">
				<font color="purple">最終更新日&nbsp;：</font>
			<% if agstrKanriData(1,0)<>"" then %>
				<font color="purple"><%=format(agstrKanriData(1,0),"yyyy年mm月dd日 hh時nn分")%></font>
			<% else %>
				&nbsp;
			<% end if %>
			</td>
		</tr>
		<tr>
			<td width="100%" colspan="2">
				&nbsp;
			</td>
		</tr>
		<tr>
			<td align="center" colspan="2">
				<strong>ASPIT管理者用の企業コードを設定(変更)することができます。</strong>
			</td>
		</tr>
		<%'■現企業コード■%>
		<tr>
			<td width="100%" colspan="2">
				&nbsp;
			</td>
		</tr>
		<tr>
			<td width="50%" align="right">
				<img Src="../image/midashi/kigyocd_old.gif" WIDTH="73" HEIGHT="17">
			</td>
			<td width="50%">&nbsp;
				<%=agstrKanriData(0,0)%>
			</td>
		</tr>
		<%'■新企業コード■%>
		<tr>
			<td width="100%" colspan="2">
				&nbsp;
			</td>
		</tr>
		<!-- upd sta Rev11.5.13 by y.ikematsu
		　   iPad/iPhone不具合対応のため、inputタグをform内に含める -->
		<form name="frmInputChk">
			<tr>
			    <td width="50%" align="right">
					<img Src="../image/midashi/kigyocd_new.gif" WIDTH="73" HEIGHT="17">
			    </td>
			    <td width="50%">&nbsp;
					<input type="text" name="newCD" value size="10" maxlength="8">
					<img src="../image/mark/Hs-8pt.gif" WIDTH="30" HEIGHT="15">
			    </td>
			</tr>
		</form>
		<!-- upd end Rev11.5.13 by y.ikematsu -->
		<tr>
			<td width="100%" colspan="2">
				&nbsp;
			</td>
		</tr>
		<%'■書き込むボタン■%>
		<tr>
			<td align="center" width="50%" colspan="2">
		        <input type="image" src="../Image/button/kakiko.gif" name="Send" value="書き込む" onclick="if (afChkData()) {frmUpdate.submit();}" WIDTH="85" HEIGHT="27">
		    </td>
		</tr>
	</table>
	<!-- 書き込み -->
	<form action="codehenkou.asp" method="post" name="frmUpdate" target="_self">
	    <input type="hidden" name="hidOldCD" value="<%=agstrKanriData(0,0)%>">
	    <input type="hidden" name="hidNewCD">
	    <input type="hidden" name="hidPhase" value="update">
		<!-- 検索条件 -->
		<input type="hidden" name="hidEigyoTanto" value="<%=Request("hidEigyoTanto")%>">
		<input type="hidden" name="hidKeyword" value="<%=Request("hidKeyword")%>">
		<input type="hidden" name="hidHyojiTaisyo" value="<%=Request("hidHyojiTaisyo")%>">
		<input type="hidden" name="hidSSentaku" value="<%=Request("hidSSentaku")%>">
		<input type="hidden" name="hidKensakuJoken" value="<%=Request("hidKensakuJoken")%>">
		<input type="hidden" name="hidSuperUser" value="<%=Request("hidSuperUser")%>">
		<input type="hidden" name="hidSQL1" value="<%=Request("hidSQL1")%>">
		<input type="hidden" name="hidSQL2" value="<%=Request("hidSQL2")%>">
		<!--Rev9.9.1-->
		<input type="hidden" name="hidHyozikensu" value="<%=Request("hidHyozikensu")%>">
		<input type="hidden" name="hidKensakuHoho" value="<%=Request("hidKensakuHoho")%>">
		<input type="hidden" name="hidSGkigyo" value="<%=Request("hidSGkigyo")%>">
		<input type="hidden" name="hidSTorihiki" value="<%=Request("hidSTorihiki")%>">
		<input type="hidden" name="hidSMeka" value="<%=Request("hidSMeka")%>">
		<input type="hidden" name="hidSTenpo" value="<%=Request("hidSTenpo")%>">
		<input type="hidden" name="hidSEigyo" value="<%=Request("hidSEigyo")%>">
		<input type="hidden" name="hidSUser" value="<%=Request("hidSUser")%>">
		<!--by Seike-->
	</form>

</body>
</html>
<%
End Sub
%>

<%
Sub asKekkaHTML()
'************************************************************************
'*  関数名　　: asKekkaHTML() 
'*  版数　　　: 001
'*  機能概要　: 更新結果画面表示
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/04/16 Ver 001 版数を001とする  by 土井
'************************************************************************
Dim xIdx
%>
<script language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//-->
</script>
<body style="margin:0px;">
<% if agKigyoDataFlg = 0 then %>
<!-- 処理ﾎﾞﾀﾝ -->
<table cellspacing="0" cellpadding="0" border="0" width="750">
	<tr><td>
	<img Src="../image/header/ALL-TK.gif" WIDTH="776" HEIGHT="55">
	</td></tr>
	<tr><td width="100%">&nbsp;</td></tr>
	<tr><td>
	<table width="750" border="0" cellspacing="0" cellpadding="0"> 
		<tr>
			<form action="../../<%= PORTAL_TOP_URL%>" method="post" id="form1" name="form1" target="_parent">
			<td width="15%" align="center">	
				<input type="image" src="../Image/button/top-go.gif" id="image1" name="image1" alt="TOPへ戻る" WIDTH="85">
			</td>
			</form>
			<td width="85%">&nbsp;</td>
		</tr>
	</table>
	<table width="750" border="0" cellspacing="0" cellpadding="0"> 
		<tr height="50px">
			<td align="center">管理者企業コードの修正が完了しました。</td>
		</tr>
		<tr>
			<form action="default.asp" method="post" name="frmBack" target="_parent">
			<td align="center">
				<input type="image" src="../image/button/back.gif" name="back" alt="一覧へ戻る" value="戻る" WIDTH="85">
			</td>
			<!-- 検索条件 -->
			<input type="hidden" name="hidEigyoTanto" value="<%=Request("hidEigyoTanto")%>">
			<input type="hidden" name="hidKeyword" value="<%=Request("hidKeyword")%>">
			<input type="hidden" name="hidSKigyo" value="<%=Request("hidSKigyo")%>">
			<input type="hidden" name="hidSTenpo" value="<%=Request("hidSTenpo")%>">
			<input type="hidden" name="hidHyojiTaisyo" value="<%=Request("hidKensakuJoken")%>">
			<input type="hidden" name="hidSSentaku" value="<%=Request("hidSSentaku")%>">
			<input type="hidden" name="hidKensakuJoken" value="<%=Request("hidKensakuJoken")%>">
			<input type="hidden" name="hidSuperUser" value="<%=Request("hidSuperUser")%>">
			<input type="hidden" name="hidSQL1" value="<%=Request("hidSQL1")%>">
			<input type="hidden" name="hidSQL2" value="<%=Request("hidSQL2")%>">
			</form>
		</tr>
	</table>
	</tr></td>
	
	<% if agintErrUserCnt <> 0 then %>
	<tr><td>
	<table width="750" align="center" border="0" cellspacing="0" cellpadding="0"> 
		<tr>
		<td align="center">以下の管理者へメール送信が行えませんでした。該当者へご連絡をお願いします。</td>
		</tr>
	</table>
	</td></tr>
	<tr><td>
	<table width="600" align="center" border="1" cellspacing="0" cellpadding="0"> 
		<tr bgcolor="orange">
		<td align="center" width="10%">会員コード</td>
		<td align="center" width="20%">企業名</td>
		<td align="center" width="20%">ユーザ名</td>
		<td align="center" width="50%">メールアドレス</td>
		</tr>
		<% for xIdx = 0 to agintErrUserCnt-1 %>
		<tr bgcolor="white">
		<td align="right"><%=agstrErrUser(0,xIdx)%></td>
		<td align="left"><%=agstrErrUser(1,xIdx)%></td>
		<td align="left"><%=agstrErrUser(2,xIdx)%></td>
		<td align="left"><%=agstrErrUser(3,xIdx)%></td>
		</tr>		
		<% next %>
	</table>
	</td></tr>
	<% end if %>
</table>
<% else %>
<table cellspacing="0" cellpadding="0" border="0" width="750">
	<tr><td>
	<img Src="../image/header/mnt-sp.gif" WIDTH="776" HEIGHT="55">
	</td></tr>
	<tr><td width="100%">&nbsp;</td></tr>
	<tr><td>
	<table width="750" border="0" cellspacing="0" cellpadding="0"> 
		<tr>
			<form action="../../<%= PORTAL_TOP_URL%>" method="post" id="form1" name="form1" target="_parent">
			<td width="15%" align="center">	
				<input type="image" src="../Image/button/top-go.gif" id="image1" name="image1" alt="TOPへ戻る" WIDTH="85">
			</td>
			</form>
			<td width="85%">&nbsp;</td>
		</tr>
	</table>
	<table width="750" border="0" cellspacing="0" cellpadding="0"> 
		<tr height="150px" valign="middle">
			<td align="center"><font color="red"><strong>
			入力された管理者企業コードは既に他企業(仕入先･メーカー)で使用されています。<br><br>別の管理者企業コードを指定してください。
			</strong></font></td>
		</tr>
		<tr>
			<form action="codehenkou.asp">
			<td align="center"><input type="image" src="../Image/button/modoru.gif" id="image1" name="image1" alt="前画面へ戻る" WIDTH="85"></td>
			<!-- 検索条件 -->
			<input type="hidden" name="hidEigyoTanto" value="<%=Request("hidEigyoTanto")%>">
			<input type="hidden" name="hidKeyword" value="<%=Request("hidKeyword")%>">
			<input type="hidden" name="hidSKigyo" value="<%=Request("hidSKigyo")%>">
			<input type="hidden" name="hidSTenpo" value="<%=Request("hidSTenpo")%>">
			<input type="hidden" name="hidHyojiTaisyo" value="<%=Request("hidHyojiTaisyo")%>">
			<input type="hidden" name="hidSSentaku" value="<%=Request("hidSSentaku")%>">
			<input type="hidden" name="hidKensakuJoken" value="<%=Request("hidKensakuJoken")%>">
			<input type="hidden" name="hidSuperUser" value="<%=Request("hidSuperUser")%>">
			<input type="hidden" name="hidSQL1" value="<%=Request("hidSQL1")%>">
			<input type="hidden" name="hidSQL2" value="<%=Request("hidSQL2")%>">
			</form>
		</tr>
	</table>
	</tr></td>

<% end if %>
</body>
</html>
<%
End Sub
%>

<%
Sub asErrorHTML(apintError)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/04/16 版数を001とする by 土井
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "error.asp?errorCd=<% = apintError %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();">
	</body>
<%
End Sub
%>


