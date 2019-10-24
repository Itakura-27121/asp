<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 12.2.16 pop_pwhenkou.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../portal/common/include.asp"-->
<!--#INCLUDE FILE="../top/common.asp"-->
<!--#INCLUDE FILE="../food/common/multidevice.asp"-->
<%
'************************************************************************
'*  ファイル名  : pop_pwhenkou.asp
'*  機能概要    : パスワード変更画面をポップアップ表示する
'*  備考        : 
'*  更新履歴    : Rev 9.8.28   新規作成（ポータル再作成） by 大庭
'*              : Rev 11.1.26  iPad/iPhone対応 by 神田
'*              : Rev 11.8.9   Android端末対応(Includeするﾌｧｲﾙをcommon_t以下に変更) by 神田
'*              : Rev 12.2.16 文言を修正 by 鈴木
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<%If Not cfEqDeviceType(G_CON_DEVICE_PC) Then
  'ﾀﾌﾞﾚｯﾄ・ｽﾏｰﾄﾌｫﾝ端末%>
<meta name="viewport" content="width=450px;">
<%End If%>
<title>パスワード変更</title>
<link rel="StyleSheet" type="text/css" href="<%=PORTAL_STYLESHEET%>">
</head>
<%

Dim apPhase

CONST CON_BackColor="#FFFFC8"
CONST CON_FieldColor="#FFFFA4"
CONST CON_TitleColor="#F97C00"
	
	
	call asMain

sub asMain
'************************************************************************
'*  関数名      : Sub asMain()
'*  機能概要    : メイン
'*  引数        : なし
'*  備考        :
'*  更新履歴    : Rev 9.8.28   新規作成（ポータル再作成） by 大庭
'************************************************************************

	'セッションチェック
	If Not cfPortalSessionChk() Then Exit Sub
	
	apPhase = trim(request("hidPhase"))

	if apPhase <> "1" then
		'初期画面表示		
		call asEditHtml(0)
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

sub asEditHTML(vErrFlg)
'************************************************************************
'*  関数名      : Sub asEditHTML()
'*  機能概要    : 画面表示
'*  引数        : ByVal vErrFlg : エラーフラグ(IN)
'*  備考        :
'*  更新履歴    : Rev 9.8.28   新規作成（ポータル再作成） by 大庭
'*              : Rev 11.5.18  連絡先未登録ﾒｯｾｰｼﾞ表示処理追加 by 池松
'************************************************************************
Dim xMsg
Dim xTblWidth

	select case vErrFlg 
	case 0 
		xMsg = "パスワードの有効期限が過ぎています。パスワードを変更してください。" 
	case 1
		xMsg = "現在のパスワードが間違っています。再度入力してください。"
	case else
		xMsg = "パスワードの更新処理に失敗しました。パスワードを変更してください。" 
	end select

%>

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

<body onload="frmPassWd.txtPwNow.focus();frmPassWd.hidPwLoadFlg.value=1" bgcolor="<%=CON_BackColor%>" >
<form name="frmPassWd" action="pop_pwhenkou.asp" method="post" target="_self" onsubmit="return false;">
<table width="100%" ALIGN="center">
<tr><td>
	<table width="100%" align="left"><tr><td align="left">
		<font color="red"><b><%=xMsg%></b></font>
	</table>
</td></tr>
<tr><td>
	<table width="100%" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1">
		<tr height="30">
			<td bgcolor="<%=CON_TitleColor%>" width="30%" nowrap>
				<font color="white"><b>&nbsp;会員様コード</b></font>
			</td>
			<td bgcolor="<%=CON_FieldColor%>" nowrap>
				&nbsp;<% = Session("LogonID") %>
			</td>
		</tr>
		<tr>
			<td bgcolor="<%=CON_TitleColor%>" width="30%" nowrap>
				<font color="white"><b>&nbsp;旧パスワード</b></font>
			</td>
			<td bgcolor="<%=CON_FieldColor%>" nowrap>
				<input type="password" style="width:100%;" name="txtPwNow" maxlength="8">
			</td>
		</tr>
		<tr>
			<td bgcolor="<%=CON_TitleColor%>" width="30%" nowrap>
				<font color="white"><b>&nbsp;新パスワード</b></font>
			</td>
			<td bgcolor="<%=CON_FieldColor%>" nowrap>
				<input type="password" style="width:100%;" name="txtPwNew" maxlength="8">
			</td>
		</tr>
		<tr>
			<td bgcolor="<%=CON_TitleColor%>" width="30%" nowrap>
				<font color="white"><b>&nbsp;新パスワード（確認）</b></font>
			</td>
			<td bgcolor="<%=CON_FieldColor%>" nowrap>
				<input type="password" style="width:100%;" name="txtPwNewRe" maxlength="8">
			</td>
		</tr>
	</table>
	<table width="90%" ALIGN="center" height="50px">
		<tr align="center"><td width="50%">	
			<img src="../Image/button/close.gif" name="close" alt="閉じる"  style="cursor: pointer"
			 onclick="window.close();" WIDTH="85" HEIGHT="27">	
		</td>
		<td width="50%">	
			<img src="../Image/button/passwordsettei.gif" ALT="パスワード設定" name="chgPw"  style="cursor: pointer"
			 onclick="asjChgPw();" WIDTH="85" HEIGHT="27">	
		</td></tr>
	</table>
</td></tr>
</table>
	<input type="hidden" name="hidPhase">
	<input type="hidden" name="hidPwLoadFlg">
</form>
</body>
</html>
<%
end sub


sub asUpdPw()
'************************************************************************
'*  関数名      : Sub asUpdPw()
'*  機能概要    : パスワード変更処理
'*  引数        : なし
'*  備考        :
'*  更新履歴    : Rev 7.8.31   新規作成  by 大庭 
'************************************************************************
Dim xSql
Dim xSysDate
Dim xCnt
Dim xPwNow

on error resume next

	xSysDate = cfSetDatetime

	'現ﾊﾟｽﾜｰﾄﾞをM_ﾕｰｻﾞより取得
	xSql = "select ﾊﾟｽﾜｰﾄﾞ from M_ユーザ "
	xSql = xSql & " where 企業CD = " & Session("ComCd") 
	xSql = xSql & " and ﾕｰｻﾞID = '" &  trim(Session("LogonID")) & "'"
	
	select case  cfGetSearchData(xSql,xPwNow,false)
	case SQL_DATA_NONE 'データ無し
		call asEditHTML(1)
		exit sub		
	case SQL_NG		   '異常終了
		call csOutputLogTxt(err.number, "asUpdPw(subwin_pw.asp):" & err.Description & "【SQL】" & xSql, "Error","menu")
		call asEditHTML(99)
		exit sub	
	end select

	'現ﾊﾟｽﾜｰﾄﾞ入力チェック
	if trim(xPwNow) <> trim(request("txtPwNow")) then
		call asEditHTML(1)
		exit sub
	end if
	
	'M_ﾕｰｻﾞ更新
	xSql = "update M_ユーザ set "
	xSql = xSql & " ﾊﾟｽﾜｰﾄﾞ='" & request("txtPwNew") & "', "
	xSql = xSql & " 更新日付 ='" & xSysDate & "'"
	xSql = xSql & " where 企業CD = " & Session("ComCd") 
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
		call asEditHTML(99)
		exit sub
	end if

	'M_ﾕｰｻﾞ権限更新
	xSql = "update M_ﾕｰｻﾞ権限 set "
	xSql = xSql & " 更新日付 ='" & xSysDate & "'"
	xSql = xSql & " where 企業CD = " & Session("ComCd") 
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
		call asEditHTML(99)
		exit sub
	end if
	
	'メール送信
	if afSendPwChangeMail(Session("ComCd"),Session("BrcCd"),trim(Session("LogonID"))) = false then
		objConn.RollbackTrans
		call cfCloseDatabase
		call asEditHTML(99)
	end if

	'ｺﾐｯﾄ
	objConn.CommitTrans		

	'データベース接続解除
	call cfCloseDatabase
	'完了HTML
	call asDisplayMsg(0)

end sub



Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名      : Sub asDisplayMsg()
'*  機能概要    : ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数        : ByVal apintMsgCd : ﾒｯｾｰｼﾞCD(IN)
'*  備考        :
'*  更新履歴    : Rev 7.8.31   新規作成  by 大庭
'************************************************************************
Dim apstrMsg	'ﾒｯｾｰｼﾞ

	If apintMsgCd = 0 Then
		If Not cfEqDeviceType(G_CON_DEVICE_PC) Then
		'ﾀﾌﾞﾚｯﾄ・ｽﾏｰﾄﾌｫﾝ端末
			apstrMsg = "パスワードを変更しました<br><br>同じ会員様コードをご利用の方へ、<br>新パスワードをご連絡ください"
		Else
			apstrMsg = "パスワードを変更しました<br><br>同じ会員様コードをご利用の方へ、新パスワードをご連絡ください"
		End If
	End If

%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<%If Not cfEqDeviceType(G_CON_DEVICE_PC) Then
  'ﾀﾌﾞﾚｯﾄ・ｽﾏｰﾄﾌｫﾝ端末%>
<meta name="viewport" content="width=450px;">
<%End If%>
<link rel="StyleSheet" type="text/css" href="ss_menu.css">
</head>
<body bgcolor="<%=CON_BackColor%>" onunload="if (window.opener!=undefined){window.opener.subWinPw=null;window.opener.location.reload(true);}">
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="70%" width="100%">
	<tr align="center" height="50%" valign="bottom">
		<td NOWRAP align="center">
			<center>
			<font color="red"><strong><%=apstrMsg%></strong></font></center>
		</td>
	</tr>
		<tr align="center">
		<td NOWRAP align="center">
			<img src="../Image/button/close.gif" name="close" alt="閉じる"  style="cursor: pointer"
			 onclick="window.close();" WIDTH="85" HEIGHT="27">	
		</td>
	</tr>
	</table>
<form name="frmBack" action="pop_pwhenkou.asp" method="post" target="_self">
	<input type="hidden" name="hidPhase">
</form>	
</body>
	
</html>
<% 
End Sub
%>
