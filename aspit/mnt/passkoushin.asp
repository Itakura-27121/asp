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
<!--#INCLUDE FILE="../top/common.asp"-->
<%
'************************************************************************
'*  ファイル名　  : passkoushin.asp
'*  機能概要　　　: 会員様パスワード変更
'*  備考　　　　　: 
'*  更新履歴　　  : 2009/04/16 Rev 9.4.16 新規作成  by 土井
'*          　　  : 2009/04/16 Rev 9.4.16 Passchk変更  by Seike
'*　　　　　　　　: 2010/11/08 Rev 10.11.8 お客様情報メンテナンス機能追加 by 神田
'*　　　　　　　　: 2011/01/26 Rev 11.1.26 iPad/iPhone対応,利用者がSVR時の対応を追加  by 神田
'*　　　　　　　　: 2016/05/25 Rev 16.5.25 脆弱性対応 by 八太
'*                : Rev 18.7.23  No.18_014 ポータル機能強化 ポータルURLを定数に置換 by 鈴木
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = PORTAL_STYLESHEET %>">
<title>会員情報</title>
</head>

<%
Dim agstrKigyoCD	'ﾛｸﾞｲﾝ企業CD
Dim agstrUserID		'ﾛｸﾞｲﾝﾕｰｻﾞID
Dim agstrTenpoCD	'ﾛｸﾞｲﾝ店舗CD
Dim agstrUserData()	'ﾕｰｻﾞｰﾃﾞｰﾀ

Dim agstrPassfalseflg
Dim xsql
Dim xPass

	agstrKigyoCD = SESSION("ComCD")
	agstrUserID = SESSION("LogonID")
	agstrTenpoCD = Session("BrcCD")
	call asMain()

    'データベース接続解除
	call cfCloseDatabase
	
Sub asMain()

	'セッションチェック
	If Not cfPortalSessionChk Then Exit Sub

	'データベース接続
	if not cfConnectDatabase then 
		call csOutputLogTxt(err.number, "asMain(passkoushin.asp):データベース接続エラー " &  err.Description, "Error","MNT")
		call asErrorHTML(99)
		exit sub
	end if
		
	select case Request("hidPhase")	
	case "kakunin"		'確認画面
		'確認画面表示
		xsql="select ﾊﾟｽﾜｰﾄﾞ from M_ﾕｰｻﾞ where 企業CD=" & agstrKigyoCD & " AND ﾕｰｻﾞID='" & agstrUserID & "'"

		select case cfGetSearchData(xsql,xPass,false)
		case SQL_NG
				Call csOutputLogTxt(err.number, "asMain(passkoushin.asp):" & err.Description & "【SQL】" & xSql, "Error","MNT")
				exit sub
		end select
		if not Trim(xPass) =Trim(Request("hidOldPass")) then
			agstrPassfalseflg=1
			if not afGetUserData then exit sub
			call asHTML()
		else
			call asKakuninHTML()
		end if
		

		
	case "update"		'ﾕｰｻﾞﾊﾟｽﾜｰﾄﾞ変更
		'ﾕｰｻﾞﾃﾞｰﾀ更新
		'Passwordﾁｪｯｸ
		'call asPasschk
		if not afUpdUserData then exit sub
		'結果画面表示
		call asKekkaHTML()

	case else		'ﾕｰｻﾞ情報表示(初期)
		'ユーザ情報取得
		if not afGetUserData then exit sub
		'検索画面表示
		call asHTML()
	
	end select

End Sub
%>
	
<%
Function afGetUserData()
'************************************************************************
'*  関数名　　: Function afGetUserData() 
'*  版数　　　: 001
'*  機能概要　: 選択されたユーザ情報取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/04/16 Ver 001 版数を001とする  by 土井
'*　　　　　　: 2010/11/08 Rev 10.11.8 お客様情報更新を追加　by 神田
'************************************************************************
Dim xSql
Dim xTemp
Dim xCnt
Dim xTblName
	
	afGetUserData = false
	
	xSql = "SELECT 利用者区分,企業名称,店舗CD,店舗名称,ﾕｰｻﾞ名,ﾊﾟｽﾜｰﾄﾞ,ﾒｰﾙｱﾄﾞﾚｽ,更新日付 "
'add sta Rev 10.11.8
	xSql = xSql & ",IsNull(お客様情報更新,0) As お客様情報更新 "
'add end Rev 10.11.8
	xSql = xSql & "FROM M_ユーザ "
	xSql = xSql & "WHERE 企業CD=" & agstrKigyoCD & " AND ﾕｰｻﾞID='" & agstrUserID & "'"
	
	select case cfMkArraySearchData(xSql,xCnt,agstrUserData,false)
	case SQL_NG
	'エラー
		Call csOutputLogTxt(err.number, "afGetUserData(passkoushin.asp):" & err.Description & "【SQL】" & xSql, "Error","MNT")
		call asErrorHTML(99)
		exit function
	case SQL_DATA_NONE
	'データ無し
		call asErrorHTML(2)
		exit function
	end select

	afGetUserData = true

End Function
%>

<%
Function afUpdUserData()
'************************************************************************
'*  関数名　　: Function afUpdUserData() 
'*  版数　　　: 001
'*  機能概要　: ユーザ更新処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/04/16 Ver 001 版数を001とする  by 土井
'************************************************************************
Dim xSql
	
	afUpdUserData = false

	'on error resume next
	objConn.BeginTrans
	
	'M_ユーザまたはM_利用停止ﾕｰｻﾞへ更新
	xSql = "UPDATE M_ユーザ SET ﾊﾟｽﾜｰﾄﾞ = '" & Request("hidNewPass") & "'"
	xSql = xSql & ", 更新日付 = '" & Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss") & "' "
	xSql = xSql & "WHERE ﾕｰｻﾞID = '" & agstrUserID & "' AND 企業CD = " & agstrKigyoCD	
	objConn.execute xSql
	
	if err<>0 then
		objConn.RollbackTrans
		Call csOutputLogTxt(err.number, "afUpdUserData(passkoushin.asp):" & err.Description & "【SQL】" & xSql, "Error","MNT")
		call asErrorHTML(12)
		exit function
	end if
	
	'M_ユーザ権限の更新日付を更新
	xSql = "UPDATE M_ユーザ権限 SET 更新日付 = '" & Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss") & "' "
	xSql = xSql & "WHERE ﾕｰｻﾞID = '" & agstrUserID & "' AND 企業CD = " & agstrKigyoCD
	'追加？
	xSql = xSql & "AND ﾊﾟｽﾜｰﾄﾞ区分 = 0 "
	'
	objConn.execute xSql
	if err<>0 then
		objConn.RollbackTrans
		Call csOutputLogTxt(err.number, "afUpdUserData(passkoushin.asp):" & err.Description & "【SQL】" & xSql, "Error","MNT")
		call asErrorHTML(12)
		exit function
	end if
	
	objConn.CommitTrans
	
	call afSendPwChangeMail(agstrKigyoCD,agstrTenpoCD,agstrUserID)

	afUpdUserData = true

End Function
%>

<%
Sub asHTML()
'************************************************************************
'*  関数名　　: asHTML() 
'*  版数　　　: 001
'*  機能概要　: ユーザ情報表示
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/04/16 Ver 001 版数を001とする  by 土井
'*  　　　　　: 2009/09/01 Rev 9.9.1 　　 項目追加  by Seike
'*　　　　　　: 2011/01/26 Rev 11.1.26 利用者がSVR時の対応　by 神田
'************************************************************************
%>
<script language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

function afPassChk(strOldPass)
{
	moto = document.frmPass.newpass.value
	moto = new String(moto)
	len = moto.length
	result = moto.search(/[^0-9a-zA-Z]/)
	//旧パスワード入力チェック
	if (strOldPass.value == '') {
		alert('旧パスワードを入力してください。')
		strOldPass.focus();
		return false;
	}
	
	//新パスワード入力チェック
	if (len < 6 || len > 8) {
		alert('パスワードは半角英数6～8文字で入力してください。')
		document.frmPass.newpass.focus();
		return false;
	}
	if (result >= 0) {
		alert('パスワードは半角英数6～8文字で入力してください。')
		document.frmPass.newpass.focus();
		return false;
	}
	if (document.frmPass.newpass.value != document.frmPass.newpass2.value) {
		alert('新パスワードが一致していません。')
		document.frmPass.newpass2.focus();
		return false;	
	}
	
	//入力値セット
	document.frmPass.hidOldPass.value = document.frmPass.oldpass.value
	document.frmPass.hidNewPass.value = document.frmPass.newpass.value
	document.frmPass.hidNewPass2.value = document.frmPass.newpass2.value
	document.frmPass.hidPhase.value = 'kakunin'
	
	return true;
}

//add sta Rev 10.11.8
//お客様情報ﾒﾝﾃﾅﾝｽ画面Close
function asjSubWinClose(){
	if(window.subWin){
		window.subWin.close();
	}
}
//お客様情報ﾒﾝﾃﾅﾝｽ画面Open
function asOpenWinToukousaki(jUserDataFlg)
{
	var jUrl;
	var jOpt;
	
	jUrl = "pop_default.asp";
	jUrl = jUrl + "?hidUserDataFlg=" + jUserDataFlg
	
	jOpt = "toolbar=no,width=800,height=680,menubar=no,scrollbars=no,status=no,location=no,resizable=yes"
	
    subWin = window.open(jUrl,"subWin",jOpt);
}
//add end Rev 10.11.8

//-->
</script>

<body style="margin:0px;" onunload="asjSubWinClose();">
<!-- 処理ﾎﾞﾀﾝ -->
<table cellspacing="0" cellpadding="0" border="0" width="750">
	<tr><td>
	<img Src="../image/header/pwd-s.gif" WIDTH="776" HEIGHT="55">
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
			<form action="addressBook.asp" method="post" id="form1" name="form1" target="_parent">
				<td width="15%" align="center">	
					<input type="image" src="../Image/button/アドレス帳.gif" id="image1" name="image1" alt="アドレス帳" WIDTH="85">
				</td>
			</form>
			<td width="50%&quot;" align="right"><font color="purple">最終更新日&nbsp;：&nbsp;</font></td>
			<td width="20%" align="left">
			<% if agstrUserData(7,0)<>"" then %>
				<font color="purple"><%=format(agstrUserData(7,0),"yyyy年mm月dd日 hh時nn分")%></font>
			<% else %>
				&nbsp;
			<% end if %>
			</td>
		</tr>
	</table>
	</tr></td>
</table>
<br>
<table width="750px" cellspacing="8" border="0" align="left">
    <tr><td>
	<!-- 企業名 -->
	<table width="100%" cellspacing="0" border="0" align="center">
        <tr>
		<td width="27%" align="right"><img Src="../image/midashi/kigyou.gif" WIDTH="73" HEIGHT="17"></td>
		<td width="3%"></td>
        <td width="70%">(<%=agstrKigyoCD%>)&nbsp;<%=agstrUserData(1,0)%></td>
        </tr>
    </table>
    </td></tr>
    <% 
    '管理者区分に応じて処理
    select case cstr(agstrUserData(0,0))
    case CON_SIIRE		'取引先
    %>        
    <tr><td>
	<!-- 営業所名 -->
    <table width="100%" cellspacing="0" border="0" align="center">
        <tr>
        <td width="27%" align="right"><img Src="../image/midashi/eigyosho.gif" WIDTH="73" HEIGHT="17"></td>
        <td width="3%"></td>
        <% if agstrUserData(2,0) = "0" then %>
			<td width="70%">指定なし</td>                    
        <% else %>
	        <td width="70%">(<%=agstrUserData(2,0)%>)&nbsp;<%=agstrUserData(3,0)%></td>
		<% end if %>
        </tr>
    </table>
    </td></tr>
	<%
    case CON_HONBU, CON_TENPO	'本部、店舗
    %>
    <tr><td>
	<!-- 店舗名 -->
    <table width="100%" cellspacing="0" border="0" align="center">
		<tr>
        <td width="27%" align="right"><img Src="../image/midashi/tenpo.gif" WIDTH="73" HEIGHT="17"></td>
        <td width="3%"></td>
        <td width="70%">(<%=agstrUserData(2,0)%>)&nbsp;<%=agstrUserData(3,0)%></td>
        </tr>
    </table>
    </td></tr>
	<%
	case else
	end select
	%>
    <tr><td>
	<!-- 会員様コード -->
    <table width="100%" cellspacing="0" border="0" align="center">
		<tr>
        <td width="27%" align="right"><img Src="../image/midashi/kaiincd.gif" WIDTH="73" HEIGHT="17"></td>
        <td width="3%"></td>
        <td width="70%"><%=agstrUserID%></td>
        </tr>
    </table>
    </td></tr>
    <tr><td>
	<!-- ユーザ名称 -->
    <table width="100%" cellspacing="0" border="0" align="center">
		<tr>
        <td width="27%" align="right"><img Src="../image/midashi/user_name.gif" WIDTH="73" HEIGHT="17"></td>
        <td width="3%"></td>
<!--chg sta Rev 10.11.8-->
	<%If agstrUserData(8,0) = "0" Or cstr(agstrUserData(0,0)) = CON_SV Then%>
        <td width="70%"><%=agstrUserData(4,0)%></td>
	<%Else%>
        <td width="40%"><%=agstrUserData(4,0)%></td>
	<!--お客様情報更新-->	
		<td width="30%">
			<form onsubmit="return false;">
			<input type="image" src="../Image/button/CustomerInfoButton.gif" name="imgCustomerInfo" value="お客様情報更新" onclick="asjSubWinClose();asOpenWinToukousaki(<%=agstrUserData(8,0)%>);" WIDTH="120" HEIGHT="27">
			</form>
		</td>
	<%End If%>
<!--chg end Rev 10.11.8-->
        </tr>
    </table>
    </td></tr>
    <tr><td>
	<!-- E-mail -->
	<table width="100%" cellspacing="0" border="0" align="center">
        <tr>
        <td width="27%" align="right"><img Src="../image/midashi/E-mail.gif" WIDTH="73" HEIGHT="17"></td>
        <td width="3%"></td>
		<td width="70%"><%=agstrUserData(6,0)%></td>
        </tr>
    </table>
    </td></tr>
    <tr><td>
	<table border="0" width="70%" align="center">
		<tr><td><hr></td></tr>
	</table>
    </td></tr>
    <tr><td>
    
<form name="frmPass" action="passkoushin.asp" method="post" target="_self" onsubmit="return false;">
    
	<table border="0" width="70%" align="center" cellspacing="0">
		<%if agstrpassfalseflg=1 then%>
			<tr><td align="center"><font color="red"><strong>旧パスワードを正しく入力してください。</strong></font></td></tr>
			<!--		<%elseif agstrpassfalseflg=2 then%>			<tr><td align="center"><font color="red"><strong>新パスワードが一致していません。</strong></font></td></tr>		<%elseif agstrpassfalseflg=3 then%>			<tr><td align="center"><font color="red"><strong>パスワードは半角英数6～8文字で入力してください。</strong></font></td></tr>			-->
		<%else%>
			<tr><td align="center"><strong>新しいパスワードを設定することが出来ます。</strong></td></tr>
		<%end if%>		
		<tr><td height="10"></td></tr>
	</table>
    </td></tr>

	<tr><td>
	<table width="750" border="0" cellspacing="0" cellpadding="0"> 
		<tr><td align="center">
            <input type="image" src="../Image/button/kakunin.gif" name="kakunin" value="内容確認" onclick="if(afPassChk(document.frmPass.oldpass)==true){document.frmPass.submit();}" WIDTH="85" HEIGHT="27">
		</td></tr>
	</table>
	</tr></td>
	<!-- 旧パスワード -->
	<tr><td>
    <table width="60%" cellspacing="0" border="0" align="center">
		<tr>
        <td width="50%" align="right"><img Src="../image/midashi/password-old.gif" WIDTH="73" HEIGHT="17"></td>
        <td width="5%"></td>
        <td width="45%">
        <input type="password" name="oldpass" value="<%=Request("hidOldPass")%>" size="10" maxlength="8">
        <img src="../image/mark/Hs-8pt.gif" WIDTH="30" HEIGHT="15"></td>
        </tr>
    </table>
    </td></tr>
	<!-- 新パスワード -->
	<tr><td>
    <table width="60%" cellspacing="0" border="0" align="center">
		<tr>
        <td width="50%" align="right"><img Src="../image/midashi/password-new1.gif" WIDTH="73" HEIGHT="17"></td>
        <td width="5%"></td>
        <td width="45%"><input type="password" name="newpass" value="<%=Request("hidNewPass")%>" size="10" maxlength="8">
        <img src="../image/mark/Hs-8pt.gif" WIDTH="30" HEIGHT="15"></td>
        </tr>
    </table>
    </td></tr>
	<!-- 新パスワード(再入力) -->
	<tr><td>
    <table width="60%" cellspacing="0" border="0" align="center">
		<tr>
        <td width="50%" align="right"><img Src="../image/midashi/password-new2.gif" WIDTH="73" HEIGHT="17"></td>
        <td width="5%"></td>
        <td width="45%"><input type="password" name="newpass2" value="<%=Request("hidNewPass2")%>" size="10" maxlength="8">
        <img src="../image/mark/Hs-8pt.gif" WIDTH="30" HEIGHT="15"></td>
        </tr>
    </table>
    </td></tr>
	<tr><td>
	<!-- パスワード説明 -->
    <table width="100%" cellspacing="3" border="0" align="center">
		<tr><td width="23%"></td><td>＜注意＞</td></tr>
		<tr>
		<td width="23%"></td>
        <td width="57%">パスワードは<strong>半角英数字6～8文字</strong>で入力してください。<br>
						数字(0～9)および大文字と小文字のアルファベット(A～Z および a～z)は使用できますが、<strong>スペース、記号は使用できません。</strong><br>
						ほかのユーザに推測されにくいパスワードにしてください。
        </td>
		<td></td>
        </tr>
    </table>
    </td></tr>
	<tr><td>
	<table width="750" border="0" cellspacing="0" cellpadding="0"> 
		<tr><td align="center">
            <input type="image" src="../Image/button/kakunin.gif" name="kakunin" value="内容確認" onclick="if(afPassChk(document.frmPass.oldpass)==true){document.frmPass.submit();}" WIDTH="85" HEIGHT="27">
		</td></tr>
	</table>
	</tr></td>

	<input type="hidden" name="hidOldPass">
	<input type="hidden" name="hidNewPass">
	<input type="hidden" name="hidNewPass2">
	<input type="hidden" name="hidPhase">
</form>


</table>
<!--
<form name="frmPass" action="passkoushin.asp" method="post" target>
	<input type="hidden" name="hidOldPass">
	<input type="hidden" name="hidNewPass">
	<input type="hidden" name="hidNewPass2">
	<input type="hidden" name="hidPhase">
</form>
-->

</body>
</html>
<%
End Sub
%>

<%
Sub asKakuninHTML()
'************************************************************************
'*  関数名　　: asKakuninHTML() 
'*  版数　　　: 001
'*  機能概要　: ユーザ情報表示(確認画面)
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
<!-- 処理ﾎﾞﾀﾝ -->
<table cellspacing="0" cellpadding="0" border="0" width="750">
	<tr><td>
	<img Src="../image/header/ALL-KN.gif" WIDTH="776" HEIGHT="55">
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
			<td>&nbsp;</td>
		</tr>
	</table>
	<table width="750" border="0" cellspacing="15" cellpadding="0">
		<tr><td></td></tr> 
	</table>
	<table width="750" border="0" cellspacing="15" cellpadding="0"> 
		<tr>
			<td align="right" width="50%">
	            <input type="image" src="../Image/button/kakiko.gif" name="Send" value="書き込む" Onclick="frmUpdate.submit();" WIDTH="85" HEIGHT="27">&nbsp;
			</td>
			<td align="left" width="50%">				
	            <input type="image" src="../Image/button/modoru.gif" name="Return" value="戻る" onclick="frmBack.submit();" WIDTH="85" HEIGHT="27">
			</td>
		</tr>
	</table>
	</tr></td>
</table>

<% 'Rev16.05.25にて、平文はすべてNGとするため、変更後は確認のメッセージのみに変更' %>
<table width="750px" cellspacing="10" border="0" style="text-align:center">
	<tr><td style="align-content:center">
        <span>パスワードを変更します。よろしいですか？</span>
    </td></tr>
</table>
<!-- 書き込み -->
<form action="passkoushin.asp" method="post" name="frmUpdate" target="_self">
    <input type="hidden" name="hidNewPass" value="<%=Request("hidNewPass")%>">
    <input type="hidden" name="hidPhase" value="update">
</form>
<!-- 戻る -->
<form action="passkoushin.asp" method="post" name="frmBack" target="_self">
    <input type="hidden" name="hidNewPass" value="<%=Request("hidNewPass")%>">
    <input type="hidden" name="hidOldPass" value="<%=Request("hidOldPass")%>">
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
			<td align="center">修正が完了しました。</td>
		</tr>
	</table>
	</tr></td>
</table>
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

