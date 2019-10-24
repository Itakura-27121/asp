<%@ Language=VBScript %>
<% Option Explicit 
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<%
'************************************************************************
'*  ファイル名　  : list.asp
'*  版数　　　　　: 001
'*  機能概要　　　: リスト表示
'*  備考　　　　　:
'*  更新履歴　　　: 2002/02/08 Ver 001 版数を001とする  by みやぎ
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GL_STYLESHEET %>">
<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
	function afChk(){
	if ((frmList.chkMenu.checked==true) || (frmList.chkSyokuzai.checked==true)){
		return true;}
		else{
		alert("処理が選択されていません");
		return false;
		}	
	}
-->
</script>	
<%
Dim agintError
Dim aglngKigyoCD
Dim agintTenpoCD
Dim agintPhase
Dim agstrSQL
Dim agstrMenuYMD
Dim agstrSyokuzaiYMD
Dim agstrZenkaiMYMD
Dim agstrZenkaiSYMD
Dim agstrMail
Dim agchkMenu
Dim agchkSyokuzai
Dim agbtnExe
Dim agchkMedis
Dim agchkSydis
Dim agstrMeta
Dim agstrMsg
Dim agstrForeColorM
Dim agstrBackColorM
Dim agstrForeColorS
Dim agstrBackColorS
Dim agintSyoriFlgM			'処理中フラグ 0:処理中1:終了
Dim agintSyoriFlgS
Dim agstrKekkaM
Dim agstrKekkaS
Dim agstrChkM
Dim agstrChkS

	call asMain
	
Sub asMain
'************************************************************************
'*  関数名　　: asMain 
'*  版数　　　: 001
'*  機能概要　: メイン
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: 
'*  更新履歴　: 2002/02/08 Ver 001 版数を001とする  by みやぎ
'************************************************************************
Dim apstrResult
	'セッションチェック
	if not cfSessionChk then exit sub
	
	aglngKigyoCD = Session("Wk_Comcd")
	agintTenpoCD = request("selTenpo")
	
	agintPhase = request("hidPhase")	'フェイズ0:検索1:実行2:結果)
	agstrChkM = request("chkMenu")
	agstrChkS = request("chkSyokuzai")
	agstrMenuYMD = request("hidMenuYMD")
	agstrSyokuzaiYMD = request("hidSyokuzaiYMD")
	
	'---初期化---
	agchkSyokuzai = ""
	agchkMenu = ""
	agbtnExe = ""
	agstrMeta = ""
	agchkMedis = ""
	agchkSYdis = ""
	agstrForeColorM = "black"
	agstrBackColorM = GL_TABLE_FIELD
	agstrForeColorS = "black"
	agstrBackColorS = GL_TABLE_FIELD
	'------------
	
	'処理中かどうか？
	if afChkSyori = false then 
		call asDisplayMsg(99)
		exit sub
	end if
	
	select case agintPhase
	case 0
		apstrResult = afGetZenkai
		call asSetMarquee
	case 1
		apstrResult = afUpdate
		call asSetMarquee
	end select
	
	if apstrResult = false then
		call asDisplayMsg(aginterror)
		exit sub
	end if
	
	
	call asHTML
	
end sub
%>
<%
function afChkSyori
'************************************************************************
'*  関数名　　: afChkSyori 
'*  版数　　　: 001
'*  機能概要　: 処理中かどうか確認
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: 
'*  更新履歴　: 2002/02/08 Ver 001 版数を001とする  by みやぎ
'*********************************************************************
Dim apFlg()
Dim apFlg2()
Dim apCnt

	afChkSyori = false
	
	agstrSQl = "select 処理中フラグ,結果CD from H_曜日別ﾒﾆｭｰ出数管理F where 企業CD = " & aglngKigyoCD
	agstrSQl = agstrSQL & " and 店舗CD = " & agintTenpoCD	
	select case cfMkArraySearchData(agstrSQL,apCnt,apFlg,True)
	case SQL_DATA_NONE
		redim preserve apFLG(1,0)
		apFlg(0,0) = 0
		apFlg(1,0) = 90
	case SQL_NG
		exit function
	end select
	agintSyoriFlgM = cint(apFlg(0,0))
	select case cint(apFlg(1,0))
	case 0
		agstrKekkaM = "正常終了"
	case 10
		agstrKekkaM = "未処理のデータがあります。メールを確認下さい"
		agstrForeColorM = "red"
	case 20
		agstrKekkaM = "データベースエラーにより処理中止"
		agstrForeColorM = "red"
	case 90
		agstrKekkaM = ""
	end select
	agstrZenkaiMYMD = agstrKekkaM
	
	agstrSQl = "select 処理中フラグ,結果CD from H_曜日別食材出数管理F where 企業CD = " & aglngKigyoCD
	agstrSQl = agstrSQL & " and 店舗CD = " & agintTenpoCD	
	select case cfMkArraySearchData(agstrSQL,apCnt,apFlg2,True)
	case SQL_DATA_NONE
		redim preserve apFlg2(1,0)
		apFlg2(0,0) = 0
		apFlg2(1,0) = 90
	case SQL_NG
		exit function
	end select
	agintSyoriFlgS = cint(apFlg2(0,0))
	select case cint(apFlg2(1,0))
	case 0
		agstrKekkaS = "正常終了"
	case 10
		agstrKekkaS = "未処理のデータがあります。メールを確認下さい"
		agstrForeColorS = "red"
	case 20
		agstrKekkaS = "データベースエラーにより処理中止"
		agstrForeColorS = "red"
	case 90
		agstrKekkaS = ""
	end select
	agstrZenkaiSYMD = agstrKekkaS
	
	if agintSyoriFlgM = 1 then 
		agstrChkM = "on"
	end if 
	if agintSyoriFlgS = 1 then 
		agstrChkS = "on" 
	end if
	
	afChkSyori =true
	
end function
%>
<%
function afGetZenkai
'************************************************************************
'*  関数名　　: afGetZenkai 
'*  版数　　　: 001
'*  機能概要　: 前回処理日取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: 
'*  更新履歴　: 2002/02/08 Ver 001 版数を001とする  by みやぎ
'*********************************************************************

	afGetZenkai = false

	agstrSQL = "select max(更新日付) from H_曜日別ﾒﾆｭｰ出数F where 企業CD = " & aglngKigyoCD & " and 店舗CD = " & agintTenpoCD
	select case cfGetSearchData(agstrSQL,agstrMenuYMD,True)
	case SQL_NG
		agintError = 99
		exit function
	end select
	
	if isnull(agstrMenuYMD) = true then
		agstrMenuYMD = "前回処理無し" & "　" & cstr(agstrZenkaiMYMD)
	else
		agstrMenuYMD = "前回処理日 " & cstr(format(agstrMenuYMD,"yyyy/mm/dd")) & "　" & cstr(agstrZenkaiMYMD)
	end if
	
	agstrSQL = "select max(更新日付) from H_曜日別食材出数F where 企業CD = " & aglngKigyoCD & " and 店舗CD = " & agintTenpoCD
	select case cfGetSearchData(agstrSQL,agstrSyokuzaiYMD,True)
	case SQL_NG
		agintError = 99
		exit function
	end select
	
	if isnull(agstrSyokuzaiYMD) = true then
		agstrSyokuzaiYMD = "前回処理無し" & "　" & cstr(agstrZenkaiSYMD)
	else
		agstrSyokuzaiYMD = "前回処理日 " & cstr(format(agstrSyokuzaiYMD,"yyyy/mm/dd")) & "　" & cstr(agstrZenkaiSYMD)
	end if
		
	afGetZenkai = true
	
end function
%>

<%
Sub asHTML
'************************************************************************
'*  関数名　　: asHTML 
'*  版数　　　: 001
'*  機能概要　: HTML作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: 
'*  更新履歴　: 2002/02/08 Ver 001 版数を001とする  by みやぎ
'*********************************************************************
%>
	<body><%=agstrMeta%>
		<table width="100%" height="100%">
		<tr>
			<td valign="middle">
			<form name="frmList" method="post" action="list.asp" target="fraList">
			<center><font color=blue><%=agstrMsg%></font>
			<table width="80%" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = GL_TABLE_BORDERCOLOR %>" bordercolordark="<% = GL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GL_TABLE_BORDERCOLORLIGHT %>">
			<tr>
				<td nowrap width="10%" rowspan="2" bgcolor="<% = GL_TABLE_TITLE %>">
					<font color="white">処理指示</font>
				</td>
				<td nowrap width="20%" height="20px" bgcolor="<% = GL_TABLE_FIELD %>">
					<font color="black">曜日別メニュー出数計算</font>
				</td>
				<td nowrap width="50%" height="20px" bgcolor="<% = agstrBackColorM %>">
					<font color="<%=agstrForeColorM%>"><%=agstrMenuYMD%></font>
				</td>
				<td nowrap width="10%" align="center" height="20px" bgcolor="<% = GL_TABLE_FIELD %>">
					<input type="checkbox" <%=agchkMenu%> name="chkMenu"  <%=agchkMedis%>>
				</td>
				<td nowrap width="10%" align="center" rowspan="2" height="20px" bgcolor="<% = GL_TABLE_FIELD %>">
					<input type="button" name="btnExe" value="実行" onclick="if (afChk()){document.frmList.submit();}" <%=agbtnExe%>>
				</td>
			</tr>
			<tr>
				<td nowrap width="20%" height="20px" bgcolor="<% = GL_TABLE_FIELD %>">
					<font color="black">曜日別食材出数計算</font>
				</td>
				<td nowrap width="50%" height="20px" bgcolor="<% = agstrBackColorS %>">
					<font color="<%=agstrForeColorS%>"><%=agstrSyokuzaiYMD%></font>
				</td>
				<td nowrap width="10%" align="center" height="20px" bgcolor="<% = GL_TABLE_FIELD %>">
					<input type="checkbox" <%=agchkSyokuzai%> name="chkSyokuzai" <%=agchkSydis%>>
				</td>
			</tr>
			</table>
			<table width="80%" BORDER="0" CELLSPACING="0" CELLPADDING="0">
			<tr><td align="left"><b><font color=red><計算方法></font></b></td></tr>
			<tr><td align="left"><font color=red>　曜日別メニュー出数計算　：新規メニューや季節により出数の再計算を行う時</font></td></tr>
			<tr><td align="left"><font color=red>　曜日別食材出数計算　　　：曜日別メニュー出数計算を反映及びレシピ変更時</font></td></tr>
			</table></center>
			<input type="hidden" name="hidPhase" value="1">
			<input type="hidden" name="hidMenuYMD" value="<%=agstrMenuYMD%>">
			<input type="hidden" name="hidSyokuzaiYMD" value="<%=agstrSyokuzaiYMD%>">
			<input type="hidden" name="selTenpo" value="<%=agintTenpoCD%>">
			</form></td></tr>
		</table>
	</body>	
<%	
end sub
%>
<%
Sub asSetMarquee
'************************************************************************
'*  関数名　　: asSetMarquee 
'*  版数　　　: 001
'*  機能概要　: マーキ作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: 
'*  更新履歴　: 2002/02/08 Ver 001 版数を001とする  by みやぎ
'*********************************************************************
		
		
		if agstrChkM = "on" then
			if agintSyoriFlgM = 1 then
				agstrMenuYMD = "<b><marquee>＜只今、曜日別メニュー出数計算中です。しばらくお待ち下さい。＞</marquee></b>"
				agchkMenu = "checked"
				agstrForeColorM = "green"
				agstrBackColorM = "lightyellow"
			end if
		end if
		
		if agstrChkS = "on" then
			if agintSyoriFlgS = 1 and  agintSyoriFlgM = 1 then
				agstrSyokuzaiYMD = "<b>上記処理後、起動しますのでしばらくお待ち下さい。</b>"
				agchkSyokuzai = "checked"
				agstrForeColorS = "blue"
			else	
				if agintSyoriFlgS = 1 then
					agstrSyokuzaiYMD = "<b><marquee>＜只今、曜日別食材出数計算中です。しばらくお待ち下さい。＞</marquee></b>"
					agchkSyokuzai = "checked"
					agstrForeColorS = "green"
					agstrBackColorS = "lightyellow"
				end if
			end if
		end if
		
		if agintSyoriFlgS = 0 and agintSyoriFlgM = 0 then
		else
			agstrMeta ="<META HTTP-EQUIV=Refresh CONTENT=10;URL=list.asp?hidPhase=0&selTenpo=" & agintTenpoCD & "&chkMenu=" & request("chkMenu") & "&chkSyokuzai=" & request("chkSyokuzai") & "&hidMenuYMD=" & request("hidMenuYMD") & "&hidSyokuzaiYMD=" & request("hidSyokuzaiYMD") & ">"
			agstrMsg="１０秒おきに自動的に更新されます。"
			agbtnExe = "disabled"
			agchkMedis = "disabled"
			agchkSYdis = "disabled"
		end if		

end sub
%>
<%
function afUpdate()
'************************************************************************
'*  関数名　　: afUpdate 
'*  版数　　　: 001
'*  機能概要　: 計算exe実行
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:				
'*  更新履歴　: 2002/02/08 Ver 001 版数を001とする  by みやぎ
'************************************************************************
Dim apintTemp
Dim wshShell		'オブジェクト
Dim apstrCommand	
Dim apGyotaiCD
	
	afUpdate = false
	on error resume next
	
	agstrSQL = "select 業態CD from M_店舗 where 企業CD = " & aglngKigyoCD & " and 店舗CD = " & agintTenpoCD
	'検索データの取得
	select case cfGetSearchData(agstrSQL,apGyotaiCD,True)
	case SQL_NG
		agintError = 99
		exit function
	end select
	
	apintTemp = 0
	if request("chkMenu") = "on" then apintTemp = 2
	if request("chkSyokuzai") = "on" then apintTemp = cint(apintTemp) + 3
	
	apstrCommand = ""
	apstrCommand = apstrCommand & RIGHT("00000000" & cstr(aglngKigyoCD),8)
	apstrCommand = apstrCommand & RIGHT("0000" & cstr(agintTenpoCD),4)
	apstrCommand = apstrCommand & RIGHT("0000" & cstr(apGyotaiCD),4)
	apstrCommand = apstrCommand & apintTemp
	
	Set wshShell = Server.CreateObject("WScript.Shell")
	'起動元判断フラグ追加 2002/01/07 miyagi
	wshShell.Run SERVER_EXEPATH & "glp020.exe " & apstrCommand & ASPIT_TYPE		
	
	Set wshShell=Nothing
	
	'処理フラグを処理中に・・・
	if agstrChkM = "on" then agintSyoriFlgM = 1
	if agstrChkS = "on" then agintSyoriFlgS = 1
	
	afUpdate = true
	
end function
%> 
<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: 
'*  更新履歴　: 2002/02/08 Ver 001 版数を001とする  by みやぎ
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
	case 99
		apstrMsg = "処理がタイムアウトになりました<BR>時間をおいて再度実行してください)"
	end select
	
%>
<body>
	<table width=100% height=100%>
	<tr><td align=center valign=center>
		<strong><font color="red"><%=apstrMsg%></font></strong>
	</td></tr></table>
</body>
</html>
<%
	
end sub
%>

