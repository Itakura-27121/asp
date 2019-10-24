<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="gmfi20common.asp"-->

<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 明細を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2011/06/20 rev 11.6.20 新規作成 山村
'************************************************************************
%>
<%
	'ﾌｨｰﾙﾄﾞ用変数
	Dim	aplngShiiresakiCd	'ﾛｸﾞｲﾝ企業CD
	Dim aplngGroupCd		'取扱商品グループコード
	Dim apstrGroupName		'取扱商品グループ名称
	Dim aplngCenterCd		'物流ｾﾝﾀｰｺｰﾄﾞ
	Dim apstrCenterName		'物流ｾﾝﾀｰ名
	Dim apstrCenterTbl()	'物流ｾﾝﾀｰ格納変数
	Dim apCenterCnt			'物流ｾﾝﾀｰ検索件数
	
	Dim aglngRecCnt			'更新件数

	Dim agintPhase		'ﾌｪｰｽﾞ

	dim aglngCnt            'ループｶｳﾝﾄで使用

	'メイン
	call asMain
	'データベース接続解除
	call cfCloseDatabase	

sub asMain()
	'セッションチェック
	if not cfSessionChk then exit sub
	
	'ﾌｨｰﾙﾄﾞ設定
	aplngCenterCd = Request("hidCenterCd")			'物流ｾﾝﾀｰコード
	apstrCenterName = Request("hidCenterName")		'物流ｾﾝﾀｰ名称
	aplngGroupCd = Request("hidGroupCd")			'取扱商品ｸﾞﾙｰﾌﾟコード
	apstrGroupName = Request("hidGroupName")		'取扱商品ｸﾞﾙｰﾌﾟ名称
	
	if Request("hidPhase") = "" then '初期起動チェック
		Call asDisplayMsg(95)
		exit sub
	end if
	
	aplngShiiresakiCd = Session("wk_ComCD")		'仕入先CDセット
	
	'フェイズ設定
	agintPhase = Request("hidPhase")
	
	if agintphase ="" then asDisplayMsg(100)

	'データベース接続
	if not(cfConnectDatabase) then
		call asDisplayMsg(99)
		exit sub
	end if
	
	select Case agintPhase
	Case 0
	'明細表示
		call asGetMeisai
	Case 1
	'更新キャンセル時表示
		call asMeisaiHTML
	Case 2
	'新規登録
		If Not(asGetCenterNameList(0)) then		'物流ｾﾝﾀｰ取得
			call asDisplayMsg(99)
			exit sub
		end if
		call asShinkiHTML
	Case 3
	'登録キャンセル時時表示
		If Not(asGetCenterNameList(0)) then		'物流ｾﾝﾀｰ取得
			call asDisplayMsg(99)
			exit sub
		end if
		call asShinkiHTML	
	Case 4
	'複写登録
		If Not(asGetCenterNameList(0)) then		'物流ｾﾝﾀｰ取得
			call asDisplayMsg(99)
			exit sub
		end if
		call asShinkiHTML
	Case 7
	'データ削除終了
		call asDelHTML
	Case 8
	'データ登録終了
		call asTourokuHTML
	Case 9
	'データ更新終了
		call asKoushinHTML
	End select

End sub
%>

<%
Sub asHTML_HEADDER()
'************************************************************************
'*  関数名　　: asHTML_HEADDER
'*  版数　　　: 001
'*  機能概要　: HTML文(ﾍｯﾀﾞｰ部)作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/06/20 rev 11.6.20 新規作成 山村
'************************************************************************

%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
//更新データチェック
function afChkKakunin()
{

	
	//科目名称ブランクチェック
	<% csIsBlank "document.frmKakunin.hidGroupName","取扱商品ｸﾞﾙｰﾌﾟ名称" %>
	<% csChkLength "document.frmKakunin.hidGroupName","20" %>
	

	return true;
}
//新規登録＆複写登録データチェック
function afChkShinki()
{
	//科目CDブランクチェック
	<% csIsBlank "document.frmKakunin.hidGroupCd","取扱商品ｸﾞﾙｰﾌﾟｺｰﾄﾞ" %>
	<% csToHankaku "document.frmKakunin.hidGroupCd" %>
	<% csIsCode "document.frmKakunin.hidGroupCd" %>
	
	if (frmKakunin.hidCenterCd.value==""){
		alert("物流ｾﾝﾀｰが設定されていません")
		return false;
	}
	
	if (afChkKakunin()==false){return false};
	return true;
}


//-->
</script>
<%
end sub
%>

<%
sub asGetMeisai()
'************************************************************************
'*  関数名　　: asGetMeisai() 
'*  版数　　　: 001
'*  機能概要　: 明細表示時のデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/06/20 rev 11.6.20 新規作成 山村
'************************************************************************
Dim xTempTbl()
Dim xTemp
	
	'SQL文作成
	xStr =" SELECT 仕分ｸﾞﾙｰﾌﾟ名称 "
	xStr = xStr & " FROM M_仕分ｸﾞﾙｰﾌﾟ_物流ｾﾝﾀｰ在庫 "
	xStr = xStr & " WHERE 物流ｾﾝﾀｰ仕入先CD=" & aplngShiiresakiCd 
	xStr = xStr & " AND 物流ｾﾝﾀｰCD=" & aplngCenterCd
	xStr = xStr & " AND 仕分ｸﾞﾙｰﾌﾟCD=" & aplngGroupCd 
	
	Select case cfMkArraySearchData(xStr,xTemp,xTempTbl,false)
	case SQL_SUCCESS
		apstrGroupName = xTempTbl(0,0)
		call asMeisaiHTML
	case SQL_DATA_NONE
	'検索データ無し
		call asDisplayMsg(1)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetMeisai(meisai.asp):" & err.Description, "Error","gmfi20")
		call asDisplayMsg(99)
	end select
end sub
%>

<%
Sub asMeisaiHTML()
'************************************************************************
'*  関数名　　: Sub asMeisaiHTML() 
'*  版数　　　: 001
'*  機能概要　: 明細表示時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/06/20 rev 11.6.20 新規作成 山村
'************************************************************************

Dim apstrEnable
Dim i 

	'HTML作成
	call asHTML_HEADDER
	

%>
	<body OnLoad="frmKakunin.hidGroupName.focus();">
		<table BORDER="0" CELLSPACING="1" CELLPADDING="1" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">			
			<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
				<input type="hidden" name="hidPhase">
				<table WIDTH="420px" height="26px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
				<tr>
					<td width="120px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">物流ｾﾝﾀｰ名称</font></td>
					
					<td bgcolor="<% = MASTER_TABLE_FIELD %>"><%= apstrCenterName%>
						<input type="hidden" name="hidCenterCd" value="<% =aplngCenterCd  %>" style="HEIGHT: 22px; WIDTH: 220px" maxlength="20">
						<input type="hidden" name="hidCenterName" value="<% =apstrCenterName  %>" style="HEIGHT: 22px; WIDTH: 220px" maxlength="20">

					</td>
				</tr>
				
				<tr height="26px">
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white" maxlength="4">取扱商品ｸﾞﾙｰﾌﾟｺｰﾄﾞ</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<% = aplngGroupCd %>
						<input type="hidden" name="hidGroupCd" value="<% = aplngGroupCd %>"></td></tr>
				<tr height="26px">
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">取扱商品ｸﾞﾙｰﾌﾟ名称</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidGroupName" maxlength="20" value="<% = apstrGroupName %>" style="HEIGHT: 22px; WIDTH: 220px" maxlength="20">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>    

				</table>
				<p>
				<table align="center" border="0" cellPadding="0" cellSpacing="2" width="340px">
				<tr>
					<td>
						<input type="button" value="更新" name="txt" style="HEIGHT: 25px; WIDTH: 110px" onclick="if (afChkKakunin()){frmKakunin.hidPhase.value=9;frmKakunin.submit();}" id="button1" name="button1"></td>
					<td>
						<input type="button" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" onclick="reset();" id="reset1" name="reset1"></td>
					<td>
						<input type="button" value="削除" style="HEIGHT: 25px; WIDTH: 110px" onclick="if (afChkKakunin()){frmKakunin.hidPhase.value=7;frmKakunin.submit();}" id="button2" name="button2"></td>
					<td align="center">
						<input type="button" value="複写登録" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.action='meisai.asp';frmKakunin.hidPhase.value=4;frmKakunin.submit();" id="button2" name="btnCopyAdd"></td>
				</table>
			</form></td></tr>
		</table>
	</body>
	</html>

<%
end sub
%>

<%
Sub asShinkiHTML()
'************************************************************************
'*  関数名　　: Sub asShinkiHTML() 
'*  版数　　　: 001
'*  機能概要　: 新規登録時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/06/20 rev 11.6.20 新規作成 山村
'************************************************************************
Dim xSelected
'HTML作成
	call asHTML_HEADDER
	
%>
	<body OnLoad="frmKakunin.hidGroupCd.focus();">
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">			
			<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
				<input type="hidden" name="hidPhase">
				<table WIDTH="420px" height="26px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
				<tr height="26px">
					<td width="120px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">物流ｾﾝﾀｰ名称</font></td>
					
					<td bgcolor="<% = MASTER_TABLE_FIELD %>">
					<select size="1" name="hidCenterCd" style="HEIGHT: 20px; WIDTH: 100%">
		
						<%  aglngCnt=0
							if cstr(aplngCenterCd)="" then aplngCenterCd=99999
							do until aglngCnt >= apCenterCnt 
								if clng(aplngCenterCd)=clng(apstrCenterTbl(0,aglngCnt)) then
									xSelected="selected"
								else
									xSelected=""
								end if
								 %>
								<option value="<%= apstrCenterTbl(0,aglngCnt)%>" <%=xSelected%>><%= apstrCenterTbl(1,aglngCnt) %></option>
								<%  
								aglngCnt = aglngCnt + 1
							loop  %>
							
					</select>
					</td>
				</tr>
				<tr height="26px">
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">取扱商品ｸﾞﾙｰﾌﾟｺｰﾄﾞ</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input maxlength="4" type="text" name="hidGroupCd" style="HEIGHT: 22px; WIDTH: 50px;text-align:right;ime-mode: disabled;" value="<% = aplngGroupCd %>">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>
				<tr height="26px">
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">取扱商品ｸﾞﾙｰﾌﾟ名称</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input maxlength="20" name="hidGroupName" value="<% = apstrGroupName %>" style="HEIGHT: 22px; WIDTH: 220px">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>    


				</table>
				<p>
				<table align="center" border="0" cellPadding="0" cellSpacing="2" width="340px">
				<tr align="center">
					<td>
						<input type="button" value="登録" name="txt" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=9;
								 if (afChkShinki()){frmKakunin.hidPhase.value=8;frmKakunin.submit();}" id="button1" name="button1"></td>
					<td>
						<input type="button" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" onclick="reset();" id="reset1" name="reset1"></td></tr>
				</table>
			</form></td></tr>
		</table>
	</body>
	</html>

<%
End sub
%>
<%
Sub asKoushinHTML()
'************************************************************************
'*  関数名　　: Sub asKoushinHTML() 
'*  版数　　　: 002
'*  機能概要　: データ更新時のHTML文作成(確認asp→明細.asp)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/06/20 rev 11.6.20 新規作成 山村
'************************************************************************
dim xTemp

On error resume next

	xStr =" SELECT 物流ｾﾝﾀｰ仕入先CD, 物流ｾﾝﾀｰCD, 仕分ｸﾞﾙｰﾌﾟCD, 仕分ｸﾞﾙｰﾌﾟ名称, ﾕｰｻﾞID, 更新日付 "
	xStr = xStr & " FROM M_仕分ｸﾞﾙｰﾌﾟ_物流ｾﾝﾀｰ在庫 "
	xStr = xStr & " WHERE 物流ｾﾝﾀｰ仕入先CD=" & aplngShiiresakiCd 
	xStr = xStr & " AND 物流ｾﾝﾀｰCD=" & aplngCenterCd
	xStr = xStr & " AND 仕分ｸﾞﾙｰﾌﾟCD=" & aplngGroupCd 
	

	objRS.Open xStr,objConn
	
	if objRS.EOF then
		'データがすでに削除されている時の処理
		call asDisplayMsg(1)
	else
		
		'データ更新
		xStr ="UPDATE M_仕分ｸﾞﾙｰﾌﾟ_物流ｾﾝﾀｰ在庫 SET"  
		xStr = xStr & " 仕分ｸﾞﾙｰﾌﾟ名称='" & apstrGroupName & "'" 
		xStr = xStr & ",ﾕｰｻﾞID='" & Session("LogonID") & "'" 
		xStr = xStr & ",更新日付='" & cfSetdatetime() & "'" 
		xStr = xStr & " WHERE 物流ｾﾝﾀｰ仕入先CD=" & aplngShiiresakiCd 
		xStr = xStr & " AND 物流ｾﾝﾀｰCD=" & aplngCenterCd
		xStr = xStr & " AND 仕分ｸﾞﾙｰﾌﾟCD=" & aplngGroupCd 
	      
		objConn.execute xStr,aglngRecCnt
		
		If ERR.NUMBER = 0 Then
			'ｴﾗｰﾛｸﾞ
			Call csInsLog(0,xStr,aglngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(4)
		Else
			'ｴﾗｰﾛｸﾞ
			call csOutputLogTxt(err.number, "afGetMeisai(meisai.asp):" & err.Description, "Error","gmfi20")
			Call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(94)
		End If

	end if
	objRS.Close

End sub
%>



<%
Sub asDelHTML()
'************************************************************************
'*  関数名　　: Sub asDelHTML() 
'*  版数　　　: 001
'*  機能概要　: データ削除時のHTML文作成(確認asp→明細.asp)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/06/20 rev 11.6.20 新規作成 山村
'************************************************************************
	Dim apintValue
	
	on Error Resume next
	
	xStr =" DELETE FROM M_仕分ｸﾞﾙｰﾌﾟ設定_物流ｾﾝﾀｰ在庫 " 
	xStr = xStr & " WHERE 物流ｾﾝﾀｰ仕入先CD= " & aplngShiiresakiCd
	xStr = xStr & " AND 物流ｾﾝﾀｰCD=" &  aplngCenterCd
	xStr = xStr & " AND 仕分ｸﾞﾙｰﾌﾟCD=" & aplngGroupCd

	objConn.execute xStr,aglngRecCnt

	If ERR.NUMBER = 0 Then
		'ｸﾞﾙｰﾌﾟ設定の削除完了
		Call csInsLog(0,xStr,aglngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	Else
		'ｴﾗｰﾛｸﾞ
		Call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(93)
		exit sub
	End If


	xStr ="DELETE FROM M_仕分ｸﾞﾙｰﾌﾟ_物流ｾﾝﾀｰ在庫 "  
	xStr = xStr & " WHERE 物流ｾﾝﾀｰ仕入先CD=" & aplngShiiresakiCd 
	xStr = xStr & " AND 物流ｾﾝﾀｰCD=" & aplngCenterCd
	xStr = xStr & " AND 仕分ｸﾞﾙｰﾌﾟCD=" & aplngGroupCd 
	
	objConn.execute xStr,aglngRecCnt

	If ERR.NUMBER = 0 Then
		'ｴﾗｰﾛｸﾞ
		Call csInsLog(0,xStr,aglngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(3)
	Else
		'ｴﾗｰﾛｸﾞ
		call csOutputLogTxt(err.number, "afGetMeisai(meisai.asp):" & err.Description, "Error","gmfi20")
		Call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(93)
	End If

End sub
%>

<%
Sub asTourokuHTML()
'************************************************************************
'*  関数名　　: Sub asTourokuHTML() 
'*  版数　　　: 002
'*  機能概要　: データ登録時のHTML文作成(確認asp→明細.asp)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/06/20 rev 11.6.20 新規作成 山村
'************************************************************************
dim xTemp

On error resume next

	xStr =" SELECT 物流ｾﾝﾀｰ仕入先CD, 物流ｾﾝﾀｰCD, 仕分ｸﾞﾙｰﾌﾟCD, 仕分ｸﾞﾙｰﾌﾟ名称, ﾕｰｻﾞID, 更新日付 "
	xStr = xStr & " FROM M_仕分ｸﾞﾙｰﾌﾟ_物流ｾﾝﾀｰ在庫 "
	xStr = xStr & " WHERE 物流ｾﾝﾀｰ仕入先CD=" & aplngShiiresakiCd 
	xStr = xStr & " AND 物流ｾﾝﾀｰCD=" & aplngCenterCd
	xStr = xStr & " AND 仕分ｸﾞﾙｰﾌﾟCD=" & aplngGroupCd 
	

	objRS.Open xStr,objConn
	
	if objRS.EOF=false then
		'すでに登録されているとき
		call asDisplayMsg(6)
		exit sub
	end if
	objRS.Close
	
	xStr =" INSERT INTO M_仕分ｸﾞﾙｰﾌﾟ_物流ｾﾝﾀｰ在庫(" 
	xStr = xStr & "物流ｾﾝﾀｰ仕入先CD, 物流ｾﾝﾀｰCD, 仕分ｸﾞﾙｰﾌﾟCD, 仕分ｸﾞﾙｰﾌﾟ名称, ﾕｰｻﾞID, 更新日付 "
	xStr = xStr & " ) VALUES ("
	xStr = xStr & "'" & aplngShiiresakiCd & "'"
	xStr = xStr & ",'" & aplngCenterCd & "'"
	xStr = xStr & ",'" & aplngGroupCd & "'"
	xStr = xStr & ",'" & apstrGroupName & "'"
	xStr = xStr & ",'" & Session("LogonID") & "'"
	xStr = xStr & ",'" & cfSetdatetime() & "'" & ")"

		objConn.execute xStr,aglngRecCnt
		If ERR.NUMBER = 0 Then
		
			'ｴﾗｰﾛｸﾞ
			Call csInsLog(0,xStr,aglngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(2)
		Else
			'ｴﾗｰﾛｸﾞ
			call csOutputLogTxt(err.number, "afGetMeisai(meisai.asp):" & err.Description, "Error","gmfi20")

			Call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(92)
		End If
	
End sub
%>

