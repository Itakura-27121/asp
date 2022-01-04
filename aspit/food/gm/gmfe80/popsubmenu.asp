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
'*  ファイル名  : ifra_MenuBmn.asp
'*  機能概要    : ﾒﾆｭｰ明細設定を表示
'*  備考        :
'*  更新履歴    : 2007/10/08 Ver 7.10.1 新規作成  by Iiduka
'*              : Rev 22.1.4   No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'************************************************************************
%>
<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
<TITLE>ﾒﾆｭｰ明細設定</TITLE>
</HEAD>

<script Language="JavaScript">
<!--
//ブラウザの戻るﾎﾞﾀﾝの無効化
history.forward(); 

//追加データチェック
function asChkTsuika(xMenu,xCount)
{
var xItem;
var xIdx;

xItem=xMenu.split(',');

	//ﾒﾆｭｰ名称ブランクチェック
	<% csIsBlank "document.frmSubMenu.txtSubMenu","ｻﾌﾞﾒﾆｭｰ" %>
	//ﾒﾆｭｰ名称文字数チェック
	<% csChkLength "document.frmSubMenu.txtSubMenu",40 %>
	//重複チェック
	for(xIdx=0;xIdx<xCount;xIdx++){
		if(xItem[xIdx]==frmSubMenu.txtSubMenu.value){
			alert('ｻﾌﾞﾒﾆｭｰが重複しています');
			frmSubMenu.txtSubMenu.focus();
			return false;
		}
	}
	
	return true;
}
-->
</script>
<%
	Dim aglngKigyoCd		    '企業コード
	Dim agintGyotaiCd		    '業態CD
	Dim agintMenuCd             'ﾒﾆｭｰCD
	Dim agintNumber             '何番目
	Dim agintSetteiCd1          '設定CD1
	Dim agintSetteiCd2          '設定CD2
	Dim agstrMenu()             'ｻﾌﾞﾒﾆｭｰ配列
	Dim agintMenuCnt            'ｻﾌﾞﾒﾆｭｰ配列数
	Dim agstrSubMenu            '登録用ｻﾌﾞﾒﾆｭｰ(aaa,bbb,ccc・・・・)
	
	
	call asMain
	'データベース接続解除
	call cfCloseDatabase
	
sub asMain()
'************************************************************************
'*  関数名　    　: sub asDisplay() 
'*  版数　　　　　: 001
'*  機能概要　　　: メイン
'*  備考　　　:
'*  更新履歴  : 2007/10/08 Ver 7.10.1 新規作成  by Iiduka
'************************************************************************
Dim xIdx
Dim xCount
Dim xLoop
Dim xarySubMenu

	'データベース接続
	if cfConnectDatabase=false then
		call asDisplayMsg(99)
		exit sub
	end if
	
	'引継ぎ情報取得
	aglngKigyoCd = Session("wk_ComCD")				'企業コード
	agintGyotaiCd = Request("intGyotaiCd")			'業態CD
	agintMenuCd = Request("intMenuCd")              'ﾒﾆｭｰCD
	agintNumber = Request("intNumber")              '何番目
	agintSetteiCd1 = Request("intSettei1")		    '設定CD1
	agintSetteiCd2 = Request("intSettei2")			'設定CD2
	agstrSubMenu = Request("strData")               '以前登録したデータ
	
	if Request("hidSakujoMenu") <> "" or Request("txtSubMenu") <> "" then 
		agintMenuCnt=0
		if Request("hidSakujoMenu") <> "" then
			xarySubMenu = Split(Request("hidSubMenu"),",",Request("hidAllCount"))
			if Request("hidAllCount") = 0 then
				xLoop=0
			else
				xLoop=Request("hidAllCount") - 1
			end if
			xCount=0
			for xIdx = 0 to xLoop
				if xarySubMenu(xIdx)<>Request("hidSakujoMenu") then
					if xCount = 0 then
						agstrSubMenu = xarySubMenu(xIdx)
					else
						agstrSubMenu = agstrSubMenu & "," & xarySubMenu(xIdx)
					end if
					xCount = xCount + 1
				end if
			next
			agintMenuCnt = xCount
		else
			xarySubMenu = Split(Request("hidSubMenu"),",",Request("hidAllCount"))
			if Request("hidAllCount") = 0 then
				xLoop=0
			else
				xLoop=Request("hidAllCount") - 1
			end if
			xCount=0
			for xIdx = 0 to Request("hidAllCount") - 1
				if xCount = 0 then
					agstrSubMenu = xarySubMenu(xIdx)
				else
					agstrSubMenu = agstrSubMenu & "," & xarySubMenu(xIdx)
				end if
				xCount = xCount + 1
			next
			agstrSubMenu = agstrSubMenu & "," & Request("txtSubMenu")
			if Request("hidAllCount") = 0 then
				agstrSubMenu = Request("txtSubMenu")
			end if
			agintMenuCnt = xCount + 1
		end if
	else
		if Request("intFlg") = "1" then
			agintMenuCnt = Request("intDataCnt")
			if agstrSubMenu = "NODATA" then
				agintMenuCnt = 0
			end if
		else
			if agintMenuCd <> "999999999" then
				'【ｻﾌﾞﾒﾆｭｰ取得】
				xStr = " SELECT ｻﾌﾞﾒﾆｭｰ名称 FROM M_ｻﾌﾞﾒﾆｭｰ"
				xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd
				xStr = xStr & " AND 業態CD = " & agintGyotaiCd
				xStr = xStr & " AND ﾒﾆｭｰCD = " & agintMenuCd
				xStr = xStr & " AND 設定CD1 = " & agintSetteiCd1
				xStr = xStr & " AND 設定CD2 = " & agintSetteiCd2
				xStr = xStr & " ORDER BY 順位,ｻﾌﾞﾒﾆｭｰ名称"

				select case cfMkArraySearchData(xStr,agintMenuCnt,agstrMenu,false)
				case SQL_DATA_NONE,SQL_DATA_DEL
					agintMenuCnt = 0
				case SQL_NG
				'DBエラー時処理
					call csOutputLogTxt(err.number, "asMain(popsubmenu.asp):" & err.Description & "【SQL】" & xStr, "Error","gmfe80")
					call asDisplayMsg()
					exit sub
				end select
						
				for xIdx = 0 to agintMenuCnt - 1
					if xIdx = 0 then
						agstrSubMenu = agstrMenu(0,xIdx)
					else
						agstrSubMenu = agstrSubMenu & "," & agstrMenu(0,xIdx)
					end if
				next
			else
				agintMenuCnt = 0
			end if
		end if
	end if

	'iframe作成
	call asCreateHTML()

end sub

sub asCreateHTML()
'************************************************************************
'*  関数名      : sub asCreateHTML() 
'*  機能概要    : 詳細HTML作成
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : 2007/10/08 Ver 7.10.1 新規作成  by Iiduka
'*              : Rev 22.1.4   No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'************************************************************************
Dim xIdx
Dim xColumn
Dim xColumn2
Dim xaryMenu

xaryMenu = Split(agstrSubMenu,",",agintMenuCnt)
%>
<script Language="JavaScript">
<!--
//更新データを親画面に渡す
function asKoushin(xNumber){
	var ifra_Kousei = window.opener.parent.fraMeisai.document.getElementById("ifra_Kousei");
	var hidSubMenu = ifra_Kousei.contentWindow.document.getElementById("hidSubMenu" + xNumber);
	var hidSubMenuCnt = ifra_Kousei.contentWindow.document.getElementById("hidSubMenuCnt" + xNumber);
	var hidSubMenuFlg = ifra_Kousei.contentWindow.document.getElementById("hidSubMenuFlg" + xNumber);
	//インラインフレームに更新データを格納
	if(document.frmSubMenu["hidAllCount"].value == 0){
		hidSubMenu.value='NODATA';
		hidSubMenuCnt.value='1';
	}else{
		hidSubMenu.value=document.frmSubMenu["hidSubMenu"].value;
		hidSubMenuCnt.value=document.frmSubMenu["hidAllCount"].value;
	}
	hidSubMenuFlg.value="1";
}

-->
</script>
<html>
	<body bgcolor="<%=MASTER_TABLE_FIELD%>">
	<form action="popsubmenu.asp" method="post" name="frmSubMenu" onsubmit="return false">
	<table ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<tr height="26px">
			<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" align="center">
				<font color="white">ｻﾌﾞﾒﾆｭｰ</font></td>
		</tr>
		<tr height="26px">
			<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" align="center">
				<input type="text" name="txtSubMenu" value="" maxlength="40" style="HEIGHT: 22px; WIDTH: 300px">
			</td>
		</tr>
	</table>
	<table ALIGN="center" BORDER="0">
		<tr height="26px">
			<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" align="center">
				<input type="button" value="追加↓" name="btnKoushin" style="HEIGHT: 25px; WIDTH: 110px" 
				onclick="if(asChkTsuika('<%=agstrSubMenu%>',<%=agintMenuCnt%>)){frmSubMenu.submit();}">
			</td>
		</tr>
	</table>
	<div ALIGN="center" width="450px"  style="border:0px;overflow:auto;position:absolute;left:40px;top:120px;">
	<table ALIGN="left" BORDER="1" CELLSPACING="0" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<tr height="26px" width="450px">
			<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" align="center" width=350>
				<font color="white">ｻﾌﾞﾒﾆｭｰ</font></td>
			<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" align="center" width=50>
				<font color="white">削除</font></td>
		</tr>
	</table>
	</div>
	<div ALIGN="center" width="500px" style="height:180px;width:460px;border:0px;overflow:auto;position:absolute;left:40px;top:146px;">
	<table ALIGN="left" BORDER="1" CELLSPACING="0" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<%
		for xIdx = 0 to agintMenuCnt-1 
			xColumn = "btnSakujo" & xIdx %>
			<tr height="26px" width="500px">
				<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" align="left" width=350>
				<% = xaryMenu(xIdx) %>
				</td>
				<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" align="center" width=50>
					<input type="button" name="<%=xColumn%>" value="削除" 
					onclick="frmSubMenu.hidSakujoMenu.value='<%=xaryMenu(xIdx)%>';frmSubMenu.submit();">
				</td>
			</tr>
		<% next %>
		<input type="hidden" name="hidAllCount" value="<%=agintMenuCnt%>">
		<input type="hidden" name="hidSubMenu" value="<%=agstrSubMenu%>">
		<input type="hidden" name="hidSakujoMenu" value="">
		<input type="hidden" name="intGyotaiCd" value="<%=agintGyotaiCd%>">
		<input type="hidden" name="intMenuCd" value="<%=agintMenuCd%>">
		<input type="hidden" name="intNumber" value="<%=agintNumber%>">
		<input type="hidden" name="intSettei1" value="<%=agintSetteiCd1%>">
		<input type="hidden" name="intSettei2" value="<%=agintSetteiCd2%>">
	</table>
	</div>
	<div ALIGN="center" style="border:0px;overflow:auto;position:absolute;left:55px;top:350px;">
	<table align="center" border="0" cellPadding="0" cellSpacing="2" WIDTH="370px" HEIGHT="26px">
	<tr HEIGHT="26px">
		<td align="center">
			<input type="button" value="更新" name="btnKoushin" style="HEIGHT: 25px; WIDTH: 110px" 
			onclick="asKoushin(<%=agintNumber%>);window.close();" id="button1" name="btnKoushin">
		</td>
		<td align="center">
			<input type="button" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id=reset1 name=reset1
			onclick="document.frmSubMenu.txtSubMenu.value='';frmSubMenu.submit();">
		</td>
	</table>
	</div>
	</form>
	</body>
</html>
<%end sub%>

<%
Sub asDisplayMsg()
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2007/10/02 Ver 7.10.1 新規作成  by Iiduka
'************************************************************************
	%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<LINK rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
	</head>
	
	<body>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
				<center>
				<font color="red"><strong>データベースエラー(管理者に問い合わせてください)</strong></font>
				</center></td></tr>
		</table>
	</body>
	
	</html>
	<% 

End sub
%>