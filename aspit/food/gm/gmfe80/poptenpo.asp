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
'*  ファイル名　  : ifra_MenuBmn.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 未使用店舗を表示
'*  備考　　　:
'*  更新履歴  : 2007/10/08 Ver 7.10.1 新規作成  by Iiduka
'*            : Rev 22.2.17 No.213 ポケットフーズ様専用画面ブラウザ対応（s-1090）by 横尾
'*            : Rev 23.5.19 メニューマスタ店舗設定より閉店店舗の除外 （help-9092） by 末永
'************************************************************************
%>
<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
<TITLE>店舗設定</TITLE>
</HEAD>

<script Language="JavaScript">
<!--
//ブラウザの戻るﾎﾞﾀﾝの無効化
history.forward(); 

//更新データを親画面に渡す
function asKoushin(xCount){
var xIdx;
var xColumn;
var xColumn2;
var xColumn3;
var xKoushinSu;
var xKoushinData;
var xKoushinName;

	xKoushinSu=0;
	xKoushinData="";
	xKoushinName="";
	for (xIdx=0;xIdx<xCount;xIdx++){
		xColumn="chkMishiyo" + xIdx;
		xColumn2="hidTenpoCd" + xIdx;
		xColumn3="hidTenpoNm" + xIdx;
		if(document.frmPopTenpo[xColumn].checked==false){
			if(xKoushinSu==0){
				xKoushinData = document.frmPopTenpo[xColumn2].value;
				xKoushinName = document.frmPopTenpo[xColumn3].value;
			}else{
				xKoushinData = xKoushinData + "," + document.frmPopTenpo[xColumn2].value;
				xKoushinName = xKoushinName + "," + document.frmPopTenpo[xColumn3].value;
			}
			xKoushinSu = xKoushinSu + 1;
		}
	}
	//親フレームに更新データを格納
	window.opener.parent.fraMeisai.frmMeisai.hidAllCount.value=document.frmPopTenpo["hidAllCount"].value;
	window.opener.parent.fraMeisai.frmMeisai.hidMishiyoData.value=xKoushinData;
	window.opener.parent.fraMeisai.frmMeisai.hidMishiyoCount.value=xKoushinSu;
	window.opener.parent.fraMeisai.frmMeisai.hidMishiyoNm.value=xKoushinName;
	window.opener.parent.fraMeisai.frmMishiyo.hidMishiyoData.value=xKoushinData;
	window.opener.parent.fraMeisai.frmMishiyo.hidMishiyoCount.value=xKoushinSu;
	window.opener.parent.fraMeisai.frmMishiyo.hidChgFlg.value=0;
	//未使用店舗フレームの再表示
	window.opener.parent.fraMeisai.frmMishiyo.submit();
	
}

//保持データ(未使用店舗CD)をセット
function agTenpoChecked(){
var xIdx;
var xIdx2;
var xData;
var xMishiyoCnt;
var xAllCnt;
var xColumn;

	xData=window.opener.parent.fraMeisai.frmMeisai.hidMishiyoData.value;
	xMishiyoCnt=window.opener.parent.fraMeisai.frmMeisai.hidMishiyoCount.value;
	xAllCnt=window.opener.parent.fraMeisai.frmMeisai.hidAllCount.value;
	xData = xData.split(",");

	if(xMishiyoCnt!=""){
		for (xIdx=0;xIdx<xAllCnt;xIdx++){
			xColumn="chkMishiyo" + xIdx;
			document.frmPopTenpo[xColumn].checked=true;
			for (xIdx2=0;xIdx2<xMishiyoCnt;xIdx2++){
				if(wkCheck[0][xIdx]==xData[xIdx2]){
					document.frmPopTenpo[xColumn].checked=false;
				}
			}
		}

	}

}
-->
</script>
<%
	Dim aglngKigyoCd		    '企業コード
	Dim agintGyotaiCd		    '業態CD
	Dim agintMenuCd             'ﾒﾆｭｰCD
	Dim agstrMenu()             '未使用ﾒﾆｭｰ配列
	Dim agintMenuCnt            '未使用ﾒﾆｭｰ配列数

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
'*            : Rev 23.5.19 メニューマスタ店舗設定より閉店店舗の除外 （help-9092） by 末永
'************************************************************************
Dim xIdx

	'データベース接続
	if cfConnectDatabase=false then
		call asDisplayMsg(99)
		exit sub
	end if
	
	'引継ぎ情報取得
	aglngKigyoCd = Session("wk_ComCD")				'企業コード
	agintGyotaiCd = Request("intGyotaiCd")			'業態CD
	agintMenuCd = Request("intMenuCd")			    'ﾒﾆｭｰCD
    Dim xstrBaseDate
	xstrBaseDate = format(Now(),"yyyy/mm/dd")
	
	'【未使用店舗取得】
	xStr = " SELECT M_未使用.店舗CD,M_店舗.店舗CD,M_店舗.店舗名称,M_地区.地区CD,M_地区.地区名称"
	xStr = xStr & " FROM M_店舗"
	xStr = xStr & " LEFT JOIN (SELECT * FROM M_店舗未使用ﾒﾆｭｰ WHERE ﾒﾆｭｰCD = " & agintMenuCd & ")M_未使用"
	xStr = xStr & " ON M_店舗.企業CD=M_未使用.企業CD"
	xStr = xStr & " AND M_店舗.店舗CD=M_未使用.店舗CD"
	xStr = xStr & " LEFT JOIN  M_地区"
	xStr = xStr & " ON M_店舗.企業CD=M_地区.企業CD"
	xStr = xStr & " AND M_店舗.地区CD=M_地区.地区CD"
	xStr = xStr & " LEFT JOIN M_店舗詳細" 
	xStr = xStr & " ON M_店舗.企業CD = M_店舗詳細.企業CD"
	xStr = xStr & " AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	xStr = xStr & " LEFT JOIN M_企業修正"
	xStr = xStr & " ON M_店舗.企業CD = M_企業修正.企業CD"
	xStr = xStr & " WHERE M_店舗.企業CD = " & aglngKigyoCd
	xStr = xStr & " AND M_店舗.業態CD = " & agintGyotaiCd

    xStr = xStr & " AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
	xStr = xStr & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	xStr = xStr & " ELSE '9999/99/99' END)>='" & xstrBaseDate & "'"		
	xStr = xStr & " ORDER BY M_地区.地区CD,M_店舗.店舗CD"

	select case cfMkArraySearchData(xStr,agintMenuCnt,agstrMenu,false)
	case SQL_NG
	'DBエラー時処理
		call csOutputLogTxt(err.number, "asMain(poptenpo.asp):" & err.Description & "【SQL】" & xStr, "Error","gmfe80")
		call asDisplayMsg()
		exit sub
	end select
%>
<script Language="JavaScript">
<!--
	wkCheck = new Array;
	for (i=0;i < 2;i++){wkCheck[i] = new Array;}
	<%for xIdx=0 to agintMenuCnt - 1 %>
		wkCheck[0][<%=xIdx%>] = "<% = agstrMenu(1,xIdx) %>"; //店舗CD
		wkCheck[1][<%=xIdx%>] = "<% = agstrMenu(3,xIdx) %>"; //地区CD
	<%next%>
-->
</script>
<%
	'iframe作成
	call asCreateHTML()

end sub

sub asCreateHTML()
'************************************************************************
'*  関数名　　: sub asCreateHTML() 
'*  版数　　　: 001
'*  機能概要　: 詳細HTML作成
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴  : 2007/10/08 Ver 7.10.1 新規作成  by Iiduka
'************************************************************************
Dim xIdx
Dim xColumn
Dim xColumn2
Dim xColumn3
Dim xChecked
Dim apintChikuCd
Dim xId
Dim xIds

Redim xChecked(agintMenuCnt - 1)
for xIdx = 0 to agintMenuCnt-1 
	if IsNull(agstrMenu(0,xIdx)) then
		xChecked(xIdx)="checked"
	else
		xChecked(xIdx)=""
	end if
next
%>
<script Language="JavaScript">
<!--
//全選択・全選択解除
function asSelect(xFlg,xChikuCd){
var xIndex;
	<%for xIdx=0 to agintMenuCnt - 1 
		xColumn = "chkMishiyo" & xIdx
	%>
	if(xFlg == 1){
		if(wkCheck[1][<%=xIdx%>]==xChikuCd){
			frmPopTenpo.<%=xColumn%>.checked=true;
		}
	}else{
		if(wkCheck[1][<%=xIdx%>]==xChikuCd){
			frmPopTenpo.<%=xColumn%>.checked=false;
		}
	}
	<%next%>
	asChgColorMain();
	
}
//背景色変更
function asChgColorMain(){
var xIdx;
	for (xIdx=0;xIdx<<%=agintMenuCnt%>;xIdx++){
		asChgColor(xIdx);
	}
}
function asChgColor(xIdx){
var xObj;
var xObj2;
var xId;
var xIds;
var xColomn;

	xId = "id" + xIdx;
	xIds = "ids" + xIdx;
	xObj = document.getElementById(xId);
	xObj2 = document.getElementById(xIds);
	xColumn = "chkMishiyo" + xIdx;

	if(document.frmPopTenpo[xColumn].checked==true){
		xObj.style.backgroundColor="<%=MASTER_TABLE_FIELD%>";
		xObj2.style.backgroundColor="<%=MASTER_TABLE_FIELD%>";
	}else{
		xObj.style.backgroundColor="gray";
		xObj2.style.backgroundColor="gray";
	}
	
}
-->
</script>
<html>
	<body bgcolor="<%=MASTER_TABLE_FIELD%>" onload="agTenpoChecked();asChgColorMain();">
	<form action="poptenpo.asp" method="post" name="frmPopTenpo" onsubmit="return false">
	<table align="center" border="0" cellPadding="0" cellSpacing="2" WIDTH="370px" HEIGHT="26px">
	<tr HEIGHT="26px">
		<td align="center">
			<input type="button" value="更新" name="btnKoushin" style="HEIGHT: 25px; WIDTH: 110px" 
			onclick="asKoushin(<%=agintMenuCnt%>);window.close();" id="button1" name="btnKoushin"></td>
			<td align="center">
				<input type="reset" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px"></td>
	</table>
	<p>
	<div ALIGN="left" width="450px" style="border:0px;overflow:auto;position:absolute;left:40px;top:70px;">
	<table ALIGN="left" BORDER="1" CELLSPACING="0" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<tr height="26px" width="450px" align="left">
			<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" align="center" width="310px">
				<font color="white">店舗名</font></td>
			<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" align="center" width="100px">
				<font color="white">使用可否</font></td>
		</tr>
	</table>
	</div>
	<div ALIGN="left" width="500px" style="height:270px;width:440px;border:0px;overflow:auto;position:absolute;left:40px;top:96px;">
	<table ALIGN="left" BORDER="1" CELLSPACING="0" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<%
        apintChikuCd = 99999
		for xIdx = 0 to agintMenuCnt-1 
			if CStr(apintChikuCd) <> CStr(agstrMenu(3,xIdx)) then 
				apintChikuCd = agstrMenu(3,xIdx) %>
			<tr height="26px" width="500px" align="left">
				<td NOWRAP bgcolor="<% = MASTER_TABLE_SUBFIELD %>" align="left" width="310px">
				<% = agstrMenu(4,xIdx) %>
				</td>
				<td NOWRAP bgcolor="<% = MASTER_TABLE_SUBFIELD %>" align="center" width="100px">
				<input type="button" name="btnSettei0" value="全選択" style="HEIGHT: 20px; WIDTH: 80px" onclick="asSelect(1,<%=agstrMenu(3,xIdx)%>)"><br />
				<input type="button" name="btnSettei1" value="全選択解除" style="HEIGHT: 20px; WIDTH: 80px" onclick="asSelect(0,<%=agstrMenu(3,xIdx)%>)">
				</td>
			</tr>
			<%end if
			xColumn = "chkMishiyo" & xIdx 
			xColumn2 = "hidTenpoCd" & xIdx 
			xColumn3 = "hidTenpoNm" & xIdx
			xId = "id" & xIdx
			xIds = "ids" & xIdx
			%>
			<tr height="26px">
				<td id="<%=xId%>" NOWRAP bgcolor="" align="left">
				<% = agstrMenu(2,xIdx) %>
				</td>
				<td id="<%=xIds%>" NOWRAP bgcolor="" align="center">
				<input type="checkbox" name="<%=xColumn%>" <%=xChecked(xIdx)%> onclick="asChgColor(<%=xIdx%>)"> 
				<input type="hidden" name="<%=xColumn2%>" value="<%=agstrMenu(1,xIdx)%>">
				<input type="hidden" name="<%=xColumn3%>" value="<%=agstrMenu(2,xIdx)%>">
				</td>
			</tr>
		<% next %>
		<input type="hidden" name="hidAllCount" value="<%=agintMenuCnt%>">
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