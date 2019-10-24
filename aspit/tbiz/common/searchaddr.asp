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
'*  ファイル名　  : service/searchAddr.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 住所検索画面（ポップアップ）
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
<title>株式会社トーホービジネスサービス：品質管理代行サービス　住所検索</title>
<script Language="JavaScript">
<!--
history.forward();
-->
</script>
</head>
<%
	Dim apstrAddr()
	Dim apintAddrCnt
	Dim apstrSyoBunrui()
	Dim apintSyoBunruiCnt
	
	Dim apintDaiBunrui
	Dim apintChuBunrui
	Dim apintPhase
	Dim apintUpdateFlg
		
	Dim apintErrorFlg 
	Dim apstrSysDate
	Dim apintHyojiFlg


	call Main

sub Main()

	'データベース接続
	Session("DB_CONNECTSTRING_MSSQL") = DB_CONNECTSTRING_MSSQL
	call cfConnectDatabase
	
	apstrSysDate = request("hidSysDate")
	
	'顧客情報ワーク登録
	if afGetAddress() = false then
		exit sub
	end if
		
	'HTML作成
	call asEditHtml
	
	'データベース接続解除
	call cfCloseDatabase	

end sub
%>
<%
function afGetAddress()
'************************************************************************
'*  関数名　　: afGetAddress() 
'*  機能概要　: 住所検索
'*  引数　　　: なし
'*  戻り値　　: true 成功； false 失敗
'*  備考　　　:
'*  更新履歴　: 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'************************************************************************
Dim xSql
	afGetAddress = false
	
	xSql = "select  left (新郵便番号,3) ZipCd1"
	xSql = xSql & ",right(新郵便番号,4) ZipCd2"
	xSql = xSql & ",case when right(left(上位住所,4),1)='県' then left(上位住所,4) else left(上位住所,3) end as 県名"
	xSql = xSql & ",right(上位住所,len(上位住所)-len(case when right(left(上位住所,4),1)='県' then left(上位住所,4) else left(上位住所,3) end)) 住所1"
	xSql = xSql & ",町域名 住所2 "
	xSql = xSql & "from M_住所 "
	xSql = xSql & "where left (新郵便番号,3) like '" & request("hidZipCd1") & "%'"
	xSql = xSql & "  and right(新郵便番号,4) like '" & request("hidZipCd2") & "%' "
	
	Select Case cfMkArraySearchData(xSql,apintAddrCnt,apstrAddr,false)
	case SQL_NG
	'ｴﾗｰ
		call asEditErrorHtml("システムエラー（管理者にお問い合わせください）")
		call csOutputLogTxt(err.number, "afGetAddress(searchAddr.asp):" & err.Description & "【SQL】" & xSql, "Error","TBiz_common")	
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		call asEditErrorHtml("住所がヒットしませんでした")
		exit function
	case SQL_SUCCESS
	end select
	
	afGetAddress = true
end function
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
Dim xIdx

if apintAddrCnt = 1 then%>
<body class="subWin" onload="//afDataSet('<%=apstrAddr(0,0)%>','<%=apstrAddr(1,0)%>','<%=apstrAddr(2,0)%>','<%=apstrAddr(3,0)%>','<%=apstrAddr(4,0)%>')">
<%else%>
<body class="subWin">
<%end if%>
<form action="service.asp" method="POST" name="frmContent" target="fraContent" onsubmit="return false">

<table width="95%" class="tblBase" valign="middle" align="center">
	<tr align="center">
		<td class="tdHeadBlue" width="80px">郵便番号</td>
		<td class="tdHeadBlue" width="80px">都道府県</td>
		<td class="tdHeadBlue" width="120px">住所1</td>
		<td class="tdHeadBlue">住所2</td>
	</tr>
	
	<%for xIdx = 0 to apintAddrCnt - 1%>
	<tr>
		<td class="tdFieldWhite" align="center">
			<a href="javascript:afDataSet('<%=apstrAddr(0,xIdx)%>','<%=apstrAddr(1,xIdx)%>','<%=apstrAddr(2,xIdx)%>','<%=apstrAddr(3,xIdx)%>','<%=apstrAddr(4,xIdx)%>')">
				<%=apstrAddr(0,xIdx) & "-" & apstrAddr(1,xIdx)%>
			</a>
		</td>
		<td class="tdFieldWhite">
			<a href="javascript:afDataSet('<%=apstrAddr(0,xIdx)%>','<%=apstrAddr(1,xIdx)%>','<%=apstrAddr(2,xIdx)%>','<%=apstrAddr(3,xIdx)%>','<%=apstrAddr(4,xIdx)%>')">
				<%=apstrAddr(2,xIdx)%>
			</a>
		</td>
		<td class="tdFieldWhite">
			<a href="javascript:afDataSet('<%=apstrAddr(0,xIdx)%>','<%=apstrAddr(1,xIdx)%>','<%=apstrAddr(2,xIdx)%>','<%=apstrAddr(3,xIdx)%>','<%=apstrAddr(4,xIdx)%>')">
				<%=apstrAddr(3,xIdx)%>
			</a>
		</td>
		<td class="tdFieldWhite">
			<a href="javascript:afDataSet('<%=apstrAddr(0,xIdx)%>','<%=apstrAddr(1,xIdx)%>','<%=apstrAddr(2,xIdx)%>','<%=apstrAddr(3,xIdx)%>','<%=apstrAddr(4,xIdx)%>')">
				<%=apstrAddr(4,xIdx)%>
			</a>
		</td>
	</tr>
	<%next%>
</table>

<table height="95%" width="20px" align="left"><tr><td></td></tr></table><%'縦ブランク%>
<table width="95%" align="center"><tr align="center"><td>
	<a onclick="window.close()" style="cursor: pointer"
	   onMouseOver="asjMouseEvent(imgCancel,'btnCancelOn')" onMouseOut="asjMouseEvent(imgCancel,'btnCancel')">
		<img id=imgCancel src="../image/btnCancel.gif" WIDTH="100" HEIGHT="25">	
	</a>
</td></tr></table>
</form>
<script Language="JavaScript">
<!--
function afDataSet(vZipCd1,vZipCD2,vKen,vAddr1,vAddr2){
	window.opener.parent.<%=request("hidform")%>.txtZipCd1.value=vZipCd1;
	window.opener.parent.<%=request("hidform")%>.txtZipCd2.value=vZipCD2;
	window.opener.parent.<%=request("hidform")%>.selKen.value=vKen;
	window.opener.parent.<%=request("hidform")%>.txtAddress1.value=vAddr1;
	window.opener.parent.<%=request("hidform")%>.txtAddress2.value=vAddr2;
	parent.window.close();
}

//コマンドボタン動作処理
function asjMouseEvent(vImg,vNm){
	vImg.src="../image/" + vNm + ".gif"
}

//-->
</script>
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
<body class="subWin">
<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center"  height="100%" width="100%">
<tr align="center" valign="bottom"><td NOWRAP align="center">
<center>
<font color="red"><strong><%=vMsg%><br></strong></font>
</center>
</td></tr>
<tr align="center"valign="top" height="10px"><td NOWRAP align="center">
</td></tr>
<tr align="center"valign="top"><td NOWRAP align="center">
	<input type="button" name="btnClose" onclick="parent.close()" value="閉じる">
</td></tr>
</table>
</body>
</html>
<%
end sub
%>