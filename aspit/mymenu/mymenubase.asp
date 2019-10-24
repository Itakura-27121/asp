<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../portal/common/include.asp"-->
<!--#INCLUDE FILE="../food/common/include.asp"-->
<!--#INCLUDE FILE="../food/common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名　  : mymenubase.asp
'*  版数　　　　　: 001
'*  機能概要　　　: マイメニューベース選択画面
'*  備考　　　　　:
'*  更新履歴　    : 2009/09/10 Ver 9.9.10 新規作成（ポータル再作成）by 大庭
'************************************************************************
%>
<%
	
	'■ 変数宣言
	Dim apTouseiKbn     '1：マイメニュー　2:本部統制メニュー(本部ユーザ用) 3:本部統制メニュー(店舗ユーザ用)
	
	Dim apUserData()
	Dim apUserCnt
	
	
	CONST CON_BackGroundColor="#FFFFC8"
	CONST CON_TitleColor="#F97C00"
	CONST CON_FieldColor="White"
	
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = PORTAL_STYLESHEET %>">
<title>マイメニューベース選択</title>
<style type="text/css">
<!-- 
	body{background-color:<% = CON_BackGroundColor %>}
		
	.clsTbl {
		border-collapse:collapse;
		border:1px;
		border-color:gray;

	}
	.clsTd {
		border:1px;
		border-style:solid;
		border-color:gray;
		height:20px;
		padding:0 5px 0 5px
	}
-->
</style>


<script Language="JavaScript">
<!--
// ﾌﾞﾗｳｻﾞの戻るﾎﾞﾀﾝを無効化
history.forward();

-->
</script>
</head>

<%	
	'メイン処理
	Call asMain()
%>

<%
Sub asMain
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/09/10 Ver 9.9.10 新規作成（ポータル再作成）by 大庭
'************************************************************************
	
	apTouseiKbn = trim(request("rdoTaisyo"))
	
	If Not(cfConnectDatabase) Then
		Call asTopErrorHTML(99)
		Exit Sub
	End If
	
	'ユーザデータ取得
	if afGetUserData() = false then
		exit Sub
	end if	

	'マイメニューベース選択画面表示
	call asEditHTML()
	
	
End Sub
%>

<%
function afGetUserData
'************************************************************************
'*  関数名　　: function afGetUserData()
'*  版数　　　: 001
'*  機能概要　: ユーザデータ取得
'*  引数　　　: 無し
'*  戻り値　　: true 成功 / false 失敗
'*  備考　　　:
'*  更新履歴　: 2009/09/10 Ver 9.9.10 新規作成（ポータル再作成）by 大庭
'************************************************************************
Dim xSql
	
	afGetUserData = false 

	
	xSql = " select M_ﾕｰｻﾞ.店舗CD,M_店舗.店舗名称,M_ﾕｰｻﾞ.ﾕｰｻﾞID,M_ﾕｰｻﾞ.ﾕｰｻﾞ名"
	xSql = xSql & " from M_ﾕｰｻﾞ"
	xSql = xSql & " left join M_店舗"
	xSql = xSql & "   on  M_ﾕｰｻﾞ.企業CD=M_店舗.企業CD"
	xSql = xSql & "   and M_ﾕｰｻﾞ.店舗CD=M_店舗.店舗CD"
	xSql = xSql & " inner join (select distinct 企業CD,店舗CD,ﾕｰｻﾞID from M_ﾏｲﾒﾆｭｰ設定"
	xSql = xSql & "            where 企業CD=" & session("ComCd") & ") M_ﾏｲﾒﾆｭｰ設定"
	xSql = xSql & "   on  M_ﾕｰｻﾞ.企業CD=M_ﾏｲﾒﾆｭｰ設定.企業CD"
	xSql = xSql & "   and M_ﾕｰｻﾞ.店舗CD=M_ﾏｲﾒﾆｭｰ設定.店舗CD"
	xSql = xSql & "   and M_ﾕｰｻﾞ.ﾕｰｻﾞID=M_ﾏｲﾒﾆｭｰ設定.ﾕｰｻﾞID"
	xSql = xSql & " where M_ﾕｰｻﾞ.企業CD=" & session("ComCd") 
		
	if apTouseiKbn= "2" then  
		xSql = xSql & "   and M_ﾕｰｻﾞ.利用者区分=3" 
	else
		xSql = xSql & "   and M_ﾕｰｻﾞ.利用者区分=4"
	end if
		
	if trim(request("txtTenpoCdFrom")) <> "" then
		xSql = xSql & "   and M_ﾕｰｻﾞ.店舗CD>=" & request("txtTenpoCdFrom")
	end if
	if trim(request("txtTenpoCdTo")) <> "" then
		xSql = xSql & "   and M_ﾕｰｻﾞ.店舗CD<=" & request("txtTenpoCdTo")
	end if
	xSql = xSql & "   and M_店舗.店舗名称 LIKE '%" & request("txtTenpoNm") & "%'"
	xSql = xSql & " order by 1"
	
	select case cfMkArraySearchData(xSql,apUserCnt,apUserData,false) 
	case SQL_DATA_NONE
'		call asMessageHTML(98)
'		exit function
	case SQL_NG
		call asMessageHTML(99)
		call csOutputLogTxt(err.number, "afGetUserData(mymenulist.asp):" & err.Description & "【SQL】" & xSql, "Error","mymenu")
		exit function
	end select

	afGetUserData = true
	
end function
%>


<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML()
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/09/10 Ver 9.9.10 新規作成（ポータル再作成）by 大庭
'************************************************************************
	Dim xIdx
	Dim xColor
	Dim xFontColor

%>
<body style="margin:10px;" scroll="auto">

<form name="frmMyMenuBase" action="mymenubase.asp" method="post" target="_self" onsubmit="return false;">
<table cellspacing="0" cellpadding="0" align=center width="470px" height="95%" border=0>
<tr height="90px" valign="top"><td>
<table align=center class="clsTbl" width="470px">
	<tr align="center">
		<td colspan="2" class="clsTd" bgcolor="<%=CON_TitleColor%>">
			<font color="white">店舗検索</font>
		</td>
	</tr>
	<tr>
		<td width="100px" class="clsTd" bgcolor="<%=CON_TitleColor%>">
			<font color="white">コード</font>
		</td>
		<td width=""  class="clsTd" bgcolor="<%=CON_FieldColor%>">
			<input type="text" name="txtTenpoCdFrom" value="<%=request("txtTenpoCdFrom")%>" style="width:100px" maxlength="4">　～　
			<input type="text" name="txtTenpoCdTo"   value="<%=request("txtTenpoCdTo")%>" style="width:100px" maxlength="4">
		</td>
	</tr>	
	<tr>
		<td width="100px"  class="clsTd" bgcolor="<%=CON_TitleColor%>">
			<font color="white">名称</font>
		</td>
		<td width=""  class="clsTd" bgcolor="<%=CON_FieldColor%>">
			<input type="text" name="txtTenpoNm" value="<%=request("txtTenpoNm")%>" style="width:300px" maxlength="50">
		</td>
	</tr>		
</table>
</td></tr>
<tr valign="top"><td>
<table align=center class="clsTbl" width="470px">
	<tr align="center">
		<td colspan="2" class="clsTd" bgcolor="<%=CON_TitleColor%>">
			<font color="white">件数：<%=apUserCnt%>件</font>
		</td>
	</tr>
	<tr align="center">
		<td width="80px" class="clsTd" bgcolor="<%=CON_TitleColor%>">
			<font color="white">コード</font>
		</td>
		<td width="" class="clsTd" bgcolor="<%=CON_TitleColor%>">
			<font color="white">店舗名称（ユーザID／ユーザ名）</font>
		</td>	
	</tr>
<%for xIdx = 0 to apUserCnt-1%>
	<tr>
		<td width="80px" class="clsTd" bgcolor="<%=CON_FieldColor%>" align="right">
			<a href="javascript:afjClickLink(<%=apUserData(0,xIdx)%>,'<%=apUserData(2,xIdx)%>');">
				<%=apUserData(0,xIdx)%>
			</a>
		</td>
		<td width="" class="clsTd" bgcolor="<%=CON_FieldColor%>">
			<a href="javascript:afjClickLink(<%=apUserData(0,xIdx)%>,'<%=apUserData(2,xIdx)%>');">
				<%=apUserData(1,xIdx)%>（
				<%=apUserData(2,xIdx)%>
				<%if trim(apUserData(3,xIdx))<>"" then%>
					／<%=apUserData(3,xIdx)%>
				<%end if%>
			</a>
			）
		</td>	
	</tr>

<%next%>
</table>
</td></tr>
<tr height="30px"><td>
<table align=center class="clsTbl" width="470px">
	<tr align="left">
		<td width="80px">
			<input type="button" name="btnKensaku" value="検索" style="width:80px" onclick="afjClickKensaku()">
		</td>
		<td width="80px">
			<input type="button" name="btnClear" value="クリア" style="width:80px" onclick="afjClickClear()">
		</td>
		<td  align="right">
			<input type="button" name="btnClose" value="閉じる" style="width:80px" onclick="window.close()">
		</td>	
	</tr>
</td></tr>
</table>
<input type="hidden" name="rdoTaisyo" value="<%=apTouseiKbn%>">
</form>
</body>
<script Language="JavaScript">
<!--
	//	リンククリック時
	function afjClickLink(vTenpo,vUser){
		window.opener.frmMyMenuTop.hidWkTime.value=''
		window.opener.frmMyMenuTop.hidBaseTenpo.value=vTenpo
		window.opener.frmMyMenuTop.hidBaseUser.value=vUser
		window.opener.frmMyMenuTop.hidBaseFlg.value="1"		
		window.opener.frmMyMenuTop.submit();
		window.opener.frmMyMenuTop.hidBaseFlg.value=""	
		window.close()
	}
	
	//	検索クリック時
	function afjClickKensaku(){
	
		if(csFuncIsNumeric2(frmMyMenuBase.txtTenpoCdFrom,4,0)==false){
			return false;
		}
		if(csFuncNumcompare(frmMyMenuBase.txtTenpoCdFrom,frmMyMenuBase.txtTenpoCdTo)==false){
			return false;
		}
		if(csFuncChkSQL(frmMyMenuBase.txtTenpoNm)==false){
			return false;
		}				
		frmMyMenuBase.submit();
	}	
	
	//	クリアクリック時
	function afjClickClear(){
	
		frmMyMenuBase.txtTenpoCdFrom.value=""
		frmMyMenuBase.txtTenpoCdTo.value=""
		frmMyMenuBase.txtTenpoNm.value=""

		//frmMyMenuBase.submit();
	}		
	

<%call csFuncIsNumeric2%>
<%call csFuncNumcompare%>
<%call csFuncChkSQL%>
//-->
</script>
</html>
<%
End Sub
%>

<%
Sub asMessageHTML(pResuleCd)
'************************************************************************
'*  関数名　　: Sub asMessageHTML() 
'*  版数　　　: 001
'*  機能概要　: メッセージHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/09/10 Ver 9.9.10 新規作成（ポータル再作成）by 大庭
'************************************************************************
%>
<script Language="JavaScript">
<!--
function GotoKekka()
{
	top.location.href = "kekka.asp?resultCd=<% = pResuleCd %>";
}
-->
</script>
<body OnLoad="GotoKekka();">
</body>
</html>
<%
End Sub
%>