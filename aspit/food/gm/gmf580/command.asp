<%@ Language=VBScript %>
<% Option Explicit 
'************************************************************************
'*  ファイル名　  : command.asp
'*  版数　　　　　: 001
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴　	 : 2001/08/02 Ver 001 版数を001とする  by 宮城
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
</head>
<script language=javascript>
<!--
//ブラウザの戻るボタンを無効化
	history.forward();

function afAskEnd()
{
	//プログラム終了確認
	<% csAskEnd "祝祭日マスタ" %>
	return true;
}
//コマンドボタン動作処理
function afKensakuimg1()
{
document.kensakuimg.src="../images/kensakukaishi_on.gif";
}
function afKensakuimg2()
{
document.kensakuimg.src="../images/kensakukaishi.gif";
}
function afkoushinimg1()
{
document.koushinimg.src="../images/koushin_on.gif";
}
function afkoushinimg2()
{
document.koushinimg.src="../images/koushin.gif";
}
function afkoushinimg3()
{
document.koushinimg.src="../images/koushin_disable.gif";
}
function afMenuimg1()
{
document.menuimg.src="../images/menu_on.gif";
}
function afMenuimg2()
{
document.menuimg.src="../images/menu.gif";
}
function afTopimg1()
{
document.topimg.src="../images/top_on.gif";
}
function afTopimg2()
{
document.topimg.src="../images/top.gif";
}
function afEnable(){
	document.koushinimg.onclick="";
}
//更新前エラーチェック
function afChk()
{
	var i = 0;
	var M = M;
	var D = D;
	var Tai_Nen;  //対象年月
		
	//複写登録時と更新登録時の区別・・・日付の妥当性の問題
	if (parent.header3.document.koushinimg.alt == "更新"){
		Tai_Nen = parent.main.document.frmHoliday.actYear1.value;
	}else{
		Tai_Nen = parent.main.document.frmHoliday.copySaki.value;
	}
	//alert(Tai_Nen)
	
	while (i <= 19) {
		if ((parent.main.frmHoliday.elements['T' + i].value == "") || (parent.main.frmHoliday.elements['T' + i].value == null))
			{i++}
		else{
			//日付の妥当性チェック
			if (parent.header3.csFuncChkDate2(Tai_Nen,parent.main.document.frmHoliday.elements['M' + i],parent.main.document.frmHoliday.elements['D' + i]))
				{
				//日付の重複チェック
				if (parent.header3.csChkCyoFuku(parent.main.document.frmHoliday.elements['M' + i],parent.main.document.frmHoliday.elements['D' + i],i))
					{i++}
				else {
					  return false
					 }
				}
			else {
				  return false
				 }
			}
					}
	return true;
}
function csChkCyoFuku(xTuki,xNichi,xGyo)
{	
	var M = M;
	var D = D;
	var i = 0;
	
	//日付重複チェック
		if ((xTuki.value =='') && (xNichi.value =='')){}
		else{
			for (i=0; i<=19; i++){
					if (i != xGyo)
						 {
						 if ((parent.main.frmHoliday.elements['M' + i].value == "") || (parent.main.frmHoliday.elements['D' + i].value == "") || (parent.main.frmHoliday.elements['T' + i].value == ""))
						 {}
						 else{
						 if ((xTuki.value + xNichi.value) == (parent.main.document.frmHoliday.elements['M' + i].value + parent.main.document.frmHoliday.elements['D' + i].value))
							{alert("日付が重複しています。");
							xTuki.focus();
							return false;}
							 };
						 };		  }
			}
		return true;
}
function csFuncChkDate2(xYear,xMonth,xDay)
{	//日付の妥当性チェック
	var xYear=xYear;
	var xMonth1=xMonth.value;
	var xDay=xDay.value;
	var xDate = new Date(xYear,xMonth1 - 1,xDay);
	var chkMonth
	
	if (xYear==''){
		alert("日付の設定が誤っています");
		if(xMonth.disabled == false){
			xMonth.focus();
			}
		return false;
	}

	chkMonth = xDate.getMonth();
	if (xMonth1 - 1 != chkMonth){
		if ((xMonth1 == '') || (xDay == ''))
			{alert("日付は省略できません")}
		else {if (parent.header3.document.koushinimg.alt == "更新")
			  {alert("日付の設定が誤っています")}
			  else
			  {alert("日付が妥当ではありません。")}}
			
		if(xMonth.disabled == false){
			xMonth.focus();
			}
		return false;
	}
	return true;
}
//-->
</script>

<body>

<table ALIGN="center" valign="middle" BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<tr>
	<!--検索ボタン(使用可)-->
		<td NOWRAP>
			<a href="#" target="_self" onMouseOver="afKensakuimg1()" onMouseOut="afKensakuimg2()">
			<img SRC="../images/kensakukaishi.gif" name="kensakuimg" alt="検索"
			 onclick="parent.header2.frmNendo.submit();" 
			 border="0" WIDTH="90" HEIGHT="18"></td></a>
			 
	<%	select case request("gmCphase")
		case "0","2"%>  
		<!--更新ボタン(使用可)-->
		<td NOWRAP>
			<a href="#" target="_self" onMouseOver="afkoushinimg1()" onMouseOut="afkoushinimg2()">
			<img SRC="../images/koushin.gif" name="koushinimg" alt="更新" 
			onclick="if (parent.header3.afChk()){parent.main.frmHoliday.submit();}" 
			border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
	<%	case else%>
		<!--更新ボタン(使用不可)-->
		<td NOWRAP>
			<img SRC="../images/koushin_disable.gif" name="koushinimg" border="0" WIDTH="90" HEIGHT="18"></td></a></tr>
	<%	end select%>
	
	<tr>
		<!--ﾒﾆｭｰに戻るボタン(使用可)-->
		<td NOWRAP>
			<a href="#" target="_self" onMouseOver="afMenuimg1()" onMouseOut="afMenuimg2()">
			<img SRC="../images/menu.gif" name="menuimg" alt="ﾒﾆｭｰに戻る" 
			onclick="javascript:if (parent.header3.afAskEnd()){parent.header3.frmMenu.submit();}" 
			border="0" WIDTH="90" HEIGHT="18"></td>
		<!--ﾛｸﾞｲﾝID入力画面に戻るボタン(使用可)-->
		<td NOWRAP>
			<a href="#" target="_self" onMouseOver="afTopimg1()" onMouseOut="afTopimg2()">
			<img SRC="../images/top.gif" name="topimg" alt="topに戻る" 
			onclick="javascript:if (parent.header3.afAskEnd()){parent.header3.frmLogin.submit();}" 
			border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
	
	<!--ﾒﾆｭｰ画面に戻る-->
	<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
	</form>
	<!--ﾛｸﾞｲﾝID入力画面に戻る-->
	<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmLogin" target="_parent" onsubmit="return false">
	</form>
</table>

</body>
</html>
