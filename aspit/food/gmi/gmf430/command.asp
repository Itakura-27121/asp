<%@ Language=VBScript %>
<% Option Explicit %>
<%
'********************************************************************************
'*  ファイル名　  : command.asp
'*  版数　　　　　: 001
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/03/02 Ver 001 版数を001とする  by 林田
'*  更新履歴　　　: 2001/03/29 Ver 002 店舗・地区単価設定画面遷移削除  by 林田
'********************************************************************************
%>
<%
'********************************************************************************
' INCLUDE 
'********************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
<script Language="JavaScript">
<!--
//ブラウザの戻るﾎﾞﾀﾝの無効化
history.forward(); 

//コマンドボタン動作処理
//メニュー画面へ戻る
function Menuimg1()
{
document.Menuimg.src="../images/menu_on.gif";
}
function Menuimg2()
{
document.Menuimg.src="../images/menu.gif";
}
//トップへ戻る
function Topimg1()
{
document.Topimg.src="../images/top_on.gif";
}
function Topimg2()
{
document.Topimg.src="../images/top.gif";
}
//画面を閉じる
function afTojiruimg1()
{
document.imgTojiru.src="../images/tojiru_on.gif";
}
function afTojiruimg2()
{
document.imgTojiru.src="../images/tojiru.gif";
}
//地区単価設定・店舗単価設定
function TikuSetteiimg1()
{
document.TikuSetteiimg.src="../images/chikusettei_on.gif";
}
function TikuSetteiimg2()
{
document.TikuSetteiimg.src="../images/chikusettei.gif";
}
function TenpoSetteiimg1()
{
document.TenpoSetteiimg.src="images/siiresettei_on.gif";
}
function TenpoSetteiimg2()
{
document.TenpoSetteiimg.src="images/siiresettei.gif";
}
function afShinkiimg1()
{
document.shinkiimg.src="images/gyosyasyokuzai_on.gif";
}
function afShinkiimg2()
{
document.shinkiimg.src="images/gyosyasyokuzai.gif";
}
var TankaWin;
function afOpenGSTWindow(xKigyo,xSyokuzaiCD,xSyokuzaiID)
{
	TankaWin = window.open("default_input.asp?hidKigyoCd=" + xKigyo + "&hidKSyokuzaiCD=" + xSyokuzaiCD + "&hidID=" + xSyokuzaiID
				,"TankaWin"
				,"width=789,height=545,toolbar=no,menubar=no,scrollbars=yes,status=no,location=no,resizable=yes");
}

//ウインドウを開く・データセット
function asOpenWin_TikuTenpo(aplngKigyoCd,aplngSyokuzaiCd)
{
	var apstrUrl;
	 
	apstrUrl="../gmf910/default.asp";
 
    TankaWin = window.open(apstrUrl + "?hidKigyoCD=" + aplngKigyoCd + "&hidSyokuzaiCD=" + aplngSyokuzaiCd
    ,"TankaWin"
    ,"width=789,height=545,toolbar=no,menubar=no,scrollbar=no,status=no,location=no,resizable=yes");
}
function askEnd()
{
	//プログラム終了確認
	<%if request("hidKidouFlg") <> "1" then%>
	<% 'csAskEnd "食材承認" %>
	<%else%>
	<% 'csAskEnd "企業食材マスタ" %>
	<%end if%>
	return true;
}

//ウインドウを閉じる
function asWindowChk()
{
	if (TankaWin==null){
		return true;
	}
	if (TankaWin.closed){
		return true;
	}else{
		TankaWin.close();
	}
}


-->
</script>
</head>
<body >
	<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<%	if request("hidCommandPhase") = 2 then%>
	<%		select case  cint(Request("hidInsertFlg")) 
			case 0,1,2,3,4	'承認一覧
			case 5			'承認一覧から遷移時は使用不可 & 新規登録時使用不可%>	
				<tr>
					<!--店舗単価設定ボタン(使用不可)-->
					<td NOWRAP ALIGN="center">
						<img SRC="images/siiresettei_disable.gif" name="TenpoSetteiimg" alt="仕入先設定不可" border="0" WIDTH="90" HEIGHT="18"></td>
				</tr>
	<%		case else%>
				<tr>
					<!--店舗単価設定ボタン(使用可)-->
					<td NOWRAP ALIGN="center">
						<a href="#" target="_self" onMouseOver="TenpoSetteiimg1();" onMouseOut="TenpoSetteiimg2();">
						<img SRC="images/siiresettei.gif" name="TenpoSetteiimg" alt="仕入先設定" 
							onclick="asWindowChk();asOpenWin_TikuTenpo(<%=Session("wk_ComCD")%>,'<%=Request("hidSyokuzaiCD")%>');" border="0" WIDTH="90" HEIGHT="18"></a></td>
				</tr>
	<%		end select%>
		<%else%>
			<tr>
				<!--店舗単価設定ボタン(使用不可)-->
				<td NOWRAP ALIGN="center">
					<img SRC="images/siiresettei_disable.gif" name="TenpoSetteiimg" alt="仕入先設定不可" border="0" WIDTH="90" HEIGHT="18"></td>
			</tr>
		<%end if%>
		
		<%if request("hidKidouFlg") <> "1" then%>
		<%else%>
		<%	select case  cint(Request("hidInsertFlg")) 
			case 1,5 '承認一覧から遷移時は使用不可%>	
			<tr>
				<!--店舗単価設定ボタン(使用不可)-->
				<td NOWRAP ALIGN="center">
					<img SRC="images/gyosyasyokuzai_disable.gif" name="shinkiimg" alt="業者食材登録" border="0" WIDTH="90" HEIGHT="18">
				</td>
			</tr>
		<%	case else%>
			<!--企業食材登録ボタン(使用可)-->
			<tr><td align="center" NOWRAP>
				<a href="#" target="_self" onMouseOver="afShinkiimg1()" onMouseOut="afShinkiimg2()">
				<img SRC="images/gyosyasyokuzai.gif" name="shinkiimg" alt="業者食材登録" onclick="afOpenGSTWindow(<%=Session("wk_ComCD")%>,'<%=request("hidSyokuzaiCD")%>',<%=request("hidID")%>);" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
		<%  end select%>
		<%end if%>
		<tr>
			<!--閉じるボタン(使用可)-->
			<td NOWRAP ALIGN="center"><a href="#" target="_self" onMouseOver="afTojiruimg1()" onMouseOut="afTojiruimg2()">
			<img SRC="../images/tojiru.gif" name="imgTojiru" alt="閉じる" 
				onclick="if (askEnd()){frmItiran.submit();}" 
				border="0" WIDTH="90" HEIGHT="18"></td>
		</tr>
	</table>
	<!--ﾒﾆｭｰ画面に戻る-->
	<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMunu" target="_parent" onsubmit="return false"></form>
	<!--ﾛｸﾞｲﾝID入力画面に戻る-->
	<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmLogin" target="_parent" onsubmit="return false"></form>
	<!--一覧へ戻る-->
	<form action="Javascript:window.close();" method="POST" name="frmItiran" target="_parent" onsubmit="return false">
	</form>
</body>
</html>

