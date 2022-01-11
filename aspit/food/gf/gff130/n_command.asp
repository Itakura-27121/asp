<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : n_command.asp
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2008/03/06 Ver 8.3.6 　新規作成 by 大庭
'*  　　　　　　　: 2008/11/28 Ver 8.11.13 確定フラグの追加 by 北原
'*  　　　　　　　: Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************************

'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
	Dim xDisable
	
	Call csSetCookie
	
	if request("hidKoushinFlg") = "1" then
		xDisable="1"      '更新後
	
	elseif request("hidKakuteiFlg") = "1" then
		xDisable="1"      '確定済
	else
	
		if cstr(request("hidShimeFlg")) ="1" then
			xDisable="1"  '締済
		else
			xDisable="0"  
		end if
	end if
	
	call asEditHtml
	
	

%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GF_StyleSheet %>">
<script Language="JavaScript">
<!--
	history.forward(); 

//ボタンが有効か否かの判定
function afIsEnabled(obj) {
	return obj.hasAttribute ? (obj.hasAttribute("disabled") == false) : (obj.disabled == false);
}

//コマンドボタン動作処理
function asfKakuteimg1()
{
    if (afIsEnabled(document.kakuteiimg)) {
        document.kakuteiimg.src="../images/kakutei_on.gif";
    }
}
function asfKakuteimg2()
{
    if (afIsEnabled(document.kakuteiimg)) {
        document.kakuteiimg.src="../images/kakutei.gif";
    }
}
function asjTojiruimg1()
{
document.tojiruimg.src="../images/tojiru_on.gif";
}
function asjTojiruimg2()
{
document.tojiruimg.src="../images/tojiru.gif";
}


//確定ボタン押下時
function asjClkKakutei(){

    if (afIsEnabled(document.kakuteiimg)==false) {return false};

	//ヘッダー部入力チェック
	if (parent.fraHeader_n.afjHeaderChk()==false){return false};
	//明細部入力チェック
	if (parent.fraMeisai_n.afjMeisaiChk() == false){return false};
	
    //確定ボタンのDisabled制御
	kakuteiimg.setAttribute("disabled", true);
	kakuteiimg.src="../images/kakutei_disable.gif";

	//ヘッダー部のデータを明細部へ移動
	parent.fraMeisai_n.frmMeisai.hidTenpoCd.value = parent.fraHeader_n.frmHeader.selTenpo.value;
	parent.fraMeisai_n.frmMeisai.hidKounyuSaki.value = parent.fraHeader_n.frmHeader.txtKounyuSaki.value;
	parent.fraMeisai_n.frmMeisai.hidDateY.value = parent.fraHeader_n.frmHeader.selDateY.value;
	parent.fraMeisai_n.frmMeisai.hidDateM.value = parent.fraHeader_n.frmHeader.selDateM.value;
	parent.fraMeisai_n.frmMeisai.hidDateD.value = parent.fraHeader_n.frmHeader.selDateD.value;
	
	//更新前にDisabled解除
	for (xIdx=0; xIdx<parent.fraMeisai_n.frmMeisai.hidRowCount.value; xIdx++){
		parent.fraMeisai_n.asjRowDisable(xIdx,false);
	}
	
	parent.fraMeisai_n.frmMeisai.submit();

}

var Win;
function asClkShinki(){
	
	//新規登録押下時
	asCloseWin();
	Win = window.open("../gff130/n_default.asp","SecondWin","toolbar=no,location=no,width=775,height=480,directories=no,status=no,menubar=no,scrollbars=no,resizable=no");
	Win.moveTo(0,0);

}

function askEnd()
{
	//プログラム終了確認
	<% csAskEnd "小口現金伝票一覧" %>
	return true;
}
function asCloseWin()
{
	if (Win==null){
		return true;
	}
	if (Win.closed){
		return true;
	}else{
		Win.close();
		return true;
	}
}


-->
</script>
</head>

<% sub asEditHtml %>

<body onunload="asCloseWin();">
	<!--コマンドボタン-->
	<table width="100%" ALIGN="center" HEIGHT="100%" BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<tr align="center"><td>
	<table width="110px" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
		<tr>
			<!--確定ボタン(使用可)-->
		<%if xDisable <> "1" then%>
			<td NOWRAP ALIGN="center"><a href="#" target="_self" onMouseOver="asfKakuteimg1()" onMouseOut="asfKakuteimg2()">
			<img SRC="../images/kakutei.gif" name="kakuteiimg" alt="確定" onclick="asjClkKakutei();" border="0" WIDTH="90" HEIGHT="18"></a></td>
		<%else%>
			<!--確定ボタン(使用不可)-->
			<td NOWRAP ALIGN="center"><a href="#" target="_self">
			<img SRC="../images/kakutei_disable.gif" name="kakuteiimg" alt="確定"  border="0" WIDTH="90" HEIGHT="18"></a></td>
		<%end if%>
		
		</tr>
		<tr>
		    <!--閉じる-->
			<td NOWRAP ALIGN="center"><a href="#" target="_self" onMouseOver="asjTojiruimg1()" onMouseOut="asjTojiruimg2()">
			<img SRC="../images/tojiru.gif" name="tojiruimg" alt="閉じる" onclick="parent.close()" border="0" WIDTH="90" HEIGHT="18"></a></td>
		</tr>
	</table>
	</td></tr>
	</table>
	</td></tr>



		<!--ﾒﾆｭｰ画面に戻る-->
		<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
		</form>
		<!--ﾛｸﾞｲﾝID入力画面に戻る-->
		<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmLogin" target="_parent" onsubmit="return false">
		</form>
	</table>
</body>
</html>

<%end sub%>

