<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名      : command.asp
'*  版数            : 001
'*  機能概要        : コマンド画面を表示
'*  備考            :
'*  更新履歴        : 2007/05/24 Ver 7.5.24 新規作成  by Iiduka
'*                  : Rev 22.1.7 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 横尾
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
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();
//ボタンが有効か否かの判定
function afIsEnabled(obj) 
{
    return obj.hasAttribute ? (obj.hasAttribute("disabled") == false) : (obj.disabled == false);
}
//コマンドボタン動作処理
function afKensakuimg1()
{
    if (afIsEnabled(document.imgKensaku)) {
		document.imgKensaku.src="../images/kensakukaishi_on.gif";
	}
}
function afKensakuimg2()
{
    if (afIsEnabled(document.imgKensaku)) {
        document.imgKensaku.src="../images/kensakukaishi.gif";
	}
}
function afFukusyaimg1()
{
    if (afIsEnabled(document.imgFukusya)) {
		document.imgFukusya.src="../images/fukusya_on.gif";
	}
}
function afFukusyaimg2()
{
    if (afIsEnabled(document.imgFukusya)) {
        document.imgFukusya.src="../images/fukusya.gif";
	}
}
function afMenuimg1()
{
document.imgMenu.src="../images/menu_on.gif";
}
function afMenuimg2()
{
document.imgMenu.src="../images/menu.gif";
}
function afTopimg1()
{
document.imgTop.src="../images/top_on.gif";
}
function afTopimg2()
{
document.imgTop.src="../images/top.gif";
}
function afTojiruimg1()
{
document.imgTojiru.src="../images/tojiru_on.gif";
}
function afTojiruimg2()
{
document.imgTojiru.src="../images/tojiru.gif";
}
function afDisabledOn()
{
    document.imgKensaku.setAttribute("disabled", true);
	document.imgKensaku.src="../images/kensakukaishi_disable.gif";
	document.imgFukusya.setAttribute("disabled", true);
	document.imgFukusya.src="../images/fukusya_disable.gif";
}
function afDisabledOff()
{
    document.imgKensaku.removeAttribute("disabled");
	document.imgKensaku.src="../images/kensakukaishi.gif";
	document.imgFukusya.removeAttribute("disabled");
	document.imgFukusya.src="../images/fukusya.gif";
}

function askEnd()
{
	//プログラム終了確認
	<% csAskEnd "摘要設定マスタ" %>
	return true;
}

//入力項目チェック
function asChkDate()
{
	//全角から半角へ変更(txtCodeFrom)
	<% csToHankaku "parent.fraList.document.frmSearch.txtCodeFrom" %>
	//数値チェック(txtCodeFrom)
	<% csIsNumeric "parent.fraList.document.frmSearch.txtCodeFrom" %>
	//全角から半角へ変更(txtCodeTo)
	<% csToHankaku "parent.fraList.document.frmSearch.txtCodeTo" %>
	//数値チェック(txtCodeTo)
	<% csIsNumeric "parent.fraList.document.frmSearch.txtCodeTo" %>
	//大小比較チェック
	<% csNumcompare "parent.fraList.document.frmSearch.txtCodeFrom","parent.fraList.document.frmSearch.txtCodeTo" %>
	//名称検索SQLチェック
	<% csChkSQL "parent.fraList.document.frmSearch.txtName" %>
	//文言検索SQLチェック
	<% csChkSQL "parent.fraList.document.frmSearch.txtMongon" %>
	
	return true;
}

//検索開始
function KensakuKaishi()
{
     if (afIsEnabled(document.imgKensaku)) {
         imgKensaku.setAttribute("disabled", true);
         imgKensaku.src="../images/kensakukaishi_disable.gif";

         if(asChkDate()){
            //フェーズ
            parent.fraList.document.frmSearch.hidPhase.value = "1";
            parent.fraList.document.frmSearch.submit(); 
        }
        else{
            imgKensaku.removeAttribute("disabled");
            imgKensaku.src="../images/kensakukaishi.gif";
        }
    }
    else{
        imgKensaku.removeAttribute("disabled");
        imgKensaku.src="../images/kensakukaishi.gif";
    }
    
}

//複写登録開始
function CopyKaishi()
{
    afDisabledOn(); //DISABLED

    //フェーズ
    parent.fraList.document.frmSearch.hidPhase.value = "3";	
    parent.fraList.document.frmSearch.submit();
    
}

//入力部初期表示
function asMKHTML_Update()
{
	//フェーズ
	parent.fraCommand.document.frmSend.hidPhase.value = parent.fraList.document.frmSearch.hidPhase.value
	//企業CD
	parent.fraCommand.document.frmSend.hidKigyoCD.value = parent.fraList.document.frmSearch.hidKigyoCD.value 
	
	parent.fraCommand.document.frmSend.submit();
}

var subWin;
function asCloseSubwin()
{
	if (parent.fraList.subWin==null){
		return true;
	}
	if (parent.fraList.subWin.closed){
		return true;
	}else{
		parent.fraList.subWin.close();
	}
}

//ウィンドウを閉じる
function asWindowClose()
{
    top.window.close();
}

-->
</script>

</head>

<body onunload="asCloseSubwin();">
	<TABLE ALIGN="center" BORDER=0 CELLSPACING=0 CELLPADDING=0 width="100%" height="100%">
	<TR><TD NOWRAP>
	<!--コマンドボタン-->
	<table  ALIGN="center" width="100%" BORDER="0" CELLSPACING="0" CELLPADDING="0">
			<tr>
				<!--検索ボタン(使用可)-->
				<td NOWRAP ALIGN="center"><a href="#" target="_self" onMouseOver="afKensakuimg1()" onMouseOut="afKensakuimg2()">
				<img SRC="../images/kensakukaishi.gif" name="imgKensaku" alt="検索" onclick="KensakuKaishi()" border="0" WIDTH="90" HEIGHT="18"></td></a>
			</tr>
			<tr>
				<!--複写登録ボタン(使用可)-->
				<td NOWRAP ALIGN="center"><a href="#" target="_self" onMouseOver="afFukusyaimg1()" onMouseOut="afFukusyaimg2()">
				<img SRC="../images/fukusya.gif" name="imgFukusya" alt="複写登録" onclick="if(asChkDate()){CopyKaishi();}" border="0" WIDTH="90" HEIGHT="18"></td></a>
			</tr>		
		<tr>
		    <!--ﾒﾆｭｰに戻るボタン(使用可)-->
			<td NOWRAP ALIGN="center"><a href="#" target="_self" onMouseOver="afMenuimg1()" onMouseOut="afMenuimg2()">
			<img SRC="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る"  
			onclick="if(askEnd()){frmMenu.submit();}" border="0" WIDTH="90" HEIGHT="18"></td></a>
		</tr>
		<tr>
		    <!--ﾛｸﾞｲﾝ画面に戻るボタン(使用可)-->
			<td NOWRAP ALIGN="center"><a href="#" target="_self" onMouseOver="afTopimg1()" onMouseOut="afTopimg2()">
			<img SRC="../images/top.gif" name="imgTop" alt="topに戻る"  
			onclick="if(askEnd()){frmLogin.submit();}" border="0" WIDTH="90" HEIGHT="18"></td></a>
		</tr>
	</table>
	</TD></TR>
	</TABLE>

<!--入力部へ-->
<form action="update.asp" method="POST" name="frmSend" target="fraUpdate">
	<input type="hidden" name="hidKigyoCD" value="">  
	<input type="hidden" name="hidCodeFrom" value="">  
	<input type="hidden" name="hidCodeTo" value="">  
	<input type="hidden" name="hidName" value="">
	<input type="hidden" name="hidMongon" value="">
	<input type="hidden" name="hidTekiyoKubun" value="">
	<input type="hidden" name="hidPhase" value="1">
	<input type="hidden" name="hidKigyoNM" value="">  
	<input type="hidden" name="hidMongonL" value="">
</form>

<!--ﾒﾆｭｰ画面に戻る-->
<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
</form>
<!--ﾛｸﾞｲﾝID入力画面に戻る-->
<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmLogin" target="_parent" onsubmit="return false">
</form>
</body>
</html>
