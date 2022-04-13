<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名  : command.asp
'*  機能概要    : コマンド画面を表示
'*  備考        :
'*  更新履歴    : 2001/02/21 Ver 001 版数を001とする  by山本
'*              : 2008/03/19 rev 8.3.19 自社仕入先CDでのソート機能追加 by 大庭
'*              : 2012/01/16 rev 12.01.16 支払伝票自動起票機能追加 by 酒匂
'*              : Rev 21.12.2  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No23 by 吉村
'*              : Rev 22.4.13  help-7691 支払伝票表示時のエラー解消 by 西野
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************

	Dim i				'カウンタ
	Dim xChikuData()	'検索結果データ
	

%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Buying_StyleSheet %>">
<script Language="JavaScript">
<!--
	history.forward(); 

//コマンドボタン動作処理
function kensakuimg1()
{
	if (kensakuimg.disabled==false){
		document.kensakuimg.src="../images/kensakukaishi_on.gif";
	}
}
function kensakuimg2()
{
	if (kensakuimg.disabled==false){
		document.kensakuimg.src="../images/kensakukaishi.gif";
	}
}
function tourokuimg1()
{
	if (tourokuimg.disabled==false){
		document.tourokuimg.src="../images/touroku_on.gif";
	}
}
function tourokuimg2()
{
	if (tourokuimg.disabled==false){
		document.tourokuimg.src="../images/touroku.gif";
	}
}
function DenpyoJidoimg1()
{
	if (DenpyoJidoImg.disabled==false){
		document.DenpyoJidoImg.src="../images/DenpyoJido_on.gif";
	}
}
function DenpyoJidoimg2()
{
	if (DenpyoJidoImg.disabled==false){
		document.DenpyoJidoImg.src="../images/DenpyoJido.gif";
	}
}
function yoteihyoimg1()
{
	if (yoteihyoImg.disabled==false){
		document.yoteihyoImg.src="../images/yoteihyo_on.gif";
	}
}
function yoteihyoimg2()
{
	if (yoteihyoImg.disabled==false){
		document.yoteihyoImg.src="../images/yoteihyo.gif";
	}
}
function menuimg1()
{
document.menuimg.src="../images/menu_on.gif";
}
function menuimg2()
{
document.menuimg.src="../images/menu.gif";
}
function topimg1()
{
document.topimg.src="../images/top_on.gif";
}
function topimg2()
{
document.topimg.src="../images/top.gif";
}

function asChkShiiresaki()
{
	if (parent.fraKensaku.frmSearch.selShiiresaki.value == "") {
		alert("仕入先を選択してください")
		return false;
	}
	return true;
}

//テキストボックスの内容別にリンク先を指定
var Win;
function asWhereInfo(xFlg)
{
	//クッキー
	parent.fraKensaku.asSetCookie();
	//仕入先検索ｻﾌﾞｳｨﾝﾄﾞｳｸﾛｰｽﾞ
	parent.fraKensaku.asCloseSubwin();
	
	//新規登録押下時
	if (xFlg == 1){
		asCloseWin();
		
		Win = window.open("","SecondWin","toolbar=no,location=no,width=775,height=480,directories=no,status=no,menubar=no,scrollbars=no,resizable=no");
		Win.moveTo(0,0);
		parent.fraKensaku.document.frmSearch.hidPhase.value = 1
		parent.fraKensaku.document.frmSearch.action = "../gkf080/default.asp"
		parent.fraKensaku.document.frmSearch.target = "SecondWin"
		parent.fraKensaku.document.frmSearch.submit();
		//アクションの初期化
		parent.fraKensaku.document.frmSearch.target="fraMeisai"
		parent.fraKensaku.document.frmSearch.action="javascript:void(0)";
		return true;
	}

	//伝票番号が未入力時==>明細asp
	if (parent.fraKensaku.document.frmSearch.txtDenpyouNo.value == "") {
	
		
		//リストボックスで[選択なし]が選択されているかチェック
		if (parent.fraKensaku.document.frmSearch.selShiiresaki[0].selected == true){
			parent.fraKensaku.document.frmSearch.hidSelected.value = 0;
			}
		else{
			parent.fraKensaku.document.frmSearch.hidSelected.value = "";
		}
		parent.fraKensaku.document.frmSearch.hidPhase.value = 0
		parent.fraKensaku.document.frmSearch.action = "meisai.asp"
		parent.fraKensaku.document.frmSearch.target = "fraMeisai"
		parent.fraKensaku.document.frmSearch.submit();
		//ボタン使用不可に
		afjDisabled();
		return true;
	}
	//伝票番号入力時==>第二画面へ
	else	
	{	
		//伝票ナンバー入力チェック
		var xValue=parent.fraKensaku.document.frmSearch.txtDenpyouNo.value;
		var i=0;
			
		while(xValue.search("[ 　]")!=-1){
			xValue=xValue.replace(" ", "").replace("　", "");
		}
		while (xValue.charAt(i)=="0"){
			xValue = xValue.slice(1,99)
		}
		if (xValue=="" && parent.fraKensaku.document.frmSearch.txtDenpyouNo.value!=""){
			xValue = "0";
		}
		for (i=0; i<xValue.length; i++)
		{
			if ("0123456789".indexOf(xValue.charAt(i),0) < 0){
				alert("正しい数値を入力してください");
				if(parent.fraKensaku.document.frmSearch.txtDenpyouNo.disabled == false){
					parent.fraKensaku.document.frmSearch.txtDenpyouNo.focus();
				}
				return false;
			}
		}
		parent.fraKensaku.document.frmSearch.txtDenpyouNo.value = xValue;

		frmTyokuDenpyo.hidDenpyouNo.value = parent.fraKensaku.document.frmSearch.txtDenpyouNo.value;
		frmTyokuDenpyo.hidPhase.value = 0
		asCloseWin();
		frmTyokuDenpyo.submit();
		//ボタン使用不可に
		afjDisabled();
		return true;
	}
}

//伝票番号クリック時→既存伝票の表示
function asOpenWin(xVal1,xVal2,xVal3,xVal4,xVal5)
{
	var url;
	
	asCloseWin();
	//仕入先検索ｻﾌﾞｳｨﾝﾄﾞｳｸﾛｰｽﾞ
	parent.fraKensaku.asCloseSubwin();
	
	url = "../gkf080/default.asp"
	url = url + "?hidShiharaibi=" + encodeURI(xVal1)
	url = url + "&hidShiharaiCd=" + encodeURI(xVal2)
	url = url + "&hidDenpyouNo=" + encodeURI(xVal4)
	url = url + "&hidPhase=" + encodeURI(xVal5)
	url = url + "&hidSort=" + encodeURI(parent.fraMeisai.frmMeisai.hidSort.value)
	url = url + "&hidLastShiharaiCd=" + encodeURI(parent.fraKensaku.frmSearch.hidLastShiharaiCd.value)
	
	Win = window.open(url, "SecondWin", "toolbar=no,width=775,height=480,location=no,directories=no,status=no,menubar=no,scrollbars=no,resizable=no");
	Win.moveTo(0,0);

}

//伝票番号を指定して、検索ボタンを押下時→既存伝票の表示
function asOpenTyokuden()
{
	Win = window.open("","SecondWin","toolbar=no,location=no,width=775,height=480,directories=no,status=no,menubar=no,scrollbars=no,resizable=no");
	parent.fraMeisai.frmTyokuden.action = "../gkf080/default.asp";
	parent.fraMeisai.frmTyokuden.target = "SecondWin";
	parent.fraMeisai.frmTyokuden.submit();
}

//支払伝票入力画面のリロード時に使用
function asjOpenWindow(){
	Win = window.open("","ReloadWin","toolbar=no,location=no,width=775,height=480,directories=no,status=no,menubar=no,scrollbars=no,resizable=no");
	Win.moveTo(0,0);
}

function askEnd()
{
	//プログラム終了確認
	<% csAskEnd "支払伝票一覧" %>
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
	}
}

//自動起票
function afjAutoInsert(){

	//リストボックスで[選択なし]が選択されているかチェック
	if (parent.fraKensaku.document.frmSearch.selShiiresaki[0].selected == true){
		parent.fraKensaku.document.frmSearch.hidSelected.value = 0;
	}else{
		parent.fraKensaku.document.frmSearch.hidSelected.value = "";
	}
	
	if (confirm(parent.fraKensaku.document.frmSearch.selShiharaibi_Year.value + "年" 
	   + parent.fraKensaku.document.frmSearch.selShiharaibi_Month.value + "月分の支払伝票を自動生成します。よろしいですか？")==false){return false;}
	parent.fraKensaku.document.frmSearch.hidPhase.value = 9;
	parent.fraKensaku.document.frmSearch.action = "meisai.asp"
	parent.fraKensaku.document.frmSearch.target = "fraMeisai"
	parent.fraKensaku.document.frmSearch.submit();
	
	afjDisabled();
	return true;
}

//ボタン使用不可に
function afjDisabled(){
	kensakuimg.disabled=true;
	tourokuimg.disabled=true;
	DenpyoJidoImg.disabled=true;
	yoteihyoImg.disabled=true;
	kensakuimg.src="../images/kensakukaishi_disable.gif";
	tourokuimg.src="../images/touroku_disable.gif";
	DenpyoJidoImg.src="../images/DenpyoJido_disable.gif";
	yoteihyoImg.src="../images/yoteihyo_disable.gif";
}

//ボタン使用可に
function afjAbled(){
	kensakuimg.disabled=false;
	tourokuimg.disabled=false;
	DenpyoJidoImg.disabled=false;
	yoteihyoImg.disabled=false;
	kensakuimg.src="../images/kensakukaishi.gif";
	tourokuimg.src="../images/touroku.gif";
	DenpyoJidoImg.src="../images/DenpyoJido.gif";
	yoteihyoImg.src="../images/yoteihyo.gif";
}


-->
</script>
</head>

<body onunload="asCloseWin();">
	<!--コマンドボタン-->
	<table  width="100%" ALIGN="center" HEIGHT="100%" BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<TR align="center"><td>
	<table  width="110px" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
		<tr>
			<!--検索ボタン(使用可)-->
			<td NOWRAP ALIGN="center"><a href="#" target="_self" onMouseOver="kensakuimg1()" onMouseOut="kensakuimg2()">
			<img SRC="../images/kensakukaishi.gif" name="kensakuimg" alt="検索"
			 onclick="if (asChkShiiresaki()){asWhereInfo(0);}" border="0" WIDTH="90" HEIGHT="18"></a></td>
		</tr>
		<tr>
			<!--新規登録ボタン(使用可)-->
			<td NOWRAP ALIGN="center"><a href="#" target="_self" onMouseOver="tourokuimg1()" onMouseOut="tourokuimg2()">
			<img SRC="../images/touroku.gif" name="tourokuimg" alt="支払伝票へ"
			 onclick="{asWhereInfo(1);}" border="0" WIDTH="90" HEIGHT="18"></a></td>
		</tr>
		<tr>
			<!--伝票自動生成ボタン-->
			<td NOWRAP ALIGN="center"><a href="#" target="_self" onMouseOver="DenpyoJidoimg1()" onMouseOut="DenpyoJidoimg2()">
			<img SRC="../images/DenpyoJido.gif" name="DenpyoJidoImg" alt="伝票自動生成"
			 onclick="afjAutoInsert()" border="0" WIDTH="90" HEIGHT="18"></a></td>
		</tr>	
		<tr>
			<!--支払予定表へ遷移-->
			<td NOWRAP ALIGN="center"><a href="#" target="_self" onMouseOver="yoteihyoimg1()" onMouseOut="yoteihyoimg2()">
			<img SRC="../images/yoteihyo.gif" name="yoteihyoImg" alt="支払予定表へ遷移"
			 onclick="if(confirm('支払伝票一覧を終了し、支払予定表へ遷移します。よろしいですか？')==true){frmYotei.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td>
		</tr>			
		<tr>
		    <!--ﾒﾆｭｰに戻るボタン(使用可)-->
			<td NOWRAP ALIGN="center"><a href="#" target="_self" onMouseOver="menuimg1()" onMouseOut="menuimg2()">
			<img SRC="../images/menu.gif" name="menuimg" alt="ﾒﾆｭｰに戻る"  
			onclick="if(askEnd()){frmMenu.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td>
		</tr>
		<tr>
		    <!--ﾛｸﾞｲﾝ画面に戻るボタン(使用可)-->
			<td NOWRAP ALIGN="center"><a href="#" target="_self" onMouseOver="topimg1()" onMouseOut="topimg2()">
			<img SRC="../images/top.gif" name="topimg" alt="topに戻る"  
			onclick="if(askEnd()){frmLogin.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td>
		</tr>
	</table>
	</TD></TR>
	</TABLE>
	</TD></TR>

			<form action="meisai.asp" name="frmTyokuDenpyo" method="post" target="fraMeisai">
				<input type="hidden" name="hidDenpyouNo">	
				<input type="hidden" name="hidPhase">	
			</form>

		<!--ﾒﾆｭｰ画面に戻る-->
		<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
		</form>
		<!--ﾛｸﾞｲﾝID入力画面に戻る-->
		<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmLogin" target="_parent" onsubmit="return false">
		</form>
		<!--支払予定表へ遷移-->
		<form action="../gkr020/default.asp" method="POST" name="frmYotei" target="_parent">
		</form>		
	</TABLE>
</body>
</html>

