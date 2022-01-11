<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　　: command.asp
'*  機能概要　　　: 物流ｾﾝﾀｰ在庫入力のコマンドボタン部
'*  備考　　　　　:
'*  更新履歴　　　: Rev 11.3.31 新規作成  by 宮本
'*  　　　　　　　: Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************************
	'変数宣言
	Dim agintCommandPhase
%>


<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GG_STYLESHEET %>">
<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

//ボタンが有効か否かの判定
function afIsEnabled(obj) {
    return obj.hasAttribute ? (obj.hasAttribute("disabled") == false) : (obj.disabled == false);
}

//コマンドボタン動作処理
function afKensakuimg1(){
    if(afIsEnabled(document.imgKensaku)) {document.imgKensaku.src="../images/kensakukaishi_on.gif";}
}
function afKensakuimg2(){
    if(afIsEnabled(document.imgKensaku)) {document.imgKensaku.src="../images/kensakukaishi.gif";}
}
function afKoushinimg1(){
    if(afIsEnabled(document.imgKoushin)) {document.imgKoushin.src="../images/koushin_on.gif";}
}
function afKoushinimg2(){
    if(afIsEnabled(document.imgKoushin)) {document.imgKoushin.src="../images/koushin.gif";}
}
function imgPreview1(){
    if(afIsEnabled(document.imgPreview)) {document.imgPreview.src="../images/preview_on.gif";}
}
function imgPreview2(){
    if(afIsEnabled(document.imgPreview)) {document.imgPreview.src="../images/preview.gif";}
}
function imgDownLoad1(){
    if(afIsEnabled(document.imgDownLoad)) {document.imgDownLoad.src="../images/download_on.gif";}
}
function imgDownLoad2(){
    if(afIsEnabled(document.imgDownLoad)) {document.imgDownLoad.src="../images/download.gif";}	
}
function imgMenu1(){
	document.imgMenu.src="../images/menu_on.gif";
}
function imgMenu2(){
	document.imgMenu.src="../images/menu.gif";
}
function imgTop1(){
	document.imgTop.src="../images/top_on.gif";
}
function imgTop2(){
	document.imgTop.src="../images/top.gif";
}
function afAskEnd()
{
	//プログラム終了確認
	<% csAskEnd "物流ｾﾝﾀｰ在庫入力" %>
	return true;
}
function afPreview(xFlg)
{
	parent.fraKensaku.frmKensaku.action="../ggf370/meisai.asp?&hidEditFlg=" + xFlg;
	parent.fraKensaku.frmKensaku.submit();
}
//入力チェック
function afChkCd(xFlg)
{
	if (xFlg == 0){
		//■検索時
		if (parent.fraKensaku.document.frmKensaku.hidDayOnOffFlg.value==1){
			alert ("検索の場合、「対象年月で出力」は選択できません");
			parent.fraKensaku.document.frmKensaku.chkHyouji.focus();
			return false;
		}	
		if (parent.fraKensaku.document.frmKensaku.hidNyuryoku.value==5){
			alert ("入力区分は指定なし以外を選択してください");
			parent.fraKensaku.document.frmKensaku.radNyuryoku[4].focus();
			return false;
		}	
		if (parent.fraKensaku.document.frmKensaku.hidNyuryoku.value==2 && parent.fraKensaku.document.frmKensaku.selNyusyukko.value=="NOSELECT") {
			alert ("入出庫区分を選択してください");
			parent.fraKensaku.document.frmKensaku.radNyuryoku[1].focus();
			return false;
		}	
		if (parent.fraKensaku.document.frmKensaku.hidNyuryoku.value==3 && parent.fraKensaku.document.frmKensaku.selNyusyukko.value=="NOSELECT") {
			alert ("入出庫区分を選択してください");
			parent.fraKensaku.document.frmKensaku.radNyuryoku[2].focus();
			return false;
		}	
		//対象年月日チェック
		if(parent.fraKensaku.afTaisyobiChk() == false){
			return false;
		}
		//対象年月日範囲チェック
		if(parent.fraKensaku.afTaisyobiHaniChk() == false){
			return false;
		}
		//入力区分が移動の場合
		if (parent.fraKensaku.document.frmKensaku.hidNyuryoku.value==4){
			if (parent.fraKensaku.document.frmKensaku.selIdousaki.value==""){
				alert ("移動先が選択されていません");
				parent.fraKensaku.document.frmKensaku.selIdousaki.focus();
				return false;
			}
		}
	}else{
		//対象日付の日を入力している場合にチェック
		if (parent.fraKensaku.document.frmKensaku.hidDayOnOffFlg.value==0){
			//対象年月日チェック
			if(parent.fraKensaku.afTaisyobiChk() == false){
					return false;
			}
		}
	}

	//食材コード、食材名称チェック
	if(parent.fraKensaku.afChkSearch() == false){
			return false;
	}

	return true;
	
}

function asOnClickKensaku() {
    if (afIsEnabled(document.imgKensaku)) {
        if (afChkCd(0)) {
            afFrmInfo(0);
        }
    }
}

function asOnClickKoushin() {
    if (afIsEnabled(document.imgKoushin)) {
        if (parent.fraMeisai.afChkUpd()) {
            if (parent.fraMeisai.afUpdateMsg()) {
                afFrmInfo(1);
            }
        }
    }
}

function asOnClickPreview() {
    if (afIsEnabled(document.imgPreview)) {
        if (afChkCd(2)) {
            afFrmInfo(2);
        }
    }
}

function afFrmInfo(xFlg)
{
	// 画像を変更
	if (xFlg != 3) {
	    document.imgKensaku.setAttribute("disabled", true);
		document.imgKensaku.src="../images/kensakukaishi_disable.gif";
		document.imgKoushin.setAttribute("disabled", true);
		document.imgKoushin.src="../images/koushin_disable.gif";
		document.imgPreview.setAttribute("disabled", true);
		document.imgPreview.src="../images/preview_disable.gif";
		document.imgDownLoad.setAttribute("disabled", true);
		document.imgDownLoad.src="../images/downLoad_disable.gif";
	}
	
	if (xFlg != 1){
		// 検索、プレビュー、ﾀﾞｳﾝﾛｰﾄﾞ
		parent.fraKensaku.document.frmKensaku.action = "../ggf370/meisai.asp?hidEditFlg=" + xFlg;
		parent.fraKensaku.asSetDispCnt();
		parent.fraKensaku.document.frmKensaku.submit();
	}else {
		// 更新
		parent.fraMeisai.document.frmMeisai.action = "../ggf370/meisai.asp?hidEditFlg=" + xFlg;
		parent.fraMeisai.document.frmMeisai.submit();
	}

}
//使用不可解除
function afPhaseChange(hidCommandPhase)
{
	if(hidCommandPhase==1){
	    parent.fraCommand.imgPreview.removeAttribute("disabled");
		parent.fraCommand.imgPreview.src="../images/preview.gif";
		parent.fraCommand.imgDownLoad.removeAttribute("disabled");
		parent.fraCommand.imgDownLoad.src="../images/downLoad.gif";
		parent.fraCommand.imgKensaku.removeAttribute("disabled");
		parent.fraCommand.imgKensaku.src="../images/kensakukaishi.gif";
		parent.fraCommand.imgKoushin.removeAttribute("disabled");
		parent.fraCommand.imgKoushin.src="../images/koushin.gif";
	}
}


-->
</script>
<% 
	Call csSetCookie	'クッキー設定関数の呼び出し
	Call csGetCookie	'クッキー取得関数の呼び出し
	
	If isnull(Request("hidCommandPhase")) Or Request("hidCommandPhase") = "" Then
		agintCommandPhase = 0
	Else
		agintCommandPhase = Request("hidCommandPhase")
	End If
	
%>
</head>
<body onload="afPhaseChange(<%=agintCommandPhase%>)">
<table height="100%" width="100%">
<tr>
	<td valign="middle" ALIGN="center">
		<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%">
			<!--検索ボタン(使用可)-->
			<tr><td align="center" NOWRAP>
			<a href="#" target="_self" onMouseOver="afKensakuimg1()" onMouseOut="afKensakuimg2()" ondblclick="return false">
			<img SRC="../images/kensakukaishi.gif" name="imgKensaku" alt="検索" onclick="asOnClickKensaku();" border="0" WIDTH="90" HEIGHT="18"></a></td>
			</tr>
			<%Select Case agintCommandPhase%>
			<%Case "1"%>
			<!--更新ボタン(使用可)-->
			<tr><td nowrap align="center">
				<a href="#" target="_self" onMouseOver="afKoushinimg1()" onMouseOut="afKoushinimg2()">
				<img src="../images/koushin.gif" name="imgKoushin" alt="更新" onclick="asOnClickKoushin();" border="0" width="90px" height="18px"></td></a>
			</tr>
			<%Case Else%>			
			<!--更新ボタン(使用不可)-->
			<tr><td nowrap align="center">
				<img src="../images/koushin_disable.gif" name="imgKoushin" alt="更新不可" WIDTH="90" HEIGHT="18"></td>
			</tr>
			<%End Select%>
			<!--ﾌﾟﾚﾋﾞｭｰ(使用可)-->
			<tr><td align="center" NOWRAP>
				<a href="#" target="_self" onMouseOver="imgPreview1()" onMouseOut="imgPreview2()">
				<img SRC="../images/preview.gif" name="imgPreview" alt="ﾌﾟﾚﾋﾞｭｰ" onclick="asOnClickPreview();" border="0" WIDTH="90" HEIGHT="18"></a></td>
			</tr>
			<!--ダウンロードボタン(使用可)-->
			<tr><td align="center" NOWRAP>
				<a href="#" target="_self" onMouseOver="imgDownLoad1()" onMouseOut="imgDownLoad2()">
				<img SRC="../images/download.gif" name="imgDownLoad" alt="ﾀﾞｳﾝﾛｰﾄﾞ" 
				     onclick="if(afChkCd(3)){afFrmInfo(3);}" border="0" WIDTH="90" HEIGHT="18"></a></td>
			</tr>
			<!--ﾒﾆｭｰに戻るボタン(使用可)-->
			<tr><td align="center" NOWRAP>
			<a href="#" target="_self" onMouseOver="imgMenu1()" onMouseOut="imgMenu2()">
			<img SRC="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る" onclick="if(afAskEnd()){frmMenu.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td>
			</tr>
			<!--ﾛｸﾞｲﾝID入力画面に戻るボタン(使用可)-->
			<tr><td align="center" NOWRAP>
			<a href="#" target="_self" onMouseOver="imgTop1()" onMouseOut="imgTop2()">
			<img SRC="../images/top.gif" name="imgTop" alt="topに戻る" onclick="if(afAskEnd()){frmTop.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td>
			</tr>
		</table>
	</td>
</tr>
</table>
<!--ﾒﾆｭｰ画面に戻る-->
<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
<input type="hidden" name="hidCommandPhase" value="<%=agintCommandPhase%>">
</form>
<!--ﾛｸﾞｲﾝID入力画面に戻る-->
<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmTop" target="_parent" onsubmit="return false">
</form>
</body>
</html>
