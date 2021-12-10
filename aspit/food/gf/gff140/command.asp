<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名  : command.asp
'*  機能概要    : コマンド画面を表示
'*  備考        :
'*  更新履歴    : 2008/03/14 Ver 001 版数を001とする  by 姫原
'*              : 2008/11/13 Ver 002                  by 土井
'*              : Rev 21.12.10 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No6 by 吉村
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GF_STYLESHEET %>">
<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

//ボタンが有効か否かの判定
function afIsEnabled(obj) {
    return obj.hasAttribute ? (obj.hasAttribute("disabled") == false) : (obj.disabled == false);
}

//コマンドボタン動作処理
function afKensakuimg1()
{
    document.imgKensaku.src="../images/kensakukaishi_on.gif";
}
function afKensakuimg2()
{
    document.imgKensaku.src="../images/kensakukaishi.gif";
}
function afExecimg1()
{
	if (afIsEnabled(document.imgExec)) {
		document.imgExec.src="../images/jikko_on.gif";
	}	
}
function afExecimg2()
{
	if (afIsEnabled(document.imgExec)) {
		document.imgExec.src="../images/jikko.gif";
	}	
}
function afExecimg3()
{
    document.imgExec.setAttribute("disabled", true);
    document.imgExec.src="../images/jikko_disable.gif";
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
function askEnd()
{
	//プログラム終了確認
	<% csAskEnd "小口現金締" %>
	return true;
}
//小口現金締開始ﾒｯｾｰｼﾞ・VBに渡す値の準備
function OkKaishi()
{					
	var wkYear
	var wkMonth
	var chkCnt
	var wkYM
	var wkDD
	var wkShimeFlg
	var xMsg
	
	wkYear = parent.fraMeisai.document.frmIchiran.Shime_Year.value;
	wkMonth = parent.fraMeisai.document.frmIchiran.Shime_Month.value;
	wkYM = parent.fraMeisai.document.frmIchiran.hidShimeYM.value;
	wkDD = parent.fraMeisai.document.frmIchiran.hidShimeDD.value;
	wkShimeFlg = parent.fraMeisai.document.frmIchiran.rdoShime.value;
	//1件以上選択されているかﾁｪｯｸ
	if (afCheckedChk()==false){
		return false;
	}
	if (wkShimeFlg == 0) {
		xMsg = "月度の締処理を行いますか？";
	}
	else {
		xMsg = "月度の締解除処理を行いますか？";
	}
	if (confirm(wkYear + "年" + wkMonth + xMsg)==true){
		parent.fraMeisai.document.frmIchiran.action = 'meisai.asp?Taisho_Year=' + wkYear + '&Taisho_Month=' + wkMonth + '&hidShimeDD=' + wkDD + '&rdoShime=' + wkShimeFlg +'&hidCommandPhase=EXECUTE';
		parent.fraMeisai.document.frmIchiran.submit();
		//afSendData();
		return true;
	}	
}

//選択チェック
function afCheckedChk()
{
	var aplngIdx=1;
	var aplngRowCnt = parent.fraMeisai.document.frmIchiran.hidRecCnt.value;
	var aplngChkCnt=0;
	
	if (aplngRowCnt != 0){	
		while (aplngIdx <= aplngRowCnt){
			if (parent.fraMeisai.document.frmIchiran.elements["chkSentaku" + aplngIdx].checked == true){ 
				aplngChkCnt++;
			}
			aplngIdx++;
		}
		
		if (aplngChkCnt == 0){ //仕入先指定が0件の場合エラー
			alert("締対象を選択してください");
			return false;
		}
	}
	return true; 
}

//検索ボタン押下
function afKensakuStart()
{
	parent.fraKensaku.document.frmKensaku.action = "meisai.asp"
	parent.fraKensaku.document.frmKensaku.target = "fraMeisai"
	parent.fraKensaku.document.frmKensaku.submit();
}

function afSendData()
{
	//企業CD
	parent.fraCommand.document.frmSend.hidKigyoCd.value = parent.fraList.document.frmSearch.hidKigyoCd.value;
	//締年月
	parent.fraCommand.document.frmSend.hidShimeYM.value = parent.fraMeisai.document.frmIchiran.hidShimeYM.value;

	var apIdx = 1;
	var apIdx2 = 0;
	var apIdxShiiresakiCnt = 0;
	var apIdxSeikyuCnt = 0;
	var apIdxShimeCnt = 0;
	var apShimebiFlg = 0;
	var apShimebi;
	var apShimebistr = "";
	var apShimebiArray = new Array();
	var apShiiresakistr = "00000000";
	var apShiiresakistr_Format;
	var apShiiresakiDatastr = "";
	var apShimePatern = "";
	var aplngRowCnt = 0; 

	while (apIdx <= parent.fraMeisai.document.frmIchiran.hidRecCnt.value){
		//対象行か？
		if (parent.fraMeisai.document.frmIchiran.elements["chkSentaku" + apIdx].checked == true){
			apIdxShiiresakiCnt++;
			//消費税計算区分=0(:請求)か？
			if (parent.fraMeisai.document.frmIchiran.elements["hidSeikyukeisanFlg" + apIdx].value == 0){
				apIdxSeikyuCnt++;
			}
			//フォーマット後の締日格納
			if (Number(parent.fraMeisai.document.frmIchiran.elements["hidShimeD" + apIdx].value) < 10){
				apShimebi = "0" + parent.fraMeisai.document.frmIchiran.elements["hidShimeD" + apIdx].value;
			}else{
				apShimebi = parent.fraMeisai.document.frmIchiran.elements["hidShimeD" + apIdx].value;
			}
	
			apShimebiFlg = 0;
			for (apIdx2 = 0; apIdx2 < apIdxShimeCnt; apIdx2++) {
			    if (apShimebiArray[apIdx2] == apShimebi){
					apShimebiFlg = 1;
					break;
				}
			}
			if(apShimebiFlg == 0){
				apIdxShimeCnt++;
				apShimebiArray[apIdxShimeCnt-1] = apShimebi;
			}
			//フォーマット後の仕入先CD格納
			apShiiresakistr = "00000000" + parent.fraMeisai.document.frmIchiran.elements["hidShiiresakiCD" + apIdx].value;
			apShiiresakistr_Format = apShiiresakistr.substring(apShiiresakistr.length-8,apShiiresakistr.length)
			//仕入先CD & 締日 & 請求単位計算フラグ
			apShiiresakiDatastr = apShiiresakiDatastr + apShiiresakistr_Format + apShimebi + parent.fraMeisai.document.frmIchiran.elements["hidSeikyukeisanFlg" + apIdx].value;
		}
		apIdx++;
	}		
	
	//締日
	for (apIdx2 = 0; apIdx2 < apIdxShimeCnt; apIdx2++) {
		apShimebistr = apShimebistr + apShimebiArray[apIdx2];
	}
	//締めパターン
	var apIdx2=0;
	var aplngRowCnt = parent.fraList.document.frmSearch.selShimebiList.length;
	while (apIdx2 < aplngRowCnt){
		if (parent.fraList.document.frmSearch.selShimebiList[apIdx2].selected == true){ 
			apShimePatern = apShimePatern + "," + parent.fraList.document.frmSearch.selShimebiList[apIdx2].value;
		}
		apIdx2++;
	}	
	
	parent.fraCommand.document.frmSend.hidShimeD.value = apShimebistr;
	parent.fraCommand.document.frmSend.hidShimeCnt.value = apIdxShimeCnt;
	//仕入先データ（仕入先CD、締日、請求単位計算フラグ）
	parent.fraCommand.document.frmSend.hidShiiresakiData.value = apShiiresakiDatastr;
	parent.fraCommand.document.frmSend.hidShiiresakiCnt.value = apIdxShiiresakiCnt;
	parent.fraCommand.document.frmSend.hidShiiresakiSeikyuCnt.value = apIdxSeikyuCnt;
	//ﾕｰｻﾞｰID
	parent.fraCommand.document.frmSend.hidUserId.value = parent.fraList.document.frmSearch.hidUserId.value;

	//締パターン
	parent.fraCommand.document.frmSend.hidShimePatern.value = apShimePatern.substring(1,apShimePatern.length);
	//処理回数
	parent.fraCommand.document.frmSend.hidShorikaisu.value = parent.fraList.document.frmSearch.hidShorikaisu.value;
	
	parent.fraCommand.document.frmSend.submit();

}

//-->
</script>

</head>


<!--<body onload="parent.fraMeisai.location.href='meisai.asp'">-->
<%
	select case Request("hidCommandPhase")
	Case "1"
'検索結果表示後	
%>
		<TABLE BORDER=0 CELLSPACING=0 CELLPADDING=0 height="100%">
		<TR><TD NOWRAP>
		<!--コマンドボタン-->
		<table  width="100%" BORDER="0" CELLSPACING="0" CELLPADDING="0">
			<tr>
				<!--検索ボタン(使用可)-->
				<td NOWRAP ALIGN="center"><a href="#" target="_self" onMouseOver="afKensakuimg1()" onMouseOut="afKensakuimg2()">
				<img SRC="../images/kensakukaishi.gif" name="imgKensaku" alt="検索" onclick="afKensakuStart();" border="0" WIDTH="90" HEIGHT="18"></td></a>
			</tr>
			<tr>
				<!--実行ボタン(使用可)-->
				<td NOWRAP ALIGN="center"><a href="#" target="_self" onMouseOver="afExecimg1()" onMouseOut="afExecimg2()">
				<img SRC="../images/jikko.gif" name="imgExec" alt="実行" onclick="OkKaishi();" border="0" WIDTH="90" HEIGHT="18"></td></a>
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
<%
Case else
'初期表示
%>
		<TABLE BORDER=0 CELLSPACING=0 CELLPADDING=0 height="100%">
		<TR><TD NOWRAP>
		<!--コマンドボタン-->
		<table  width="100%" BORDER="0" CELLSPACING="0" CELLPADDING="0">
			<tr>
				<!--検索ボタン(使用可)-->
				<td NOWRAP ALIGN="center"><a href="#" target="_self" onMouseOver="afKensakuimg1()" onMouseOut="afKensakuimg2()">
				<img SRC="../images/kensakukaishi.gif" name="imgKensaku" alt="検索" onclick="afKensakuStart();" border="0" WIDTH="90" HEIGHT="18"></td></a>
			</tr>
			<tr>
				<!--実行ボタン(使用不可)-->
				<td NOWRAP ALIGN="center">
				<img SRC="../images/jikko_disable.gif" name="imgExec" alt="実行不可" border="0" WIDTH="90" HEIGHT="18" disabled></td></a>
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
<%
	end select
%>

		<!--ﾒﾆｭｰ画面に戻る-->
		<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
		</form>
		<!--ﾛｸﾞｲﾝID入力画面に戻る-->
		<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmLogin" target="_parent" onsubmit="return false">
		</form>
		<!--小口現金締処理実行Exe起動-->
		<form action="kensaku.asp" method="POST" name="frmSend" target="fraMeisai">
			<input type="hidden" name="hidKigyoCd">
			<input type="hidden" name="hidShimeYM">
			<input type="hidden" name="hidUserId">
			<input type="hidden" name="hidCommandPhase" value = "EXECUTE">
			<input type="hidden" name="hidShimeYM" value="<%=Request("hidShimeYM")%>">
			<input type="hidden" name="hidShimeBYM" value="<%=Request("hidShimeBYM")%>">
			<input type="hidden" name="hidShimeDD" value="<%=Request("hidShimeDD")%>">
			<input type="hidden" name="hidGetudoFlg" value="<%=Request("hidGetudoFlg")%>">
		</form>
	</TABLE>
</body>
</html>

<%
Sub asDispMsg(apintMsgCD)
'************************************************************************
'*  関数名　　: asDispMsg() 
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成(全画面)
'*  引数　　　: apintMsgCD :エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/11/13 Ver 001 版数を001とする  by 土井
'************************************************************************
	Dim apstrMsg  '表示メッセージ
	Dim DispYY
	Dim DispMM
	
	if trim(agstrShimeYM) <> "" then
		DispYY = left(trim(agstrShimeYM),4)
		DispMM = right(trim(agstrShimeYM),2)
	end if
		
	select case apintMsgCD
	case 1
		apstrMsg = "締年月日取得に失敗しました。"
	case 2
		apstrMsg = "締処理は実行済です。"
	case EXC_ERR					'実行ｴﾗｰ
		apstrMsg = "締処理中にエラーが発生しました。管理者にご連絡ください。"
	end select
	'HTML作成
%>
	<script language="JavaScript">
	<!--
	function asErr_HTML()
	{
		parent.location.href="data_none.asp?xMsg=<%=apstrMsg%>";
	}
	-->
	</script>
	<body onload="asErr_HTML();">
	</body>
	</html>
<%
end sub
%>
