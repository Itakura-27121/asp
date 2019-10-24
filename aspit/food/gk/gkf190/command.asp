<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : command.asp
'*  版数　　　　　: 001
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2004/03/30 Ver 001 版数を001とする  by toho大森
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
<link rel="StyleSheet" type="text/css" href="<% = Buying_STYLESHEET %>">
<script Language="JavaScript">
<!--
	history.forward(); 
	var Win;
	//ｳｲﾝﾄﾞｳを閉じる
	function asWindowChk()
	{
		if (Win==null){
			return true;
		}
		if (Win.closed){
			return true;
		}else{
//			Win.close();
		}
	}

//コマンドボタン動作処理
function kakuteiimg1()
{
document.kakuteiimg.src="../images/kakutei_on.gif";
}
function kakuteiimg2()
{
document.kakuteiimg.src="../images/kakutei.gif";
}
function kakuteishinkiimg1()
{
document.kakuteishinkiimg.src="../images/kakuteishinki_on.gif";
}
function kakuteishinkiimg2()
{
document.kakuteishinkiimg.src="../images/kakuteishinki.gif";
}
function tojiruimg1()
{
document.tojiruimg.src="../images/tojiru_on.gif";
}
function tojiruimg2()
{
document.tojiruimg.src="../images/tojiru.gif";
}
function asWindowClose()
{
    top.window.close();
}

//*********************************入力項目チェックstart*****************************
function asChkText(xFlg)
{
	var xZeroCnt = 0;
	if (xFlg==1){
		//新規登録時の検索部日付妥当性チェック
		<% csChkDate "parent.fraKensaku.document.frmSearch.selshinkiShiharaibi_Year","parent.fraKensaku.document.frmSearch.selshinkiShiharaibi_Month","parent.fraKensaku.document.frmSearch.selshinkiShiharaibi_Day" %>

		for (var i=0; i<7; i++){
			if (typeof(parent.fraMeisai.document.frmMeisai.elements['txtKingaku' + i]) != "undefined"){
				//2001/06/01 修正 otani
				if (parent.fraMeisai.document.frmMeisai.elements['txtKingaku' + i].value != 0){
					xZeroCnt=1;
				}
			}
		}
		if (xZeroCnt == 0){ 	
			alert("金額が入力されていません");
			return false;
		}
	}
	
	var xCnt;
	xCnt = 0;
	//新規登録時などで1行も入力されていないときエラーメッセージを出力
	if (typeof(parent.fraMeisai.document.frmMeisai.elements['txtKingaku0']) == "undefined"){
		alert("明細を入力してください");
		return false;
	}
	
	//支払方法未入力時のテキストボックスのデータチェック
	//支払方法が未入力のときテキストに何らかの数値が入っていた場合
	//空白に置換する
	for (var i=0; i<=6; i++){
		var xNameKin = "txtKingaku" + i; 
		var xNameTegata = "txtTegataNo" + i;
		var xNameKey = "selShiharaiMethod" + i;
		
		if (typeof(parent.fraMeisai.document.frmMeisai.elements[xNameKin]) != "undefined"){
			if (parent.fraMeisai.document.frmMeisai.elements[xNameKey].selectedIndex == -1){ 
				if (parent.fraMeisai.document.frmMeisai.elements[xNameKin].value != ""){		
					parent.fraMeisai.document.frmMeisai.elements[xNameKin].value = "";
					parent.fraMeisai.asCalcuKei(xNameKin,xNameKey);
				}
			}
			if (parent.fraMeisai.document.frmMeisai.elements[xNameKey].selectedIndex == -1){ 
				if (parent.fraMeisai.document.frmMeisai.elements[xNameTegata].value != ""){		
					parent.fraMeisai.document.frmMeisai.elements[xNameTegata].value = "";
				}
			}
		}
	}

	//合計金額桁数チェック
    if (parent.fraMeisai.document.frmMeisai.hidGoukeiKingaku.value > 99999999){
		alert("合計支払金額が許容範囲(8桁)を超えています。")
		parent.fraMeisai.document.frmMeisai.txtKingaku0.focus();
		return false;
	}

	//名細部コントロール数取得
	xCnt = 0;
	for (var i=0; i<=6; i++){
		xName = "selShiharaiMethod" + i 
		if (typeof(parent.fraMeisai.document.frmMeisai.elements[xName]) != "undefined"){
			//支払方法が未入力の場合はコントロール数に含めない
			if (parent.fraMeisai.document.frmMeisai.elements[xName].selectedIndex != -1){ 
					xCnt++
			}
		}
	}
    //明細ﾃﾞｰﾀの件数
    parent.fraMeisai.document.frmMeisai.hidMeisaiCnt.value = xCnt;
    
    //支払金額チェック
	for (var i = 0; i < xCnt; i++){
		var xName;
		var xNumber;
		xName = "txtKingaku" + i 
		xNumber = parseInt(i)
		
		xNumber++
		if (parent.fraMeisai.document.frmMeisai.elements[xName].value == ""){
			alert("支払金額を入力してください"+":" + xNumber + "行目")	
			//parent.fraMeisai.document.frmMeisai.elements[xName].focus();
				return false;
		}

		//8桁以上の入力を抑制 → 追加
		if (parent.fraMeisai.document.frmMeisai.elements[xName].value >99999999){
			alert("支払金額は8桁以上入力できません"+":" + xNumber + "行目");
			parent.fraMeisai.document.frmMeisai.elements[xName].focus();
			return false;
		}
	}	

    //手形ナンバーチェック
	for (var i = 0; i < xCnt; i++){
		var xNameMethod;
		var xNameTegata;
		var xNumber;
		xNameMethod = "selShiharaiMethod" + i 
		xNameTegata = "txtTegataNo" + i
		xNumber = parseInt(i)

		xNumber++
		if (parent.fraMeisai.document.frmMeisai.elements[xNameMethod].selectedIndex==3){
			if (parent.fraMeisai.document.frmMeisai.elements[xNameTegata].value==""){
				alert("手形番号を入力してください"+":" + xNumber + "行目");
				parent.fraMeisai.document.frmMeisai.elements[xNameTegata].focus();
				return false;
				}
			}
		else{
			if (parent.fraMeisai.document.frmMeisai.elements[xNameTegata].value != ""){
				alert("支払方法が手形以外の場合は手形番号を入力できません"+":" + xNumber + "行目");
				//parent.fraMeisai.document.frmMeisai.elements[xNameTegata].value = "";
				//parent.fraMeisai.document.frmMeisai.elements[xNameTegata].focus();
				return false;
			}
		}
	}

    //手形満期日チェック
	for (var i = 0; i < xCnt; i++){
		var xNameMethod;
		var xNameShiharaiNen;
		var xNumber;
		xNameMethod = "selShiharaiMethod" + i 
		xNameShiharaiNen = "selMankibi_Year" + i
		xNameShiharaiTuki = "selMankibi_Month" + i
		xNameShiharaiHi = "selMankibi_Day" + i

		//明細部日付妥当性チェック
		if (parent.fraMeisai.document.frmMeisai.elements[xNameMethod].selectedIndex==3){
			<% csChkDate "parent.fraMeisai.document.frmMeisai.elements[xNameShiharaiNen]","parent.fraMeisai.document.frmMeisai.elements[xNameShiharaiTuki]","parent.fraMeisai.document.frmMeisai.elements[xNameShiharaiHi]" %>
		}
		
		xNumber = parseInt(i)
		xNumber++
		if (parent.fraMeisai.document.frmMeisai.elements[xNameMethod].selectedIndex==3){
			if (parent.fraMeisai.document.frmMeisai.elements[xNameShiharaiNen].selectedIndex==0){
				alert("手形満期日(年)を選択してください"+":" + xNumber + "行目")
				//parent.fraMeisai.document.frmMeisai.elements[xNameShiharaiNen].focus();
				return false;
				}
			if (parent.fraMeisai.document.frmMeisai.elements[xNameShiharaiTuki].selectedIndex==0){
				alert("手形満期日(月)を選択してください"+":" + xNumber + "行目")
				//parent.fraMeisai.document.frmMeisai.elements[xNameShiharaiTuki].focus();
				return false;
				}
			if (parent.fraMeisai.document.frmMeisai.elements[xNameShiharaiHi].selectedIndex==0){
				alert("手形満期日(日)を選択してください"+":" + xNumber + "行目")
				//parent.fraMeisai.document.frmMeisai.elements[xNameShiharaiHi].focus();
				return false;
				}
			}
		else{	
			if (parent.fraMeisai.document.frmMeisai.elements[xNameShiharaiNen].selectedIndex!=0){
				alert("支払方法が手形以外の場合は日付の設定はできません"+":" + xNumber + "行目");
				return false;
				}
			if (parent.fraMeisai.document.frmMeisai.elements[xNameShiharaiTuki].selectedIndex!=0){
				alert("支払方法が手形以外の場合は日付の設定はできません"+":" + xNumber + "行目");
				return false;
				}
			if (parent.fraMeisai.document.frmMeisai.elements[xNameShiharaiHi].selectedIndex!=0){
				alert("支払方法が手形以外の場合は日付の設定はできません"+":" + xNumber + "行目");
				return false;
				}
			}
		}
	return true;
}
//**********************************入力チェックend********************************************

function asSendData(xFlg)
{
	//新規登録時、以下の情報を明細部の各項目に送る
	if (xFlg==1){
		parent.fraMeisai.document.frmMeisai.hidDenpyouNo.value = parent.fraKensaku.document.frmSearch.hidDenpyouNo.value;

		var xMonth;
		var xDay;
		//ストリングオブジェクト作成
		xMonth = new String(parent.fraKensaku.document.frmSearch.selshinkiShiharaibi_Month.value)
		xDay = new String(parent.fraKensaku.document.frmSearch.selshinkiShiharaibi_Day.value)
		//文字数が1の場合0を追加
		if (xMonth.length == 1){
			xMonth =  "0" + xMonth 
		}
		//文字数が1の場合0を追加
		if (xDay.length == 1){
			xDay = "0" + xDay
		}
		//支払日
		parent.fraMeisai.document.frmMeisai.hidShiharaibi.value = parent.fraKensaku.document.frmSearch.selshinkiShiharaibi_Year.value + "/" +
																  xMonth + "/" + xDay;
		//支払い先
		parent.fraMeisai.document.frmMeisai.hidShiharaiCd.value = parent.fraKensaku.document.frmSearch.selShiharaisaki.value;
		parent.fraMeisai.document.frmMeisai.hidFCKigyoCd.value = parent.fraKensaku.document.frmSearch.selKigyo.value;
		Win = window.open("","KoushinWin","toolbar=no,location=no,width=400,height=200,directories=no,status=no,menubar=no,scrollbars=no,resizable=no");
	}
	else{
		//支払日
		parent.fraMeisai.document.frmMeisai.hidShiharaibi.value = parent.fraKensaku.document.frmSearch.hidShiharaibi.value; 

		//支払い先
		parent.fraMeisai.document.frmMeisai.hidShiharaiCd.value = parent.fraKensaku.document.frmSearch.hidShiharaiCd.value;
		parent.fraMeisai.document.frmMeisai.hidFCKigyoCd.value = parent.fraKensaku.document.frmSearch.hidFCKigyoCd.value;
		Win = window.open("","KoushinWin","toolbar=no,location=no,width=400,height=200,directories=no,status=no,menubar=no,scrollbars=no,resizable=no");
		parent.fraMeisai.document.frmMeisai.hidLastKoushinbi.value = parent.fraKensaku.frmSearch.hidLastKoushinbi.value;
	}
	parent.fraMeisai.document.frmMeisai.submit();
}
-->
</script>
</head>

<body onunload="asWindowChk();">

	<!--コマンドボタン-->
	<table width="100%" ALIGN="center" HEIGHT="100%" BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<tr align="center"><td>
	<table width="110px" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
		<%
		if request("hidPhase") = 0 then
		'更新時
		%>
			<tr>
				<!--確定ボタン(使用可)-->
				<td NOWRAP ALIGN="center"><a href="javascript:void(0)" target="_self" onMouseOver="kakuteiimg1();" onMouseOut="kakuteiimg2();">
				<img SRC="../images/kakutei.gif" name="kakuteiimg" alt="確定データ登録" onclick="if (asChkText(0)){if (confirm('データを更新します。よろしいですか？')){asSendData(0);}}" border="0" WIDTH="90" HEIGHT="18"></td></a>
			</tr>
		<%
		elseif request("hidPhase") = 9 then
		%>
			<tr>
				<!--確定ボタン(使用不可)-->
				<td NOWRAP ALIGN="center"><a href="javascript:void(0)" target="_self">
				<img SRC="../images/kakutei_disable.gif" name="kakuteidisableimg" alt="確定使用不可" border="0" WIDTH="90" HEIGHT="18"></td></a>
			</tr>
		<%
		else
		'新規時
		%>	
			<tr>
				<!--確定ボタン(使用可)-->
				<td NOWRAP ALIGN="center"><a href="javascript:void(0)" target="_self" onMouseOver="kakuteiimg1();" onMouseOut="kakuteiimg2(1);">
				<img SRC="../images/kakutei.gif" name="kakuteiimg" alt="確定データ登録" onclick="if (asChkText(1)){if (confirm('データを更新します。よろしいですか？')){asSendData(1);}}" border="0" WIDTH="90" HEIGHT="18"></td></a>
			</tr>
		<%
		end if
		%>
		
		<tr>
			<!--閉じるボタン(使用可)-->
			<td NOWRAP ALIGN="center"><a href="javascript:void(0)" target="_self" onMouseOver="tojiruimg1();" onMouseOut="tojiruimg2()">
			<img SRC="../images/tojiru.gif" name="tojiruimg" alt="前画面へ戻る" onclick="{asWindowClose();}" border="0" WIDTH="90" HEIGHT="18"></td></a>
		</tr>
	</table>
	</td></tr>
	</table>
	</td></tr>
	</table>
	
<form action="meisai.asp" method="POST" name="frmInfo" target="fraMeisai">
    <input type="hidden" name="hidSelectKigyoCd">
    <input type="hidden" name="hidHattyubi">
</form>

</body>
</html>

