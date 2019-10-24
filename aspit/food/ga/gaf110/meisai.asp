<%@ Language=VBScript %>
<% option explicit%>
<%
'************************************************************************
'*  ﾌｧｲﾙ名		: meisai.asp
'*  版数			: 002
'*  機能概要		: 検索結果画面表示・更新処理
'*  備考			:
'*  更新履歴　　	: 2001/09/20 Ver 001 版数を001とする  by 宮城
'*  　　　　　　	: 2003/03/26 Rev 002 支払内訳欄の「組」表示を「件」へ変更 by toho大森
'*  　　　　　　	: 2004/10/04 Rev 4.10.4 チケットマスタが13件以上の場合のバグ修正 by 山村
'*  　　　　　　	: 2008/10/20 Rev 8.10.20 現金売上チェック(関数名afGen)のバグ修正 by 北原
'*                  : 2009/10/02 Rev 9.10.2  入力制御対応　by 大庭
'*                  : 2009/10/26 Rev 9.10.26 入力可能時刻による制御を追加 by 鈴木
'************************************************************************

'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%
Response.Buffer = TRUE 
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">

<script language="javascript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
function CommandRedraw(vPhase)
{
	parent.fraCommand.location.href="command.asp?hidCommandPhase="+ vPhase + "&hidstart=<%=request("hidstart")%>&nextjyoken=<%=request("nextjyoken")%>";
}
//フォーカスセット
function afSet_Focus()
{
	//parent.fraMeisai.frmMeisai.selWether.focus();
}
function afKoushin_Chk()
{
	if (afTicket()==false){return false;}
	//if (afErrorchk()==false){return false;}
	//イベントを発生させる3/14
	if (afKeisan(<%=agintHasu%>)==false){return false;}
	if (afGen()==false){return false;}
	if (afKinsyuGoukei()==false){return false;}
	
	//総売上
	if (frmMeisai.txtSouuri.value == ''){frmMeisai.txtSouuri.value = 0;}
	frmMeisai.txtSouuri.value = cfChgStrToNum(frmMeisai.txtSouuri.value)
	if (csFuncIsBlank(document.frmMeisai.txtSouuri,"総売上")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtSouuri)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txtSouuri,9,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txtSouuri)==false){return false;}
	cfFormatNumber(frmMeisai.txtSouuri,9,0,1,false)
	//割引
	if (frmMeisai.txtWaribiki.value == ''){frmMeisai.txtWaribiki.value = 0;}
	frmMeisai.txtWaribiki.value = cfChgStrToNum(frmMeisai.txtWaribiki.value)
	if (csFuncIsBlank(document.frmMeisai.txtWaribiki,"割引金額")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtWaribiki)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txtWaribiki,9,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txtWaribiki)==false){return false;}
	cfFormatNumber(frmMeisai.txtWaribiki,9,0,1,false)
	//割引組数
	
	if (frmMeisai.txtWaribikiKumi.value == ''){frmMeisai.txtWaribikiKumi.value = 0;}
	frmMeisai.txtWaribikiKumi.value = cfChgStrToNum(frmMeisai.txtWaribikiKumi.value)
	if (csFuncIsBlank(document.frmMeisai.txtWaribikiKumi,"割引組数")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtWaribikiKumi)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txtWaribikiKumi,6,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txtWaribikiKumi)==false){return false;}
	cfFormatNumber(frmMeisai.txtWaribikiKumi,6,0,1,false)
	//値引組数
	
	if (frmMeisai.txtNebikiKumi.value == ''){frmMeisai.txtNebikiKumi.value = 0;}
	frmMeisai.txtNebikiKumi.value = cfChgStrToNum(frmMeisai.txtNebikiKumi.value)
	if (csFuncIsBlank(document.frmMeisai.txtNebikiKumi,"値引組数")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtNebikiKumi)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txtNebikiKumi,6,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txtNebikiKumi)==false){return false;}
	cfFormatNumber(frmMeisai.txtNebikiKumi,6,0,1,false)
	//値引
	
	if (frmMeisai.txtNebiki.value == ''){frmMeisai.txtNebiki.value = 0;}
	frmMeisai.txtNebiki.value = cfChgStrToNum(frmMeisai.txtNebiki.value)
	if (csFuncIsBlank(document.frmMeisai.txtNebiki,"値引金額")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtNebiki)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txtNebiki,9,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txtNebiki)==false){return false;}
	cfFormatNumber(frmMeisai.txtNebiki,9,0,1,false)
	//販促組数
	
	if (frmMeisai.txtHansokuKumi.value == ''){frmMeisai.txtHansokuKumi.value = 0;}
	frmMeisai.txtHansokuKumi.value = cfChgStrToNum(frmMeisai.txtHansokuKumi.value)
	if (csFuncIsBlank(document.frmMeisai.txtHansokuKumi,"販促券組数")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtHansokuKumi)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txtHansokuKumi,6,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txtHansokuKumi)==false){return false;}
	cfFormatNumber(frmMeisai.txtHansokuKumi,6,0,1,false)
	//販促券
	
	if (frmMeisai.txtHansoku.value == ''){frmMeisai.txtHansoku.value = 0;}
	frmMeisai.txtHansoku.value = cfChgStrToNum(frmMeisai.txtHansoku.value)
	if (csFuncIsBlank(document.frmMeisai.txtHansoku,"販促券金額")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtHansoku)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txtHansoku,9,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txtHansoku)==false){return false;}
	cfFormatNumber(frmMeisai.txtHansoku,9,0,1,false)
	//値引後売上
	//if (frmMeisai.txtNebikigo.value == ''){frmMeisai.txtNebikigo.value = 0;}
	//if (csFuncIsBlank(document.frmMeisai.txtNebikigo,"値引後売上")==false){return false;}
	//if (csFuncToHankaku(document.frmMeisai.txtNebikigo)==false){return false;}
	//if (csFuncIsNumeric2(document.frmMeisai.txtNebikigo,9,0)==false){return false;}
	//if (afPluschk(document.frmMeisai.txtNebikigo)==false){return false;}
	
	
	//ｻｰﾋﾞｽ料
	
	if (frmMeisai.txtService.value == ''){frmMeisai.txtService.value = 0;}
	frmMeisai.txtService.value = cfChgStrToNum(frmMeisai.txtService.value)
	if (csFuncIsBlank(document.frmMeisai.txtService,"ｻｰﾋﾞｽ料")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtService)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txtService,9,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txtService)==false){return false;}
	cfFormatNumber(frmMeisai.txtService,9,0,1,false)
	//純売上
	txtJyunuri.innerHTML  = cfChgStrToNum(txtJyunuri.innerHTML)
	if (txtJyunuri.innerHTML>999999999 || txtJyunuri.innerHTML<-999999999){
		alert("純売上がｵｰﾊﾞｰﾌﾛｰしました");
		txtJyunuri.innerHTML=afCanma(txtJyunuri.innerHTML)
		return false;
	}
	txtJyunuri.innerHTML=afCanma(txtJyunuri.innerHTML)
	//外税対象売上
	
	if (frmMeisai.txtSoto.value == ''){frmMeisai.txtSoto.value = 0;}
	frmMeisai.txtSoto.value = cfChgStrToNum(frmMeisai.txtSoto.value)
	if (csFuncIsBlank(document.frmMeisai.txtSoto,"外税対象売上")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtSoto)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txtSoto,9,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txtSoto)==false){return false;}
	cfFormatNumber(frmMeisai.txtSoto,9,0,1,false)
	//内税対象売上
	
	if (frmMeisai.txtUchi.value == ''){frmMeisai.txtUchi.value = 0;}
	frmMeisai.txtUchi.value = cfChgStrToNum(frmMeisai.txtUchi.value)
	if (csFuncIsBlank(document.frmMeisai.txtUchi,"内税対象売上")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtUchi)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txtUchi,9,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txtUchi)==false){return false;}
	cfFormatNumber(frmMeisai.txtUchi,9,0,1,false)
	//非課税対象売上
	
	if (frmMeisai.txtHika.value == ''){frmMeisai.txtHika.value = 0;}
	frmMeisai.txtHika.value = cfChgStrToNum(frmMeisai.txtHika.value)
	if (csFuncIsBlank(document.frmMeisai.txtHika,"非課税対象売上")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtHika)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txtHika,9,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txtHika)==false){return false;}
	cfFormatNumber(frmMeisai.txtHika,9,0,1,false)
	//消費税
	
	if (frmMeisai.txtSyouhi.value == ''){frmMeisai.txtSyouhi.value = 0;}
	frmMeisai.txtSyouhi.value = cfChgStrToNum(frmMeisai.txtSyouhi.value)
	if (csFuncIsBlank(document.frmMeisai.txtSyouhi,"消費税")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtSyouhi)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txtSyouhi,9,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txtSyouhi)==false){return false;}
	cfFormatNumber(frmMeisai.txtSyouhi,9,0,1,false)
	//内税消費税
	
	if (frmMeisai.txtUchiSyouhi.value == ''){frmMeisai.txtUchiSyouhi.value = 0;}
	frmMeisai.txtUchiSyouhi.value = cfChgStrToNum(frmMeisai.txtUchiSyouhi.value)
	if (csFuncIsBlank(document.frmMeisai.txtUchiSyouhi,"内税消費税")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtUchiSyouhi)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txtUchiSyouhi,9,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txtUchiSyouhi)==false){return false;}
	cfFormatNumber(frmMeisai.txtUchiSyouhi,9,0,1,false)
	//組数
	
	if (frmMeisai.txtKumi.value == ''){frmMeisai.txtKumi.value = 0;}
	frmMeisai.txtKumi.value = cfChgStrToNum(frmMeisai.txtKumi.value)
	if (csFuncIsBlank(document.frmMeisai.txtKumi,"組数")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtKumi)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txtKumi,6,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txtKumi)==false){return false;}
	cfFormatNumber(frmMeisai.txtKumi,6,0,1,false)
	//客数
	
	if (frmMeisai.txtKyaku.value == ''){frmMeisai.txtKyaku.value = 0;}
	frmMeisai.txtKyaku.value = cfChgStrToNum(frmMeisai.txtKyaku.value)
	if (csFuncIsBlank(document.frmMeisai.txtKyaku,"客数")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtKyaku)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txtKyaku,6,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txtKyaku)==false){return false;}
	cfFormatNumber(frmMeisai.txtKyaku,6,0,1,false)
	//現金組数
	
	if (frmMeisai.txtGenkumi.value == ''){frmMeisai.txtGenkumi.value = 0;}
	frmMeisai.txtGenkumi.value = cfChgStrToNum(frmMeisai.txtGenkumi.value)
	if (csFuncIsBlank(document.frmMeisai.txtGenkumi,"現金組数")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtGenkumi)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txtGenkumi,6,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txtGenkumi)==false){return false;}
	cfFormatNumber(frmMeisai.txtGenkumi,6,0,1,false)
	//現金金額
	
	if (frmMeisai.txtGen.value == ''){frmMeisai.txtGen.value = 0;}
	frmMeisai.txtGen.value = cfChgStrToNum(frmMeisai.txtGen.value)
	if (csFuncIsBlank(document.frmMeisai.txtGen,"現金金額")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtGen)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txtGen,9,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txtGen)==false){return false;}
	cfFormatNumber(frmMeisai.txtGen,9,0,1,false)
	//クレジット組数
	
	if (frmMeisai.txtCrekumi.value == ''){frmMeisai.txtCrekumi.value = 0;}
	frmMeisai.txtCrekumi.value = cfChgStrToNum(frmMeisai.txtCrekumi.value)
	if (csFuncIsBlank(document.frmMeisai.txtCrekumi,"クレジット組数")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtCrekumi)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txtCrekumi,6,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txtCrekumi)==false){return false;}
	cfFormatNumber(frmMeisai.txtCrekumi,6,0,1,false)
	//クレジット金額
	
	if (frmMeisai.txtCre.value == ''){frmMeisai.txtCre.value = 0;}
	frmMeisai.txtCre.value = cfChgStrToNum(frmMeisai.txtCre.value)
	if (csFuncIsBlank(document.frmMeisai.txtCre,"クレジット金額")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtCre)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txtCre,9,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txtCre)==false){return false;}
	cfFormatNumber(frmMeisai.txtCre,9,0,1,false)
	//金券組数
	
	if (frmMeisai.txtKinkumi.value == ''){frmMeisai.txtKinkumi.value = 0;}
	frmMeisai.txtKinkumi.value = cfChgStrToNum(frmMeisai.txtKinkumi.value)
	if (csFuncIsBlank(document.frmMeisai.txtKinkumi,"金券組数")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtKinkumi)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txtKinkumi,6,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txtKinkumi)==false){return false;}
	cfFormatNumber(frmMeisai.txtKinkumi,6,0,1,false)
	//金券金額
	
	if (frmMeisai.txtKin.value == ''){frmMeisai.txtKin.value = 0;}
	frmMeisai.txtKin.value = cfChgStrToNum(frmMeisai.txtKin.value)
	if (csFuncIsBlank(document.frmMeisai.txtKin,"金券金額")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtKin)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txtKin,9,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txtKin)==false){return false;}
	cfFormatNumber(frmMeisai.txtKin,9,0,1,false)
	//クーポン釣銭有り組数
	
	if (frmMeisai.txtCTAkumi.value == ''){frmMeisai.txtCTAkumi.value = 0;}
	frmMeisai.txtCTAkumi.value = cfChgStrToNum(frmMeisai.txtCTAkumi.value)
	if (csFuncIsBlank(document.frmMeisai.txtCTAkumi,"クーポン釣銭有り組数")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtCTAkumi)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txtCTAkumi,6,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txtCTAkumi)==false){return false;}
	cfFormatNumber(frmMeisai.txtCTAkumi,6,0,1,false)
	//クーポン釣銭有り金額
	
	if (frmMeisai.txtCTA.value == ''){frmMeisai.txtCTA.value = 0;}
	frmMeisai.txtCTA.value = cfChgStrToNum(frmMeisai.txtCTA.value)
	if (csFuncIsBlank(document.frmMeisai.txtCTA,"クーポン釣銭有り金額")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtCTA)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txtCTA,9,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txtCTA)==false){return false;}
	cfFormatNumber(frmMeisai.txtCTA,9,0,1,false)
	//クーポン釣銭無し組数
	
	if (frmMeisai.txtCTNkumi.value == ''){frmMeisai.txtCTNkumi.value = 0;}
	frmMeisai.txtCTNkumi.value = cfChgStrToNum(frmMeisai.txtCTNkumi.value)
	if (csFuncIsBlank(document.frmMeisai.txtCTNkumi,"クーポン釣銭無し組数")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtCTNkumi)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txtCTNkumi,6,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txtCTNkumi)==false){return false;}
	cfFormatNumber(frmMeisai.txtCTNkumi,6,0,1,false)
	//クーポン釣銭無し金額
	
	if (frmMeisai.txtCTN.value == ''){frmMeisai.txtCTN.value = 0;}
	frmMeisai.txtCTN.value = cfChgStrToNum(frmMeisai.txtCTN.value)
	if (csFuncIsBlank(document.frmMeisai.txtCTN,"クーポン釣銭無し金額")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtCTN)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txtCTN,9,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txtCTN)==false){return false;}
	cfFormatNumber(frmMeisai.txtCTN,9,0,1,false)
	//掛売組数
	
	if (frmMeisai.txtKakekumi.value == ''){frmMeisai.txtKakekumi.value = 0;}
	frmMeisai.txtKakekumi.value = cfChgStrToNum(frmMeisai.txtKakekumi.value)
	if (csFuncIsBlank(document.frmMeisai.txtKakekumi,"掛売組数")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtKakekumi)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txtKakekumi,6,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txtKakekumi)==false){return false;}
	cfFormatNumber(frmMeisai.txtKakekumi,6,0,1,false)
	//掛売金額
	
	if (frmMeisai.txtKake.value == ''){frmMeisai.txtKake.value = 0;}
	frmMeisai.txtKake.value = cfChgStrToNum(frmMeisai.txtKake.value)
	if (csFuncIsBlank(document.frmMeisai.txtKake,"掛売金額")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtKake)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txtKake,9,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txtKake)==false){return false;}
	cfFormatNumber(frmMeisai.txtKake,9,0,1,false)
	//端数値引組数
	
	if (frmMeisai.txtHasukumi.value == ''){frmMeisai.txtHasukumi.value = 0;}
	frmMeisai.txtHasukumi.value = cfChgStrToNum(frmMeisai.txtHasukumi.value)
	if (csFuncIsBlank(document.frmMeisai.txtHasukumi,"端数値引組数")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtHasukumi)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txtHasukumi,6,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txtHasukumi)==false){return false;}
	cfFormatNumber(frmMeisai.txtHasukumi,6,0,1,false)
	//端数値引金額
	
	if (frmMeisai.txtHasu.value == ''){frmMeisai.txtHasu.value = 0;}
	frmMeisai.txtHasu.value = cfChgStrToNum(frmMeisai.txtHasu.value)
	if (csFuncIsBlank(document.frmMeisai.txtHasu,"端数値引金額")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtHasu)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txtHasu,9,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txtHasu)==false){return false;}
	cfFormatNumber(frmMeisai.txtHasu,9,0,1,false)
	//戻し件数
	
	if (frmMeisai.txtModoken.value == ''){frmMeisai.txtModoken.value = 0;}
	frmMeisai.txtModoken.value = cfChgStrToNum(frmMeisai.txtModoken.value)
	if (csFuncIsBlank(document.frmMeisai.txtModoken,"戻し件数")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtModoken)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txtModoken,6,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txtModoken)==false){return false;}
	cfFormatNumber(frmMeisai.txtModoken,6,0,1,false)
	//戻し金額
	
	if (frmMeisai.txtModo.value == ''){frmMeisai.txtModo.value = 0;}
	frmMeisai.txtModo.value = cfChgStrToNum(frmMeisai.txtModo.value)
	if (csFuncIsBlank(document.frmMeisai.txtModo,"戻し金額")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtModo)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txtModo,9,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txtModo)==false){return false;}
	cfFormatNumber(frmMeisai.txtModo,9,0,1,false)
	//訂正件数
	
	if (frmMeisai.txtTeiken.value == ''){frmMeisai.txtTeiken.value = 0;}
	frmMeisai.txtTeiken.value = cfChgStrToNum(frmMeisai.txtTeiken.value)
	if (csFuncIsBlank(document.frmMeisai.txtTeiken,"訂正件数")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtTeiken)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txtTeiken,6,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txtTeiken)==false){return false;}
	cfFormatNumber(frmMeisai.txtTeiken,6,0,1,false)
	//訂正金額
	
	if (frmMeisai.txtTei.value == ''){frmMeisai.txtTei.value = 0;}
	frmMeisai.txtTei.value = cfChgStrToNum(frmMeisai.txtTei.value)
	if (csFuncIsBlank(document.frmMeisai.txtTei,"訂正金額")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtTei)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txtTei,9,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txtTei)==false){return false;}
	cfFormatNumber(frmMeisai.txtTei,9,0,1,false)
	//準備金
	
	if (frmMeisai.txtJyunbi.value == ''){frmMeisai.txtJyunbi.value = 0;}
	frmMeisai.txtJyunbi.value = cfChgStrToNum(frmMeisai.txtJyunbi.value)
	if (csFuncIsBlank(document.frmMeisai.txtJyunbi,"準備金")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtJyunbi)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txtJyunbi,9,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txtJyunbi)==false){return false;}
	cfFormatNumber(frmMeisai.txtJyunbi,9,0,1,false)
	//現金売上
	//if (frmMeisai.txtGenuri.value == ''){frmMeisai.txtGenuri.value = 0;}
	//if (csFuncIsBlank(document.frmMeisai.txtGenuri,"現金売上")==false){return false;}
	//if (csFuncToHankaku(document.frmMeisai.txtGenuri)==false){return false;}
	//if (csFuncIsNumeric2(document.frmMeisai.txtGenuri,9,0)==false){return false;}
	//if (afPluschk(document.frmMeisai.txtGenuri)==false){return false;}
	//入金件数
	
	if (frmMeisai.txtNyuken.value == ''){frmMeisai.txtNyuken.value = 0;}
	frmMeisai.txtNyuken.value = cfChgStrToNum(frmMeisai.txtNyuken.value)
	if (csFuncIsBlank(document.frmMeisai.txtNyuken,"入金件数")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtNyuken)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txtNyuken,6,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txtNyuken)==false){return false;}
	cfFormatNumber(frmMeisai.txtNyuken,6,0,1,false)
	//入金金額
	
	if (frmMeisai.txtNyu.value == ''){frmMeisai.txtNyu.value = 0;}
	frmMeisai.txtNyu.value = cfChgStrToNum(frmMeisai.txtNyu.value)
	if (csFuncIsBlank(document.frmMeisai.txtNyu,"入金金額")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtNyu)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txtNyu,9,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txtNyu)==false){return false;}
	cfFormatNumber(frmMeisai.txtNyu,9,0,1,false)
	//出金件数
	
	if (frmMeisai.txtSyuken.value == ''){frmMeisai.txtSyuken.value = 0;}
	frmMeisai.txtSyuken.value = cfChgStrToNum(frmMeisai.txtSyuken.value)
	if (csFuncIsBlank(document.frmMeisai.txtSyuken,"出金件数")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtSyuken)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txtSyuken,6,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txtSyuken)==false){return false;}
	cfFormatNumber(frmMeisai.txtSyuken,6,0,1,false)
	//出金金額
	
	if (frmMeisai.txtSyu.value == ''){frmMeisai.txtSyu.value = 0;}
	frmMeisai.txtSyu.value = cfChgStrToNum(frmMeisai.txtSyu.value)
	if (csFuncIsBlank(document.frmMeisai.txtSyu,"出金金額")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtSyu)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txtSyu,9,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txtSyu)==false){return false;}
	cfFormatNumber(frmMeisai.txtSyu,9,0,1,false)
	//返金件数
	
	if (frmMeisai.txtHenken.value == ''){frmMeisai.txtHenken.value = 0;}
	frmMeisai.txtHenken.value = cfChgStrToNum(frmMeisai.txtHenken.value)
	if (csFuncIsBlank(document.frmMeisai.txtHenken,"返金件数")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtHenken)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txtHenken,6,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txtHenken)==false){return false;}
	cfFormatNumber(frmMeisai.txtHenken,6,0,1,false)
	//返金金額
	
	if (frmMeisai.txtHen.value == ''){frmMeisai.txtHen.value = 0;}
	frmMeisai.txtHen.value = cfChgStrToNum(frmMeisai.txtHen.value)
	if (csFuncIsBlank(document.frmMeisai.txtHen,"返金金額")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtHen)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txtHen,9,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txtHen)==false){return false;}
	cfFormatNumber(frmMeisai.txtHen,9,0,1,false)
	//レジ残高
	
	if (frmMeisai.txtRejiZan.value == ''){frmMeisai.txtRejiZan.value = 0;}
	frmMeisai.txtRejiZan.value = cfChgStrToNum(frmMeisai.txtRejiZan.value)
	if (csFuncIsBlank(document.frmMeisai.txtRejiZan,"レジ残高")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtRejiZan)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txtRejiZan,9,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txtRejiZan)==false){return false;}
	cfFormatNumber(frmMeisai.txtRejiZan,9,0,1,false)
	//過不足
	txtKabu.innerHTML = cfChgStrToNum(txtKabu.innerHTML)
	if (txtKabu.innerHTML>999999999 || txtKabu.innerHTML<-999999999){
		alert("過不足がｵｰﾊﾞｰﾌﾛｰしました");
		txtKabu.innerHTML=afCanma(txtKabu.innerHTML)
		return false;
	}
	txtKabu.innerHTML=afCanma(txtKabu.innerHTML)
	//銀行入金額
	txtGinnyu.innerHTML = cfChgStrToNum(txtGinnyu.innerHTML)
	if (txtGinnyu.innerHTML>999999999 || txtGinnyu.innerHTML<-999999999){
		alert("銀行入金額がｵｰﾊﾞｰﾌﾛｰしました");
		txtGinnyu.innerHTML=afCanma(txtGinnyu.innerHTML)
		return false;
	}
	txtGinnyu.innerHTML=afCanma(txtGinnyu.innerHTML)
	//if (frmMeisai.txtGinnyu.innerHTML == ''){frmMeisai.txtGinnyu.value = 0;}
	//if (csFuncIsBlank(document.frmMeisai.txtGinnyu,"銀行入金額")==false){return false;}
	//if (csFuncToHankaku(document.frmMeisai.txtGinnyu)==false){return false;}
	//if (csFuncIsNumeric2(document.frmMeisai.txtGinnyu,9,0)==false){return false;}
	//釣銭回収額
	
	if (frmMeisai.txtTuri.value == ''){frmMeisai.txtTuri.value = 0;}
	frmMeisai.txtTuri.value = cfChgStrToNum(frmMeisai.txtTuri.value)
	if (csFuncIsBlank(document.frmMeisai.txtTuri,"釣銭回収額")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtTuri)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txtTuri,9,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txtTuri)==false){return false;}
	cfFormatNumber(frmMeisai.txtTuri,9,0,1,false)
	//仕入準備金
	
	if (frmMeisai.txtShiireJ.value == ''){frmMeisai.txtShiireJ.value = 0;}
	frmMeisai.txtShiireJ.value = cfChgStrToNum(frmMeisai.txtShiireJ.value)
	if (csFuncIsBlank(document.frmMeisai.txtShiireJ,"仕入準備金")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtShiireJ)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txtShiireJ,9,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txtShiireJ)==false){return false;}
	cfFormatNumber(frmMeisai.txtShiireJ,9,0,1,false)
	//仕入金
	
	if (frmMeisai.txtShiire.value == ''){frmMeisai.txtShiire.value = 0;}
	frmMeisai.txtShiire.value = cfChgStrToNum(frmMeisai.txtShiire.value)
	if (csFuncIsBlank(document.frmMeisai.txtShiire,"仕入金")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtShiire)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txtShiire,9,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txtShiire)==false){return false;}
	cfFormatNumber(frmMeisai.txtShiire,9,0,1,false)
	//繰越準備金
	
	if (frmMeisai.txtKuri.value == ''){frmMeisai.txtKuri.value = 0;}
	frmMeisai.txtKuri.value = cfChgStrToNum(frmMeisai.txtKuri.value)
	if (csFuncIsBlank(document.frmMeisai.txtKuri,"繰越準備金")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtKuri)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txtKuri,9,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txtKuri)==false){return false;}
	cfFormatNumber(frmMeisai.txtKuri,9,0,1,false)
	//入金後過不足
	txtNyukabu.innerHTML = cfChgStrToNum(txtNyukabu.innerHTML)
	if (txtNyukabu.innerHTML>999999999 || txtNyukabu.innerHTML<-999999999){
		alert("入金後過不足がｵｰﾊﾞｰﾌﾛｰしました");
		txtNyukabu.innerHTML=afCanma(txtNyukabu.innerHTML)
		return false;
	}
	txtNyukabu.innerHTML=afCanma(txtNyukabu.innerHTML)
	//if (frmMeisai.txtNyukabu.value == ''){frmMeisai.txtNyukabu.value = 0;}
	//if (csFuncIsBlank(document.frmMeisai.txtNyukabu,"入金後過不足")==false){return false;}
	//if (csFuncToHankaku(document.frmMeisai.txtNyukabu)==false){return false;}
	//if (csFuncIsNumeric2(document.frmMeisai.txtNyukabu,9,0)==false){return false;}
	//金種10000
	if (frmMeisai.txt10000.value == ''){frmMeisai.txt10000.value = 0;}
	if (csFuncIsBlank(document.frmMeisai.txt10000,"金種10000")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txt10000)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txt10000,6,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txt10000)==false){return false;}
	//金種5000
	if (frmMeisai.txt5000.value == ''){frmMeisai.txt5000.value = 0;}
	if (csFuncIsBlank(document.frmMeisai.txt5000,"金種5000")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txt5000)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txt5000,6,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txt5000)==false){return false;}
	//金種2000
	if (frmMeisai.txt2000.value == ''){frmMeisai.txt2000.value = 0;}
	if (csFuncIsBlank(document.frmMeisai.txt2000,"金種2000")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txt2000)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txt2000,6,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txt2000)==false){return false;}
	//金種1000
	if (frmMeisai.txt1000.value == ''){frmMeisai.txt1000.value = 0;}
	if (csFuncIsBlank(document.frmMeisai.txt1000,"金種1000")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txt1000)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txt1000,6,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txt1000)==false){return false;}
	//金種500
	if (frmMeisai.txt500.value == ''){frmMeisai.txt500.value = 0;}
	if (csFuncIsBlank(document.frmMeisai.txt500,"金種500")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txt500)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txt500,6,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txt500)==false){return false;}
	//金種100
	if (frmMeisai.txt100.value == ''){frmMeisai.txt100.value = 0;}
	if (csFuncIsBlank(document.frmMeisai.txt100,"金種100")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txt100)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txt100,6,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txt100)==false){return false;}
	//金種50
	if (frmMeisai.txt50.value == ''){frmMeisai.txt50.value = 0;}
	if (csFuncIsBlank(document.frmMeisai.txt50,"金種50")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txt50)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txt50,6,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txt50)==false){return false;}
	//金種10
	if (frmMeisai.txt10.value == ''){frmMeisai.txt10.value = 0;}
	if (csFuncIsBlank(document.frmMeisai.txt10,"金種10")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txt10)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txt10,6,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txt10)==false){return false;}
	//金種5
	if (frmMeisai.txt5.value == ''){frmMeisai.txt5.value = 0;}
	if (csFuncIsBlank(document.frmMeisai.txt5,"金種5")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txt5)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txt5,6,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txt5)==false){return false;}
	//金種1
	
	if (frmMeisai.txt1.value == ''){frmMeisai.txt1.value = 0;}
	if (csFuncIsBlank(document.frmMeisai.txt1,"金種1")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txt1)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txt1,6,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txt1)==false){return false;}
	 

	return true;
}
<% call csFuncIsBlank %>
<% call csFuncToHankaku %>
<% call csFuncIsNumeric2 %>

function afErrorchk()
{
/*	
	//レジ残高,金種金額合計-----銀行入金額、金種金額合計
	if (frmMeisai.hidKingou.value == txtGinnyu.innerHTML)
	{
		return true;
	}
	else
	{
		alert("レジ残高と金種金額合計が異なります")
		return false;
	} 
*/
}

function afPluschk(xObject)
{
	//マイナス入力チェック
	//メッセージ表示・セットフォーカス
	var xVal = xObject.value;
	if(xVal<0)
	{
		alert("0以上を入力して下さい");
		//ロックされていない場合のみセットフォーカス
		if(xObject.disabled == false){
			xObject.focus();
		}
		return false;
	}
}
function afCanmaFormat()
{	if (frmMeisai.txtSoto.value == ''){frmMeisai.txtSoto.value = 0;}
	frmMeisai.txtSoto.value = cfChgStrToNum(frmMeisai.txtSoto.value)
	if (frmMeisai.txtSoto.value>999999999){alert("9桁以上の入力はできません");frmMeisai.txtSoto.focus();return false;}
	if (csFuncIsBlank(document.frmMeisai.txtSoto,"外税対象売上")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtSoto)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txtSoto,9,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txtSoto)==false){return false;}
	cfFormatNumber(frmMeisai.txtSoto,9,0,1,false)
	
	if (frmMeisai.txtUchi.value == ''){frmMeisai.txtUchi.value = 0;}
	frmMeisai.txtUchi.value = cfChgStrToNum(frmMeisai.txtUchi.value)
	if (frmMeisai.txtUchi.value>999999999){alert("9桁以上の入力はできません");frmMeisai.txtUchi.focus();return false;}
	if (csFuncIsBlank(document.frmMeisai.txtUchi,"内税対象売上")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtUchi)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txtUchi,9,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txtUchi)==false){return false;}
	cfFormatNumber(frmMeisai.txtUchi,9,0,1,false)
	
	if (frmMeisai.txtHika.value == ''){frmMeisai.txtHika.value = 0;}
	frmMeisai.txtHika.value = cfChgStrToNum(frmMeisai.txtHika.value)
	if (frmMeisai.txtHika.value>999999999){alert("9桁以上の入力はできません");frmMeisai.txtHika.focus();return false;}
	
	if (csFuncIsBlank(document.frmMeisai.txtHika,"非課税対象売上")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtHika)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txtHika,9,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txtHika)==false){return false;}
	cfFormatNumber(frmMeisai.txtHika,9,0,1,false)
	
	if (frmMeisai.txtWaribikiKumi.value == ''){frmMeisai.txtWaribikiKumi.value = 0;}
	frmMeisai.txtWaribikiKumi.value = cfChgStrToNum(frmMeisai.txtWaribikiKumi.value)
	if (frmMeisai.txtWaribikiKumi.value>999999){alert("6桁以上の入力はできません");frmMeisai.txtWaribikiKumi.focus();return false;}
	
	if (csFuncIsBlank(document.frmMeisai.txtWaribikiKumi,"割引組数")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtWaribikiKumi)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txtWaribikiKumi,6,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txtWaribikiKumi)==false){return false;}
	cfFormatNumber(frmMeisai.txtWaribikiKumi,6,0,1,false)
	
	if (frmMeisai.txtNebikiKumi.value == ''){frmMeisai.txtNebikiKumi.value = 0;}
	frmMeisai.txtNebikiKumi.value = cfChgStrToNum(frmMeisai.txtNebikiKumi.value)
	if (frmMeisai.txtNebikiKumi.value>999999){alert("6桁以上の入力はできません");frmMeisai.txtNebikiKumi.focus();return false;}
	
	if (csFuncIsBlank(document.frmMeisai.txtNebikiKumi,"値引組数")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtNebikiKumi)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txtNebikiKumi,6,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txtNebikiKumi)==false){return false;}
	cfFormatNumber(frmMeisai.txtNebikiKumi,6,0,1,false)
	
	if (frmMeisai.txtHansokuKumi.value == ''){frmMeisai.txtHansokuKumi.value = 0;}
	frmMeisai.txtHansokuKumi.value = cfChgStrToNum(frmMeisai.txtHansokuKumi.value)
	if (frmMeisai.txtHansokuKumi.value>999999){alert("6桁以上の入力はできません");frmMeisai.txtHansokuKumi.focus();return false;}
	
	if (csFuncIsBlank(document.frmMeisai.txtHansokuKumi,"販促組数")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtHansokuKumi)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txtHansokuKumi,6,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txtHansokuKumi)==false){return false;}
	cfFormatNumber(frmMeisai.txtHansokuKumi,6,0,1,false)
	
	if (frmMeisai.txtKumi.value == ''){frmMeisai.txtSouuri.value = 0;}
	frmMeisai.txtKumi.value = cfChgStrToNum(frmMeisai.txtKumi.value)
	if (frmMeisai.txtKumi.value>999999){alert("6桁以上の入力はできません");frmMeisai.txtKumi.focus();return false;}
	
	if (csFuncIsBlank(document.frmMeisai.txtKumi,"組数")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtKumi)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txtKumi,6,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txtKumi)==false){return false;}
	cfFormatNumber(frmMeisai.txtKumi,6,0,1,false)
	
	if (frmMeisai.txtKyaku.value == ''){frmMeisai.txtKyaku.value = 0;}
	frmMeisai.txtKyaku.value = cfChgStrToNum(frmMeisai.txtKyaku.value)
	if (frmMeisai.txtKyaku.value>999999){alert("6桁以上の入力はできません");frmMeisai.txtKyaku.focus();return false;}
	
	if (csFuncIsBlank(document.frmMeisai.txtKyaku,"客数")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtKyaku)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txtKyaku,6,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txtKyaku)==false){return false;}
	cfFormatNumber(frmMeisai.txtKyaku,6,0,1,false)
	
	if (frmMeisai.txtGenkumi.value == ''){frmMeisai.txtGenkumi.value = 0;}
	frmMeisai.txtGenkumi.value = cfChgStrToNum(frmMeisai.txtGenkumi.value)
	if (frmMeisai.txtGenkumi.value>999999){alert("6桁以上の入力はできません");frmMeisai.txtGenkumi.focus();return false;}
	
	if (csFuncIsBlank(document.frmMeisai.txtGenkumi,"現金組数")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtGenkumi)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txtGenkumi,6,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txtGenkumi)==false){return false;}
	cfFormatNumber(frmMeisai.txtGenkumi,6,0,1,false)
	
	if (frmMeisai.txtCrekumi.value == ''){frmMeisai.txtCrekumi.value = 0;}
	frmMeisai.txtCrekumi.value = cfChgStrToNum(frmMeisai.txtCrekumi.value)
	if (frmMeisai.txtCrekumi.value>999999){alert("6桁以上の入力はできません");frmMeisai.txtCrekumi.focus();return false;}
	
	if (csFuncIsBlank(document.frmMeisai.txtCrekumi,"ｸﾚｼﾞｯﾄ組数")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtCrekumi)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txtCrekumi,6,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txtCrekumi)==false){return false;}
	cfFormatNumber(frmMeisai.txtCrekumi,6,0,1,false)
	
	if (frmMeisai.txtKinkumi.value == ''){frmMeisai.txtKinkumi.value = 0;}
	frmMeisai.txtKinkumi.value = cfChgStrToNum(frmMeisai.txtKinkumi.value)
	if (frmMeisai.txtKinkumi.value>999999){alert("6桁以上の入力はできません");frmMeisai.txtKinkumi.focus();return false;}
	
	if (csFuncIsBlank(document.frmMeisai.txtKinkumi,"金券組数")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtKinkumi)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txtKinkumi,6,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txtKinkumi)==false){return false;}
	cfFormatNumber(frmMeisai.txtKinkumi,6,0,1,false)
	
	if (frmMeisai.txtCTAkumi.value == ''){frmMeisai.txtCTAkumi.value = 0;}
	frmMeisai.txtCTAkumi.value = cfChgStrToNum(frmMeisai.txtCTAkumi.value)
	if (frmMeisai.txtCTAkumi.value>999999){alert("6桁以上の入力はできません");frmMeisai.txtCTAkumi.focus();return false;}
	
	if (csFuncIsBlank(document.frmMeisai.txtCTAkumi,"ｸｰﾎﾟﾝ釣銭有り組数")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtCTAkumi)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txtCTAkumi,6,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txtCTAkumi)==false){return false;}
	cfFormatNumber(frmMeisai.txtCTAkumi,6,0,1,false)
	
	if (frmMeisai.txtCTNkumi.value == ''){frmMeisai.txtCTNkumi.value = 0;}
	frmMeisai.txtCTNkumi.value = cfChgStrToNum(frmMeisai.txtCTNkumi.value)
	if (frmMeisai.txtCTNkumi.value>999999){alert("6桁以上の入力はできません");frmMeisai.txtCTNkumi.focus();return false;}
	
	if (csFuncIsBlank(document.frmMeisai.txtCTNkumi,"ｸｰﾎﾟﾝ釣銭無し組数")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtCTNkumi)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txtCTNkumi,6,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txtCTNkumi)==false){return false;}
	cfFormatNumber(frmMeisai.txtCTNkumi,6,0,1,false)
	
	if (frmMeisai.txtKakekumi.value == ''){frmMeisai.txtKakekumi.value = 0;}
	frmMeisai.txtKakekumi.value = cfChgStrToNum(frmMeisai.txtKakekumi.value)
	if (frmMeisai.txtKakekumi.value>999999){alert("6桁以上の入力はできません");frmMeisai.txtKakekumi.focus();return false;}
	
	if (csFuncIsBlank(document.frmMeisai.txtKakekumi,"掛売組数")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtKakekumi)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txtKakekumi,6,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txtKakekumi)==false){return false;}
	cfFormatNumber(frmMeisai.txtKakekumi,6,0,1,false)
	
	if (frmMeisai.txtHasukumi.value == ''){frmMeisai.txtHasukumi.value = 0;}
	frmMeisai.txtHasukumi.value = cfChgStrToNum(frmMeisai.txtHasukumi.value)
	if (frmMeisai.txtHasukumi.value>999999){alert("6桁以上の入力はできません");frmMeisai.txtHasukumi.focus();return false;}
	
	if (csFuncIsBlank(document.frmMeisai.txtHasukumi,"端数値引組数")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtHasukumi)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txtHasukumi,6,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txtHasukumi)==false){return false;}
	cfFormatNumber(frmMeisai.txtHasukumi,6,0,1,false)
	
	if (frmMeisai.txtModoken.value == ''){frmMeisai.txtModoken.value = 0;}
	frmMeisai.txtModoken.value = cfChgStrToNum(frmMeisai.txtModoken.value)
	if (frmMeisai.txtModoken.value>999999){alert("6桁以上の入力はできません");frmMeisai.txtModoken.focus();return false;}
	
	if (csFuncIsBlank(document.frmMeisai.txtModoken,"戻し件数")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtModoken)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txtModoken,6,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txtModoken)==false){return false;}
	cfFormatNumber(frmMeisai.txtModoken,6,0,1,false)
	
	if (frmMeisai.txtTeiken.value == ''){frmMeisai.txtTeiken.value = 0;}
	frmMeisai.txtTeiken.value = cfChgStrToNum(frmMeisai.txtTeiken.value)
	if (frmMeisai.txtTeiken.value>999999){alert("6桁以上の入力はできません");frmMeisai.txtTeiken.focus();return false;}
	
	if (csFuncIsBlank(document.frmMeisai.txtTeiken,"訂正件数")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtTeiken)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txtTeiken,6,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txtTeiken)==false){return false;}
	cfFormatNumber(frmMeisai.txtTeiken,6,0,1,false)
	
	if (frmMeisai.txtNyuken.value == ''){frmMeisai.txtNyuken.value = 0;}
	frmMeisai.txtNyuken.value = cfChgStrToNum(frmMeisai.txtNyuken.value)
	if (frmMeisai.txtNyuken.value>999999){alert("6桁以上の入力はできません");frmMeisai.txtNyuken.focus();return false;}
	
	if (csFuncIsBlank(document.frmMeisai.txtNyuken,"入金件数")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtNyuken)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txtNyuken,6,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txtNyuken)==false){return false;}
	cfFormatNumber(frmMeisai.txtNyuken,6,0,1,false)
	
	if (frmMeisai.txtSyuken.value == ''){frmMeisai.txtSyuken.value = 0;}
	frmMeisai.txtSyuken.value = cfChgStrToNum(frmMeisai.txtSyuken.value)
	if (frmMeisai.txtSyuken.value>999999){alert("6桁以上の入力はできません");frmMeisai.txtSyuken.focus();return false;}
	
	if (csFuncIsBlank(document.frmMeisai.txtSyuken,"出金件数")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtSyuken)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txtSyuken,6,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txtSyuken)==false){return false;}
	cfFormatNumber(frmMeisai.txtSyuken,6,0,1,false)
	
	if (frmMeisai.txtHenken.value == ''){frmMeisai.txtHenken.value = 0;}
	frmMeisai.txtHenken.value = cfChgStrToNum(frmMeisai.txtHenken.value)
	if (frmMeisai.txtHenken.value>999999){alert("6桁以上の入力はできません");frmMeisai.txtHenken.focus();return false;}
	
	if (csFuncIsBlank(document.frmMeisai.txtHenken,"返金件数")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtHenken)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txtHenken,6,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txtHenken)==false){return false;}
	cfFormatNumber(frmMeisai.txtHenken,6,0,1,false)
	
	if (frmMeisai.txtModo.value == ''){frmMeisai.txtModo.value = 0;}
	frmMeisai.txtModo.value = cfChgStrToNum(frmMeisai.txtModo.value)
	if (frmMeisai.txtModo.value>999999999){alert("9桁以上の入力はできません");frmMeisai.txtModo.focus();return false;}
	
	if (csFuncIsBlank(document.frmMeisai.txtModo,"戻し金額")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtModo)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txtModo,9,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txtModo)==false){return false;}
	cfFormatNumber(frmMeisai.txtModo,9,0,1,false)
	
	if (frmMeisai.txtTei.value == ''){frmMeisai.txtTei.value = 0;}
	frmMeisai.txtTei.value = cfChgStrToNum(frmMeisai.txtTei.value)
	if (frmMeisai.txtTei.value>999999999){alert("9桁以上の入力はできません");frmMeisai.txtTei.focus();return false;}
	
	if (csFuncIsBlank(document.frmMeisai.txtTei,"訂正金額")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtTei)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txtTei,9,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txtTei)==false){return false;}
	cfFormatNumber(frmMeisai.txtTei,9,0,1,false)
	
	if (frmMeisai.txtCre.value == ''){frmMeisai.txtCre.value = 0;}
	frmMeisai.txtCre.value = cfChgStrToNum(frmMeisai.txtCre.value)
	if (frmMeisai.txtCre.value>999999999){alert("9桁以上の入力はできません");frmMeisai.txtCre.focus();return false;}
	
	if (csFuncIsBlank(document.frmMeisai.txtCre,"ｸﾚｼﾞｯﾄ金額")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtCre)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txtCre,9,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txtCre)==false){return false;}
	cfFormatNumber(frmMeisai.txtCre,9,0,1,false)
	
	if (frmMeisai.txtKin.value == ''){frmMeisai.txtKin.value = 0;}
	frmMeisai.txtKin.value = cfChgStrToNum(frmMeisai.txtKin.value)
	if (frmMeisai.txtKin.value>999999999){alert("9桁以上の入力はできません");frmMeisai.txtKin.focus();return false;}
	
	if (csFuncIsBlank(document.frmMeisai.txtKin,"金券金額")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtKin)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txtKin,9,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txtKin)==false){return false;}
	cfFormatNumber(frmMeisai.txtKin,9,0,1,false)
	
	if (frmMeisai.txtCTA.value == ''){frmMeisai.txtCTA.value = 0;}
	frmMeisai.txtCTA.value = cfChgStrToNum(frmMeisai.txtCTA.value)
	if (frmMeisai.txtCTA.value>999999999){alert("9桁以上の入力はできません");frmMeisai.txtCTA.focus();return false;}
	
	if (csFuncIsBlank(document.frmMeisai.txtCTA,"ｸｰﾎﾟﾝ釣銭有り金額")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtCTA)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txtCTA,9,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txtCTA)==false){return false;}
	cfFormatNumber(frmMeisai.txtCTA,9,0,1,false)
	
	if (frmMeisai.txtCTN.value == ''){frmMeisai.txtCTN.value = 0;}
	frmMeisai.txtCTN.value = cfChgStrToNum(frmMeisai.txtCTN.value)
	if (frmMeisai.txtCTN.value>999999999){alert("9桁以上の入力はできません");frmMeisai.txtCTN.focus();return false;}
	
	if (csFuncIsBlank(document.frmMeisai.txtCTN,"ｸｰﾎﾟﾝ釣銭無し金額")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtCTN)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txtCTN,9,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txtCTN)==false){return false;}
	cfFormatNumber(frmMeisai.txtCTN,9,0,1,false)
	
	if (frmMeisai.txtKake.value == ''){frmMeisai.txtKake.value = 0;}
	frmMeisai.txtKake.value = cfChgStrToNum(frmMeisai.txtKake.value)
	if (frmMeisai.txtKake.value>999999999){alert("9桁以上の入力はできません");frmMeisai.txtKake.focus();return false;}
	
	if (csFuncIsBlank(document.frmMeisai.txtKake,"掛売金額")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtKake)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txtKake,9,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txtKake)==false){return false;}
	cfFormatNumber(frmMeisai.txtKake,9,0,1,false)
	
	if (frmMeisai.txtTei.value == ''){frmMeisai.txtTei.value = 0;}
	frmMeisai.txtTei.value = cfChgStrToNum(frmMeisai.txtTei.value)
	if (frmMeisai.txtTei.value>999999999){alert("9桁以上の入力はできません");frmMeisai.txtTei.focus();return false;}
	
	if (csFuncIsBlank(document.frmMeisai.txtTei,"訂正金額")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtTei)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txtTei,9,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txtTei)==false){return false;}
	cfFormatNumber(frmMeisai.txtTei,9,0,1,false)
}

function afCanma(xNum)
{	
	/* カンマ編集を行う */
	var xNumeric;
	var v_point;
	var v_result = "";
	var v_offset = 0;
	
	if (xNum < 0){v_offset = 1;}		
	xNumeric = String(xNum);
	v_point = xNumeric.indexOf(".", 0);

	if (v_point >=0){
		v_result = xNumeric.substring(v_point, xNumeric.length);
		v_point = v_point - 1;
	} else {
		v_point = xNumeric.length - 1;
	}
		
	for (var i=v_point; i>=v_offset;){
		for (var j=0; j<3; j++){
			v_result = xNumeric.charAt(i--) + v_result;
			if (i < v_offset){break;}
		}
		if (j == 3){v_result = "," + v_result;}
	}
	if (xNum >= 0){}else{
		v_result = "-" + v_result
	}
	return(v_result);
}

function afKeisan(xHasu)
{	
	//"純売上"の計算
	if (frmMeisai.txtSouuri.value == ''){frmMeisai.txtSouuri.value = 0;}
	frmMeisai.txtSouuri.value = cfChgStrToNum(frmMeisai.txtSouuri.value)
	if (frmMeisai.txtSouuri.value>999999999){alert("9桁以上の入力はできません");frmMeisai.txtSouuri.focus();return false;}
	if (csFuncIsBlank(document.frmMeisai.txtSouuri,"総売上")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtSouuri)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txtSouuri,9,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txtSouuri)==false){return false;}

	if (frmMeisai.txtNebiki.value == ''){frmMeisai.txtNebiki.value = 0;}
	frmMeisai.txtNebiki.value = cfChgStrToNum(frmMeisai.txtNebiki.value)
	if (frmMeisai.txtNebiki.value>999999999){alert("9桁以上の入力はできません");frmMeisai.txtNebiki.focus();return false;}
	
	if (csFuncIsBlank(document.frmMeisai.txtNebiki,"値引金額")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtNebiki)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txtNebiki,9,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txtNebiki)==false){return false;}
	
	if (frmMeisai.txtHansoku.value == ''){frmMeisai.txtHansoku.value = 0;}
	frmMeisai.txtHansoku.value = cfChgStrToNum(frmMeisai.txtHansoku.value)
	if (frmMeisai.txtHansoku.value>999999999){alert("9桁以上の入力はできません");frmMeisai.txtHansoku.focus();return false;}
	
	if (csFuncIsBlank(document.frmMeisai.txtHansoku,"販促券金額")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtHansoku)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txtHansoku,9,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txtHansoku)==false){return false;}
	
	if (frmMeisai.txtWaribiki.value == ''){frmMeisai.txtWaribiki.value = 0;}
	frmMeisai.txtWaribiki.value = cfChgStrToNum(frmMeisai.txtWaribiki.value)
	if (frmMeisai.txtWaribiki.value>999999999){alert("9桁以上の入力はできません");frmMeisai.txtWaribiki.focus();return false;}
	
	if (csFuncIsBlank(document.frmMeisai.txtWaribiki,"割引金額")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtWaribiki)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txtWaribiki,9,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txtWaribiki)==false){return false;}
	
	if (frmMeisai.txtService.value == ''){frmMeisai.txtService.value = 0;}
	frmMeisai.txtService.value = cfChgStrToNum(frmMeisai.txtService.value)
	if (frmMeisai.txtService.value>999999999){alert("9桁以上の入力はできません");frmMeisai.txtService.focus();return false;}
	
	if (csFuncIsBlank(document.frmMeisai.txtService,"ｻｰﾋﾞｽ料")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtService)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txtService,9,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txtService)==false){return false;}
	
	if (frmMeisai.txtHasu.value == ''){frmMeisai.txtHasu.value = 0;}
	frmMeisai.txtHasu.value = cfChgStrToNum(frmMeisai.txtHasu.value)
	if (cfChgStrToNum(frmMeisai.txtHasu.value)>999999999){alert("9桁以上の入力はできません");frmMeisai.txtHasu.focus();return false;}
	
	if (csFuncIsBlank(document.frmMeisai.txtHasu,"端数値引金額")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtHasu)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txtHasu,9,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txtHasu)==false){return false;}
	
	var Sou = frmMeisai.txtSouuri.value;
	var Wari = frmMeisai.txtWaribiki.value;
	var Nebi = frmMeisai.txtNebiki.value;
	var Han = frmMeisai.txtHansoku.value;
	var Ser = frmMeisai.txtService.value;
	var Hasu = frmMeisai.txtHasu.value;
	var Jyun;
	var go;
	
	
	//端数値引区分による判断
	if (xHasu==0)
	{
		Jyun = eval(Sou) - eval(Wari) - eval(Nebi) - eval(Han) + eval(Ser);			//純売上
		go = eval(Sou) - eval(Wari) - eval(Nebi) - eval(Han);
		
	}else
	{
		Jyun = eval(Sou) - eval(Wari) - eval(Nebi) - eval(Han) + eval(Ser)-eval(Hasu);	//純売上(-端数値引)
		go = eval(Sou) - eval(Wari) - eval(Nebi) - eval(Han)-eval(Hasu);  //値引後売上(-端数値引)
	}
	
	go=afCanma(go);
	txtNebikigo.innerHTML = go;	//値引後売上
	
	go=afCanma(Jyun);
	txtJyunuri.innerHTML = "";
	txtJyunuri.innerHTML = go;
	frmMeisai.hidJyun.value = Jyun;	//純売上
	
	cfFormatNumber(frmMeisai.txtSouuri,9,0,1,false)
	cfFormatNumber(frmMeisai.txtWaribiki,9,0,1,false)
	cfFormatNumber(frmMeisai.txtNebiki,9,0,1,false)
	cfFormatNumber(frmMeisai.txtHansoku,9,0,1,false)
	cfFormatNumber(frmMeisai.txtService,9,0,1,false)
	cfFormatNumber(frmMeisai.txtHasu,9,0,1,false)
	
	afGoukei();
}
function afGoukei()
{
	//"合計"の計算
	if (frmMeisai.txtSyouhi.value == ''){frmMeisai.txtSyouhi.value = 0;}
	frmMeisai.txtSyouhi.value = cfChgStrToNum(frmMeisai.txtSyouhi.value)
	if (cfChgStrToNum(frmMeisai.txtSyouhi.value)>999999999){alert("9桁以上の入力はできません");frmMeisai.txtSyouhi.focus();return false;}
	
	if (csFuncIsBlank(document.frmMeisai.txtSyouhi,"消費税")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtSyouhi)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txtSyouhi,9,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txtSyouhi)==false){return false;}
	
	if (frmMeisai.txtUchiSyouhi.value == ''){frmMeisai.txtUchiSyouhi.value = 0;}
	frmMeisai.txtUchiSyouhi.value = cfChgStrToNum(frmMeisai.txtUchiSyouhi.value)
	if (cfChgStrToNum(frmMeisai.txtUchiSyouhi.value)>999999999){alert("9桁以上の入力はできません");frmMeisai.txtUchiSyouhi.focus();return false;}
	
	if (csFuncIsBlank(document.frmMeisai.txtUchiSyouhi,"内税消費税")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtUchiSyouhi)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txtUchiSyouhi,9,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txtUchiSyouhi)==false){return false;}
	
	var Jyun = cfChgStrToNum(txtJyunuri.innerHTML);
	var Syou = frmMeisai.txtSyouhi.value;
	var Uchi = frmMeisai.txtUchiSyouhi.value;
	var Gou;
	
	Gou = eval(Jyun) + eval(Syou);			//合計
	Gou=afCanma(Gou);
	
	txtGoukei.innerHTML = "";
	txtGoukei.innerHTML = Gou;
	
	cfFormatNumber(frmMeisai.txtSyouhi,9,0,1,false)
	cfFormatNumber(frmMeisai.txtUchiSyouhi,9,0,1,false)
}
function afRiron()
{
	//"理論残高"の計算
	if (frmMeisai.txtJyunbi.value == ''){frmMeisai.txtJyunbi.value = 0;}
	frmMeisai.txtJyunbi.value = cfChgStrToNum(frmMeisai.txtJyunbi.value)
	if (cfChgStrToNum(frmMeisai.txtJyunbi.value)>999999999){alert("9桁以上の入力はできません");frmMeisai.txtJyunbi.focus();return false;}
	
	if (csFuncIsBlank(document.frmMeisai.txtJyunbi,"準備金")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtJyunbi)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txtJyunbi,9,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txtJyunbi)==false){return false;}
	
	if (frmMeisai.txtGen.value == ''){frmMeisai.txtGen.value = 0;}
	frmMeisai.txtGen.value = cfChgStrToNum(frmMeisai.txtGen.value)
	if (cfChgStrToNum(frmMeisai.txtGen.value)>999999999){alert("9桁以上の入力はできません");frmMeisai.txtGen.focus();return false;}
	
	if (csFuncIsBlank(document.frmMeisai.txtGen,"現金金額")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtGen)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txtGen,9,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txtGen)==false){return false;}
	
	if (frmMeisai.txtNyu.value == ''){frmMeisai.txtNyu.value = 0;}
	frmMeisai.txtNyu.value = cfChgStrToNum(frmMeisai.txtNyu.value)
	if (cfChgStrToNum(frmMeisai.txtNyu.value)>999999999){alert("9桁以上の入力はできません");frmMeisai.txtNyu.focus();return false;}
	
	if (csFuncIsBlank(document.frmMeisai.txtNyu,"入金金額")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtNyu)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txtNyu,9,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txtNyu)==false){return false;}
	
	if (frmMeisai.txtSyu.value == ''){frmMeisai.txtSyu.value = 0;}
	frmMeisai.txtSyu.value = cfChgStrToNum(frmMeisai.txtSyu.value)
	if (cfChgStrToNum(frmMeisai.txtSyu.value)>999999999){alert("9桁以上の入力はできません");frmMeisai.txtSyu.focus();return false;}
	
	if (csFuncIsBlank(document.frmMeisai.txtSyu,"出金金額")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtSyu)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txtSyu,9,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txtSyu)==false){return false;}
	
	if (frmMeisai.txtHen.value == ''){frmMeisai.txtHen.value = 0;}
	frmMeisai.txtHen.value = cfChgStrToNum(frmMeisai.txtHen.value)
	if (cfChgStrToNum(frmMeisai.txtHen.value)>999999999){alert("9桁以上の入力はできません");frmMeisai.txtHen.focus();return false;}
	
	if (csFuncIsBlank(document.frmMeisai.txtHen,"返金金額")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtHen)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txtHen,9,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txtHen)==false){return false;}
	
	var Jyun = frmMeisai.txtJyunbi.value;
	var Gen = frmMeisai.txtGen.value;
	var Nyu = frmMeisai.txtNyu.value;
	var Syutu = frmMeisai.txtSyu.value;
	var hen = frmMeisai.txtHen.value;
	var Riron;
	
	Riron = eval(Jyun) + eval(Gen) + eval(Nyu) - eval(Syutu) - eval(hen);	//理論残高
	
	Riron=afCanma(Riron);
	txtRiron.innerHTML ="";
	txtRiron.innerHTML =Riron;
	
	cfFormatNumber(frmMeisai.txtJyunbi,9,0,1,false)
	cfFormatNumber(frmMeisai.txtGen,9,0,1,false)
	cfFormatNumber(frmMeisai.txtNyu,9,0,1,false)
	cfFormatNumber(frmMeisai.txtSyu,9,0,1,false)
	cfFormatNumber(frmMeisai.txtHen,9,0,1,false)
	
	afMove();	
}

function afKinsyu(txtBox,txtGou,xSyu)
{
	//"金額"の計算
	
	if (txtBox.value == ''){txtBox.value = 0;}
	if (csFuncIsBlank(txtBox,txtBox)==false){return false;}
	if (csFuncToHankaku(txtBox)==false){return false;}
	if (csFuncIsNumeric2(txtBox,6,0)==false){return false;}
	if (afPluschk(txtBox)==false){return false;}
	
	var xValue = txtBox.value;
	var Kingaku;
	if (xValue == ''){xValue = 0;}
	
	Kingaku = eval(xValue) * eval(xSyu);					//金種別金額
	Kingaku=afCanma(Kingaku);
	txtGou.innerHTML = "";
	txtGou.innerHTML = Kingaku;
	afKinsyuGoukei();
}
function afKinsyuGoukei()
{
	//"金種合計"の計算
	if (frmMeisai.txt10000.value == ''){frmMeisai.txt10000.value = 0;}
	if (csFuncIsBlank(document.frmMeisai.txt10000,"金種10000")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txt10000)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txt10000,6,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txt10000)==false){return false;}
	if (frmMeisai.txt5000.value == ''){frmMeisai.txt5000.value = 0;}
	if (csFuncIsBlank(document.frmMeisai.txt5000,"金種5000")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txt5000)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txt5000,6,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txt5000)==false){return false;}
	if (frmMeisai.txt2000.value == ''){frmMeisai.txt2000.value = 0;}
	if (csFuncIsBlank(document.frmMeisai.txt2000,"金種2000")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txt2000)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txt2000,6,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txt2000)==false){return false;}
	if (frmMeisai.txt1000.value == ''){frmMeisai.txt1000.value = 0;}
	if (csFuncIsBlank(document.frmMeisai.txt1000,"金種1000")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txt1000)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txt1000,6,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txt1000)==false){return false;}
	if (frmMeisai.txt500.value == ''){frmMeisai.txt500.value = 0;}
	if (csFuncIsBlank(document.frmMeisai.txt500,"金種500")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txt500)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txt500,6,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txt500)==false){return false;}
	if (frmMeisai.txt100.value == ''){frmMeisai.txt100.value = 0;}
	if (csFuncIsBlank(document.frmMeisai.txt100,"金種100")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txt100)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txt100,6,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txt100)==false){return false;}
	if (frmMeisai.txt50.value == ''){frmMeisai.txt50.value = 0;}
	if (csFuncIsBlank(document.frmMeisai.txt50,"金種50")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txt50)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txt50,6,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txt50)==false){return false;}
	if (frmMeisai.txt10.value == ''){frmMeisai.txt10.value = 0;}
	if (csFuncIsBlank(document.frmMeisai.txt10,"金種10")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txt10)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txt10,6,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txt10)==false){return false;}
	if (frmMeisai.txt5.value == ''){frmMeisai.txt5.value = 0;}
	if (csFuncIsBlank(document.frmMeisai.txt5,"金種5")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txt5)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txt5,6,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txt5)==false){return false;}
	if (frmMeisai.txt1.value == ''){frmMeisai.txt1.value = 0;}
	if (csFuncIsBlank(document.frmMeisai.txt1,"金種1")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txt1)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txt1,6,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txt1)==false){return false;}
	
	var Manken = frmMeisai.txt10000.value;
	var ftken = frmMeisai.txt5000.value;
	var ttken = frmMeisai.txt2000.value;
	var tken = frmMeisai.txt1000.value;
	var fhken = frmMeisai.txt500.value;
	var ohken = frmMeisai.txt100.value;
	var fken = frmMeisai.txt50.value;
	var tenken = frmMeisai.txt10.value;
	var fiveken = frmMeisai.txt5.value;
	var oneken = frmMeisai.txt1.value;
	var goukei;
	var gou;
	goukei = eval(Manken) * 10000 + eval(ftken) * 5000 + eval(ttken) * 2000
		   + eval(tken) * 1000 + eval(fhken) * 500 + eval(ohken) * 100
		   + eval(fken) * 50 + eval(tenken) * 10 + eval(fiveken) * 5 + eval(oneken);
		   
	gou=afCanma(goukei);
	txtKG.innerHTML = "";
	txtKG.innerHTML = gou;				//金種金額総計
	frmMeisai.hidKingou.value = goukei;		//金種金額合計(隠し)			
	afMove()	
}
function afMove()
{
	//"過不足""レジ残金""入金後過不足""銀行入金額"の計算
	if (frmMeisai.txtRejiZan.value == ''){frmMeisai.txtRejiZan.value = 0;}
	frmMeisai.txtRejiZan.value = cfChgStrToNum(frmMeisai.txtRejiZan.value)
	if (cfChgStrToNum(frmMeisai.txtRejiZan.value)>999999999){alert("9桁以上の入力はできません");frmMeisai.txtRejiZan.focus();return false;}
	
	if (csFuncIsBlank(document.frmMeisai.txtRejiZan,"レジ残高")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtRejiZan)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txtRejiZan,9,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txtRejiZan)==false){return false;}
	
	if (frmMeisai.txtTuri.value == ''){frmMeisai.txtTuri.value = 0;}
	frmMeisai.txtTuri.value = cfChgStrToNum(frmMeisai.txtTuri.value)
	if (cfChgStrToNum(frmMeisai.txtTuri.value)>999999999){alert("9桁以上の入力はできません");frmMeisai.txtTuri.focus();return false;}
	
	if (csFuncIsBlank(document.frmMeisai.txtTuri,"釣銭回収額")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtTuri)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txtTuri,9,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txtTuri)==false){return false;}
	
	if (frmMeisai.txtShiireJ.value == ''){frmMeisai.txtShiireJ.value = 0;}
	frmMeisai.txtShiireJ.value = cfChgStrToNum(frmMeisai.txtShiireJ.value)
	if (cfChgStrToNum(frmMeisai.txtShiireJ.value)>999999999){alert("9桁以上の入力はできません");frmMeisai.txtShiireJ.focus();return false;}
	
	if (csFuncIsBlank(document.frmMeisai.txtShiireJ,"仕入準備金")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtShiireJ)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txtShiireJ,9,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txtShiireJ)==false){return false;}
	
	if (frmMeisai.txtShiire.value == ''){frmMeisai.txtShiire.value = 0;}
	frmMeisai.txtShiire.value = cfChgStrToNum(frmMeisai.txtShiire.value)
	if (cfChgStrToNum(frmMeisai.txtShiire.value)>999999999){alert("9桁以上の入力はできません");frmMeisai.txtShiire.focus();return false;}
	
	if (csFuncIsBlank(document.frmMeisai.txtShiire,"仕入金")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtShiire)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txtShiire,9,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txtShiire)==false){return false;}
	
	if (frmMeisai.txtKuri.value == ''){frmMeisai.txtKuri.value = 0;}
	frmMeisai.txtKuri.value = cfChgStrToNum(frmMeisai.txtKuri.value)
	if (cfChgStrToNum(frmMeisai.txtKuri.value)>999999999){alert("9桁以上の入力はできません");frmMeisai.txtKuri.focus();return false;}
	
	if (csFuncIsBlank(document.frmMeisai.txtKuri,"繰越準備金")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtKuri)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txtKuri,9,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txtKuri)==false){return false;}
	
	var Kei = cfChgStrToNum(txtKG.innerHTML) //金種合計
	var Daka = frmMeisai.txtRejiZan.value;	 //レジ残高
	var Shiire = frmMeisai.txtShiire.value	 //仕入金
	var ShiireJ = frmMeisai.txtShiireJ.value	//仕入準備金
	var Kuri = frmMeisai.txtKuri.value		 //繰越準備金
	var Turi = frmMeisai.txtTuri.value		 //釣銭回収額
	var Riron = cfChgStrToNum(txtRiron.innerHTML) //理論残高
	var Gin									 //銀行入金額
	var NyuKabu								//入金後過不足
	var Kabu								//過不足
	var retu
	
	retu=afCanma(Daka);
	txtZan.innerHTML = "";
	txtZan.innerHTML = retu;		//レジ残金
	
	Gin = eval(Daka) + eval(ShiireJ) - eval(Shiire) - eval(Kuri) - eval(Turi)
	retu=afCanma(Gin);
	txtGinnyu.innerHTML = "";
	txtGinnyu.innerHTML = retu;			//銀行入金額
	frmMeisai.hidGinnyu.value = Gin;	//銀行入金額(隠し)
	
	NyuKabu = eval(Kei) - eval(Gin)
	retu=afCanma(NyuKabu);
	txtNyukabu.innerHTML = "";
	txtNyukabu.innerHTML = retu;		//入金後過不足
	frmMeisai.hidNyugo.value = NyuKabu; //入金後過不足(隠し)
	
	Kabu = eval(Daka) - eval(Riron)
	
	retu=afCanma(Kabu);
	txtKabu.innerHTML = "";
	txtKabu.innerHTML = retu;		//過不足
	frmMeisai.hidKabu.value = Kabu; //過不足(隠し)
	
	cfFormatNumber(frmMeisai.txtRejiZan,9,0,1,false)
	cfFormatNumber(frmMeisai.txtShiire,9,0,1,false)
	cfFormatNumber(frmMeisai.txtShiireJ,9,0,1,false)
	cfFormatNumber(frmMeisai.txtKuri,9,0,1,false)
	cfFormatNumber(frmMeisai.txtTuri,9,0,1,false)
}
function afGen()
{
	//現金金額
	if (frmMeisai.txtGen.value == ''){frmMeisai.txtGen.value = 0;}
	frmMeisai.txtGen.value = cfChgStrToNum(frmMeisai.txtGen.value)
	if (cfChgStrToNum(frmMeisai.txtGen.value)>999999999){alert("9桁以上の入力はできません");frmMeisai.txtGen.focus();return false;}
	if (csFuncIsBlank(document.frmMeisai.txtGen,"現金金額")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtGen)==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txtGen,9,0)==false){return false;}
	if (afPluschk(document.frmMeisai.txtGen)==false){return false;}
	
	var Genkin = frmMeisai.txtGen.value;
	Genkin=afCanma(Genkin);
	txtGenuri.innerHTML = "";
	txtGenuri.innerHTML = Genkin; 
	
	afRiron();
}
-->
</script>
<%
Dim apintError
Dim aglngKigyoCd				'所属企業コード
Dim agintkbn 					'本部or店舗
Dim agstrDate					'対象日
Dim agstrDateF					'対象日FROM
Dim agstrSessionID
Dim agstrSysDate
Dim agintYoubi					'曜日区分
Dim agintKyujitu                '休日区分
Dim agintNendo                  '売上年度
Dim aglngSyucd                  '週CD
Dim agintTenpo				    '店舗ﾃﾞｰﾀ
Dim agstrSql

Dim agintNendoFlg
Dim agintGetudoFlg
Dim agstrKessanM
Dim agstrKessanD
Dim agstrDateN_F
Dim agstrDateN_T

Dim agvalTblData()				'検索結果データ配列
Dim apvalTblCnt					'検索結果データ
Dim agvalGouData()				'検索結果データ配列
Dim apvalGouCnt					'検索結果データ
Dim agvalTicData()				'検索結果データ
Dim apvalTicCnt					'検索結果データ配列
Dim apintTicketCnt

Dim apintKSFlg					'新規or更新判断
Dim apintSFlg					'削除ﾌﾗｸﾞ
Dim agintTenpoCD
Dim agintTicCnt

Dim agintMsg
Dim apstart
Dim agintTMflg
Dim YosanKyaku
Dim JissekiKyaku
Dim YosanKin
Dim JissekiKin
Dim Hiritu
Dim agintHasu
Dim agintHasuCnt

Dim aglngkoushin()

call cfFormatNumber

call asMain


Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/09/17 Ver 001 版数を001とする  by 宮城
'************************************************************************
	Dim apintIdx
	dim apintFhase
	
	'ｾｯｼｮﾝﾁｪｯｸ
	if not cfSessionChk then exit sub
	
	apintFhase = request("hidPhase")
	if apintFhase = 0 then				'----検索ボタン押下時----
		
		for apintIdx = 0 to 2
			select case apintIdx
			case 0
				'引継データの格納
				 apintError = Getdate
			case 1
				'ファイルの検索
				 apintError =  Kensaku
			case 2
				'HTML本文
				apintError =  SetHTML
			end select
			if apintError <> SQL_SUCCESS then
				call asErrorHTML(apintError)
				Exit Sub
			end if	
		next
	
	else								'----更新ボタン押下時----
		Redim preserve aglngkoushin(63)
		call asGetKoushinData			'更新時データ取得
		
		apintError = SearchDate		    'データ検索
		if apintError = SQL_NG then
			call asErrorHTML(apintError)
			Exit Sub
		end if
		call asMakedata					'新規用データ作成
						
		if not(cfConnectDatabase) then  'データベース接続
			call asDisplayMsg(99)			'接続エラー
			exit sub
		end if
	
		objConn.BeginTrans				'ﾄﾗﾝｻﾞｸｼｮﾝ
		
		if apintSFlg = 1 then			 'A_日別チケット売上F該当データ削除
			'既存データの削除
			apintError = DeleteTicDate
			if apintError = SQL_NG then
				objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
				call cfCloseDatabase		'接続解除
				call asErrorHTML(apintError)
				Exit Sub
			end if
		end if
		
		if apintKSFlg = 0 then			'新規登録
			apinterror = afShinki
			agintMsg = 0
		else							'更新登録
			apinterror = afKoushin
			agintMsg = 1
		end if
		
		if apintError = SQL_NG then
			objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
			call cfCloseDatabase			'接続解除
			call asErrorHTML(apintError)
			Exit Sub
		end if
		
		objConn.CommitTrans				'ｺﾐｯﾄ
		call cfCloseDatabase			'接続解除
		
		call asEndHTML(agintMsg)
	end if
	
end sub
function asMakedata
'************************************************************************
'*  関数名　　: function asMakedata() 
'*  版数　　　: 001
'*  機能概要　: 登録データの作成(新規)
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2001/09/26 Ver 001 版数を001とする  by 宮城
'************************************************************************
	Dim xHoli
	Dim xSyu()
	Dim xNendo
	Dim xGatudo
	Dim xDay
	Dim xSyucd
	Dim xYoubi
	Dim xSyo
	Dim apTemp
	Dim apintCnt
	Dim apintidx
	
	agstrSessionID = Session("LogonID")			'セッションID
	agstrSysDate = cfSetdatetime()				'更新日付
	xDay = aglngkoushin(2)						'売上日
	agstrKessanM = request("hidkessanM")		'決算月
	agstrKessanD = request("hidKessanD")		'決算日
	agintNendoFlg = request("hidNendoFlg")		'年度ﾌﾗｸﾞ
	agintGetudoFlg = request("hidGetudoFlg")	'月度ﾌﾗｸﾞ
		
	'月度を検索
'	xGatudo=cfChangeNengetudo(xDay,agstrKessanM,agstrKessanD,agintNendoFlg,agintGetudoFlg)
	call csGetGetudo(xDay,agstrKessanD,agintGetudoFlg,xGatudo)
	'年度を検索
'	agintNendo= left(xGatudo,4)							'年度
	agintNendo = cfGetNendo(xGatudo,agstrKessanM,agintNendoFlg)
	    
'    call csChangeNendo(left(xGatudo,4),right("00" & agstrKessanM,2),right("00" & agstrKessanD,2),agintNendoFlg,agintGetudoFlg,agstrDateN_F,agstrDateN_T)
	
	agstrSql = "SELECT 週初曜日,週初日 FROM M_企業 " _
			 & "WHERE 企業CD =" & aglngkoushin(0)	
	'検索データの取得
	select case cfMkArraySearchData(agstrSql,apTemp,xSyu,True)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "asMakedata(meisai.asp):" & err.Description & "【SQL】" & agstrSql, "Error","gaf110")
		call asErrorHTML(SQL_NG)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asErrorHTML(2)
		exit function
	end select
	
'	xSyo = cstr(cInt(Left(xDay,4))) & "/" & cstr(xSyu(1,0))	'週初日を取得"yyyy/mm/dd"
	
'	xYoubi = weekday(xSyo)
	apintidx = xSyu(0,0)
	
	aglngSyucd = cfGetWeekCd(xDay,apintidx,xSyu(1,0),right("00" & agstrKessanM,2) & "/" & right("00" & agstrKessanD,2),agintNendoFlg,agintGetudoFlg)
'	do until cint(apintidx) = cint(xYoubi)					'週初日が属する週の初日を取得するために日間隔を取得
'		if apintidx = "7" then
'			apintidx = "1"
'		else
'			apintidx = cint(apintidx) + 1
'		end if
'		apintCnt = cint(apintCnt) + 1
'	loop
	
'	if cint(apintCnt) <> 0 then						'週初日が週の頭でないとき
'		xSyo = dateadd("d",-cint(apintcnt),xSyo)
'	end if
	
'	if cdate(xSyo) > cdate(xDay) then			'前年の週初日から計算するとき"前年/週初日"
'		xSyo = cstr(cInt(Left(xDay,4))-1) & "/" & cstr(xSyu(1,0))
'	end if
	
'	xSyucd = DateDiff("ww",xSyo,xDay,xSyu(0,0))
	
'	xSyucd = "00" & cstr(cint(xSyucd) + 1)
	
'	aglngSyucd = cstr(left(xSyo,4)) & cstr(right(xSyucd,2))			'週CD
	
	agintYoubi = weekday(xDay)							'曜日区分
	
	agstrSql = "SELECT 名称 FROM M_祝祭日 " _
			 & "WHERE 年月日 ='" & aglngkoushin(2) & "'"
	'検索データの取得
	select case (cfGetSearchData(agstrSql,xHoli,true))
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "asMakedata(meisai.asp):" & err.Description & "【SQL】" & agstrSql, "Error","gaf110")
		call asErrorHTML(SQL_NG)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		select case agintYoubi
		case 7
			xDay = 1								'休日区分
		case 1
			xDay = 2								'休日区分
		case else 
			xDay = 0								'休日区分
		end select
	case else
	'検索データ有り
		xDay = 2									'休日区分
	end select
	agintKyujitu = xDay
end function
function afShinki
'************************************************************************
'*  関数名　　: function afShinki() 
'*  版数　　　: 001
'*  機能概要　: 新規登録
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2001/09/25 Ver 001 版数を001とする  by 宮城
'************************************************************************
	Dim apstrSQL
	Dim i
	
	apstrSQL = "INSERT INTO A_日別売上F (" _
			   & "企業CD,店舗CD,売上日,売上年度,週CD,曜日区分,休日区分,天候,総売上,割引件数,割引金額,値引件数," _
			   & "値引金額,販促券件数,販促券金額,ｻｰﾋﾞｽ料,純売上,外税対象売上,内税対象売上,非課税対象売上,消費税," _
			   & "内税消費税,組数,客数,現金売上件数,現金売上金額,ｸﾚｼﾞｯﾄ売上件数,ｸﾚｼﾞｯﾄ売上金額,金券売上件数," _
			   & "金券売上金額,ｸｰﾎﾟﾝ売上釣銭あり件数,ｸｰﾎﾟﾝ売上釣銭あり金額," _
			   & "ｸｰﾎﾟﾝ売上釣銭なし件数,ｸｰﾎﾟﾝ売上釣銭なし金額,掛売売上件数,掛売売上金額,端数値引件数,端数値引金額," _
			   & "戻し件数,戻し金額,訂正件数,訂正金額,準備金,入金件数,入金金額,出金件数,出金金額,返金件数,返金金額," _
			   & "ﾚｼﾞ残高,銀行入金額,釣銭回収額,過不足,仕入準備金,仕入金,繰越準備金,入金後過不足,金種10000," _
			   & "金種5000,金種2000,金種1000,金種500,金種100,金種50,金種10,金種5,金種1,ﾕｰｻﾞID,更新日付) " 
			   
	apstrSQL = apstrSQL & "VALUES (" & _
			   aglngkoushin(0) & "," & aglngkoushin(1) & ",'" & aglngkoushin(2) & "'," & _
			  agintNendo & "," & aglngSyucd & "," & agintYoubi & "," & agintKyujitu & "," & aglngkoushin(3) & "," & _
			  aglngkoushin(4) & "," & aglngkoushin(5) & "," & aglngkoushin(6) & "," & _ 
			  aglngkoushin(7) & "," & aglngkoushin(8) & "," & aglngkoushin(9) & "," & _
			  aglngkoushin(10) & "," & aglngkoushin(12) & "," & aglngkoushin(13) & "," & _
			  aglngkoushin(14) & "," & aglngkoushin(15) & "," & aglngkoushin(16) & "," & aglngkoushin(17) & "," & _
			  aglngkoushin(18) & "," & aglngkoushin(19) & "," & aglngkoushin(20) & "," & aglngkoushin(21) & "," & _
			  aglngkoushin(22) & "," & aglngkoushin(23) & "," & aglngkoushin(24) & "," & aglngkoushin(25) & "," & _
			  aglngkoushin(26) & "," & aglngkoushin(27) & "," & aglngkoushin(28) & "," & aglngkoushin(29) & "," & _
			  aglngkoushin(30) & "," & aglngkoushin(31) & "," & aglngkoushin(32) & "," & aglngkoushin(33) & "," & _
			  aglngkoushin(34) & "," & aglngkoushin(35) & "," & aglngkoushin(36) & "," & aglngkoushin(37) & "," & _
			  aglngkoushin(38) & "," & aglngkoushin(39) & "," & aglngkoushin(40) & "," & aglngkoushin(41) & "," & _
			  aglngkoushin(42) & "," & aglngkoushin(43) & "," & aglngkoushin(44) & "," & aglngkoushin(45) & "," & _
			  aglngkoushin(46) & "," & aglngkoushin(47) & "," & aglngkoushin(48) & "," & aglngkoushin(49) & "," & _
			  aglngkoushin(50) & "," & aglngkoushin(51) & "," & aglngkoushin(52) & "," & aglngkoushin(53) & "," & _
			  aglngkoushin(54) & "," & aglngkoushin(55) & "," & aglngkoushin(56) & "," & aglngkoushin(57) & "," & _
			  aglngkoushin(58) & "," & aglngkoushin(59) & "," & aglngkoushin(60) & "," & aglngkoushin(61) & "," & _
			  aglngkoushin(62) & "," & aglngkoushin(63) & ",'" & agstrSessionID & "','" & agstrSysDate & "')"
	
	select case cfExecSql(apstrSQL)
	case false
		'エラー
		call csOutputLogTxt(err.number, "afShinki(meisai.asp):" & err.Description & "【SQL】" & agstrSql, "Error","gaf110")
		afShinki = SQL_NG
		exit function
	case true 
		afShinki  = SQL_SUCCESS
	end select
	
	for i = 0 to agintTicCnt			'-----日別ﾁｹｯﾄ売上-----
		if ccur(agvalTicData(i,4))<>0 or ccur(agvalTicData(i,3))<>0 then
		'0件データは登録しない
			apstrSql = "insert into A_日別チケット売上F (" _
					 & "企業CD,店舗CD,売上日,ﾁｹｯﾄCD,ﾁｹｯﾄ名称,件数,金額,ﾕｰｻﾞID,更新日付) " _
					 & "VALUES (" & aglngkoushin(0) & "," & aglngkoushin(1) & ", " _
					 & "'" & aglngkoushin(2) & "'," & agvalTicData(i,2) & "," _
					 & "'" & agvalTicData(i,1) & "'," & agvalTicData(i,3) & "," & agvalTicData(i,4) & "," _
					 & "'" & agstrSessionID & "','" & agstrSysDate & "')"
			select case cfExecSql(apstrSQL)
			case false
				'エラー
				call csOutputLogTxt(err.number, "afShinki(meisai.asp):" & err.Description & "【SQL】" & agstrSql, "Error","gaf110")
				afShinki = SQL_NG
				objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
				exit for
			case true 
				afShinki  = SQL_SUCCESS
			end select
		end if
	next
end function

function afKoushin
'************************************************************************
'*  関数名　　: function afKoushin() 
'*  版数　　　: 001
'*  機能概要　: 更新登録
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2001/09/25 Ver 001 版数を001とする  by 宮城
'************************************************************************
	Dim apstrSQL
	Dim i
	
	agstrSessionID = Session("LogonID")			'セッションID
	agstrSysDate = cfSetdatetime()				'更新日付
	
	 apstrSQL = "UPDATE A_日別売上F SET " & _
				"天候 = " & aglngkoushin(3) & "," & _
				"総売上 = " & aglngkoushin(4) & "," & _
				"割引件数 = " & aglngkoushin(5) & "," & _
				"割引金額 = " & aglngkoushin(6) & "," & _
				"値引件数 =" & aglngkoushin(7) & "," & _
				"値引金額 = " & aglngkoushin(8) & "," & _
				"販促券件数 = " & aglngkoushin(9) & "," & _
				"販促券金額 = " & aglngkoushin(10) & "," & _
				"ｻｰﾋﾞｽ料 = " & aglngkoushin(12) & "," & _
				"純売上 = " & aglngkoushin(13) & "," & _
				"外税対象売上 = " & aglngkoushin(14) & "," & _
				"内税対象売上 = " & aglngkoushin(15) & "," & _
				"非課税対象売上 = " & aglngkoushin(16) & "," & _
				"消費税 = " & aglngkoushin(17) & "," & _
				"内税消費税 = " & aglngkoushin(18) & "," & _
				"組数 = " & aglngkoushin(19) & "," & _
				"客数 = " & aglngkoushin(20) & "," & _
				"現金売上件数 = " & aglngkoushin(21) & "," & _
				"現金売上金額 = " & aglngkoushin(22) & "," & _
				"ｸﾚｼﾞｯﾄ売上件数 = " & aglngkoushin(23) & "," & _
				"ｸﾚｼﾞｯﾄ売上金額 = " & aglngkoushin(24) & "," & _
				"金券売上件数 = " & aglngkoushin(25) & "," & _
				"金券売上金額 = " & aglngkoushin(26) & "," & _
				"ｸｰﾎﾟﾝ売上釣銭あり件数 = " & aglngkoushin(27) & "," & _
				"ｸｰﾎﾟﾝ売上釣銭あり金額 = " & aglngkoushin(28) & "," & _
				"ｸｰﾎﾟﾝ売上釣銭なし件数 = " & aglngkoushin(29) & "," & _
				"ｸｰﾎﾟﾝ売上釣銭なし金額 = " & aglngkoushin(30) & "," & _
				"掛売売上件数 = " & aglngkoushin(31) & "," & _
				"掛売売上金額 = " & aglngkoushin(32) & "," & _
				"端数値引件数 = " & aglngkoushin(33) & "," & _
				"端数値引金額 = " & aglngkoushin(34) & "," & _
				"戻し件数 = " & aglngkoushin(35) & "," & _
				"戻し金額 = " & aglngkoushin(36) & "," & _
				"訂正件数 = " & aglngkoushin(37) & "," & _
				"訂正金額 = " & aglngkoushin(38) & "," & _
				"準備金 = " & aglngkoushin(39) & "," & _
				"入金件数 = " & aglngkoushin(40) & "," & _
				"入金金額 = " & aglngkoushin(41) & "," & _
				"出金件数 = " & aglngkoushin(42) & "," & _
				"出金金額 = " & aglngkoushin(43) & "," & _
				"返金件数 = " & aglngkoushin(44) & "," & _
				"返金金額 = " & aglngkoushin(45) & "," & _
				"ﾚｼﾞ残高 = " & aglngkoushin(46) & "," & _
				"銀行入金額 = " & aglngkoushin(47) & "," & _
				"釣銭回収額 = " & aglngkoushin(48) & "," & _
				"過不足 = " & aglngkoushin(49) & "," & _
				"仕入準備金 = " & aglngkoushin(50) & "," & _
				"仕入金 = " & aglngkoushin(51) & "," & _
				"繰越準備金 = " & aglngkoushin(52) & "," & _
				"入金後過不足 = " & aglngkoushin(53) & "," & _
				"金種10000 = " & aglngkoushin(54) & "," & _
				"金種5000 = " & aglngkoushin(55) & "," & _
				"金種2000 = " & aglngkoushin(56) & "," & _
				"金種1000 = " & aglngkoushin(57) & "," & _
				"金種500 = " & aglngkoushin(58) & "," & _
				"金種100 = " & aglngkoushin(59) & "," & _
				"金種50 = " & aglngkoushin(60) & "," & _
				"金種10 = " & aglngkoushin(61) & "," & _
				"金種5 = " & aglngkoushin(62) & "," & _
				"金種1 = " & aglngkoushin(63) & "," & _
				"ﾕｰｻﾞID = '" & agstrSessionID & "'," & _
				"更新日付 = '" & agstrSysDate & "' " & _
				"WHERE 企業CD = " & aglngkoushin(0) & " " & _
			    "AND 店舗CD = " & aglngkoushin(1) & " " & _
			    "AND 売上日 = '" & aglngkoushin(2) & "'"
			    
	select case cfExecSql(apstrSQL)
	case false
		'エラー
		call csOutputLogTxt(err.number, "afKoushin(meisai.asp):" & err.Description & "【SQL】" & agstrSql, "Error","gaf110")
		afKoushin = SQL_NG
		exit function
	case true 
		afKoushin  = SQL_SUCCESS
	end select
	
	for i = 0 to agintTicCnt			'-----日別ﾁｹｯﾄ売上-----
		if ccur(agvalTicData(i,4))<>0 or ccur(agvalTicData(i,3))<>0 then
		'0件データは登録しない
			apstrSql = "insert into A_日別チケット売上F (" _
					 & "企業CD,店舗CD,売上日,ﾁｹｯﾄCD,ﾁｹｯﾄ名称,件数,金額,ﾕｰｻﾞID,更新日付) " _
					 & "VALUES (" & aglngkoushin(0) & "," & aglngkoushin(1) & ", " _
					 & "'" & aglngkoushin(2) & "'," & agvalTicData(i,2) & "," _
					 & "'" & agvalTicData(i,1) & "'," & agvalTicData(i,3) & "," & agvalTicData(i,4) & "," _
					 & "'" & agstrSessionID & "','" & agstrSysDate & "')"
			select case cfExecSql(apstrSQL)
			case false
				'エラー
				call csOutputLogTxt(err.number, "afShinki(meisai.asp):" & err.Description & "【SQL】" & agstrSql, "Error","gaf110")
				afKoushin = SQL_NG
				exit for
			case true 
				afKoushin  = SQL_SUCCESS
			end select
		end if
	next
end function

sub asGetKoushinData
'************************************************************************
'*  関数名　　: sub asGetKoushinData() 
'*  版数　　　: 001
'*  機能概要　: データ取得((更新時))
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2001/09/25 Ver 001 版数を001とする  by 宮城
'************************************************************************
	Dim i
	
	aglngkoushin(0) = request("hidKigyo")			'企業CD
	aglngkoushin(1) = request("hidTenpo")			'店舗CD
	aglngkoushin(2) = request("hidDate")			'売上日
	aglngkoushin(3) = request("selWether")			'天候
	aglngkoushin(4) = clng(request("txtSouuri"))				'総売上
	aglngkoushin(5) = clng(request("txtWaribikiKumi"))	'割引件数
	aglngkoushin(6) = clng(request("txtWaribiki"))		'割引金額
	aglngkoushin(7) = clng(request("txtNebikiKumi"))		'値引件数
	aglngkoushin(8) = clng(request("txtNebiki"))		'値引金額
	aglngkoushin(9) = clng(request("txtHansokuKumi"))		'販促件数
	aglngkoushin(10) = clng(request("txtHansoku"))		'販促金額
	'aglngkoushin(11) = request("txtNebikigo")		'値引後売上
	aglngkoushin(12) = clng(request("txtService"))		'ｻｰﾋﾞｽ料
	aglngkoushin(13) = request("hidJyun")		'純売上
	aglngkoushin(14) = clng(request("txtSoto"))			'外税
	aglngkoushin(15) = clng(request("txtUchi"))			'内税
	aglngkoushin(16) = clng(request("txtHika"))			'非課税
	aglngkoushin(17) = clng(request("txtSyouhi"))			'消費税
	aglngkoushin(18) = clng(request("txtUchiSyouhi"))		'内税消費税
	aglngkoushin(19) = clng(request("txtKumi"))			'組数
	aglngkoushin(20) = clng(request("txtKyaku"))			'客数
	aglngkoushin(21) = clng(request("txtGenkumi"))		'現金組数
	aglngkoushin(22) = clng(request("txtGen"))			'現金金額
	aglngkoushin(23) = clng(request("txtCrekumi"))		'クレジット件数
	aglngkoushin(24) = clng(request("txtCre"))			'クレジット売上
	aglngkoushin(25) = clng(request("txtKinkumi"))		'金券件数
	aglngkoushin(26) = clng(request("txtKin"))			'金券金額
	aglngkoushin(27) = clng(request("txtCTAkumi"))		'ｸｰﾎﾟﾝ釣銭有り組数
	aglngkoushin(28) = clng(request("txtCTA"))			'ｸｰﾎﾟﾝ釣銭有り金額
	aglngkoushin(29) = clng(request("txtCTNkumi"))		'ｸｰﾎﾟﾝ釣銭無し組数
	aglngkoushin(30) = clng(request("txtCTN"))			'ｸｰﾎﾟﾝ釣銭無し金額
	aglngkoushin(31) = clng(request("txtKakekumi"))		'掛売組数
	aglngkoushin(32) = clng(request("txtKake"))			'掛売金額
	aglngkoushin(33) = clng(request("txtHasukumi"))		'販促組数
	aglngkoushin(34) = clng(request("txtHasu"))			'販促金額
	aglngkoushin(35) = clng(request("txtModoken"))		'戻し組数
	aglngkoushin(36) = clng(request("txtModo"))			'戻し金額
	aglngkoushin(37) = clng(request("txtTeiken"))			'訂正組数
	aglngkoushin(38) = clng(request("txtTei"))			'訂正金額
	aglngkoushin(39) = clng(request("txtJyunbi"))		'準備金
	aglngkoushin(40) = clng(request("txtNyuken"))			'入金件数
	aglngkoushin(41) = clng(request("txtNyu"))			'入金金額
	aglngkoushin(42) = clng(request("txtSyuken"))			'出金組数
	aglngkoushin(43) = clng(request("txtSyu"))			'出金金額
	aglngkoushin(44) = clng(request("txtHenken"))			'返金組数
	aglngkoushin(45) = clng(request("txtHen"))			'返金金額
	aglngkoushin(46) = clng(request("txtRejiZan"))		'レジ残高
	aglngkoushin(47) = request("hidGinnyu")			'銀行入金額
	aglngkoushin(48) = clng(request("txtTuri"))			'釣銭回収額
	aglngkoushin(49) = request("hidKabu")			'過不足
	aglngkoushin(50) = clng(request("txtShiireJ"))		'仕入準備金
	aglngkoushin(51) = clng(request("txtShiire"))			'仕入金
	aglngkoushin(52) = clng(request("txtKuri"))			'繰越準備金
	aglngkoushin(53) = request("hidNyugo")			'入金後過不足
	aglngkoushin(54) = request("txt10000")			'金種１００００
	aglngkoushin(55) = request("txt5000")			'金種５０００
	aglngkoushin(56) = request("txt2000")			'金種２０００
	aglngkoushin(57) = request("txt1000")			'金種１０００
	aglngkoushin(58) = request("txt500")			'金種５００
	aglngkoushin(59) = request("txt100")			'金種１００
	aglngkoushin(60) = request("txt50")				'金種５０
	aglngkoushin(61) = request("txt10")				'金種１０
	aglngkoushin(62) = request("txt5")				'金種５
	aglngkoushin(63) = request("txt1")				'金種１
	
	agintTicCnt = request("hidTicCnt")				'ﾁｹｯﾄカウント
	redim preserve agvalTicData(agintTicCnt,4)
	for i = 0 to agintTicCnt
		agvalTicData(i,1) = request("hidTicNM" & i & "")	'ﾁｹｯﾄ名称
		agvalTicData(i,2) = request("hidTicCD" & i & "")	'ﾁｹｯﾄCD
		agvalTicData(i,3) = clng(request("txtTM" & i & ""))		'回数
		agvalTicData(i,4) = clng(request("txtTK" & i & ""))		'金額
	next
		
end sub

function SearchDate
'************************************************************************
'*  関数名　　: function SearchDate() 
'*  版数　　　: 001
'*  機能概要　: データの検索(更新時)
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2001/09/25 Ver 001 版数を001とする  by 宮城
'************************************************************************
	Dim apTemp
	
	'SQL文作成(A_日別チケット売上F)
	agstrSql = "SELECT 件数 FROM A_日別ﾁｹｯﾄ売上F " _
			 & "WHERE 企業CD =" & aglngkoushin(0) & " " _
			 & "AND 店舗CD =" & aglngkoushin(1) & " " _
			 & "AND 売上日 ='" & aglngkoushin(2) & "'"
	
	'検索データの取得
	select case (cfGetSearchData(agstrSql,apTemp,true))
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "SearchDate(meisai.asp):" & err.Description & "【SQL】" & agstrSql, "Error","gaf110")
		SearchDate = SQL_NG
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		SearchDate  = SQL_SUCCESS
		apintSFlg = 0
	case SQL_SUCCESS
	'検索データ有り
		SearchDate  = SQL_SUCCESS
		apintSFlg = 1
	end select
	
	'SQL文作成(A_日別売上F)
	agstrSql = "SELECT 企業CD FROM A_日別売上F " _
			 & "WHERE (((企業CD)=" & aglngkoushin(0) & ") " _
			 & "AND ((店舗CD)=" & aglngkoushin(1) & ") " _
			 & "AND ((売上日)='" & aglngkoushin(2) & "'))"
	
	'検索データの取得
	select case (cfGetSearchData(agstrSql,apTemp,true))
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "SearchDate(meisai.asp):" & err.Description & "【SQL】" & agstrSql, "Error","gaf110")
		SearchDate = SQL_NG
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		SearchDate = SQL_SUCCESS
		apintKSFlg = 0
	case SQL_SUCCESS
		'検索データ有り
		SearchDate = SQL_SUCCESS
		apintKSFlg = 1
	end select	
end function

function DeleteTicDate
'************************************************************************
'*  関数名　　: function DeleteTicDate() 
'*  版数　　　: 001
'*  機能概要　: データ削除(更新時)
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2001/09/25 Ver 001 版数を001とする  by 宮城
'************************************************************************
	Dim apstrSQL
	
	apstrSQL = "delete from A_日別チケット売上F " _ 	
			 & "WHERE (((企業CD)=" & aglngkoushin(0) & ") " _
			 & "AND ((店舗CD)=" & aglngkoushin(1) & ") " _
			 & "AND ((売上日)='" & aglngkoushin(2) & "'));"
	
	select case cfExecSql(apstrSQL)
	case false
		'エラー
		call csOutputLogTxt(err.number, "DeleteTicDate(meisai.asp):" & err.Description & "【SQL】" & agstrSql, "Error","gaf110")
		DeleteTicDate = SQL_NG
	case true 
		DeleteTicDate  = SQL_SUCCESS
	end select
	
end function

function Getdate
'************************************************************************
'*  関数名　　: function Getdate() 
'*  版数　　　: 001
'*  機能概要　: 検索条件格納処理
'*  引数　　　: 無し
'*  戻り値　　:
'*  備考　　　:
'*  更新履歴　: 2001/09/17 Ver 001 版数を001とする  by 宮城
'************************************************************************
	Dim apstrDateY
	Dim apstrDateM
	Dim apstrDateD

	aglngKigyoCd = Request("hidKigyoCd")
	agintkbn = request("hidkbn")
	if agintkbn = 1 then  '本部
		agintTenpo = request("selTenpo")
	else				  '店舗
		agintTenpo = request("hidTenpoData")
	end if
	
	'売上日
	apstrDateY = request("Taisyo_Year")
	apstrDateM = request("Taisyo_Month")
	apstrDateD = request("Taisyo_Day")
	agstrDate = apstrDateY & "/" & apstrDateM & "/" & apstrDateD
	
	agstrKessanM = request("hidkessanM")
	agstrKessanD = request("hidKessanD")
	agintNendoFlg = request("hidNendoFlg")
	agintGetudoFlg = request("hidGetudoFlg")
	
	Getdate  = SQL_SUCCESS
end function

function Kensaku
'************************************************************************
'*  関数名　　: function Kensaku() 
'*  版数　　　: 001
'*  機能概要　: 検索＆格納処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2001/09/17 Ver 001 版数を001とする  by 宮城
'************************************************************************
	Dim apintIdx
	
	'SQL文作成(A_売上基本Fから端数値引区分の取得)
	call asMakebaseSQL()	
	
	'検索データの取得
	select case cfGetSearchData(agstrSql,agintHasu,True)
	case SQL_NG
	'エラー
		Kensaku = SQL_NG
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		Kensaku = 999
		exit function
	end select
	Kensaku = SQL_SUCCESS
	
	'SQL文作成(A_日別売上F)
	call asMakeSQL()	
	
	'検索データの取得
	select case cfMkArraySearchData(agstrSql,apvalTblCnt,agvalTblData,True)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "Kensaku(meisai.asp):" & err.Description & "【SQL】" & agstrSql, "Error","gaf110")
		Kensaku = SQL_NG
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		Kensaku = SQL_DATA_NONE
		Redim preserve agvalTblData(69,0)
		for apintIdx = 0 to 69
			agvalTblData(apintIdx,0) = "0"	'配列に0をセット
		next
	end select	
	
	'SQL文作成(A_日別売上の項目を合計した値)
	call asMakeGoukeiSQL()	
	
	'検索データの取得
	select case cfMkArraySearchData(agstrSql,apvalGouCnt,agvalGouData,True)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "Kensaku(meisai.asp):" & err.Description & "【SQL】" & agstrSql, "Error","gaf110")
		Kensaku = SQL_NG
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		Kensaku = SQL_DATA_NONE
		Redim preserve agvalGouData(5,0)
		for apintIdx = 0 to 5
			agvalGouData(apintIdx,0) = "0" '配列に0をセット
		next
	end select
	Kensaku = SQL_SUCCESS
	
	'SQL文作成(A_日別チケット売上F)
	call asMakeChicSQL()	
	
	'検索データの取得
	select case cfMkArraySearchData(agstrSql,apvalTicCnt,agvalTicData,True)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "Kensaku(meisai.asp):" & err.Description & "【SQL】" & agstrSql, "Error","gaf110")
		Kensaku = SQL_NG
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		Kensaku = SQL_DATA_NONE
		Kensaku = afMaketbl  'チケットマスタからデータの取得
		exit function
	end select
	Kensaku = SQL_SUCCESS
	
end function

function afMaketbl
'************************************************************************
'*  関数名　　: function afMaketbl() 
'*  版数　　　: 001
'*  機能概要　: チケットマスタよりデータ抽出(日別チケットF無時)
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2001/09/20 Ver 001 版数を001とする  by 宮城
'************************************************************************
	dim apintidx
	agintTMflg = 0
	agstrSql = "select ﾁｹｯﾄCD,名称,ﾁｹｯﾄ区分,企業CD,ﾕｰｻﾞID from M_売上ﾁｹｯﾄ " _
			 & "WHERE ((企業CD)=" & aglngKigyoCd & ") " 
			 
'検索データの取得
	select case cfMkArraySearchData(agstrSql,apvalTicCnt,agvalTicData,True)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afMaketbl(meisai.asp):" & err.Description & "【SQL】" & agstrSql, "Error","gaf110")
		'call asErrorHTML(99)
		afMaketbl = SQL_NG
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintTMflg = 1
		'redim preserve agvalTicData(0,0)
		'afMaketbl = 3
		'exit function
	case else
		for apintidx = 0 to ubound(agvalTicData,2)
			agvalTicData(3,apintidx) = 0
			agvalTicData(4,apintidx) = 0
		next
	end select
	
	afMaketbl = SQL_SUCCESS
end function
sub asMakebaseSQL
'************************************************************************
'*  関数名　　: Sub asMakebaseSQL() 
'*  版数　　　: 001
'*  機能概要　: SQL文作成処理()
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/09/27 Ver 001 版数を001とする  by 宮城
'************************************************************************
	agstrSql = "SELECT 端数値引区分 FROM M_売上基本 " _
			 & "WHERE 企業CD=" & aglngKigyoCd 		
end sub

sub asMakeSQL
'************************************************************************
'*  関数名　　: Sub asMakeSQL() 
'*  版数　　　: 001
'*  機能概要　: SQL文作成処理()
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/09/20 Ver 001 版数を001とする  by 宮城
'************************************************************************
	agstrSql = "SELECT A_日別売上F.* FROM A_日別売上F " _
			 & "WHERE (((A_日別売上F.企業CD)=" & aglngKigyoCd & ") " _
			 & "AND ((A_日別売上F.店舗CD)=" & agintTenpo & ") " _
			 & "AND ((A_日別売上F.売上日)='" & agstrDate & "'));"
end sub

sub asMakeChicSQL
'************************************************************************
'*  関数名　　: Sub asMakeChicSQL() 
'*  版数　　　: 001
'*  機能概要　: SQL文作成処理(チケット売上)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/09/20 Ver 001 版数を001とする  by 宮城
'************************************************************************
'	agstrSql = "SELECT ﾁｹｯﾄCD,ﾁｹｯﾄ名称,売上日,件数,金額 FROM A_日別ﾁｹｯﾄ売上F " _
'			 & "WHERE (((企業CD)=" & aglngKigyoCd & ") " _
'			 & "AND ((店舗CD)=" & agintTenpo & ") " _
'			 & "AND ((売上日)='" & agstrDate & "')) " 
	agstrSql = "SELECT ﾁｹｯﾄCD,ﾁｹｯﾄ名称,売上日,SUM(件数),SUM(金額) FROM (" _
	         & "SELECT ﾁｹｯﾄCD,ﾁｹｯﾄ名称,売上日,件数,金額 FROM A_日別ﾁｹｯﾄ売上F " _
			 & "WHERE 企業CD=" & aglngKigyoCd & " " _
			 & "AND 店舗CD=" & agintTenpo & " " _
			 & "AND 売上日='" & agstrDate & "' " _
			 & "UNION " _
			 & "SELECT ﾁｹｯﾄCD,名称 ﾁｹｯﾄ名称,'" & agstrDate & "',0,0 FROM M_売上ﾁｹｯﾄ " _
			 & "WHERE 企業CD=" & aglngKigyoCd & ") TBL_ﾁｹｯﾄ " _
			 & "GROUP BY ﾁｹｯﾄCD,ﾁｹｯﾄ名称,売上日 " _
			 & "ORDER BY 1,2"
end sub

sub asMakeGoukeiSQL
'************************************************************************
'*  関数名　　: Sub asMakeGoukeiSQL() 
'*  版数　　　: 001
'*  機能概要　: SQL文作成処理(合計した値)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/09/20 Ver 001 版数を001とする  by 宮城
'************************************************************************
	agstrSql = "SELECT A_日別売上F.総売上-A_日別売上F.割引金額-A_日別売上F.値引金額- " _
			 & "A_日別売上F.販促券金額 AS 値引後売上,A_日別売上F.純売上+A_日別売上F.消費税-" _
			 & "A_日別売上F.内税消費税 AS 合計,A_日別売上F.準備金+A_日別売上F.現金売上金額+" _
			 & "A_日別売上F.入金金額-A_日別売上F.出金金額-A_日別売上F.返金金額 AS 理論残高, " _
			 & "A_日別売上F.金種10000*10000+A_日別売上F.金種5000*5000+A_日別売上F.金種2000*2000+" _
			 & "A_日別売上F.金種1000*1000+A_日別売上F.金種500*500+A_日別売上F.金種100*100+" _
			 & "A_日別売上F.金種50*50+A_日別売上F.金種10*10+A_日別売上F.金種5*5+A_日別売上F.金種1 " _
			 & "AS 金種金額合計, Sum(A_日別ﾁｹｯﾄ売上F.金額) AS 金額の合計 " _
			 & "FROM A_日別売上F INNER JOIN A_日別ﾁｹｯﾄ売上F AS A_日別ﾁｹｯﾄ売上F ON " _
			 & "(A_日別売上F.売上日 = A_日別ﾁｹｯﾄ売上F.売上日) AND (A_日別売上F.店舗CD = A_日別ﾁｹｯﾄ売上F.店舗CD) " _
			 & "AND (A_日別売上F.企業CD = A_日別ﾁｹｯﾄ売上F.企業CD) " _
			 & "GROUP BY A_日別売上F.総売上-A_日別売上F.割引金額-A_日別売上F.値引金額-" _
			 & "A_日別売上F.販促券金額,A_日別売上F.企業CD,A_日別売上F.店舗CD,A_日別売上F.売上日," _
			 & "A_日別売上F.純売上+A_日別売上F.消費税-A_日別売上F.内税消費税,A_日別売上F.準備金+" _
			 & "A_日別売上F.現金売上金額+A_日別売上F.入金金額-A_日別売上F.出金金額-A_日別売上F.返金金額, " _
			 & "A_日別売上F.金種10000*10000+A_日別売上F.金種5000*5000+A_日別売上F.金種2000*2000+" _
			 & "A_日別売上F.金種1000*1000+A_日別売上F.金種500*500+A_日別売上F.金種100*100+" _
			 & "A_日別売上F.金種50*50+A_日別売上F.金種10*10+A_日別売上F.金種5*5+A_日別売上F.金種1 " _
			 & "HAVING (((A_日別売上F.企業CD)=" & aglngKigyoCd & ") AND ((A_日別売上F.店舗CD)=" & agintTenpo & ") " _
			 & "AND ((A_日別売上F.売上日)='" & agstrDate & "'));"
end sub

function SetHTML
'************************************************************************
'*  関数名　　: function SetHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成(検索結果)
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2001/09/17 Ver 001 版数を001とする  by 宮城
'*  　　　　　: 2008/10/20 Rev 8.10.20 金種の桁数を3桁から4桁に変更 by 北原
'*            : 2009/10/02 Rev 9.10.2 入力制御対応　by 大庭
'*            : 2009/10/26 Rev 9.10.26 入力可能時刻による制御を追加 by 鈴木
'************************************************************************
	dim apintIdx
	dim dateF
	dim apintIndex
	
	Dim xTemp()
	Dim xCnt
	
	Dim xReadOnly
	Dim xTextStyle
	Dim xCommandPhase
	
	'★入力制御なし
	xReadOnly=""
	xTextStyle=""
	xCommandPhase=1
	
	if agintkbn = "0" then '店舗ログイン時のみ入力制御チェック
		agstrSql="select 入力制御区分,入力制御日数, IsNull(入力可能時刻, '00:00') FROM M_企業修正 "
		agstrSql=agstrSql & " where 企業CD=" & aglngKigyoCd
	
		select case cfMkArraySearchData(agstrSql,xCnt,xTemp,True)
		case SQL_NG
			call csOutputLogTxt(err.number, "SetHTML(meisai.asp):" & err.Description & "【SQL】" & agstrSql, "Error","gaf110")
			SetHTML = SQL_NG
			exit function
		case SQL_DATA_NONE
		case else
			If xTemp(0,0)="1" Then
				Dim xstrTempTime
				xstrTempTime = Format(DateAdd("d", CInt(xTemp(1,0)), agstrDate),"YYYY/MM/DD") & " " & xTemp(2,0)
				If xstrTempTime  < left(cfSetdatetime(),16) Then
					'★入力制御有り
					xReadOnly="READONLY"                                                 'ﾃｷｽﾄ修正不可
					xTextStyle="border:none;background-color:transparent;height:16px;"   'ﾃｷｽﾄﾎﾞｯｸｽを透明にしてﾗﾍﾞﾙにみせかける
					xCommandPhase=0                                                      '更新ﾎﾞﾀﾝ押下不可
				End If
			end if

		end select
	end if
	
%>
<body onload="CommandRedraw(<%=xCommandPhase%>);afSet_Focus();">

	<form name="frmMeisai" method="post" target="fraMeisai" onsubmit="return false" action="meisai.asp?hidPhase=1&hidstart=<%=request("hidstart")%>&nextjyoken=<%=request("nextjyoken")%>">
	<table align="center" border="0" cellspacing="0" cellpadding="0">
	<tr VALIGN="top"><td>
		<table ALIGN="center" VALIGN="top" WIDTH="*,*" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = BUYING_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
		<tr height="24px" >
			<td width="100px"bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
				<font color="white">  ★ 天候 ★</font></td>
			<td width="120px" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>&nbsp;</td>
			<td width="120px" align="left" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
			&nbsp;&nbsp;
		<%if xReadOnly="" then%>	
				<select width="80px" size='1' name="selWether" style="HEIGHT: 20px; WIDTH: 80px">
			<%	if agvalTblData(7,0) = "0" then%>
					<option value=0 selected>未入力</option>
			<%	else%>
					<option value=0>未入力</option>
			<%	end if
				if agvalTblData(7,0) = "1" then%>
					<option value=1 selected>晴</option>
			<%	else%>
					<option value=1>晴</option>
			<%	end if
				if agvalTblData(7,0) = "2" then%>
					<option value=2 selected>曇</option>
			<%	else%>
					<option value=2>曇</option>
			<%	end if
				if agvalTblData(7,0) = "3" then%>
					<option value=3 selected>雨</option>
			<%	else%>
					<option value=3>雨</option>
			<%	end if
				if agvalTblData(7,0) = "4" then%>
					<option value=4 selected>雪</option>
			<%	else%>
					<option value=4>雪</option>
			<%	end if			
				if agvalTblData(7,0) = "5" then%>
					<option value=5 selected>その他</option>
			<%	else%>
					<option value=5>その他</option>
			<%	end if%>					
				</select>
		<%else%>
			<%select case agvalTblData(7,0)%>
			<%case "0"%>
				未入力
			<%case "1"%>
				晴
			<%case "2"%>
				曇
			<%case "3"%>
				雨
			<%case "4"%>
				雪
			<%case "5"%>
				その他
			<%end select%>
		<%end if%>
		</td></tr>
		<tr height="24px">
			<td bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
				<font color="white">総売上</font></td>
			<td bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>&nbsp;</td>
			<td align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
				<input onchange="afKeisan(<%=agintHasu%>);" type=text maxlength=11 <%=xReadOnly%> style="<%=xTextStyle%>width:90px;text-align:right" name="txtSouuri" value="<%=agvalTblData(8,0)%>">&nbsp;円&nbsp;</td></tr>
		<tr height="24px">
			<td bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
				<font color="white">&nbsp;&nbsp;&nbsp;&nbsp;割引</font></td>
			<td align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
				<input type=text onchange="afCanmaFormat();" maxlength=7 <%=xReadOnly%> style="<%=xTextStyle%>width:80px;text-align:right" name="txtWaribikiKumi" value="<%=agvalTblData(9,0)%>">&nbsp;組&nbsp;</td>
			<td align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
				<input type=text onchange="afKeisan(<%=agintHasu%>);" maxlength=11 <%=xReadOnly%> style="<%=xTextStyle%>width:90px;text-align:right" name="txtWaribiki" value="<%=agvalTblData(10,0)%>">&nbsp;円&nbsp;</td></tr>
		<tr height="24px">
			<td bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
				<font color="white">&nbsp;&nbsp;&nbsp;&nbsp;値引</font></td>
			<td align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
				<input type=text onchange="afCanmaFormat();" maxlength=7 <%=xReadOnly%> style="<%=xTextStyle%>width:80px;text-align:right" name="txtNebikiKumi" value="<%=agvalTblData(11,0)%>">&nbsp;組&nbsp;</td>
			<td align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
				<input type=text onchange="afKeisan(<%=agintHasu%>);" maxlength=11 <%=xReadOnly%> style="<%=xTextStyle%>width:90px;text-align:right" name="txtNebiki" value="<%=agvalTblData(12,0)%>">&nbsp;円&nbsp;</td></tr>
		<tr height="24px">
			<td bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
				<font color="white">&nbsp;&nbsp;&nbsp;&nbsp;販促券</font></td>
			<td align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
				<input type=text onchange="afCanmaFormat();" maxlength=7 <%=xReadOnly%> style="<%=xTextStyle%>width:80px;text-align:right" name="txtHansokuKumi" value="<%=agvalTblData(13,0)%>">&nbsp;枚&nbsp;</td>
			<td width="120px" height="24px" align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
				<input type=text onchange="afKeisan(<%=agintHasu%>);" maxlength=11 <%=xReadOnly%> style="<%=xTextStyle%>width:90px;text-align:right" name="txtHansoku"value="<%=agvalTblData(14,0)%>">&nbsp;円&nbsp;</td></tr>
		<tr height="24px">
			<td bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
				<font color="white">値引後売上</font></td>
			<td bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>&nbsp;</td>
			<td align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
				<label style="margin-right:1px" align="right" id="txtNebikigo" ><%=agvalTblData(0,0)%></label>&nbsp;円&nbsp;</td></tr>
		<tr height="24px">
			<td bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
				<font color="white">ｻｰﾋﾞｽ料</font></td>
			<td width="120px" height="24px"bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>&nbsp;</td>
			<td width="120px" height="24px"align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
				<input type=text onchange="afKeisan(<%=agintHasu%>);" maxlength=11 <%=xReadOnly%> style="<%=xTextStyle%>width:90px;text-align:right" name="txtService" value="<%=agvalTblData(15,0)%>">&nbsp;円&nbsp;</td></tr>
		<tr height="24px">
			<td bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
				<font color="white">純売上</font></td>
			<td bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
		<%if agintHasu <> "0" then%>
			<font color="red">端数値引後</font>
		<%end if%>
			&nbsp;</td>
			<td align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
				<label style="margin-right:1px" align="right"  id="txtJyunuri" ><%=agvalTblData(16,0)%></label>&nbsp;円&nbsp;</td></tr>
		<tr height="24px">
			<td bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
				<font color="white">外税対象売上</font></td>
			<td bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>&nbsp;</td>
			<td align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
				<input type=text onchange="afCanmaFormat();" maxlength=11 <%=xReadOnly%> style="<%=xTextStyle%>width:90px;text-align:right" name="txtSoto" value="<%=agvalTblData(17,0)%>">&nbsp;円&nbsp;</td></tr>
		<tr height="24px">
			<td bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
				<font color="white">内税対象売上</font></td>
			<td bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>&nbsp;</td>
			<td align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
				<input type=text onchange="afCanmaFormat();" maxlength=11 <%=xReadOnly%> style="<%=xTextStyle%>width:90px;text-align:right" name="txtUchi" value="<%=agvalTblData(18,0)%>">&nbsp;円&nbsp;</td>	</tr>
		<tr height="24px">
			<td bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
				<font color="white">非課税対象売上</font></td>
			<td bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>&nbsp;</td>
			<td align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
				<input type=text onchange="afCanmaFormat();" maxlength=11 <%=xReadOnly%> style="<%=xTextStyle%>width:90px;text-align:right" name="txtHika" value="<%=agvalTblData(19,0)%>">&nbsp;円&nbsp;</td></tr>
		<tr height="24px">
			<td bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
				<font color="white">消費税</font></td>
			<td bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>&nbsp;</td>
			<td align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
				<input type=text onchange="afGoukei();" maxlength=11 <%=xReadOnly%> style="<%=xTextStyle%>width:90px;text-align:right" name="txtSyouhi" value="<%=agvalTblData(20,0)%>">&nbsp;円&nbsp;</td></tr>
		<tr height="24px">
			<td bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
				<font color="white">(内税消費税)</font></td>
			<td bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>&nbsp;</td>
			<td align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
				<input type=text onchange="afGoukei();" maxlength=11 <%=xReadOnly%> style="<%=xTextStyle%>width:90px;text-align:right" name="txtUchiSyouhi" value="<%=agvalTblData(21,0)%>">&nbsp;円&nbsp;	</td></tr>
		<tr height="24px">
			<td bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
				<font color="white">合計</font></td>
			<td bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>&nbsp;</td>
			<td align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
				<label style="margin-right:1px" maxlength=14 align="right"  id="txtGoukei"><%=agvalGouData(1,0)%></label>&nbsp;円&nbsp;</td></tr>
		<tr height="24px">
			<td bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
				<font color="white">組数</font></td>
			<td align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
				<input type=text onchange="afCanmaFormat();" maxlength=7 <%=xReadOnly%> style="<%=xTextStyle%>width:80px;text-align:right" name="txtKumi" value="<%=agvalTblData(22,0)%>">&nbsp;組&nbsp;</td>
			<td align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>&nbsp;</td></tr>
		<tr height="24px">
			<td bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
				<font color="white">客数</font></td>
			<td align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
				<input type=text onchange="afCanmaFormat();" maxlength=7 <%=xReadOnly%> style="<%=xTextStyle%>width:80px;text-align:right" name="txtKyaku" value="<%=agvalTblData(23,0)%>">&nbsp;名&nbsp;</td>
			<td align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>&nbsp;</td></tr>
		<tr height="24px">
			<td bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
				<font color="white">支払内訳</font></td>
			<td align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>&nbsp;</td>
			<td align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>&nbsp;</td></tr>
		<tr height="24px">
			<td bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
				<font color="white">&nbsp;&nbsp;&nbsp;&nbsp;現金</font></td>
			<% '「組」→「件」 %>
			<td align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
				<input type=text onchange="afCanmaFormat();" maxlength=7 <%=xReadOnly%> style="<%=xTextStyle%>width:80px;text-align:right" name="txtGenkumi" value="<%=agvalTblData(24,0)%>">&nbsp;件&nbsp;</td>
			<td align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
				<input type=text maxlength=11 onchange="afGen();" <%=xReadOnly%> style="<%=xTextStyle%>width:90px;text-align:right" name="txtGen" value="<%=agvalTblData(25,0)%>">&nbsp;円&nbsp;</td></tr>
		<tr height="24px">
			<td bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
				<font color="white">&nbsp;&nbsp;&nbsp;&nbsp;クレジット</font></td>
			<% '「組」→「件」 %>
			<td align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
				<input type=text onchange="afCanmaFormat();" maxlength=7 <%=xReadOnly%> style="<%=xTextStyle%>width:80px;text-align:right" name="txtCrekumi" value="<%=agvalTblData(26,0)%>">&nbsp;件&nbsp;</td>
			<td align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
				<input type=text onchange="afCanmaFormat();" maxlength=11 <%=xReadOnly%> style="<%=xTextStyle%>width:90px;text-align:right" name="txtCre" value="<%=agvalTblData(27,0)%>">&nbsp;円&nbsp;</td></tr>
		<tr height="24px">
			<td bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
				<font color="white">&nbsp;&nbsp;&nbsp;&nbsp;金券</font></td>
			<% '「組」→「件」 %>
			<td align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
				<input type=text onchange="afCanmaFormat();" maxlength=7 <%=xReadOnly%> style="<%=xTextStyle%>width:80px;text-align:right" name="txtKinkumi" value="<%=agvalTblData(28,0)%>">&nbsp;件&nbsp;</td>
			<td width="120px" height="24px" align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
				<input type=text onchange="afCanmaFormat();" maxlength=11 <%=xReadOnly%> style="<%=xTextStyle%>width:90px;text-align:right" name="txtKin" value="<%=agvalTblData(29,0)%>">&nbsp;円&nbsp;</td></tr>
		<tr height="24px">
			<td bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
				<font color="white">&nbsp;&nbsp;&nbsp;&nbsp;ｸｰﾎﾟﾝ(釣銭有)</font></td>
			<% '「組」→「件」 %>
			<td align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
				<input type=text onchange="afCanmaFormat();" maxlength=7 <%=xReadOnly%> style="<%=xTextStyle%>width:80px;text-align:right" name="txtCTAkumi" value="<%=agvalTblData(30,0)%>">&nbsp;件&nbsp;</td>
			<td align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
				<input type=text onchange="afCanmaFormat();" maxlength=11 <%=xReadOnly%> style="<%=xTextStyle%>width:90px;text-align:right" name="txtCTA" value="<%=agvalTblData(31,0)%>">&nbsp;円&nbsp;</td></tr>
		<tr height="24px">
			<td bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
				<font color="white">&nbsp;&nbsp;&nbsp;&nbsp;ｸｰﾎﾟﾝ(釣銭無)</font></td>
			<% '「組」→「件」 %>
			<td align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
				<input type=text onchange="afCanmaFormat();" maxlength=7 <%=xReadOnly%> style="<%=xTextStyle%>width:80px;text-align:right" name="txtCTNkumi" value="<%=agvalTblData(32,0)%>">&nbsp;件&nbsp;</td>
			<td align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
				<input type=text onchange="afCanmaFormat();" maxlength=11 <%=xReadOnly%> style="<%=xTextStyle%>width:90px;text-align:right" name="txtCTN" value="<%=agvalTblData(33,0)%>">&nbsp;円&nbsp;</td></tr>
		<tr height="24px">
			<td bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
				<font color="white">&nbsp;&nbsp;&nbsp;&nbsp;掛売</font></td>
			<% '「組」→「件」 %>
			<td align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
				<input type=text onchange="afCanmaFormat();" maxlength=7 <%=xReadOnly%> style="<%=xTextStyle%>width:80px;text-align:right" name="txtKakekumi" value="<%=agvalTblData(34,0)%>">&nbsp;件&nbsp;</td>
			<td align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
				<input type=text onchange="afCanmaFormat();" maxlength=11 <%=xReadOnly%> style="<%=xTextStyle%>width:90px;text-align:right" name="txtKake" value="<%=agvalTblData(35,0)%>">&nbsp;円&nbsp;</td></tr>
		<tr height="24px">
			<td bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
				<font color="white">&nbsp;&nbsp;&nbsp;&nbsp;端数値引</font></td>
			<% '「組」→「件」 %>
			<td align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
				<input type=text onchange="afCanmaFormat();" maxlength=7 <%=xReadOnly%> style="<%=xTextStyle%>width:80px;text-align:right" name="txtHasukumi" value="<%=agvalTblData(36,0)%>">&nbsp;件&nbsp;</td>
			<td align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
				<input type=text onchange="afKeisan(<%=agintHasu%>);" maxlength=11 <%=xReadOnly%> style="<%=xTextStyle%>width:90px;text-align:right" name="txtHasu" value="<%=agvalTblData(37,0)%>">&nbsp;円&nbsp;</td></tr>
		<tr height="24px">
			<td bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
				<font color="white">戻し</font></td>
			<td align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
				<input type=text onchange="afCanmaFormat();" maxlength=7 <%=xReadOnly%> style="<%=xTextStyle%>width:80px;text-align:right" name="txtModoken" value="<%=agvalTblData(38,0)%>">&nbsp;件&nbsp;</td>
			<td width="120px" height="24px" align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
				<input type=text onchange="afCanmaFormat();" maxlength=11 <%=xReadOnly%> style="<%=xTextStyle%>width:90px;text-align:right" name="txtModo" value="<%=agvalTblData(39,0)%>">&nbsp;円&nbsp;</td></tr>
		<tr height="24px">
			<td bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
				<font color="white">訂正</font></td>
			<td align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
				<input type=text onchange="afCanmaFormat();"  maxlength=7 <%=xReadOnly%> style="<%=xTextStyle%>width:80px;text-align:right" name="txtTeiken" value="<%=agvalTblData(40,0)%>">&nbsp;件&nbsp;</td>
			<td align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
				<input type=text onchange="afCanmaFormat();" maxlength=11 <%=xReadOnly%> style="<%=xTextStyle%>width:90px;text-align:right" name="txtTei" value="<%=agvalTblData(41,0)%>">&nbsp;円&nbsp;</td></tr>
		<tr height="24px">
			<td bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
				<font color="white">準備金</font></td>
			<td align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>&nbsp;</td>
			<td align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
				<input type=text onchange="afRiron();" maxlength=11 <%=xReadOnly%> style="<%=xTextStyle%>width:90px;text-align:right" name="txtJyunbi" value="<%=agvalTblData(42,0)%>">&nbsp;円&nbsp;</td>	</tr>
		<tr height="24px">
			<td bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
				<font color="white">現金売上</font></td>
			<td align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>&nbsp;</td>
			<td align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
				<label align="right" style="margin-right:1px" id="txtGenuri" ><%=cfChgKingaku(agvalTblData(25,0))%></label>&nbsp;円&nbsp;</td></tr>
		<tr height="24px">
			<td bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
				<font color="white">入金</font></td>
			<td align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
				<input type=text onchange="afCanmaFormat();" maxlength=7 <%=xReadOnly%> style="<%=xTextStyle%>width:80px;text-align:right" name="txtNyuken" value="<%=agvalTblData(43,0)%>">&nbsp;件&nbsp;</td>
			<td align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
				<input type=text onchange="afRiron();" maxlength=11 <%=xReadOnly%> style="<%=xTextStyle%>width:90px;text-align:right" name="txtNyu" value="<%=agvalTblData(44,0)%>">&nbsp;円&nbsp;</td></tr>
		<tr height="24px">
			<td bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
				<font color="white">出金</font></td>
			<td align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
				<input type=text onchange="afCanmaFormat();" maxlength=7 <%=xReadOnly%> style="<%=xTextStyle%>width:80px;text-align:right" name="txtSyuken" value="<%=agvalTblData(45,0)%>">&nbsp;件&nbsp;</td>
			<td align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
				<input type=text onchange="afRiron();" maxlength=11 <%=xReadOnly%> style="<%=xTextStyle%>width:90px;text-align:right" name="txtSyu" value="<%=agvalTblData(46,0)%>">&nbsp;円&nbsp;</td></tr>
		<tr height="24px">
			<td bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
				<font color="white">返金</font></td>
			<td align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
				<input type=text onchange="afCanmaFormat();" maxlength=7 <%=xReadOnly%> style="<%=xTextStyle%>width:80px;text-align:right" name="txtHenken" value="<%=agvalTblData(47,0)%>">&nbsp;件&nbsp;</td>
			<td align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
				<input type=text onchange="afRiron();" maxlength=11 <%=xReadOnly%> style="<%=xTextStyle%>width:90px;text-align:right" name="txtHen" value="<%=agvalTblData(48,0)%>">&nbsp;円&nbsp;</td></tr>
		<tr height="24px">
			<td bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
				<font color="white">理論残高</font></td>
			<td align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>&nbsp;</td>
			<td align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
				<label align="right" style="margin-right:1px" id="txtRiron" ><%=agvalGouData(2,0)%></label>&nbsp;円&nbsp;</td></tr>
		<tr height="24px">
			<td bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
				<font color="white">レジ残高</font></td>
			<td align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>&nbsp;</td>
			<td align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
				<input type=text maxlength=11 onchange="afMove();"<%=xReadOnly%> style="<%=xTextStyle%>width:90px;text-align:right" name="txtRejiZan" value="<%=agvalTblData(49,0)%>">&nbsp;円&nbsp;</td></tr>
		<tr height="24px">
			<td bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
				<font color="white">過不足</font></td>
			<td align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>&nbsp;</td>
			<td align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
				<label  maxlength=13 align="right" style="margin-right:1px" id="txtKabu"><%=agvalTblData(52,0)%></label>&nbsp;円&nbsp;</td></tr>
		</table>
	</td>
	
	<td valign="top">
		<table BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = BUYING_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
		<tr height="24px">
			<td width="100px" bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
				<font color="white">レジ残金</font></td>
			<td width="120px" align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>&nbsp;</td>
			<td width="120px" align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
				<label align="right" style="margin-right:1px" id="txtZan"><%=agvalTblData(49,0)%></label>&nbsp;円&nbsp;</td></tr>
		<tr height="24px">
			<td bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
				<font color="white">仕入準備金</font></td>
			<td align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>&nbsp;</td>
			<td align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
				<input type=text maxlength=11 onchange="afMove();" <%=xReadOnly%> style="<%=xTextStyle%>width:90px;text-align:right" name="txtShiireJ" value="<%=agvalTblData(53,0)%>">&nbsp;円&nbsp;</td></tr>
		<tr height="24px">
			<td bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
				<font color="white">仕入金</font></td>
			<td align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>&nbsp;</td>
			<td align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
				<input type=text maxlength=11 onchange="afMove();" <%=xReadOnly%> style="<%=xTextStyle%>width:90px;text-align:right" name="txtShiire" value="<%=agvalTblData(54,0)%>">&nbsp;円&nbsp;</td></tr>
		<tr height="24px">
			<td bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
				<font color="white">繰越準備金</font></td>
			<td align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>&nbsp;</td>
			<td align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
				<input type=text maxlength=11 onchange="afMove();" <%=xReadOnly%> style="<%=xTextStyle%>width:90px;text-align:right" name="txtKuri" value="<%=agvalTblData(55,0)%>">&nbsp;円&nbsp;</td></tr>
		<tr height="24px">
			<td bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
				<font color="white">釣銭回収額</font></td>
			<td align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>&nbsp;</td>
			<td align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
				<input type=text maxlength=11 onchange="afMove();" <%=xReadOnly%> style="<%=xTextStyle%>width:90px;text-align:right" name="txtTuri" value="<%=agvalTblData(51,0)%>">&nbsp;円&nbsp;</td></tr>
		<tr height="24px">
			<td bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
				<font color="white">銀行入金額</font></td>
			<td align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>&nbsp;</td>
			<td align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
				<label align="right" style="margin-right:1px" id="txtGinnyu"><%=agvalTblData(50,0)%></label>&nbsp;円&nbsp;</td></tr>
		<tr height="24px">
			<td bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
				<font color="white">入金後過不足</font></td>
			<td width="120px" height="24px" align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>&nbsp;</td>
			<td width="120px" height="24px" align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
				<label align="right" style="margin-right:1px"id="txtNyukabu"><%=agvalTblData(56,0)%></label>&nbsp;円&nbsp;</td></tr>
		</table>

		<br>

		<table ALIGN="center"  VALIGN="middle" WIDTH="*" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = BUYING_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
		<tr height="24px">
			<td width="100px" bgcolor="<% = SELL_TABLE_TITLE %>"  nowrap>
				<font color="white">銀行入金内訳</font></td>
			<td width="120px" align="center" bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
				<font color="white">数量</font></td>
			<td width="120px" align="center" bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
				<font color="white">金額</font></td></tr>
		<tr height="24px">
			<td bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
				<font color="white">金種10000</font>	</td>
			<td align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
				<input type=text onchange="afKinsyu(document.frmMeisai.txt10000,txt10000KG,10000);" maxlength=4 <%=xReadOnly%> style="<%=xTextStyle%>width:60px;text-align:right" name="txt10000" value="<%=agvalTblData(57,0)%>">&nbsp;枚&nbsp;</td>
			<td align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
				<label  align="right" style="margin-right:1px" id="txt10000KG"><%=cfChgKingaku(clng(agvalTblData(57,0))*10000)%></label>&nbsp;円&nbsp;</td></tr>
		<tr height="24px">
			<td bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
				<font color="white">金種5000</font></td>
			<td align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
				<input type=text onchange="afKinsyu(document.frmMeisai.txt5000,txt5000KG,5000);" maxlength=4 <%=xReadOnly%> style="<%=xTextStyle%>width:60px;text-align:right" name="txt5000" value="<%=agvalTblData(58,0)%>">&nbsp;枚&nbsp;</td>
			<td  align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
				<label align="right" style="margin-right:1px" id="txt5000KG"><%=cfChgKingaku(clng(agvalTblData(58,0))*5000)%></label>&nbsp;円&nbsp;</td></tr>
		<tr height="24px">
			<td bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
				<font color="white">金種2000</font></td>
			<td align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
				<input type=text onchange="afKinsyu(document.frmMeisai.txt2000,txt2000KG,2000);"maxlength=4 <%=xReadOnly%> style="<%=xTextStyle%>width:60px;text-align:right" name="txt2000" value="<%=agvalTblData(59,0)%>">&nbsp;枚&nbsp;</td>
			<td align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
				<label align="right" style="margin-right:1px" id="txt2000KG"><%=cfChgKingaku(clng(agvalTblData(59,0))*2000)%></label>&nbsp;円&nbsp;</td></tr>
		<tr height="24px">
			<td bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
				<font color="white">金種1000</font></td>
			<td align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
				<input type=text onchange="afKinsyu(document.frmMeisai.txt1000,txt1000KG,1000);" maxlength=4 <%=xReadOnly%> style="<%=xTextStyle%>width:60px;text-align:right" name="txt1000" value="<%=agvalTblData(60,0)%>">&nbsp;枚&nbsp;</td>
			<td align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
				<label align="right" style="margin-right:1px" id="txt1000KG"><%=cfChgKingaku(clng(agvalTblData(60,0))*1000)%></label>&nbsp;円&nbsp;</td></tr>
		<tr height="24px">
			<td width="100px" bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
				<font color="white">金種500</font></td>
			<td align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
				<input type=text onchange="afKinsyu(document.frmMeisai.txt500,txt500KG,500);" maxlength=4 <%=xReadOnly%> style="<%=xTextStyle%>width:60px;text-align:right" name="txt500" value="<%=agvalTblData(61,0)%>">&nbsp;枚&nbsp;</td>
			<td align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
				<label align="right" style="margin-right:1px" id="txt500KG"><%=cfChgKingaku(clng(agvalTblData(61,0))*500)%></label>&nbsp;円&nbsp;</td></tr>
		<tr height="24px">
			<td bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
				<font color="white">金種100</font></td>
			<td align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
				<input type=text onchange="afKinsyu(document.frmMeisai.txt100,txt100KG,100);" maxlength=4 <%=xReadOnly%> style="<%=xTextStyle%>width:60px;text-align:right" name="txt100" value="<%=agvalTblData(62,0)%>">&nbsp;枚&nbsp;</td>
			<td align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
				<label align="right" style="margin-right:1px" id="txt100KG"><%=cfChgKingaku(clng(agvalTblData(62,0))*100)%></label>&nbsp;円&nbsp;</td></tr>
		<tr height="24px">
			<td bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
				<font color="white">金種50</font></td>
			<td align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
				<input type=text onchange="afKinsyu(document.frmMeisai.txt50,txt50KG,50);" maxlength=4 <%=xReadOnly%> style="<%=xTextStyle%>width:60px;text-align:right" name="txt50" value="<%=agvalTblData(63,0)%>">&nbsp;枚&nbsp;</td>
			<td align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
				<label align="right" style="margin-right:1px" style="margin-right:1px" id="txt50KG"><%=cfChgKingaku(clng(agvalTblData(63,0))*50)%></label>&nbsp;円&nbsp;</td></tr>
		<tr height="24px">
			<td bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
				<font color="white">金種10</font></td>
			<td align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
				<input type=text onchange="afKinsyu(document.frmMeisai.txt10,txt10KG,10);" maxlength=4 <%=xReadOnly%> style="<%=xTextStyle%>width:60px;text-align:right" name="txt10" value="<%=agvalTblData(64,0)%>">&nbsp;枚&nbsp;</td>
			<td align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
				<label align="right" style="margin-right:1px" id="txt10KG"><%=cfChgKingaku(clng(agvalTblData(64,0))*10)%></label>&nbsp;円&nbsp;</td></tr>
		<tr height="24px">
			<td bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
				<font color="white">金種5</font></td>
			<td align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
				<input type=text onchange="afKinsyu(document.frmMeisai.txt5,txt5KG,5);" maxlength=4 <%=xReadOnly%> style="<%=xTextStyle%>width:60px;text-align:right" name="txt5" value="<%=agvalTblData(65,0)%>">&nbsp;枚&nbsp;</td>
			<td align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
				<label align="right" style="margin-right:1px" id="txt5KG"><%=cfChgKingaku(clng(agvalTblData(65,0))*5)%></label>&nbsp;円&nbsp;</td></tr>
		<tr height="24px">
			<td bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
				<font color="white">金種1</font></td>
			<td align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
				<input type=text onchange="afKinsyu(document.frmMeisai.txt1,txt1KG,1);" maxlength=4 <%=xReadOnly%> style="<%=xTextStyle%>width:60px;text-align:right" name="txt1" value="<%=agvalTblData(66,0)%>">&nbsp;枚&nbsp;</td>
			<td align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
				<label align="right" style="margin-right:1px" id="txt1KG"><%=cfChgKingaku(clng(agvalTblData(66,0)))%></label>&nbsp;円&nbsp;</td></tr>
		<tr height="24px">
			<td bgcolor="<% = SELL_TABLE_TITLE %>" colspan="2" nowrap>
				<font color="white">合計</font></td>
			<td align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
				<label  maxlength=11 style="margin-right:1px" align="right"  id="txtKG"><%=agvalGouData(3,0)%></label>&nbsp;円&nbsp;</td></tr>
		</table>
		<br>
<%	if agintTMflg = 0 then%>
		<table BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = BUYING_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
		<tr height="24px">
			<td width="100px" bgcolor="<% = SELL_TABLE_TITLE %>"  nowrap>
				<font color="white">チケット名称</font></td>
			<td width="120px" align="center" bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
				<font color="white">回数</font></td>
			<td width="120px" align="center" bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
				<font color="white">金額</font></td></tr>
<%		for apintidx = 0 to ubound(agvalTicData,2)%>
		<tr height="24px">
			<td bgcolor="<% = SELL_TABLE_TITLE %>"  nowrap>
				<font color="white"><%=agvalTicData(1,apintidx)%></font></td>
			<td align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
				<input type=text onchange="afTicCanFormat(document.frmMeisai.txtTM<%=apintidx%>);" 
				maxlength=7 <%=xReadOnly%> style="<%=xTextStyle%>width:80px;text-align:right" name="txtTM<%=apintidx%>" value="<%=cfKanmaformat(agvalTicData(3,apintidx))%>">&nbsp;回&nbsp;</td>
			<td align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
				<input type=text onchange="if(asTicKinFormat(document.frmMeisai.txtTK<%=apintidx%>)){if(afTicketSum()){}};"
				 maxlength=11 <%=xReadOnly%> style="<%=xTextStyle%>width:80px;text-align:right" name="txtTK<%=apintidx%>" value="<%=cfKanmaformat(agvalTicData(4,apintidx))%>">&nbsp;円&nbsp;
				<input type="hidden" name="hidTicNM<%=apintidx%>" value="<%= agvalTicData(1,apintidx)%>">
				<input type="hidden" name="hidTicCD<%=apintidx%>" value="<%= agvalTicData(0,apintidx)%>"></td></tr>
<%
			apintTicketCnt = apintidx    'チケット数を変数に格納
		next
%>
		<tr height="24px">
			<td bgcolor="<% = SELL_TABLE_TITLE %>" colspan="2" nowrap>
				<font color="white">合計</font></td>
			<td align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
				<label align="right" style="margin-right:1px" id="txtTG">0</label>&nbsp;円&nbsp;</td></tr>
	</table>
	
	<script language="javascript">
	<!--
		function afTicCanFormat(xObject)
	{	
		if (xObject.value == ''){xObject.value = 0;}
		xObject.value = cfChgStrToNum(xObject.value);
		if (xObject.value>999999){alert("6桁以上の入力はできません");xObject.focus();return false;}
		
		if (csFuncIsBlank(xObject,"チケット回数")==false){return false;}
		if (csFuncToHankaku(xObject)==false){return false;}
		if (csFuncIsNumeric2(xObject,6,0)==false){return false;}
		if (afPluschk(xObject)==false){return false;}
		cfFormatNumber(xObject,6,0,1,false);
		return true;
	}
	function asTicKinFormat(xObject)
	{
		if (xObject.value == ''){xObject.value = 0;}
		xObject.value = cfChgStrToNum(xObject.value);
		if (xObject.value>999999999){alert("9桁以上の入力はできません");xObject.focus();return false;}
		
		if (csFuncIsBlank(xObject,"チケット金額")==false){return false;}
		if (csFuncToHankaku(xObject)==false){return false;}
		if (csFuncIsNumeric2(xObject,9,0)==false){return false;}
		if (afPluschk(xObject)==false){return false;}
		cfFormatNumber(xObject,9,0,1,false);
		return true;
	}
	function afTicket()
	{
		var i = 0;
		var xObject;
		var xObject2;
		var Kaisu;
		var Kingaku;
		
		while (i <= <%=apintTicketCnt%>)
		{
			//チケット回数
			xObject = document.frmMeisai.elements['txtTM' + i]
			if (xObject.value == ''){xObject.value = 0;}
			xObject.value = cfChgStrToNum(xObject.value)
			if (xObject.value>999999){alert("6桁以上の入力はできません");xObject.focus();return false;break;}
			if (csFuncIsBlank(xObject,"チケット回数")==false){return false;break;}
			if (csFuncToHankaku(xObject)==false){return false;break;}
			if (csFuncIsNumeric2(xObject,6,0)==false){return false;break;}
			if (afPluschk(xObject)==false){return false;}
			//チケット金額
			xObject2 = document.frmMeisai.elements['txtTK' + i]
			if (xObject2.value == ''){xObject2.value = 0;}
			xObject2.value = cfChgStrToNum(xObject2.value)
			if (xObject2.value>999999999){alert("9桁以上の入力はできません");xObject2.focus();return false;break;}
			if (csFuncIsBlank(xObject2,"チケット金額")==false){return false;break;}
			if (csFuncToHankaku(xObject2)==false){return false;break;}
			if (csFuncIsNumeric2(xObject2,9,0)==false){return false;break;}
			if (afPluschk(xObject2)==false){return false;break;}
			
			Kaisu = xObject.value
			Kingaku = xObject2.value
			
			cfFormatNumber(xObject,6,0,1,false)
			cfFormatNumber(xObject2,9,0,1,false)
			
			if (Kaisu == 0)
			{}
			else{
				if (Kingaku == 0)
				{
					alert("チケット売上に入力ミスが存在します")
					return false;break;
				}
			}
			if (Kingaku == 0)
			{}
			else{
				if (Kaisu == 0)
				{	
					alert("チケット売上に入力ミスが存在します")
					return false;break;	
				}
			}
			i++;
		}
	}
	function afTicketSum()
	{
		var i = 0;
		var xObject;
		var xKinValue = 0;
		var n = <%=apintTicketCnt%>;
		
		while(i <= n)
		{
			//チケット金額の合計
			xObject = document.frmMeisai.elements['txtTK' + i]
			if (xObject.value == ''){xObject.value = 0;}
			xObject.value = cfChgStrToNum(xObject.value)
			if (csFuncIsBlank(xObject,"チケット金額")==false){break}
			if (csFuncToHankaku(xObject)==false){break;}
			if (csFuncIsNumeric2(xObject,9,0)==false){break;}
			if (afPluschk(xObject)==false){break;}
			
			xKinValue = eval(xKinValue) + eval(xObject.value);
			cfFormatNumber(xObject,9,0,1,false);
			i++;
		}
		xKinValue=afCanma(xKinValue);
		txtTG.innerHTML = "";
		txtTG.innerHTML = xKinValue;
		
	}
	afTicketSum();
	//-->
	</script>
<%	else
		apintTicketCnt = -1  	'チケット数を変数に格納
%>
	<script language="javascript">
	<!--
		function afTicket(){return true;}
	//-->
	</script>
<%	end if%>
		<input type="hidden" name="hidDate" value="<%=agstrDate%>">
		<input type="hidden" name="hidTenpo" value="<%=agintTenpo%>">
		<input type="hidden" name="hidKigyo" value="<%=aglngKigyoCd%>">
		<input type="hidden" name="hidGinnyu" value="0">
		<input type="hidden" name="hidNyugo" value="0">
		<input type="hidden" name="hidKingou" value="0">
		<input type="hidden" name="hidKabu" value="0">
		<input type="hidden" name="hidJyun" value="<%=agvalTblData(16,0)%>">
		<input type="hidden" name="hidKessanD" value="<% = agstrKessanD %>">
		<input type="hidden" name="hidKessanM" value="<% = agstrKessanM %>">
		<input type="hidden" name="hidNendoFlg" value="<% = agintNendoFlg %>">
		<input type="hidden" name="hidGetudoFlg" value="<% = agintGetudoFlg %>">
		<input type="hidden" name="hidTicCnt" value="<%= apintTicketCnt%>">
		<input type="hidden" name="nextjyoken" value="<%=request("nextjyoken")%>">
		
	</td></tr>
	</table>
	</form>
	
</body>
<script language="javascript">
<!--
	afKeisan(<%=agintHasu%>);
	afGoukei();
	afRiron();
	afKinsyuGoukei();
	afMove();
	afCanmaFormat();
	
-->
</script>
</html>
<%	
	SetHTML = SQL_SUCCESS
end function

function cfKanmaformat(xNum)
'************************************************************************
'*  関数名　　: function cfKanmaformat()
'*  版数　　　: 001
'*  機能概要　: カンマ編集(9桁まで)
'*  引数　　　: xNum（編集対象変数)
'*  戻り値　　: 変換後文字列
'*  備考　　　:
'*  更新履歴　: 2001/09/19 Ver 001 版数を001とする  by 宮城
'************************************************************************
Dim apintNum
Dim apintKekka
Dim apintLen

	apintNum = xNum
	select case len(apintNum)
	case 1,2,3
		apintKekka = apintNum
	case 6,5,4
		apintLen = len(apintNum) - 3
		apintKekka = left(apintNum,apintLen) & "," & right(apintNum,3)				
	case 7,8,9
		apintLen = len(apintNum) - 6
		apintKekka = left(apintNum,apintLen) & "," & mid(apintNum,apintLen + 1,3) & "," & right(apintNum,3)
	
	end select 
	cfKanmaformat = apintKekka
end function

function cfRoundNumber(apcurNumber,apintKeta)
'************************************************************************
'*  関数名　　: function cfRoundNumber()
'*  版数　　　: 001
'*  機能概要　: 四捨五入をする
'*  引数　　　: apcurNumber(in) 変換対象数値
'*  　　　　　: apintKeta(in) 変換桁数	 1:1の桁　	2:10の桁		3:100の桁		
'*  戻り値　　: 変換後文字列
'*  備考　　　:
'*  更新履歴　: 2001/04/26 Ver 001 版数を001とする  by 志藤
'************************************************************************
Dim aplngRate		'桁数
Dim apResult		'変換後数値
Dim apResultInt

	'桁判定
	select case cint(apintKeta)
	case 2		'10の桁
		aplngRate = 10
	case 3		'100の桁
		aplngRate = 100
	case else	'1の桁
		aplngRate = 1
	end select
	apResult = Round(ccur(apcurNumber) * 10)
	apResultInt = (ccur(apResult) / 10) / ccur(aplngRate)
	
	'数値丸め
	if InStr(1,cstr(apResultInt),".")<>0 and right(apResultInt,1)="5" then
		apResult = Round(ccur(apResultInt)) + 1
	else
		apResult = Round(ccur(apResultInt))
	end if
	
	'数値設定
	cfRoundNumber = ccur(apResult) * ccur(aplngRate)
end function
%>
<%
Sub asErrorHTML(apintError)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: apintError(IN):SQL_DATA_NONE･･･ﾃﾞｰﾀ無し・SQL_NG･･･ﾃﾞｰﾀﾍﾞｰｽｴﾗｰ
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/09/19 Ver 001 版数を001とする  by 宮城
'************************************************************************
	Dim apstrMsg  'エラーメッセージ
	
	'エラー分別
	select case apintError
		case SQL_DATA_NONE
			apstrMsg = "検索データはありませんでした"
		case SQL_NG
			apstrMsg = "データベースエラー(管理者に問い合わせてください)"
		case 2 
			apstrMsg = "企業マスタに必要なデータが存在しません"
		case 3
			apstrMsg = "売上ﾁｹｯﾄﾏｽﾀにデータが存在しません"
		case 999
			apstrMsg = "売上基本ﾏｽﾀに必要なデータが存在しません"
		case ELSE
			apstrMsg = "WKテーブルの作成に失敗しました"
	end select
	'HTML作成
	
	%>
	
	<body>
	<form action="command.asp?hidCommandPhase=0&hidstart=<%=request("hidstart")%>&nextjyoken=<%=request("nextjyoken")%>" name="frmError" target="fraCommand">
	<center>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center"><td nowrap align="center"><font color="red" ><strong><% = apstrMsg%><strong></font>
	</td></tr></table></center>
	</form>
	</body>
	<script language="javascript">
	<!--
		parent.fraCommand.location.href='command.asp?hidCommandPhase=0&hidstart=<%=request("hidstart")%>&nextjyoken=<%=request("nextjyoken")%>';
	-->
	</script>	
	</html>
<%
end sub

sub asEndHTML(MsgCd)
'************************************************************************
'*  関数名　　: Sub asEndHTML() 
'*  版数　　　: 001
'*  機能概要　: 処理終了HTML文作成
'*  引数　　　: 0:新規,1:更新
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/09/26 Ver 001 版数を001とする  by 宮城
'************************************************************************
	Dim apstrMsg

	select case MsgCd
		case 0
			apstrMsg = "新規登録が正常に完了しました"
		case 1
			apstrMsg = "更新登録が正常に完了しました"
	end select
	'HTML作成
	
	%>	
	<body>
	<form action="command.asp?hidCommandPhase=0&hidstart=<%=request("hidstart")%>&nextjyoken=<%=request("nextjyoken")%>" name="frmCommit" target="fraCommand">
	<center>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center"><td nowrap align="center"><font color="red" ><strong><% = apstrMsg%><strong></font>
	</td></tr></table></center>
	</body>
	</form>
	<script language="javascript">
	<!--
		parent.fraCommand.location.href='command.asp?hidCommandPhase=0&hidstart=<%=request("hidstart")%>&nextjyoken=<%=request("nextjyoken")%>';
	-->
	</script>	
	</html>
<%
end sub%>