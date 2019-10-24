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
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 店舗メニューマスタの明細表示
'*  備考　　　　　:
'*  更新履歴　　　: 2002/08/07 Ver 001 版数を001とする  by 中本
'*  更新履歴　　　: 2004/09/24 Ver 4.9.24 メニュー部門⇒メニュー部門予約に修正  by 山村
'************************************************************************
Const NAME_MAXLENGTH = "30"		

	Dim agintIndx 			'カウンタ
	Dim agstrTenpoData()	'検索結果データ
	Dim agintTenpoCnt		'検索データ総数
	Dim agstrBumonData()	'検索結果データ
	Dim agintBumonCnt		'検索データ総数
	Dim agblnResultFlg		'検索結果
	Dim aglngKigyoCd		'企業コード

	'ﾌｨｰﾙﾄﾞ用変数
    Dim aglngKidoTenpoCd	'所属店舗コード
    Dim agintTenpoKbn		'店舗区分【0：店舗 1：本部】
	
	Dim aglngTenpoCd		'店舗CD
	Dim agintMenuCd			'ﾒﾆｭｰCD
	Dim agstrTenpoNm		'店舗名称
	Dim agstrMenuNm			'ﾒﾆｭｰ名称
	Dim agintBumonCd		'ﾒﾆｭｰ部門CD
	Dim agintBumonNm		'ﾒﾆｭｰ部門名称
	Dim agintBaika			'売価

	Dim aglngGenka			'原価
	Dim agcurGenkaRate		'原価率
	Dim agcurNaiyoryo		'内容量
	Dim agintTicketKbn		'ﾁｹｯﾄ区分
	Dim aglngTicketMenuCd	'ﾁｹｯﾄﾒﾆｭｰｺｰﾄﾞ
	Dim agintCounter		'ｶｳﾝﾀ
	Dim aglngWkTicketCd		'存在ﾁｪｯｸ用ﾁｹｯﾄｺｰﾄﾞ

	Dim apintRecCont
	'メイン
	call asMain
	
sub asMain()
	
	Dim apintPhase			'ﾌｪｰｽﾞ
	
	'セッションチェック
	if not cfSessionChk then exit sub

	aglngKigyoCd = Session("wk_ComCD")			'企業コード
	aglngKidoTenpoCd = Session("wk_BrcCD")		'店舗CD
	
	if afGetTenpoKbn() = false then exit sub	'店舗区分を取得

	'ﾌｨｰﾙﾄﾞ用変数
	aglngTenpoCd = Request("selTenpoCd")			'店舗CD
	agintMenuCd = Request("txtMenuCd")				'ﾒﾆｭｰCD
	agstrTenpoNm = Request("hidTenpoNm")			'店舗名称
	agstrMenuNm = Request("hidMenuNm")				'ﾒﾆｭｰ名称
	agintBumonCd = Request("selBumonCd")			'ﾒﾆｭｰ部門CD
	agintBumonNm = Request("hidBumonNm")			'ﾒﾆｭｰ部門名称
	agintBaika = Request("txtBaika")				'売価
	aglngGenka = Request("txtGenka")				'原価
	agcurGenkaRate = Request("txtGenkaRate")		'原価率
	agcurNaiyoryo = Request("txtNaiyoryo")			'内容量
	agintTicketKbn = Request("selTicketKbn")		'ﾁｹｯﾄ区分
	aglngTicketMenuCd = Request("txtTicketMenuCd")	'ﾁｹｯﾄﾒﾆｭｰｺｰﾄﾞ
	agintCounter = Request("txtCounter")			'ｶｳﾝﾀ

	'フェイズ設定
	apintPhase = Request("hidPhase")

	select Case apintPhase
	Case 0
	'明細表示
		call asGetMeisai
	Case 1
	'更新キャンセル時表示
		call asMeisaiHTML
	Case 2,3,4
	'新規登録
		call asShinkiHTML
	Case 7
	'データ削除終了
		call asDelHTML
	Case 8
	'データ登録終了
		call asTourokuHTML
	Case 9
	'データ更新終了
		call asKoushinHTML
	End select
End sub
%>

<%
Sub asHTML_HEADDER()
'************************************************************************
'*  関数名　　: asHTML_HEADDER
'*  版数　　　: 001
'*  機能概要　: HTML文(ﾍｯﾀﾞｰ部)作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/08/07 Ver 001 版数を001とする  by 中本
'************************************************************************

%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
	</head>
<%
	call csRoundNumber
	call cfFmtPoint
%>
	<script Language="JavaScript">
	<!--
	//ブラウザの戻るﾎﾞﾀﾝの無効化
	history.forward(); 

	//更新データチェック
	function ChkKakunin()
	{
		//ﾒﾆｭｰ名称ブランクチェック
		<% csIsBlank "document.frmKakunin.hidMenuNm","ﾒﾆｭｰ名称" %>
		//ﾒﾆｭｰ名称文字数チェック
		<% csChkLength "document.frmKakunin.hidMenuNm",NAME_MAXLENGTH %>
		//ﾒﾆｭｰ部門ブランクチェック
		<% csIsBlank "document.frmKakunin.selBumonCd","ﾒﾆｭｰ部門名称" %>
		//売価ブランクチェック
		<% csIsBlank "document.frmKakunin.txtBaika","売価" %>
		//売価数値チェック
		if (csFuncIsCode(document.frmKakunin.txtBaika,0)==false){return false};					
		//原価ブランクチェック
		<% csIsBlank "document.frmKakunin.txtGenka","原価" %>
		//原価数値チェック
		if (csFuncIsCode(document.frmKakunin.txtGenka,0)==false){return false};					
		//原価率ブランクチェック
		<% csIsBlank "document.frmKakunin.txtGenkaRate","原価率" %>
		//原価率数値チェック
		<% csIsNumeric "document.frmKakunin.txtGenkaRate" %>
		if (Number(document.frmKakunin.txtGenkaRate.value)>999.99 || Number(document.frmKakunin.txtGenkaRate.value)<0){
			alert("原価率は0～999.99の範囲内で入力してください");
			document.frmKakunin.txtGenkaRate.focus();
			return false;}
		//内容量ブランクチェック
		<% csIsBlank "document.frmKakunin.txtNaiyoryo","内容量" %>
		//内容量数値チェック
		<% csIsNumeric "document.frmKakunin.txtNaiyoryo" %>
		if (Number(document.frmKakunin.txtNaiyoryo.value)>99999.99 || Number(document.frmKakunin.txtNaiyoryo.value)<0){
			alert("内容量は0～99999.99の範囲内で入力してください");
			document.frmKakunin.txtNaiyoryo.focus();
			return false;}
		//ﾁｹｯﾄﾒﾆｭｰCDブランクチェック
		if(document.frmKakunin.selTicketKbn.value=="1"){
			<% csIsBlank "document.frmKakunin.txtTicketMenuCd","ﾁｹｯﾄﾒﾆｭｰｺｰﾄﾞ" %>
		}
		//ｶｳﾝﾀ数値ﾁｪｯｸ
		if(document.frmKakunin.txtCounter!=""){
			<% csIsNumeric "document.frmKakunin.txtCounter" %>
		}			
		return true;
	}
	function afToHankaku()
	{
		<% csToHankaku "document.frmKakunin.txtGenka" %>
		<% csToHankaku "document.frmKakunin.txtBaika" %>
		<% csToHankaku "document.frmKakunin.txtGenkaRate" %>
		<% csToHankaku "document.frmKakunin.txtNaiyoryo" %>
		<% csToHankaku "document.frmKakunin.txtCounter" %>
	}
	//新規登録＆複写登録データチェック
	function ChkShinki()
	{
		//ﾒﾆｭｰCDブランクチェック
		<% csIsBlank "document.frmKakunin.txtMenuCd","ﾒﾆｭｰｺｰﾄﾞ" %>
		//ﾒﾆｭｰCDを全角から半角へ変換
		<% csToHankaku "document.frmKakunin.txtMenuCd" %>
		//ﾒﾆｭｰCD数値チェック
		<% csIsCode "document.frmKakunin.txtMenuCd" %>
		if (ChkKakunin()==false){return false}
		return true;
	}
	<%
	call csFuncIsCode
	%>
	function afKeisan(apIdx)
	{
		var apNumber;
		
		//売価計算 
/*		if (frmKakunin.txtGenkaRate.value!="" && Number(frmKakunin.txtGenkaRate.value)!=0
		   && frmKakunin.txtGenka.value!="" && Number(frmKakunin.txtGenka.value)!=0 
		   && frmKakunin.txtBaika.value==""){

			apNumber=frmKakunin.txtGenka.value/(frmKakunin.txtGenkaRate.value/100);
			
			frmKakunin.txtBaika.value=csRoundNumber(apNumber,1,1);
			if (frmKakunin.txtBaika.value=="NaN"){
				frmKakunin.txtBaika.value=0;
			}
		}
*/		
	if (apIdx==0){ 
		//原価計算 
		if (frmKakunin.txtGenkaRate.value!="" && Number(frmKakunin.txtGenkaRate.value)!=0
		   && frmKakunin.txtBaika.value!="" && Number(frmKakunin.txtBaika.value)!=0 
		   && (frmKakunin.txtGenka.value=="" || Number(frmKakunin.txtGenka.value)==0)){

			apNumber=frmKakunin.txtBaika.value*frmKakunin.txtGenkaRate.value/100;
				
			frmKakunin.txtGenka.value=csRoundNumber(apNumber,1,1);
			if (frmKakunin.txtGenka.value=="NaN"){
				frmKakunin.txtGenka.value=0;
			}
		}
	}else{
		//原価率計算
		if (frmKakunin.txtGenka.value!="" && Number(frmKakunin.txtGenka.value)!=0
		   && frmKakunin.txtBaika.value!="" && Number(frmKakunin.txtBaika.value)!=0 
		   && (frmKakunin.txtGenkaRate.value=="" || Number(frmKakunin.txtGenkaRate.value)==0)){

			apNumber=frmKakunin.txtGenka.value/frmKakunin.txtBaika.value*100*100;

			frmKakunin.txtGenkaRate.value=csRoundNumber(apNumber,1,1)/100;
			frmKakunin.txtGenkaRate.value=cfFmtPoint(frmKakunin.txtGenkaRate.value,2);
			
			if (frmKakunin.txtGenkaRate.value=="NaN"){
				frmKakunin.txtGenkaRate.value=0;
			}
		}
	}
	}


	//名称セット
	function afSendNm()
	{
		if (document.frmKakunin.selBumonCd.selectedIndex <= -1){return false};
		frmKakunin.hidBumonNm.value=frmKakunin.selBumonCd[frmKakunin.selBumonCd.selectedIndex].text;

		if (document.frmKakunin.selTicketKbn.selectedIndex <= -1){return false};
		frmKakunin.hidTicketKbnNm.value=frmKakunin.selTicketKbn[frmKakunin.selTicketKbn.selectedIndex].text;
		
	}

	function afSetTicketMenu(agTicketMenuCd)
	{
		//ﾁｹｯﾄﾒﾆｭｰCD入力制御
		if (document.frmKakunin.selTicketKbn.selectedIndex == 1)
		{
			//document.frmKakunin.txtTicketMenuCd.disabled = false;
			//document.frmKakunin.txtTicketMenuCd.style.backgroundColor="White";
			//parent.fraMeisai.divHissu.innerHTML="<img src='../../common/images/necessary.gif' WIDTH='41' HEIGHT='17'>";
			parent.fraMeisai.divHissu.innerHTML="<input name='txtTicketMenuCd' value='" + agTicketMenuCd + "' style='HEIGHT:22px; WIDTH:80px; text-align:right; background-Color:white;' maxlength='8' onblur='afToHankaku();'>" +
												"<img src='../../common/images/necessary.gif' WIDTH='41' HEIGHT='17'>";
		}else{
			//document.frmKakunin.txtTicketMenuCd.value="";
			//document.frmKakunin.txtTicketMenuCd.disabled = true;
			//document.frmKakunin.txtTicketMenuCd.style.backgroundColor="DarkGray";
			//parent.fraMeisai.divHissu.innerHTML="";
			parent.fraMeisai.divHissu.innerHTML="<input name='txtTicketMenuCd' value='' style='HEIGHT: 22px; WIDTH: 80px;text-align:right; background-Color:DarkGray; maxlength='8' disabled>";
		}
	
		return true;
	}

	//-->
	</script>
<%
end Sub
%>

<%
Sub asGetMeisai()
'************************************************************************
'*  関数名　　: asGetMeisai
'*  版数　　　: 001
'*  機能概要　: ﾌｨｰﾙﾄﾞデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/08/07 Ver 001 版数を001とする  by 中本
'************************************************************************
Dim xTemp

on error resume next

	'データベース接続
	if cfConnectDatabase=false then
		call asDisplayMsg(99)
		exit sub
	end if
	
	'M_店舗存在チェック
	xStr ="SELECT 店舗CD FROM M_店舗 "
	xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = " & aglngTenpoCd
	objRS.Open xStr,objConn

	if err<>0 then
		call asDisplayMsg(99)
	else
		if objRS.EOF then
			call asDisplayMsg(1)
			exit sub
		end if
	end if
		
	objRS.close

	'SQL文作成
	xStr ="SELECT M_店舗.店舗CD, M_店舗.店舗名称, M_ｻﾝ店舗ﾒﾆｭｰ予約.ﾒﾆｭｰCD, M_ｻﾝ店舗ﾒﾆｭｰ予約.ﾒﾆｭｰ名称," 
	xStr = xStr & "RIGHT('0000' + CONVERT(varchar,M_ｻﾝ店舗ﾒﾆｭｰ予約.業態CD),4) + RIGHT('0000' + CONVERT(varchar,ﾒﾆｭｰ部門CD),4) as 部門,"
	xStr = xStr & "M_ｻﾝ店舗ﾒﾆｭｰ予約.ﾒﾆｭｰ部門CD,M_ｻﾝ店舗ﾒﾆｭｰ予約.売価,M_ｻﾝ店舗ﾒﾆｭｰ予約.原価,M_ｻﾝ店舗ﾒﾆｭｰ予約.原価率"
	xStr = xStr & ",M_ｻﾝ店舗ﾒﾆｭｰ予約.内容量,M_ｻﾝ店舗ﾒﾆｭｰ予約.ﾁｹｯﾄ区分,M_ｻﾝ店舗ﾒﾆｭｰ予約.ﾁｹｯﾄﾒﾆｭｰCD,M_ｻﾝ店舗ﾒﾆｭｰ予約.ｶｳﾝﾀ "
	xStr = xStr & "FROM M_ｻﾝ店舗ﾒﾆｭｰ予約,M_店舗 "
	xStr = xStr & "WHERE M_ｻﾝ店舗ﾒﾆｭｰ予約.店舗CD = M_店舗.店舗CD AND M_ｻﾝ店舗ﾒﾆｭｰ予約.企業CD = M_店舗.企業CD " 
	xStr = xStr & "AND M_ｻﾝ店舗ﾒﾆｭｰ予約.企業CD = " & aglngKigyoCd & " AND M_ｻﾝ店舗ﾒﾆｭｰ予約.店舗CD = " & aglngTenpoCd  & " AND M_ｻﾝ店舗ﾒﾆｭｰ予約.ﾒﾆｭｰCD = " & agintMenuCd

	objRS.Open xStr,objConn

	if err<>0 then
		call asDisplayMsg(99)
	else
		if objRS.EOF then
			call asDisplayMsg(2)
		else
			agstrTenpoNm = objRS("店舗名称")
			aglngTenpoCd = objRS("店舗CD") 
			agintMenuCd = objRS("ﾒﾆｭｰCD")
			agstrMenuNm = objRS("ﾒﾆｭｰ名称")
			agintBumonCd = objRS("部門")
			agintBaika = objRS("売価")
			aglngGenka = objRS("原価")					'原価
			agcurGenkaRate = objRS("原価率")				'原価率
			agcurNaiyoryo = objRS("内容量")				'内容量
			agintTicketKbn = objRS("ﾁｹｯﾄ区分")			'ﾁｹｯﾄ区分
			aglngTicketMenuCd = objRS("ﾁｹｯﾄﾒﾆｭｰCD")		'ﾁｹｯﾄﾒﾆｭｰｺｰﾄﾞ
			agintCounter = objRS("ｶｳﾝﾀ")				'ｶｳﾝﾀ

			'データベース接続解除
			call cfCloseDatabase

			call asMeisaiHTML
			exit sub
		end if
	end if

	'データベース接続解除
	call cfCloseDatabase
end sub
%>
	
<%
Sub asMeisaiHTML()
'************************************************************************
'*  関数名　　: asMeisaiHTML
'*  版数　　　: 001
'*  機能概要　: 明細表示時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/08/07 Ver 001 版数を001とする  by 中本
'************************************************************************
'Dim apstrEnable
	
'	if cstr(Session("ComType"))=CON_ASPIT then
'		apstrEnable=""
'	else
'		apstrEnable="disabled"
'	end if	
	xStr = "SELECT RIGHT('0000' + CONVERT(varchar,M_店舗.業態CD),4) + RIGHT('0000' + CONVERT(varchar,ﾒﾆｭｰ部門CD),4)," & _
		   "ﾒﾆｭｰ部門名称,M_店舗.店舗CD " & _
		   "FROM M_店舗 inner JOIN M_ｻﾝ店舗ﾒﾆｭｰ部門予約 ON " & _
		   "M_店舗.企業CD=M_ｻﾝ店舗ﾒﾆｭｰ部門予約.企業CD AND M_店舗.店舗CD = M_ｻﾝ店舗ﾒﾆｭｰ部門予約.店舗CD " & _
		   "WHERE M_店舗.企業CD = " & aglngKigyoCd & " AND 店舗区分 = 0 " & _
		   "AND M_店舗.店舗CD = " & aglngTenpoCd & _
		   " ORDER BY M_店舗.店舗CD,M_店舗.業態CD,ﾒﾆｭｰ部門CD"

	'検索データの取得
	agblnResultFlg = cfMkArraySearchData(xStr,agintBumonCnt,agstrBumonData,True)
		
	select case agblnResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
'		call asDisplayMsg(7)
'		exit sub
	case SQL_NG
	'Dbエラー時処理
		call asDisplayMsg(99)
		exit sub
	end select


	'HTML作成
	call asHTML_HEADDER
%>
<body onLoad="afSetTicketMenu('<%=aglngTicketMenuCd%>');frmKakunin.hidMenuNm.focus();">
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center">
		<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
			<input type="hidden" name="hidPhase">
			<input type="hidden" name="hidTenpoKbn" value="<%=agintTenpoKbn%>">
			<table WIDTH="370px" HEIGHT="26px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
<% if agintTenpoKbn="1" then	'本部起動の場合%>
			<tr>
				<td width="110px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">店舗コード</font></td>
				<td noWrap HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = aglngTenpoCd %></label>
					<input type="hidden" name="selTenpoCd" value="<% = aglngTenpoCd %>"></td></tr>
			<tr>
				<td width="110px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">店舗名称</font></td>
				<td noWrap HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = agstrTenpoNm %></label>
					<input type="hidden" name="hidTenpoNm" value="<% = agstrTenpoNm %>"></td></tr>
<% else%>
			<input type="hidden" name="selTenpoCd" value="<% = aglngTenpoCd %>">
<% end if%>
			<tr>
				<td width="110px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ﾒﾆｭｰｺｰﾄﾞ</font></td>
				<td noWrap HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = agintMenuCd %></label>
					<input type="hidden" name="txtMenuCd" value="<% = agintMenuCd %>"></td></tr>
			<tr>
				<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ﾒﾆｭｰ名称</font></td>
				<td noWrap width="260px" HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				   <input name="hidMenuNm" value="<% = agstrMenuNm %>" style="HEIGHT: 22px; WIDTH:215px" maxlength="30">
				   <img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>  
			<tr>  
				<td width="110px" bgcolor="<% = MASTER_TABLE_TITLE %>">
					<font color="white">ﾒﾆｭｰ部門名称</font></td>
				<td noWrap width="260px" HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
					<select size="1" id="BumonList" name="selBumonCd" style="WIDTH:215px">
<%
				call csMakeList(agstrBumonData,0,1,agintBumonCd,false,agintBumonCnt)
%>
					</select>
					<input type="hidden" name="hidBumonNm"></td></tr>
<%
				call asCommonHTML()
%>			
		<p>
			<table align="center" border="0" cellPadding="0" cellSpacing="2" width="370px" HEIGHT="26px">
			<tr>
				<td align="center">
					<input type="button" value="更新" name="btnKoushin" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=9;afSendNm();if (ChkKakunin()){frmKakunin.submit();}" id="button1" name="btnKoushin"></td>
				<td align="center">
					<input type="reset" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="resReset" onclick="reset();afSetTicketMenu('<%=aglngTicketMenuCd%>');"></td>
				<td align="center">
					<input type="button" value="削除" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=7;afSendNm();frmKakunin.submit();" id="button2" name="btnDelete"></td>
				<td align="center">
					<input type="button" value="複写登録" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.action='meisai.asp';frmKakunin.hidPhase.value=4;frmKakunin.submit();" id="button2" name="btnCopyAdd"></td></tr>
			</table>
		</form>
		<form action="command.asp?hidTenpoKbn='<%=agintTenpoKbn%>'" method="post" name="frmCommand" target="fraCommand" onsubmit="return false">
			<input type="hidden" name="hidCommandPhase">
			<input type="hidden" name="selHyoujiKensuList"></form></td></tr>
	</table>
</body>
</html>
<%
End sub
%>
<% 
Sub asCommonHTML()
'************************************************************************
'*  関数名　　: asCommonHTML 
'*  版数　　　: 001
'*  機能概要　: 共通部のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/08/07 Ver 001 版数を001とする  by 中本
'************************************************************************
'HTML作成
	Dim apstrSelected
%>
	<tr HEIGHT="26px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">売価</font></td>
		<td noWrap width="260px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input name="txtBaika" value="<% = agintBaika %>" style="HEIGHT: 22px; WIDTH: 80px;text-align:right" maxlength="8" onchange="afToHankaku();afKeisan(1);">
			<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>    
	<tr HEIGHT="26px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">原価</font></td>
		<td noWrap width="260px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input name="txtGenka" value="<% = aglngGenka %>" style="HEIGHT: 22px; WIDTH: 80px;text-align:right" maxlength="8" onchange="afToHankaku();afKeisan(1);">
			<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>    
	<tr HEIGHT="26px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">原価率</font></td>
		<td noWrap width="260px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input name="txtGenkaRate" value="<% = formatnumber(agcurGenkaRate,2,-1,0,0) %>" style="HEIGHT: 22px; WIDTH: 80px;text-align:right" maxlength="6" onchange="afToHankaku();afKeisan(0);"><font color="black"> ％</font>
			<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>    
	<tr HEIGHT="26px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">内容量</font></td>
		<td noWrap width="260px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input name="txtNaiyoryo" value="<% = formatnumber(agcurNaiyoryo,2,-1,0,0) %>" style="HEIGHT: 22px; WIDTH: 80px;text-align:right" maxlength="8" onblur="afToHankaku();"> ｸﾞﾗﾑ　(DM販売集計時使用)
			</td></tr>    
	<tr HEIGHT="26px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ﾁｹｯﾄ区分</font></td>
		<td noWrap width="260px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<select size="1" id="selTicketKbn" name="selTicketKbn" style="WIDTH:215px" onchange="afSetTicketMenu('');">
<%	if agintTicketKbn = "1" then%>
				<option value="0">通常メニュー</option>
				<option value="1" selected>チケット</option>
<%	else%>
				<option value="0" selected>通常メニュー</option>
				<option value="1">チケット</option>
<%  end if%>
			</select>
			<input type="hidden" name="hidTicketKbnNm"></td></tr>    
	<tr>
		<td width="110px" bgcolor="<% = MASTER_TABLE_TITLE %>" nowrap><font color="white">ﾁｹｯﾄ対象ﾒﾆｭｰｺｰﾄﾞ</font></td>
		<td noWrap HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<div id=divHissu></div>
			</td></tr>
	<tr>
		<td width="110px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ｶｳﾝﾀ</font></td>
		<td noWrap HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input name="txtCounter" value="<% = agintCounter%>" style="HEIGHT: 22px; WIDTH: 80px;text-align:right" maxlength="3" onblur="afToHankaku();">　(客数(喫茶時)・セット数(別注ギフト時)計算用)
			</td></tr>
	</table>
<%
end sub
%>

<%
Sub asShinkiHTML()
'************************************************************************
'*  関数名　　: asShinkiHTML 
'*  版数　　　: 001
'*  機能概要　: 新規登録/複写登録時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/08/07 Ver 001 版数を001とする  by 中本
'************************************************************************
'HTML作成

	'M_店舗検索
	'SQL文
	xStr = "SELECT 店舗CD,店舗名称 FROM M_店舗 " & _
		   "WHERE 企業CD = " & aglngKigyoCd & " AND 店舗区分 = 0 " & _
		   "ORDER BY 店舗CD"

	'検索データの取得
	agblnResultFlg = cfMkArraySearchData(xStr,agintTenpoCnt,agstrTenpoData,True)
		
	select case agblnResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asDisplayMsg(1)
		exit sub
	case SQL_NG
	'Dbエラー時処理
		call asDisplayMsg(99)
		exit sub
	end select
	
	'M_ﾒﾆｭｰ部門
	xStr = "SELECT RIGHT('0000' + CONVERT(varchar,M_店舗.業態CD),4) + RIGHT('0000' + CONVERT(varchar,ﾒﾆｭｰ部門CD),4)," & _
		   "ﾒﾆｭｰ部門名称,M_店舗.店舗CD " & _
		   "FROM M_店舗 INNER JOIN M_ｻﾝ店舗ﾒﾆｭｰ部門予約 ON " & _
		   "M_店舗.企業CD=M_ｻﾝ店舗ﾒﾆｭｰ部門予約.企業CD AND M_店舗.店舗CD = M_ｻﾝ店舗ﾒﾆｭｰ部門予約.店舗CD " & _
		   "WHERE M_店舗.企業CD = " & aglngKigyoCd & " AND 店舗区分 = 0 " & _
		   "ORDER BY M_店舗.店舗CD,M_店舗.業態CD,M_ｻﾝ店舗ﾒﾆｭｰ部門予約.ﾒﾆｭｰ部門CD"

	'検索データの取得
	agblnResultFlg = cfMkArraySearchData(xStr,agintBumonCnt,agstrBumonData,True)
		
	select case agblnResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
'		call asDisplayMsg(7)
'		exit sub
	case SQL_NG
	'Dbエラー時処理
		call asDisplayMsg(99)
		exit sub
	end select

	cgstrSecondValueNm	= "valMenuBumon"							'ﾒﾆｭｰ部門リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtMenuBumon"								'ﾒﾆｭｰ部門リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntMenuBumon"							'ﾒﾆｭｰ部門リスト組織上位毎カウント JAVA格納配列名
	call csMoveArray(agstrTenpoData,cgintFirst)						'配列セット(店舗)
	call csMoveArray(agstrBumonData,cgintSecond)					'配列セット(ﾒﾆｭｰ部門)
	call csMakeSecondArray(agblnResultFlg,agintTenpoCnt,0,2,0,1)	'Java配列セット
	call csChgSecondListValue

	call asHTML_HEADDER

%>
<% if agintTenpoKbn="1" then	'本部起動の場合%>
	<body OnLoad="afSetTicketMenu('<%=aglngTicketMenuCd%>');frmKakunin.selTenpoCd.focus();csChgSecondListValue(frmKakunin.selBumonCd,frmKakunin.selTenpoCd.selectedIndex,'<%=agintBumonCd%>',false,false,valMenuBumon,txtMenuBumon,cntMenuBumon);">
<% else%>
	<body OnLoad="afSetTicketMenu('<%=aglngTicketMenuCd%>');frmKakunin.txtMenuCd.focus();csChgSecondListValue(frmKakunin.selBumonCd,0,'<%=agintBumonCd%>',false,false,valMenuBumon,txtMenuBumon,cntMenuBumon);">
<% end if%>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
			<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
				<input type="hidden" name="hidPhase">
				<input type="hidden" name="hidTenpoKbn" value="<%=agintTenpoKbn%>">
				<table WIDTH="370px" HEIGHT="26px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
<% if agintTenpoKbn="1" then	'本部起動の場合%>
				<tr HEIGHT="26px">
					<td width="80px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">店舗名称</font></td>
					<td noWrap width="260px" HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<select size="1" id="List" name="selTenpoCd" style="WIDTH:215px" onchange="csChgSecondListValue(frmKakunin.selBumonCd,frmKakunin.selTenpoCd.selectedIndex,null,false,false,valMenuBumon,txtMenuBumon,cntMenuBumon);">
<%
					call csMakeList(agstrTenpoData,0,1,aglngTenpoCd,false,agintTenpoCnt)
%>
						</select>
						<input type="hidden" name="hidTenpoNm" value="<%= agstrTenpoNm %>"></td></tr>
<% else%>
				<input type="hidden" name="selTenpoCd" value="<%= agstrTenpoData(0,0) %>"></td></tr>
<% end if%>						
				<tr HEIGHT="26px">
					<td width="100px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ﾒﾆｭｰｺｰﾄﾞ</font></td>
					<td noWrap width="260px" HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="txtMenuCd" style="text-align:right" value="<%=agintMenuCd%>" style="HEIGHT: 22px; WIDTH: 70px" maxlength="8">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr> 
				<tr HEIGHT="26px">
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ﾒﾆｭｰ名称</font></td>
					<td noWrap width="260px" HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidMenuNm" style="HEIGHT: 22px; WIDTH:215px" value="<%=agstrMenuNm%>" maxlength="30">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>    
				<tr HEIGHT="26px">  
					<td width="110px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">ﾒﾆｭｰ部門名称</font></td>
					<td noWrap width="260px" HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<select size="1" id="BumonList" name="selBumonCd" style="WIDTH:215px">
						</select>
						<input type="hidden" name="hidBumonNm"></td></tr>
<%
					call asCommonHTML()
%>			
				<p>
				<table align="center" border="0" cellPadding="0" cellSpacing="2" width="350px" HEIGHT="26px">
				<tr>
<% if agintTenpoKbn="1" then	'本部起動の場合%>
					<td NOWRAP align="center">
						<input type="button" value="登録" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=8;frmKakunin.hidTenpoNm.value=frmKakunin.selTenpoCd[frmKakunin.selTenpoCd.selectedIndex].text;afSendNm();if (ChkShinki()){frmKakunin.submit();}" id="button1" name="btnTouroku"></td>
					<td NOWRAP align="center">
						<input type="button" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1" onclick="reset();csChgSecondListValue(frmKakunin.selBumonCd,frmKakunin.selTenpoCd.selectedIndex,'<%=agintBumonCd%>',false,false,valMenuBumon,txtMenuBumon,cntMenuBumon);afSetTicketMenu('<%=aglngTicketMenuCd%>');"></td></tr>
<% else%>
					<td NOWRAP align="center">
						<input type="button" value="登録" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=8;afSendNm();if(ChkShinki()){frmKakunin.submit();}" id="button1" name="btnTouroku"></td>
					<td NOWRAP align="center">
						<input type="button" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1" onclick="reset();csChgSecondListValue(frmKakunin.selBumonCd,0,'<%=agintBumonCd%>',false,false,valMenuBumon,txtMenuBumon,cntMenuBumon);afSetTicketMenu('<%=aglngTicketMenuCd%>');"></td></tr>
<% end if%>
				</table>
			</form>
			<form action="command.asp?hidTenpoKbn='<%=agintTenpoKbn%>'" method="post" name="frmCommand" target="fraCommand" onsubmit="return false">
				<input type="hidden" name="hidCommandPhase">
				<input type="hidden" name="selHyoujiKensuList"></form></td></tr>
		</table>
	</body>
	</html>
	<%
End sub
%>

<%
function afChkMaster()
'************************************************************************
'*  関数名　　: asKoushinHTML
'*  版数　　　: 001
'*  機能概要　: データ更新時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/08/07 Ver 001 版数を001とする  by 中本
'************************************************************************
Dim xTempArray()
Dim xTemp
Dim xblnResult

	afChkMaster = false
	'M_企業存在チェック
	xStr ="SELECT 企業CD FROM M_企業 WHERE 企業CD = " & aglngKigyoCd 
	xblnResult = cfMkArraySearchData(xStr,xTemp,xTempArray,True)
	select case xblnResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asDisplayMsg(8)
		exit function
	case SQL_NG
	'Dbエラー時処理
		call asDisplayMsg(99)
		exit function
	end select
	
	'M_店舗存在チェック
	xStr ="SELECT 店舗CD FROM M_店舗 "
	xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = "  & aglngTenpoCd
	xblnResult = cfMkArraySearchData(xStr,xTemp,xTempArray,True)
	select case xblnResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asDisplayMsg(1)
		exit function
	case SQL_NG
	'Dbエラー時処理
		call asDisplayMsg(99)
		exit function
	end select

	'M_ﾒﾆｭｰ部門存在チェック
	xStr ="SELECT ﾒﾆｭｰ部門CD FROM M_ｻﾝ店舗ﾒﾆｭｰ部門予約 "
	xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd & " AND ﾒﾆｭｰ部門CD = "  & clng(right(agintBumonCd,4))
	xblnResult = cfMkArraySearchData(xStr,xTemp,xTempArray,True)
	select case xblnResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asDisplayMsg(9)
		exit function
	case SQL_NG
	'Dbエラー時処理
		call asDisplayMsg(99)
		exit function
	end select
	
	'ﾁｹｯﾄ登録時、ﾁｹｯﾄｺｰﾄﾞ存在ﾁｪｯｸ
	if agintTicketKbn="1" then	
		xStr ="SELECT ﾒﾆｭｰCD FROM M_ｻﾝ店舗ﾒﾆｭｰ予約 "
		xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = "  & aglngTenpoCd
		xStr = xStr & " AND ﾁｹｯﾄ区分 = 1" 
		xblnResult = cfMkArraySearchData(xStr,xTemp,xTempArray,True)
		select case xblnResult
		case SQL_SUCCESS
			aglngWkTicketCd=xTempArray(0,0)
			if Request("hidPhase")=8	then'登録時ｴﾗｰ
				call asDisplayMsg(10)
				exit function
			else	'更新時、更新対象以外にﾁｹｯﾄｺｰﾄﾞが存在した場合ｴﾗｰ
				if cstr(aglngWkTicketCd) <> cstr(agintMenuCd) then
					call asDisplayMsg(10)
					exit function
				end if				
			end if
		case SQL_DATA_NONE,SQL_DATA_DEL
		case SQL_NG
		'Dbエラー時処理
			call asDisplayMsg(99)
			exit function
		end select
	end if

	afChkMaster = true

end function
%>
<%
Sub asKoushinHTML()
'************************************************************************
'*  関数名　　: asKoushinHTML
'*  版数　　　: 001
'*  機能概要　: データ更新時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/08/07 Ver 001 版数を001とする  by 中本
'************************************************************************
	dim xTemp

on error resume next

	
	if not(afChkMaster) then exit sub
	'データベース接続
	if cfConnectDatabase=false then
		call asDisplayMsg(99)
		exit sub
	end if

	'SQL文作成
	xStr ="SELECT ﾒﾆｭｰCD FROM M_ｻﾝ店舗ﾒﾆｭｰ予約" 
	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = " & aglngTenpoCd 
	xStr = xStr & " AND ﾒﾆｭｰCD = " & Request("txtMenuCd") 
	
	objRS.Open xStr,objConn,3,3

	if err<>0 then
		call asDisplayMsg(99)
	else	
		if objRS.EOF then
			'データがすでに削除さている時の処理
			call asDisplayMsg(2)	
		else
			xStr = " UPDATE M_ｻﾝ店舗ﾒﾆｭｰ予約 SET" & _
				   " ﾒﾆｭｰ名称 = '" & agstrMenuNm & "'" & _
				   ",ﾒﾆｭｰ部門CD = " & clng(cfSetZero(right(agintBumonCd,4))) & _
				   ",売価 = " & agintBaika & _
				   ",原価 = " & aglngGenka & _
				   ",原価率 = " & agcurGenkaRate & _
				   ",内容量 = " & agcurNaiyoryo & _
				   ",ﾁｹｯﾄ区分 = " & agintTicketKbn & _
				   ",ﾁｹｯﾄﾒﾆｭｰCD = " & cfSetZero(aglngTicketMenuCd) & _
				   ",ｶｳﾝﾀ = " & cfSetZero(agintCounter) & _
				   ",ﾕｰｻﾞID = '" & Session("LogonID") & "'" & _
				   ",更新日付 = '" & cfSetDatetime() & "'" & _
				   " WHERE 企業CD = " & aglngKigyoCd & _
				   " AND 店舗CD = " & aglngTenpoCd & _
				   " AND ﾒﾆｭｰCD = " & agintMenuCd	
			
			objConn.EXECUTE xStr,apintRecCont

			'HTML作成
			if err<>0 then
			'ﾒｯｾｰｼﾞ表示
				CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				call asDisplayMsg(99)
			else
				CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				call asDisplayMsg(6)
			end if
		end if
	end if
	
	'データベース接続解除
	call cfCloseDatabase
	
End sub
%>



<%
Sub asDelHTML()
'************************************************************************
'*  関数名　　: asDelHTML() 
'*  版数　　　: 001
'*  機能概要　: データ削除時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/08/07 Ver 001 版数を001とする  by 中本
'************************************************************************
	dim xTemp

on error resume next

	'データベース接続
	if cfConnectDatabase=false then
		call asDisplayMsg(99)
		exit sub
	end if

	'SQL文作成
	xStr ="DELETE FROM M_ｻﾝ店舗ﾒﾆｭｰ予約" 
	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = " & aglngTenpoCd 
	xStr = xStr & " AND ﾒﾆｭｰCD = " & Request("txtMenuCd") 

	'データ削除
	objConn.execute xStr
	
	if err<>0 then
		call asDisplayMsg(99)
	else	
		call asDisplayMsg(5)
	end if
	
	'データベース接続解除
	call cfCloseDatabase
	
End sub
%>

<%
Sub asTourokuHTML()
'************************************************************************
'*  関数名　　: asTourokuHTML 
'*  版数　　　: 001
'*  機能概要　: データ登録時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/08/07 Ver 001 版数を001とする  by 中本
'************************************************************************
	dim xTemp

on error resume next

	if not(afChkMaster) then exit sub

	'データベース接続
	if cfConnectDatabase=false then
		call asDisplayMsg(99)
		exit sub
	end if

	'データ重複チェック
	xStr ="SELECT ﾒﾆｭｰCD FROM M_ｻﾝ店舗ﾒﾆｭｰ予約" 
	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = " & aglngTenpoCd 
	xStr = xStr & " AND ﾒﾆｭｰCD = " & Request("txtMenuCd") 

	objRS.Open xStr,objConn

	if err<>0 then
		call asDisplayMsg(99)
	else	
		if not(objRS.EOF) then
			call asDisplayMsg(3)
			'データベース接続解除
			call cfCloseDatabase
			exit sub
		end if
	end if
	
	objRS.Close
	
	xStr =" INSERT INTO M_ｻﾝ店舗ﾒﾆｭｰ予約 ("
	xStr = xStr & "企業CD,店舗CD,業態CD,ﾒﾆｭｰ部門CD,ﾒﾆｭｰCD,ﾒﾆｭｰCDX,ﾒﾆｭｰ名称"
	xStr = xStr & ",売価,原価,原価率" 
	xStr = xStr & ",内容量,ﾁｹｯﾄ区分,ﾁｹｯﾄﾒﾆｭｰCD,ｶｳﾝﾀ" 
	xStr = xStr & ",ﾕｰｻﾞID,更新日付) VALUES ("
	xStr = xStr & aglngKigyoCd & "," & aglngTenpoCd 
	xStr = xStr & "," & clng(cfSetZero(left(agintBumonCd,4))) & "," & clng(cfSetZero(right(agintBumonCd,4))) 
	xStr = xStr & "," & agintMenuCd & ",'" & agintMenuCd & "','" & agstrMenuNm & "'" 
	xStr = xStr & "," & agintBaika & "," & aglngGenka & "," & agcurGenkaRate 
	xStr = xStr & "," & agcurNaiyoryo & "," & agintTicketKbn & "," & cfSetZero(aglngTicketMenuCd) & "," & cfSetZero(agintCounter)  
	xStr = xStr & ",'" & Session("LogonID") & "'" 
	xStr = xStr & ",'" & cfSetDatetime() & "'" & ")"

	'SQL実行
	objConn.EXECUTE xStr,apintRecCont
		
	if err<>0 then
	'ﾒｯｾｰｼﾞ表示
		CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(99)
	else
		CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(4)
	end if

	'データベース接続解除
	call cfCloseDatabase
	
End sub
%>

<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/08/07 Ver 001 版数を001とする  by 中本
'************************************************************************
Dim apstrMsg
Dim apstrMsg2

	apstrMsg2=""	
	select case apintMsgCd
	case 1
		apstrMsg = "店舗コード「" & aglngTenpoCd & "」は、他のユーザによりデータが削除されています"
	case 2
		apstrMsg = "メニューコード「" & agintMenuCd & "」は、他のユーザによりデータが削除されています"
	case 3
		apstrMsg = "メニューコード「" & agintMenuCd & "」は登録済みです"
	case 4
		apstrMsg = "登録が終了しました"
	case 5
		apstrMsg = "削除が終了しました"
	case 6
		apstrMsg = "更新が終了しました"
	case 7
		apstrMsg = "店舗メニュー部門マスタが登録されていません"
	case 8
		apstrMsg = "企業コード「" & aglngKigyoCd & "」は、他のユーザによりデータが削除されています"
	case 9
		apstrMsg = "店舗メニュー部門コード「" & clng(right(agintBumonCd,4)) & "」は、他のユーザによりデータが削除されています"
	case 10
		apstrMsg = "チケットはメニューコード「" & aglngWkTicketCd & "」で既に登録されています"
	case 99
		apstrMsg = "処理がタイムアウトになりました"
		apstrMsg2 = "時間をおいて再度実行してください"
	end select	
	
	%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
	</head>
	
	<body>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
				<center>
				<font color="red"><strong><%=apstrMsg%><br><%=apstrMsg2%></strong></font>
<%
	if apintMsgCd=3 or apintMsgCd=10 then
%>
				<form action="meisai.asp" method="post" target="fraMeisai" id="form1" name="form1">
<%		if Request("hidPhase") = 8 then%>
					<input type="hidden" name="hidPhase" value="3">
<%		else%>
					<input type="hidden" name="hidPhase" value="1">
<%		end if%>
					<input type="hidden" name="txtMenuCd" value="<% = agintMenuCd %>">
					<input type="hidden" name="selTenpoCd" value="<% = aglngTenpoCd %>">
					<input type="hidden" name="hidTenpoNm" value="<% = agstrTenpoNm %>">
					<input type="hidden" name="hidMenuNm" value="<% = agstrMenuNm %>">
					<input type="hidden" name="txtBaika" value="<% = agintBaika %>">
					<input type="hidden" name="selBumonCd" value="<% = agintBumonCd %>">
					<input type="hidden" name="txtGenka" value="<% = aglngGenka %>">
					<input type="hidden" name="txtGenkaRate" value="<% = agcurGenkaRate %>">
					<input type="hidden" name="txtNaiyoryo" value="<% = agcurNaiyoryo %>">
					<input type="hidden" name="selTicketKbn" value="<% = agintTicketKbn %>">
					<input type="hidden" name="txtTicketMenuCd" value="<% = aglngTicketMenuCd %>">
					<input type="hidden" name="txtCounter" value="<% = agintCounter %>">
					<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1"></form>
<%
	end if
%>
				</center></td></tr>
		</table>
	</body>
	
	</html>
	<% 

End sub
%>

<%
function afGetTenpoKbn()
'************************************************************************
'*  関数名　　: function afGetTenpoKbn() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2002/08/07 Ver 001 版数を001とする  by 中本
'************************************************************************
    Dim apstrSQL				'SQL文

	afGetTenpoKbn = false
	
	'店舗マスタからデータ取得
	apstrSQL = "SELECT M_店舗.店舗区分" _
			 & " FROM M_店舗" _
			 & " WHERE M_店舗.企業CD = " & aglngKigyoCd _
			 & " AND M_店舗.店舗CD = " & aglngKidoTenpoCd 
			 
	select case cfGetSearchData(apstrSQL,agintTenpoKbn,True)
	case SQL_NG
	'エラー
		call asErrorHTML(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asErrorHTML(0)
		exit function
	end select
	
	afGetTenpoKbn = true
	
End function
%>
