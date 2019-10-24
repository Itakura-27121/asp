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
'*  更新履歴　　　: 2004/07/30 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apFcOwnerKigyoCd		'企業CD(FCジー)
Dim aplngKigyoCd			'企業CD(FCザー)
Dim apstrKigyoNm			'企業名称
Dim apstrKigyoData()		'企業(FCザー)検索結果データ
Dim apintKigyoCnt			'企業(FCザー)検索データ総数
Dim apblnKigyoResult		'企業(FCザー)検索結果
Dim aplngTenpoCd			'店舗CD
Dim apstrTenpoNm			'店舗名称
Dim apstrTenpoData()		'店舗検索結果データ
Dim apintTenpoCnt			'店舗検索データ総数
Dim apblnTenpoResult		'店舗検索結果
Dim apstrBumonData()		'部門検索結果データ
Dim apintBumonCnt			'部門検索データ総数
Dim apstrBumonResult		'部門検索結果

'ﾌｨｰﾙﾄﾞ用変数
Dim apintBumonCd			'ﾒﾆｭｰ部門CD
Dim apintMenuCd				'ﾒﾆｭｰCD
Dim apstrMenuNm				'ﾒﾆｭｰ名称
Dim apintBaika				'売価
Dim aplngGenka				'原価
Dim apcurGenkaRate			'原価率
Dim apintBumonCdNew			'新ﾒﾆｭｰ部門CD
Dim apstrMenuNmNew			'新ﾒﾆｭｰ名称
Dim apintBaikaNew			'新売価
Dim aplngGenkaNew			'新原価
Dim apcurGenkaRateNew		'新原価率


Const NAME_MAXLENGTH = "30"		

	Dim apintIndx 			'カウンタ

	'ﾌｨｰﾙﾄﾞ用変数
	
	Dim apstrEndYear
	Dim apstrEndMonth
	Dim apstrEndDay
	Dim apstrStaYearOld
	Dim apstrStaMonthOld
	Dim apstrStaDayOld
	Dim apstrStaYearNew
	Dim apstrStaMonthNew
	Dim apstrStaDayNew
	Dim xOldDate
	Dim xNewDate
	Dim xEndDate
	
	Dim xRecCont
	
	Dim apstrDisable
	
	'メイン
	call asMain
	
Sub asMain()
		
	'セッションチェック
	if not cfSessionChk then exit sub

	'Sessionセット
	apFcOwnerKigyoCd = Session("wk_ComCD")		'企業コード(FCジー)
	
	'引継変数セット
	aplngKigyoCd = Request("selKigyoCd")		'企業コード(FCザー)
	apstrKigyoNm = Request("hidKigyoNm")		'企業名称
	aplngTenpoCd = Request("selTenpoCd")		'店舗CD
	apstrTenpoNm = Request("hidTenpoNm")		'店舗名称

	apintMenuCd = Request("txtMenuCd")		'ﾒﾆｭｰCD
	
	apstrMenuNm = Request("hidMenuNmOld")		'ﾒﾆｭｰ名称
	apintBumonCd = Request("selBumonCdOld")	'ﾒﾆｭｰ部門CD
	apintBaika = Request("txtBaikaOld")		'売価
	aplngGenka = Request("txtGenkaOld")		'原価
	apcurGenkaRate = Request("txtGenkaRateOld")'原価率
	
	if Request("hidPhase") <> 4 and Request("hidPhase") <> 3 then
		apstrMenuNmNew = Request("hidMenuNmNew")		'ﾒﾆｭｰ名称
		apintBumonCdNew = Request("selBumonCdNew")		'ﾒﾆｭｰ部門CD
		apintBaikaNew = Request("txtBaikaNew")			'売価
		aplngGenkaNew = Request("txtGenkaNew")			'原価
		apcurGenkaRateNew = Request("txtGenkaRateNew")	'原価率
		apstrStaYearNew = Request("hidStrYearNew")
		apstrStaMonthNew = Request("hidStrMonthNew")
		apstrStaDayNew = Request("hidStrDayNew")
	else
		apstrStaMonthNew = 99
		apstrStaDayNew = 99
	end if
	
	apstrEndYear = Request("hidEndYear")
	apstrEndMonth = Request("hidEndMonth")
	apstrEndDay = Request("hidEndDay")
	apstrStaYearOld = Request("hidStrYearOld")
	apstrStaMonthOld = Request("hidStrMonthOld")
	apstrStaDayOld = Request("hidStrDayOld")

	
	xEndDate = apstrEndYear & "/" & apstrEndMonth & "/" & apstrEndDay
	xOldDate = apstrStaYearOld & "/" & apstrStaMonthOld & "/" & apstrStaDayOld
	xNewDate = apstrStaYearNew & "/" & apstrStaMonthNew & "/" & apstrStaDayNew
	if xEndDate = "/99/99" or xEndDate = "//" or isdate(xEndDate) = false then xEndDate = "9999/99/99"
	if xOldDate = "/99/99" or xOldDate = "//" or isdate(xOldDate) = false then xOldDate = "0000/00/00"
	if xNewDate = "/99/99" or xNewDate = "//" or isdate(xNewDate) = false then xNewDate = "9999/99/99"	'フェイズ設定

	'データベース接続
	if cfConnectDatabase=false then
		call asDisplayMsg(99)
		exit sub
	end if

	select Case Request("hidPhase")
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
	
	'データベース接続解除
	call cfCloseDatabase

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
'*  更新履歴　: 2001/02/28 Ver 001 版数を001とする  by 山村
'*  更新履歴　: 2001/07/13 Ver 002 項目追加による修正  by 山村
'*          　: 2012/05/29 Rev 12.5.29 ﾒﾆｭｰCD型・桁数変更対応 by tamura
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
%>
	<script Language="JavaScript">
	<!--
	//ブラウザの戻るﾎﾞﾀﾝの無効化
	history.forward(); 

	//更新データチェック
	function ChkKakunin()
	{
		//ﾒﾆｭｰ名称ブランクチェック
		<% csIsBlank "document.frmKakunin.hidMenuNmOld","ﾒﾆｭｰ名称" %>
		//ﾒﾆｭｰ名称文字数チェック
		<% csChkLength "document.frmKakunin.hidMenuNmOld",NAME_MAXLENGTH %>
		//売価ブランクチェック
		<% csIsBlank "document.frmKakunin.txtBaikaOld","売価" %>
		//売価数値チェック
		if (csFuncIsCode(document.frmKakunin.txtBaikaOld,0)==false){return false};					
		//ﾒﾆｭｰ部門ブランクチェック
		<% csIsBlank "document.frmKakunin.selBumonCdOld","ﾒﾆｭｰ部門名称" %>
		//原価ブランクチェック
		<% csIsBlank "document.frmKakunin.txtGenkaOld","原価" %>
		//原価数値チェック
		if (csFuncIsCode(document.frmKakunin.txtGenkaOld,0)==false){return false};					
		//原価率ブランクチェック
		<% csIsBlank "document.frmKakunin.txtGenkaRateOld","原価率" %>
		//原価率数値チェック
		<% csIsNumeric "document.frmKakunin.txtGenkaRateOld" %>
		if (Number(document.frmKakunin.txtGenkaRateOld.value)>999.99 || Number(document.frmKakunin.txtGenkaRateOld.value)<0){
			alert("原価率は0～999.99の範囲内で入力してください");
			document.frmKakunin.txtGenkaRateOld.focus();
			return false;}
						if ((document.frmKakunin.hidEndYear.value==''&&document.frmKakunin.hidEndMonth.value==99&&document.frmKakunin.hidEndDay.value==99)==false){
			//終了年を全角から半角へ変換
			<% csToHankaku "document.frmKakunin.hidEndYear" %>
			//終了年数値チェック
			<% csIsCode "document.frmKakunin.hidEndYear" %>
			//終了日チェック
			<%csChkDate "document.frmKakunin.hidEndYear","document.frmKakunin.hidEndMonth","document.frmKakunin.hidEndDay"%>
		}
		if ((document.frmKakunin.hidStrYearOld.value==''&&document.frmKakunin.hidStrMonthOld.value==99&&document.frmKakunin.hidStrDayOld.value==99)==false){
			//現開始年を全角から半角へ変換
			<% csToHankaku "document.frmKakunin.hidStrYearOld" %>
			//現開始年数値チェック
			<% csIsCode "document.frmKakunin.hidStrYearOld" %>
			//現開始日チェック
			<%csChkDate "document.frmKakunin.hidStrYearOld","document.frmKakunin.hidStrMonthOld","document.frmKakunin.hidStrDayOld"%>
			//予約日はシステム+180日以降エラー
			if (afNengetuChk(document.frmKakunin.hidStrYearOld.value,document.frmKakunin.hidStrMonthOld.value,document.frmKakunin.hidStrDayOld.value)==false){
				document.frmKakunin.hidStrYearOld.focus();
				return false;
			}
		}
		if ((document.frmKakunin.hidStrYearNew.value==''&&document.frmKakunin.hidStrMonthNew.value==99&&document.frmKakunin.hidStrDayNew.value==99
			 &&document.frmKakunin.hidMenuNmNew.value==''&&document.frmKakunin.selBumonCdNew.value=='NOSELECT'&&document.frmKakunin.txtBaikaNew.value==''
			 &&document.frmKakunin.txtGenkaNew.value==''&&document.frmKakunin.txtGenkaRateNew.value=='')==false){			//新開始年を全角から半角へ変換
			if ((document.frmKakunin.hidStrYearNew.value==''&&document.frmKakunin.hidStrMonthNew.value==99&&document.frmKakunin.hidStrDayNew.value==99)==true){
				alert("新予約日を設定して下さい")
				document.frmKakunin.hidStrYearNew.focus();
				return false;
			}
			<% csToHankaku "document.frmKakunin.hidStrYearNew" %>
			//新開始年数値チェック
			<% csIsCode "document.frmKakunin.hidStrYearNew" %>
			//新開始日チェック
			<%csChkDate "document.frmKakunin.hidStrYearNew","document.frmKakunin.hidStrMonthNew","document.frmKakunin.hidStrDayNew"%>
			//予約日はシステム+180日以降エラー
			if (afNengetuChk(document.frmKakunin.hidStrYearNew.value,document.frmKakunin.hidStrMonthNew.value,document.frmKakunin.hidStrDayNew.value)==false){
				document.frmKakunin.hidStrYearNew.focus();
				return false;
			}
			if ((document.frmKakunin.hidStrYearOld.value==''&&document.frmKakunin.hidStrMonthOld.value==99&&document.frmKakunin.hidStrDayOld.value==99)==false){
				//対象年月日(From,To)大小比較チェック
				if (csFuncDatecompare(frmKakunin.hidStrYearOld,frmKakunin.hidStrMonthOld,frmKakunin.hidStrDayOld,frmKakunin.hidStrYearNew,frmKakunin.hidStrMonthNew,frmKakunin.hidStrDayNew)==false){return false;}
			}
			//新ﾒﾆｭｰ名称ブランクチェック
			<% csIsBlank "document.frmKakunin.hidMenuNmNew","新ﾒﾆｭｰ名称" %>
			//新ﾒﾆｭｰ部門ブランクチェック
			if ((document.frmKakunin.selBumonCdNew.value=='NOSELECT')==true){
				alert("新ﾒﾆｭｰ部門を選択して下さい");
				document.frmKakunin.selBumonCdNew.focus();
				return false;}		
			//新売価ブランクチェック
			<% csIsBlank "document.frmKakunin.txtBaikaNew","新売価" %>
			//新原価ブランクチェック
			<% csIsBlank "document.frmKakunin.txtGenkaNew","新原価" %>
			//新原価率ブランクチェック
			<% csIsBlank "document.frmKakunin.txtGenkaRateNew","新原価率" %>
			//新ﾒﾆｭｰ名称文字数チェック	
			<% csChkLength "document.frmKakunin.hidMenuNmNew",NAME_MAXLENGTH %>
			//新売価数値チェック
			if (csFuncIsCode(document.frmKakunin.txtBaikaNew,0)==false){return false};					
			//新原価数値チェック
			if (csFuncIsCode(document.frmKakunin.txtGenkaNew,0)==false){return false};	
			//新原価率数値チェック
			<% csIsNumeric "document.frmKakunin.txtGenkaRateNew" %>
			if (Number(document.frmKakunin.txtGenkaRateNew.value)>999.99 || Number(document.frmKakunin.txtGenkaRateNew.value)<0){
					alert("新原価率は0～999.99の範囲内で入力してください");
					document.frmKakunin.txtGenkaRateNew.focus();
					return false;}	
		}
		
		return true;
	}
	function afToHankaku()
	{
		<% csToHankaku "document.frmKakunin.txtGenkaOld" %>
		<% csToHankaku "document.frmKakunin.txtBaikaOld" %>
		<% csToHankaku "document.frmKakunin.txtGenkaRateOld" %>
		<% csToHankaku "document.frmKakunin.txtGenkaNew" %>
		<% csToHankaku "document.frmKakunin.txtBaikaNew" %>
		<% csToHankaku "document.frmKakunin.txtGenkaRateNew" %>
	}
	//新規登録＆複写登録データチェック
	function ChkShinki()
	{
		//ﾒﾆｭｰCDチェック
		<% csChkMenuCd "document.frmKakunin.txtMenuCd","ﾒﾆｭｰｺｰﾄﾞ" %>
		if (document.frmKakunin.txtMenuCd.value == 0){
			alert("メニューコードに0のみは登録できません。");
			document.frmKakunin.txtMenuCd.focus();
			return false;
		}
		if (ChkKakunin()==false){return false}
		return true;
	}
	<%
	call csFuncIsCode
	%>
	//名称セット
	function afSendNm()
	{
		if (document.frmKakunin.selBumonCdOld.selectedIndex <= -1){return false};
		frmKakunin.hidBumonNmOld.value=frmKakunin.selBumonCdOld[frmKakunin.selBumonCdOld.selectedIndex].text;
		frmKakunin.hidBumonNmNew.value=frmKakunin.selBumonCdNew[frmKakunin.selBumonCdNew.selectedIndex].text;
	}
		//年月チェック(検索ボタン押下時)
	function afNengetuChk(xDate,xMonth,xDay)
	{
		//月のフォーマット
		if (xMonth.length == 1){
			xDate = xDate + "0" + xMonth;
		}else{
			xDate = xDate + xMonth;
		}
		//日のフォーマット
		if (xDay.length == 1){
			xDate = xDate + "0" + xDay;
		}else{
			xDate = xDate + xDay;
		}
		//システム月以後はエラー
		if (frmKakunin.hidDate.value<xDate){
			alert("予約日はシステム日付から１８０日の間で設定して下さい");
			return false;
		}
		
		return true;
	}
	function csFuncDatecompare(xFromYear,xFromMonth,xFromDay,xToYear,xToMonth,xToDay)
{
	var FromYear=xFromYear.value;
	var FromMonth=xFromMonth.value;
	var FromDay=xFromDay.value;
	var FromDate;
	var ToYear=xToYear.value;
	var ToMonth=xToMonth.value;
	var ToDay=xToDay.value;
	var ToDate;
	var chkstr;
	var i;
	FromDate = FromYear;
	//From月のフォーマット
	if (FromMonth.length == 1){
		FromDate = FromDate + "0" + FromMonth;
	}else{
		FromDate = "" + FromDate + FromMonth;
	}
	//From日のフォーマット
	if (FromDay.length == 1){
		FromDate = FromDate + "0" + FromDay;
	}else{
		FromDate = "" + FromDate + FromDay;
	}
	ToDate = ToYear;
	//To月のフォーマット
	if (ToMonth.length == 1){
		ToDate = ToDate + "0" + ToMonth;
	}else{
		ToDate = "" + ToDate + ToMonth;
	}
	//To日のフォーマット
	if (ToDay.length == 1){
		ToDate = ToDate + "0" + ToDay;
	}else{
		ToDate = "" + ToDate + ToDay;
	}
	if (eval(FromDate) >= eval(ToDate)){
		alert("新ﾒﾆｭｰの予約日は現ﾒﾆｭｰの予約日以降に設定して下さい");
		return false;
	}
	return true;
}
	function afKeisan(apIdx)
	{
	var apNumber
		if (apIdx==1){
			//原価率計算
			if (frmKakunin.txtGenkaOld.value!="" && frmKakunin.txtBaikaOld.value!="" && Number(frmKakunin.txtBaikaOld.value)!=0 && (Number(frmKakunin.txtGenkaRateOld.value)==0 || frmKakunin.txtGenkaRateOld.value=="")){
				apNumber=frmKakunin.txtGenkaOld.value/frmKakunin.txtBaikaOld.value*100*100;
				frmKakunin.txtGenkaRateOld.value=csRoundNumber(apNumber,1,1)/100;
				if (frmKakunin.txtGenkaRateOld.value=="NaN"){
					frmKakunin.txtGenkaRateOld.value=0;}}}
		else{
			//原価計算
			if (frmKakunin.txtGenkaRateOld.value!="" && (Number(frmKakunin.txtGenkaOld.value)==0 || frmKakunin.txtGenkaOld.value=="")){
				apNumber=frmKakunin.txtBaikaOld.value*frmKakunin.txtGenkaRateOld.value/100;
				frmKakunin.txtGenkaOld.value=csRoundNumber(apNumber,1,1);
				if (frmKakunin.txtGenkaOld.value=="NaN"){
					frmKakunin.txtGenkaOld.value=0;}}}
	}
	function afKeisanNew(apIdx)
	{
	var apNumber
		if (apIdx==1){
			//原価率計算
			if (frmKakunin.txtGenkaNew.value!="" && frmKakunin.txtBaikaNew.value!="" && Number(frmKakunin.txtBaikaNew.value)!=0 && (Number(frmKakunin.txtGenkaRateNew.value)==0 || frmKakunin.txtGenkaRateNew.value=="")){
				apNumber=frmKakunin.txtGenkaNew.value/frmKakunin.txtBaikaNew.value*100*100;
				frmKakunin.txtGenkaRateNew.value=csRoundNumber(apNumber,1,1)/100;
				if (frmKakunin.txtGenkaRateNew.value=="NaN"){
					frmKakunin.txtGenkaRateNew.value=0;}}}
		else{
			//原価計算
			if (frmKakunin.txtGenkaRateNew.value!="" && (Number(frmKakunin.txtGenkaNew.value)==0 || frmKakunin.txtGenkaNew.value=="")){
				apNumber=frmKakunin.txtBaikaNew.value*frmKakunin.txtGenkaRateNew.value/100;
				frmKakunin.txtGenkaNew.value=csRoundNumber(apNumber,1,1);
				if (frmKakunin.txtGenkaNew.value=="NaN"){
					frmKakunin.txtGenkaNew.value=0;}}}
	}

	function setImage()
	{
		var Inner;
		if ((document.frmKakunin.hidStrYearNew.value==''&&document.frmKakunin.hidStrMonthNew.value==99&&document.frmKakunin.hidStrDayNew.value==99
			 &&document.frmKakunin.hidMenuNmNew.value==''&&document.frmKakunin.selBumonCdNew.value=='NOSELECT'&&document.frmKakunin.txtBaikaNew.value==''
			 &&document.frmKakunin.txtGenkaNew.value==''&&document.frmKakunin.txtGenkaRateNew.value=='')==true){
			Inner="";
		}else{
			Inner="<img src='../../common/images/necessary.gif' WIDTH=41 HEIGHT=16>";
		}
		divMenuNM.innerHTML=Inner;
		divBaika.innerHTML=Inner;
		divGenkaNM.innerHTML=Inner;
		divGenkaRate.innerHTML=Inner;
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
'*  更新履歴　: 2004/07/30 Ver 001 版数を001とする  by 山村
'*          　: 2012/05/29 Rev 12.5.29 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'************************************************************************
Dim xTemp
Dim xTmpAry()
Dim xResult

Const XCON_KIGYONM=0
Const XCON_TENPONM=1
Const XCON_MENUCD=2
Const XCON_MENUNM=3
Const XCON_BUMONCD=4
Const XCON_BAIKA=5
Const XCON_GENKA=6
Const XCON_GENKAR=7
Const XCON_ENDDAY=8
Const XCON_YOYAKU=9
Const XCON_NEWYOYAKU=10
Const XCON_NEWMENUNM=11
Const XCON_NEWBUMONCD=12
Const XCON_NEWBAIKA=13
Const XCON_NEWGENKA=14
Const XCON_NEWGENKAR=15


'on error resume next

	
	'M_店舗存在チェック
	xStr ="SELECT 店舗CD FROM M_店舗 "
	xStr = xStr & " WHERE 企業CD = " & aplngKigyoCd
	xStr = xStr & " AND 店舗CD = " & aplngTenpoCd
	xStr = xStr & " AND FCｵｰﾅｰ企業CD = " & apFcOwnerKigyoCd

	xResult = cfMkArraySearchData(xStr,xTemp,xTmpAry,false)
	select case xResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asDisplayMsg(1)
		exit sub
	case SQL_NG
	'Dbエラー時処理
		call asDisplayMsg(99)
		exit sub
	end select

	'SQL文作成
	xStr ="SELECT M_企業.企業略称,M_店舗.店舗名称,ﾒﾆｭｰCD,ﾒﾆｭｰ名称,ﾒﾆｭｰ部門CD" 
	xStr = xStr & ",売価,原価,原価率,"
	xStr = xStr & "終了日,予約日,新予約日"
	xStr = xStr & ",新ﾒﾆｭｰ名称,"
	xStr = xStr & "CASE WHEN 新ﾒﾆｭｰ部門CD IS NULL THEN 9999999999 ELSE 新ﾒﾆｭｰ部門CD END as 新ﾒﾆｭｰ部門CD,"
	xStr = xStr & "CASE WHEN 新売価 IS NULL THEN 9999999999 ELSE 新売価 END as 新売価,"
	xStr = xStr & "CASE WHEN 新原価 IS NULL THEN 9999999999 ELSE 新原価 END as 新原価,"
	xStr = xStr & "CASE WHEN 新原価率 IS NULL THEN 9999999999 ELSE 新原価率 END as 新原価率 "
	xStr = xStr & " FROM M_店舗ﾒﾆｭｰ,M_店舗,M_企業"
	xStr = xStr & " WHERE M_店舗ﾒﾆｭｰ.店舗CD = M_店舗.店舗CD"
	xStr = xStr & " AND M_店舗ﾒﾆｭｰ.企業CD = M_店舗.企業CD " 
	xStr = xStr & " AND M_店舗ﾒﾆｭｰ.企業CD = M_企業.企業CD " 
	xStr = xStr & " AND M_店舗ﾒﾆｭｰ.企業CD = " & aplngKigyoCd 
	xStr = xStr & " AND M_店舗ﾒﾆｭｰ.店舗CD = " & aplngTenpoCd  
	xStr = xStr & " AND M_店舗ﾒﾆｭｰ.ﾒﾆｭｰCD = '" & apintMenuCd & "'"

	xResult = cfMkArraySearchData(xStr,xTemp,xTmpAry,false)
	select case xResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asDisplayMsg(2)
		exit sub
	case SQL_NG
	'Dbエラー時処理
		call asDisplayMsg(99)
		exit sub
	end select

	apstrKigyoNm = xTmpAry(XCON_KIGYONM,0)			'企業名
	apstrTenpoNm = xTmpAry(XCON_TENPONM,0)			'店舗名
	apintMenuCd = xTmpAry(XCON_MENUCD,0)			'ﾒﾆｭｰCD
	apstrMenuNm = xTmpAry(XCON_MENUNM,0)			'ﾒﾆｭｰ名
	apintBumonCd = xTmpAry(XCON_BUMONCD,0)			'部門CD
	apintBaika = xTmpAry(XCON_BAIKA,0)				'売価
	aplngGenka = xTmpAry(XCON_GENKA,0)				'原価
	apcurGenkaRate = xTmpAry(XCON_GENKAR,0)			'原価率			
	apstrMenuNmNew = xTmpAry(XCON_NEWMENUNM,0)		'新ﾒﾆｭｰ名称
	apintBumonCdNew = xTmpAry(XCON_NEWBUMONCD,0)	'新ﾒﾆｭｰ部門名称
	
	if ccur(apintBumonCdNew) = 9999999999 then apintBumonCdNew = "NOSELECT"
	apintBaikaNew = xTmpAry(XCON_NEWBAIKA,0)			'新売価
	if ccur(apintBaikaNew) = 9999999999 then apintBaikaNew = ""
	aplngGenkaNew = xTmpAry(XCON_NEWGENKA,0)			'新原価
	if ccur(aplngGenkaNew) = 9999999999 then aplngGenkaNew = ""
	apcurGenkaRateNew = xTmpAry(XCON_NEWGENKAR,0)		'新原価率
	if ccur(apcurGenkaRateNew) = 9999999999 then apcurGenkaRateNew = ""
			
	if xTmpAry(XCON_ENDDAY,0) = "9999/99/99" then
		apstrEndYear = ""
		apstrEndMonth = 99
		apstrEndDay = 99
	else
		apstrEndYear = Year(xTmpAry(XCON_ENDDAY,0))
		apstrEndMonth = month(xTmpAry(XCON_ENDDAY,0))
		apstrEndDay = day(xTmpAry(XCON_ENDDAY,0))
	end if
	if xTmpAry(XCON_YOYAKU,0) = "0000/00/00" then
		apstrStaYearOld = ""
		apstrStaMonthOld = 99
		apstrStaDayOld = 99
	else
		apstrStaYearOld = Year(xTmpAry(XCON_YOYAKU,0))
		apstrStaMonthOld = month(xTmpAry(XCON_YOYAKU,0))
		apstrStaDayOld = day(xTmpAry(XCON_YOYAKU,0))
	end if
	if xTmpAry(XCON_NEWYOYAKU,0) = "9999/99/99" then
		apstrStaYearNew = ""
		apstrStaMonthNew = 99
		apstrStaDayNew = 99
	else
		apstrStaYearNew = Year(xTmpAry(XCON_NEWYOYAKU,0))
		apstrStaMonthNew = month(xTmpAry(XCON_NEWYOYAKU,0))
		apstrStaDayNew = day(xTmpAry(XCON_NEWYOYAKU,0))
	end if

	call asMeisaiHTML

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
'*  更新履歴　: 2004/07/30 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xEnable
	
	apstrDisable = ""
	
	if cstr(Session("ComType"))=CON_ASPIT then
		xEnable=""
	else
		xEnable="disabled"
	end if
		
	xStr = " SELECT ﾒﾆｭｰ部門CD,ﾒﾆｭｰ部門名称,店舗CD " & _
		   " FROM M_店舗ﾒﾆｭｰ部門 " & _
		   " WHERE 企業CD = " & aplngKigyoCd & _
		   " AND 店舗CD = " & aplngTenpoCd & _
		   " ORDER BY 店舗CD,ﾒﾆｭｰ部門CD"

	'検索データの取得
	apstrBumonResult = cfMkArraySearchData(xStr,apintBumonCnt,apstrBumonData,false)
	select case apstrBumonResult
	case SQL_NG
	'Dbエラー時処理
		call asDisplayMsg(99)
		exit sub
	end select

	'HTML作成
	call asHTML_HEADDER

%>
<body onLoad="frmKakunin.hidMenuNmOld.focus();setImage();">
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center">
		<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
			<input type="hidden" name="hidPhase">
			<table WIDTH="520px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
			<tr HEIGHT="25px">
				<td width="17%" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">企業名称(R)</font></td>
				<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<% = apstrKigyoNm %>
					<input type="hidden" name="hidKigyoNm" value="<% = apstrKigyoNm %>">
					<input type="hidden" name="selKigyoCd" value="<% = aplngKigyoCd %>"></td></tr>
			<tr HEIGHT="25px">
				<td bgcolor="<% = MASTER_TABLE_TITLE %>">
					<font color="white">店舗コード</font></td>
				<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<% = aplngTenpoCd %>
					<input type="hidden" name="selTenpoCd" value="<% = aplngTenpoCd %>"></td></tr>
			<tr HEIGHT="25px">
				<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">店舗名称</font></td>
				<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = apstrTenpoNm %></label>
					<input type="hidden" name="hidTenpoNm" value="<% = apstrTenpoNm %>"></td></tr>
			<tr HEIGHT="25px">
				<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ﾒﾆｭｰｺｰﾄﾞ</font></td>
				<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = apintMenuCd %></label>
					<input type="hidden" name="txtMenuCd" value="<% = apintMenuCd %>"></td></tr>
<%
				call asCommonHTML()
%>			
		<p>
			<table align="center" border="0" cellPadding="0" cellSpacing="2" width="370px">
				<td align="center">
					<input type="button" value="更新" name="btnKoushin" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=9;
							afSendNm();if (ChkKakunin()){frmKakunin.submit();}" id="button1" name="btnKoushin"></td>
				<td align="center">
					<input type="button" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="resReset" onclick="reset();setImage();"></td>
				<td align="center">
					<input type="button" value="削除" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=7;afSendNm();frmKakunin.submit();" id="button2" name="btnDelete" <%=xEnable%>></td>
				<td align="center">
					<input type="button" value="複写登録" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.action='meisai.asp';frmKakunin.hidPhase.value=4;frmKakunin.submit();" id="button2" name="btnCopyAdd"></td></tr>
			</table>
		</form>
		<form action="command.asp" method="post" name="frmCommand" target="fraCommand" onsubmit="return false">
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
'*  更新履歴　: 2004/07/30 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xIdx

'HTML作成
%>
	<tr HEIGHT="25px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">終了日</font>
			<input type="hidden" name="hidDate" value="<%=cstr(YEAR(DATEADD("D",180,NOW))) & CSTR(RIGHT("00" & MONTH(DATEADD("D",180,NOW)),2)) & CSTR(DAY(DATEADD("D",180,NOW)))%>"></td>
		<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="3">
			<input type="text" name="hidEndYear" style="WIDTH: 40px" style="text-align:right" maxlength="4" value="<%=apstrEndYear%>">年
			<select size="1" name="hidEndMonth" style="WIDTH: 40px">
			<option value="99">&nbsp;</option>
<%
	for xIdx = 1 to 12	
		if cint(xIdx) = cint(apstrEndMonth) then
%> 			<option value="<%=right("00" & xIdx,2)%>" selected><%=xIdx %></option>	<%
		else
%> 			<option value="<%=right("00" & xIdx,2)%>"><%=xIdx %></option>	<%
 		end if
	next	
%>
			</select>月
			<select size="1" name="hidEndDay" style="WIDTH: 40px">
			<option value="99">&nbsp;</option>
<%
	for xIdx = 1 to 31	
		if cint(xIdx) = cint(apstrEndDay) then
%> 			<option value="<%=right("00" & xIdx,2)%>" selected><%=xIdx %></option>	<%
		else
%> 			<option value="<%=right("00" & xIdx,2)%>"><%=xIdx %></option>	<%
 		end if
	next	
%>
	       </select>日</td></tr>
	</table>
	
	<table WIDTH="520px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr HEIGHT="25px">
		<td noWrap width="17%" bgcolor="<% = MASTER_TABLE_TITLE %>">&nbsp;</td>
		<td width="34%" bgcolor="<% = MASTER_TABLE_TITLE %>" align="center"><font color="white">現情報</font></td>
		<td width="15%" bgcolor="<% = MASTER_TABLE_TITLE %>" align="center">
		<input <%=apstrDisable%> type="button" name="btnCopy" onclick="
				frmKakunin.hidMenuNmNew.value=frmKakunin.hidMenuNmOld.value;
				frmKakunin.selBumonCdNew.value=frmKakunin.selBumonCdOld.value;
				frmKakunin.txtBaikaNew.value=frmKakunin.txtBaikaOld.value;
				frmKakunin.txtGenkaNew.value=frmKakunin.txtGenkaOld.value;
				frmKakunin.txtGenkaRateNew.value=frmKakunin.txtGenkaRateOld.value;
				setImage();"
		 value="コピー⇒" style="width:100%"></td>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" align="center">
			<font color="white">新情報</font></td></tr>				
	</table> 
	
	<table WIDTH="520px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr HEIGHT="25px">
		<td width="17%" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">予約日</font></td>
		<td width="42%" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input type="text" name="hidStrYearOld" style="WIDTH: 40px" style="text-align:right" maxlength="4" value="<%=apstrStaYearOld%>">年
			<select size="1" name="hidStrMonthOld" style="WIDTH: 40px">
			<option value="99">&nbsp;</option>
<%
	for xIdx = 1 to 12	
		if cint(xIdx) = cint(apstrStaMonthOld) then
%> 			<option value="<%=right("00" & xIdx,2)%>" selected><%=xIdx %></option>	<%
		else
%> 			<option value="<%=right("00" & xIdx,2)%>"><%=xIdx %></option>	<%
 		end if
	next	
%>
			</select>月
			<select size="1" name="hidStrDayOld" style="WIDTH: 40px">
			<option value="99">&nbsp;</option>
<%
	for xIdx = 1 to 31	
		if cint(xIdx) = cint(apstrStaDayOld) then
%> 			<option value="<%=right("00" & xIdx,2)%>" selected><%=xIdx %></option>	<%
		else
%> 			<option value="<%=right("00" & xIdx,2)%>"><%=xIdx %></option>	<%
 		end if
	next	
%>
	       </select>日</td>
       <td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" >
			<input <%=apstrDisable%> type="text" name="hidStrYearNew" style="WIDTH: 40px" style="text-align:right" maxlength="4" value="<%=apstrStaYearNew%>" onblur="setImage();">年
			<select <%=apstrDisable%> size="1" name="hidStrMonthNew" style="WIDTH: 40px" onchange="setImage();">
			<option value="99">&nbsp;</option>
<%
	for xIdx = 1 to 12	
		if cint(xIdx) = cint(apstrStaMonthNew) then
%> 			<option value="<%=right("00" & xIdx,2)%>" selected><%=xIdx %></option>	<%
		else
%> 			<option value="<%=right("00" & xIdx,2)%>"><%=xIdx %></option>	<%
 		end if
	next	
%>
			</select>月
			<select <%=apstrDisable%> size="1" name="hidStrDayNew" style="WIDTH: 40px">
			<option value="99">&nbsp;</option>
<%
	for xIdx = 1 to 31	
		if cint(xIdx) = cint(apstrStaDayNew) then
%> 			<option value="<%=right("00" & xIdx,2)%>" selected><%=xIdx %></option>	<%
		else
%> 			<option value="<%=right("00" & xIdx,2)%>"><%=xIdx %></option>	<%
 		end if
	next	
%>
           </select>日<a id="divYoyaku"></a></td></tr>
	<tr HEIGHT="25px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ﾒﾆｭｰ名称</font></td>
		<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
		   <input name="hidMenuNmOld" value="<% = apstrMenuNm %>" style="HEIGHT: 22px; WIDTH:160px" maxlength="30">
		   <img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td>
		<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
		   <input <%=apstrDisable%> name="hidMenuNmNew" value="<% = apstrMenuNmNew %>" style="HEIGHT: 22px; WIDTH:160px" maxlength="30" onchange="setImage();">
		   <a id="divMenuNM"></a></td></tr>  
	<tr HEIGHT="25px">  
		<td bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">ﾒﾆｭｰ部門名称</font></td>
		<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<select size="1" id="BumonListOld" name="selBumonCdOld" style="WIDTH:160px">
<%
		if Request("hidPhase")<>"2" and Request("hidPhase")<>"3" and Request("hidPhase")<>"4" then
			call csMakeList(apstrBumonData,0,1,apintBumonCd,false,apintBumonCnt)
		end if
%>
			</select>
			<input type="hidden" name="hidBumonNmOld"></td>
		<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<select <%=apstrDisable%> size="1" id="BumonListNew" name="selBumonCdNew" style="WIDTH:160px" onchange="setImage();">
<%
		if Request("hidPhase")<>"2" and Request("hidPhase")<>"3" and Request("hidPhase")<>"4" then
			call csMakeList(apstrBumonData,0,1,apintBumonCdNew,true,apintBumonCnt)
		end if
%>
			</select><a id="divBumon"></a>
			<input type="hidden" name="hidBumonNmNew"></td>
	</tr>
	<tr HEIGHT="25px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">売価</font></td>
		<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input name="txtBaikaOld" value="<% = apintBaika %>" style="HEIGHT: 22px; WIDTH: 80px;text-align:right" maxlength="6" onblur="afToHankaku();afKeisan(0);afKeisan(1);">
			<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td>
		<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input <%=apstrDisable%> name="txtBaikaNew" value="<% = apintBaikaNew %>" onchange="setImage();" style="HEIGHT: 22px; WIDTH: 80px;text-align:right" maxlength="6" onblur="afToHankaku();afKeisanNew(0);afKeisanNew(1);">
			<a id="divBaika"></a></td></tr>    
	<tr HEIGHT="25px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">原価</font></td>
		<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input name="txtGenkaOld" value="<% = aplngGenka %>" style="HEIGHT: 22px; WIDTH: 80px;text-align:right" maxlength="6" onblur="afToHankaku();afKeisan(1);">
			<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td>
		<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input <%=apstrDisable%> name="txtGenkaNew" value="<% = aplngGenkaNew %>" onchange="setImage();" style="HEIGHT: 22px; WIDTH: 80px;text-align:right" maxlength="6" onblur="afToHankaku();afKeisanNew(1);">
			<a id="divGenkaNM"></a></td></tr>    
	<tr HEIGHT="25px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">原価率</font></td>
		<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input name="txtGenkaRateOld" value="<% = formatnumber(apcurGenkaRate,2,-1,0,-1) %>" style="HEIGHT: 22px; WIDTH: 80px;text-align:right" maxlength="6" onblur="afToHankaku();afKeisan(0);">
			<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td>
		<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<%if apcurGenkaRateNew <> "" then%>
				<input <%=apstrDisable%> name="txtGenkaRateNew" value="<% = formatnumber(apcurGenkaRateNew,2,-1,0,-1) %>" onchange="setImage();" style="HEIGHT: 22px; WIDTH: 80px;text-align:right" maxlength="6" onblur="afToHankaku();afKeisanNew(0);">
			<%else%>
				<input <%=apstrDisable%> name="txtGenkaRateNew" value onchange="setImage();" style="HEIGHT: 22px; WIDTH: 80px;text-align:right" maxlength="6" onblur="afToHankaku();afKeisanNew(0);">
			<%end if%>
			<a id="divGenkaRate"></a></td></tr>    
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
'*  更新履歴　: 2001/01/10 Ver 001 版数を001とする  by 山村
'*          　: 2012/05/29 Rev 12.5.29 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'************************************************************************
Dim xSql
	
	apstrDisable = "disabled"
	
	'SQL文作成(FCザー取得)
	xSql = "SELECT M_企業.企業CD,M_企業.企業略称 FROM M_企業"
	xSql = xSql & " INNER JOIN (SELECT 企業CD FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & apFcOwnerKigyoCd & " AND 店舗区分 = 0) FC_店舗"
	xSql = xSql & " ON M_企業.企業CD=FC_店舗.企業CD"
	xSql = xSql & " GROUP BY M_企業.企業CD,M_企業.企業略称" 
	xSql = xSql & " ORDER BY M_企業.企業CD" 

	'検索データの取得
	apblnKigyoResult = cfMkArraySearchData(xSql,apintKigyoCnt,apstrKigyoData,false)		
	select case apblnKigyoResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asDisplayMsg(1)
		exit sub
	case SQL_NG
	'Dbエラー時処理
		call asDisplayMsg(99)
		exit sub
	end select
	
	'M_店舗検索
	'SQL文
	xSql = " SELECT 企業CD,店舗CD,店舗名称"
	xSql = xSql & " FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & apFcOwnerKigyoCd & " AND 店舗区分=0"
	xSql = xSql & " ORDER BY 企業CD,店舗CD"
		
	'検索データの取得
	apblnTenpoResult = cfMkArraySearchData(xSql,apintTenpoCnt,apstrTenpoData,false)
	select case apblnTenpoResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asDisplayMsg(1)
		exit sub
	case SQL_NG
	'DBエラー時処理
		call asDisplayMsg(99)
		exit sub
	end select
	
	'M_ﾒﾆｭｰ部門
	xSql = "SELECT M_店舗ﾒﾆｭｰ部門.企業CD,FC_店舗.店舗CD,ﾒﾆｭｰ部門CD,ﾒﾆｭｰ部門名称 FROM M_店舗ﾒﾆｭｰ部門 "
	xSql = xSql & " INNER JOIN (SELECT 企業CD,店舗CD FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & apFcOwnerKigyoCd & " AND 店舗区分=0) FC_店舗 "
	xSql = xSql & " ON M_店舗ﾒﾆｭｰ部門.企業CD = FC_店舗.企業CD "
	xSql = xSql & " AND M_店舗ﾒﾆｭｰ部門.店舗CD = FC_店舗.店舗CD "
	xSql = xSql & " ORDER BY M_店舗ﾒﾆｭｰ部門.企業CD,FC_店舗.店舗CD,ﾒﾆｭｰ部門CD"

	'検索データの取得
	apstrBumonResult = cfMkArraySearchData(xSql,apintBumonCnt,apstrBumonData,false)
		
	select case apstrBumonResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asDisplayMsg(7)
		exit sub
	case SQL_NG
	'Dbエラー時処理
		call asDisplayMsg(1)
		exit sub
	end select
	
	call asHTML_HEADDER

	cgstrSecondValueNm	= "valTenpo"							'ﾒﾆｭｰ部門リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtTenpo"								'ﾒﾆｭｰ部門リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntTenpo"							'ﾒﾆｭｰ部門リスト組織上位毎カウント JAVA格納配列名
	call csMoveArray(apstrKigyoData,cgintFirst)						'配列セット(店舗)
	call csMoveArray(apstrTenpoData,cgintSecond)					'配列セット(ﾒﾆｭｰ部門)
	call csMakeSecondArray(apblnTenpoResult,apintKigyoCnt,0,0,1,2)	'Java配列セット

	cgstrThirdValueNm	= "valMenuBumon"						'ﾒﾆｭｰｸﾞﾙｰﾌﾟリストボックスVALUE JAVA格納配列名
	cgstrThirdTextNm = "txtMenuBumon"							'ﾒﾆｭｰｸﾞﾙｰﾌﾟリストボックスTEXT JAVA格納配列名
	cgstrThirdCountNm	= "cntMenuBumon"						'ﾒﾆｭｰｸﾞﾙｰﾌﾟリストカウント JAVA格納配列名
	call csMoveArray(apstrBumonData,cgintThird)						'配列セット(ﾒﾆｭｰｸﾞﾙｰﾌﾟ)
	call csMakeThirdArray(apstrBumonResult,apintKigyoCnt,0,0,1,0,1,2,3)	'Java配列セット

	call csChgSecondListValue
	call csChgThirdListValue
	

%>
	<body OnLoad="frmKakunin.selTenpoCd.focus();setImage();
				  csChgSecondListValue(frmKakunin.selTenpoCd,frmKakunin.selKigyoCd.selectedIndex,'<%=aplngTenpoCd%>',false,false,valTenpo,txtTenpo,cntTenpo);
				  csChgThirdListValue(frmKakunin.selBumonCdOld,frmKakunin.selKigyoCd.selectedIndex,frmKakunin.selTenpoCd.selectedIndex,'<%=apintBumonCd%>',false,false,false,valMenuBumon,txtMenuBumon,cntMenuBumon);
				  csChgThirdListValue(frmKakunin.selBumonCdNew,frmKakunin.selKigyoCd.selectedIndex,frmKakunin.selTenpoCd.selectedIndex,'<%=apintBumonCdNew%>',false,false,true,valMenuBumon,txtMenuBumon,cntMenuBumon);">
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
			<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
				<input type="hidden" name="hidPhase">
				<table WIDTH="520px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
				<tr HEIGHT="25px">
					<td width="17%" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">企業名称(R)</font></td>
					<td bgcolor="<% = MASTER_TABLE_FIELD %>">
						<select size="1" id="List" name="selKigyoCd" style="WIDTH:215px"
						 onchange="csChgSecondListValue(frmKakunin.selTenpoCd,frmKakunin.selKigyoCd.selectedIndex,'<%=aplngTenpoCd%>',false,false,valTenpo,txtTenpo,cntTenpo);
								   csChgThirdListValue(frmKakunin.selBumonCdOld,frmKakunin.selKigyoCd.selectedIndex,frmKakunin.selTenpoCd.selectedIndex,'<%=apintBumonCd%>',false,false,false,valMenuBumon,txtMenuBumon,cntMenuBumon);">
<%
					call csMakeList(apstrKigyoData,0,1,aplngKigyoCd,false,apintKigyoCnt)
%>
						</select>
						<input type="hidden" name="hidKigyoNm" value="<%= apstrTenpoNm %>"></td></tr>
				<tr HEIGHT="25px">
					<td bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">店舗名称</font></td>
					<td bgcolor="<% = MASTER_TABLE_FIELD %>">
						<select size="1" id="List" name="selTenpoCd" style="WIDTH:215px" 
						onchange="csChgThirdListValue(frmKakunin.selBumonCdOld,frmKakunin.selKigyoCd.selectedIndex,frmKakunin.selTenpoCd.selectedIndex,'<%=apintBumonCd%>',false,false,false,valMenuBumon,txtMenuBumon,cntMenuBumon);">
						</select>
						<input type="hidden" name="hidTenpoNm" value="<%= apstrTenpoNm %>"></td></tr>
				<tr HEIGHT="25px">
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ﾒﾆｭｰｺｰﾄﾞ</font></td>
					<td bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="txtMenuCd" style="text-align:right" value="<%=apintMenuCd%>" style="HEIGHT: 22px; WIDTH: 110px" maxlength="14">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr> 
<%
					call asCommonHTML()
%>			
				<p>
				<table align="center" border="0" cellPadding="0" cellSpacing="2" width="350px">
				<tr>
					<td NOWRAP align="center">
						<input type="button" value="登録" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=8;
								 frmKakunin.hidTenpoNm.value=frmKakunin.selTenpoCd[frmKakunin.selTenpoCd.selectedIndex].text;
								 frmKakunin.hidKigyoNm.value=frmKakunin.selKigyoCd[frmKakunin.selKigyoCd.selectedIndex].text;
							     afSendNm();if (ChkShinki()){frmKakunin.submit();}" id="button1" name="btnTouroku"></td>
					<td NOWRAP align="center">
						<input type="button" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1" 
						onclick="reset();setImage();csChgSecondListValue(frmKakunin.selTenpoCd,frmKakunin.selKigyoCd.selectedIndex,'<%=aplngTenpoCd%>',false,false,valTenpo,txtTenpo,cntTenpo);
								 csChgThirdListValue(frmKakunin.selBumonCdOld,frmKakunin.selKigyoCd.selectedIndex,frmKakunin.selTenpoCd.selectedIndex,'<%=apintBumonCd%>',false,false,false,valMenuBumon,txtMenuBumon,cntMenuBumon);"></td></tr>
				</table>
			</form>
			<form action="command.asp" method="post" name="frmCommand" target="fraCommand" onsubmit="return false">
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
'*  更新履歴　: 2001/09/13 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xTempArray()
Dim xTemp
Dim xblnResult

	afChkMaster = false
	'M_企業存在チェック
	xStr ="SELECT 企業CD FROM M_企業 WHERE 企業CD = " & aplngKigyoCd 
	xblnResult = cfMkArraySearchData(xStr,xTemp,xTempArray,false)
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
	xStr = xStr & "WHERE 企業CD = " & aplngKigyoCd & " AND 店舗CD = "  & aplngTenpoCd
	xblnResult = cfMkArraySearchData(xStr,xTemp,xTempArray,false)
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
	xStr ="SELECT ﾒﾆｭｰ部門CD FROM M_店舗ﾒﾆｭｰ部門 "
	xStr = xStr & "WHERE 企業CD = " & aplngKigyoCd & " AND ﾒﾆｭｰ部門CD = "  & clng(right(apintBumonCd,4))
	xblnResult = cfMkArraySearchData(xStr,xTemp,xTempArray,false)
	select case xblnResult
'	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
'		call asDisplayMsg(9)
'		exit function
	case SQL_NG
	'Dbエラー時処理
		call asDisplayMsg(99)
		exit function
	end select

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
'*  更新履歴　: 2001/01/10 Ver 001 版数を001とする  by 山村
'*  更新履歴　: 2001/07/13 Ver 002 項目追加による修正  by 山村
'*          　: 2012/05/29 Rev 12.5.29 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'************************************************************************
	dim xTemp

on error resume next

	
	if not(afChkMaster) then exit sub


	'SQL文作成
	xStr ="SELECT ﾒﾆｭｰCD FROM M_店舗ﾒﾆｭｰ" 
	xStr = xStr & " WHERE 企業CD = " & aplngKigyoCd & " AND 店舗CD = " & aplngTenpoCd 
	xStr = xStr & " AND ﾒﾆｭｰCD = '" & Request("txtMenuCd") & "'"
	
	objRS.Open xStr,objConn,3,3

	if err<>0 then
		call asDisplayMsg(99)
	else	
		if objRS.EOF then
			'データがすでに削除さている時の処理
			call asDisplayMsg(2)	
		else
			if apintBaikaNew = "" then apintBaikaNew = "null"
			if aplngGenkaNew = "" then aplngGenkaNew = "null"
			if apcurGenkaRateNew = "" then apcurGenkaRateNew = "null"
			if apintBumonCdNew = "NOSELECT" OR apintBumonCdNew = "" then apintBumonCdNew = "null"

			xStr = " UPDATE M_店舗ﾒﾆｭｰ SET" & _
				   " ﾒﾆｭｰ名称 = '" & apstrMenuNm & "'" & _
				   ",ﾒﾆｭｰ部門CD = " & clng(right(apintBumonCd,4)) & _
				   ",売価 = " & apintBaika & _
				   ",原価 = " & aplngGenka & _
				   ",原価率 = " & apcurGenkaRate & _
				   ",終了日 = '" & xEndDate & "'" & _
				   ",予約日 = '" & xOldDate & "'" & _
				   ",新予約日 = '" & xNewDate & "'" & _
				   ",新ﾒﾆｭｰ名称 = '" & apstrMenuNmNew & "'" & _
				   ",新ﾒﾆｭｰ部門CD = " & apintBumonCdNew & _
				   ",新売価 = " & apintBaikaNew & _
				   ",新原価 = " & aplngGenkaNew & _
				   ",新原価率 = " & apcurGenkaRateNew & _
				   ",ﾕｰｻﾞID = '" & Session("LogonID") & "'" & _
				   ",更新日付 = '" & cfSetDatetime() & "'" & _
				   " WHERE 企業CD = " & aplngKigyoCd & _
				   " AND 店舗CD = " & aplngTenpoCd & _
				   " AND ﾒﾆｭｰCD = '" & apintMenuCd & "'"	
			
			objConn.EXECUTE xStr,xRecCont

			'HTML作成
			if err<>0 then
			'ﾒｯｾｰｼﾞ表示
				CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				call asDisplayMsg(99)
			else
				CALL csInsLog(1,xStr,xRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				call asDisplayMsg(6)
			end if
		end if
	end if
	
	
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
'*  更新履歴　: 2001/01/10 Ver 001 版数を001とする  by 山村
'*          　: 2012/05/29 Rev 12.5.29 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'************************************************************************
	dim xTemp

on error resume next


	'SQL文作成
	xStr ="DELETE FROM M_店舗ﾒﾆｭｰ" 
	xStr = xStr & " WHERE 企業CD = " & aplngKigyoCd & " AND 店舗CD = " & aplngTenpoCd 
	xStr = xStr & " AND ﾒﾆｭｰCD = '" & Request("txtMenuCd") & "'"

	'データ削除
	objConn.execute xStr
	
	if err<>0 then
		call asDisplayMsg(99)
	else	
		call asDisplayMsg(5)
	end if
	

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
'*  更新履歴　: 2001/01/10 Ver 001 版数を001とする  by 山村
'*  更新履歴　: 2001/07/13 Ver 002 項目追加による修正  by 山村
'*          　: 2012/05/29 Rev 12.5.29 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'************************************************************************
	dim xTemp
Dim Gyotai 
on error resume next

	if not(afChkMaster) then exit sub
	
	xStr ="SELECT 業態CD FROM M_店舗" 
	xStr = xStr & " WHERE 企業CD = " & aplngKigyoCd & " AND 店舗CD = " & aplngTenpoCd 	
	Select Case cfGetSearchData(xStr,Gyotai,false)
	case SQL_NG
		call asDisplayMsg(99)
		exit sub
	case SQL_DATA_NONE
		call asDisplayMsg(1)
		exit sub
	end select
	
	'データ重複チェック
	xStr ="SELECT ﾒﾆｭｰCD FROM M_店舗ﾒﾆｭｰ" 
	xStr = xStr & " WHERE 企業CD = " & aplngKigyoCd & " AND 店舗CD = " & aplngTenpoCd 
	xStr = xStr & " AND ﾒﾆｭｰCD = '" & Request("txtMenuCd") & "'"
	objRS.Open xStr,objConn

	if err<>0 then
		call asDisplayMsg(99)
	else	
		if not(objRS.EOF) then
			call asDisplayMsg(3)
			exit sub
		end if
	end if
	
	objRS.Close
	if apintBaikaNew = "" then apintBaikaNew = "null"
	if aplngGenkaNew = "" then aplngGenkaNew = "null"
	if apcurGenkaRateNew = "" then apcurGenkaRateNew = "null"
	if apintBumonCdNew = "NOSELECT" OR apintBumonCdNew = "" then apintBumonCdNew = "null"
	
	xStr=" INSERT INTO M_店舗ﾒﾆｭｰ (企業CD,店舗CD,業態CD,ﾒﾆｭｰCD," & _
		 " ﾒﾆｭｰ名称,ﾒﾆｭｰ部門CD,売価,原価,原価率," & _
		 " 終了日,予約日,新予約日,新ﾒﾆｭｰ名称," & _
		 " 新ﾒﾆｭｰ部門CD,新売価,新原価,新原価率," & _
		 " ﾕｰｻﾞID,更新日付) VALUES ( " & aplngKigyoCd & "," & aplngTenpoCd & _
		 "," & Gyotai & ",'" & apintMenuCd & "','" & apstrMenuNm & "'" & _
		 "," & apintBumonCd & "," & apintBaika & "," & aplngGenka & "," & apcurGenkaRate & _
		 ",'" & xEndDate & "','" & xOldDate  & "','" & xNewDate  & "','" & apstrMenuNmNew & "'" & _
		 "," & apintBumonCdNew & "," & apintBaikaNew & "," & aplngGenkaNew & "," & apcurGenkaRateNew & _
		 ",'" & Session("LogonID") & "'" & _
		 ",'" & cfSetDatetime() & "'" & ")"
	'SQL実行
	objConn.EXECUTE xStr,xRecCont
		
	if err<>0 then
	'ﾒｯｾｰｼﾞ表示
		CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(99)
	else
		CALL csInsLog(1,xStr,xRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(4)
	end if


End sub
%>

<%
Sub asDisplayMsg(xMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: xMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/13 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xMsg

	select case xMsgCd
	case 1
		xMsg = "店舗コード「" & aplngTenpoCd & "」は、他のユーザによりデータが削除されています"
	case 2
		xMsg = "メニューコード「" & apintMenuCd & "」は、他のユーザによりデータが削除されています"
	case 3
		xMsg = "メニューコード「" & apintMenuCd & "」は登録済みです"
	case 4
		xMsg = "登録が終了しました"
	case 5
		xMsg = "削除が終了しました"
	case 6
		xMsg = "更新が終了しました"
	case 7
		xMsg = "店舗メニュー部門マスタが登録されていません"
	case 8
		xMsg = "企業コード「" & aplngKigyoCd & "」は、他のユーザによりデータが削除されています"
	case 9
		xMsg = "店舗メニュー部門コード「" & clng(right(apintBumonCd,4)) & "」は、他のユーザによりデータが削除されています"
	case 99
		xMsg = "データベースエラー(管理者に問い合わせてください)"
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
				<font color="red"><strong><%=xMsg%></strong></font>
<%
	if xMsgCd=3 then
%>
				<form action="meisai.asp" method="post" target="fraMeisai" id="form1" name="form1">
					<input type="hidden" name="hidPhase" value="3">
					<input type="hidden" name="txtMenuCd" value="<% = apintMenuCd %>">
					<input type="hidden" name="selTenpoCd" value="<% = aplngTenpoCd %>">
					<input type="hidden" name="hidMenuNm" value="<% = apstrMenuNm %>">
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

