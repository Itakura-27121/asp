<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************	
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../common/getChannel.asp"-->
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: メニューマスタの明細表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/01/10 Ver 001 版数を001とする  by 山村
'*  更新履歴　　　: 2001/07/13 Ver 002 項目追加による修正  by 山村
'*  更新履歴　　　: 2006/08/29 Ver 003 ﾒﾆｭｰ分類,ﾚｼﾋﾟ原価追加  by 山村
'*  更新履歴　　　: 2010/02/12 Rev 10.2.12 原価/原価率税抜き計算機能追加 by M.Iiduka
'*  更新履歴　　　: 2010/12/09 Rev 10.12.09 更新時、ﾒﾆｭｰ部門が絞り込まれない不具合対応 by M.Iiduka
'*  更新履歴　　　: 2012/04/18 Rev 12.4.18 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'*  更新履歴      : Rev 17.7.6 No.17_035  店舗メニューマスタ削除機能の本部利用可(s-693) by 藤本
'*                : Rev 19.9.2   No.18_015 軽減税率対応⑥売上管理 by 廣瀬
'*                : Rev 19.10.17 No.18_015 再計算の消費税率区分対応 by 八太
'*                : Rev 22.7.20  V2A9-293 販売チャネル別利益管理機能の作成について  by 白水     
'*                : Rev 22.10.20 V2A9-439メニューマスタ（店舗メニューマスタ）の分類リストレイアウトくずれ/オーダブック作成支援のエラー改修 by大隈  
'************************************************************************
Const NAME_MAXLENGTH = "50"		

	Dim agintIndx 			'カウンタ
	Dim agstrGyotaiData()	'検索結果データ
	Dim agintGyotaiCnt		'検索データ総数
	Dim agstrBumonData()	'検索結果データ
	Dim agintBumonCnt		'検索データ総数
	Dim agblnResultFlg		'検索結果
	Dim aglngKigyoCd		'企業コード
	Dim agstrHanbaichData()	        '検索結果データ(販売チャネル)
	Dim agintHanbaichTotalData		'検索データ総数(販売チャネル)

	'ﾌｨｰﾙﾄﾞ用変数
	Dim agintGyotaiCd		'業態CD
	Dim agintMenuCd			'ﾒﾆｭｰCD
	Dim agstrGyotaiNm		'業態名称
	Dim agstrMenuNm			'ﾒﾆｭｰ名称
	Dim agintBumonCd		'ﾒﾆｭｰ部門CD
	Dim agintBumonNm		'ﾒﾆｭｰ部門名称
	Dim agintBaika			'売価
	Dim agintTime			'発注ﾘｰﾄﾞﾀｲﾑ
	Dim aglngGenka			'原価
	Dim agcurGenkaRate		'原価率
	Dim agintABCKbn			'ABC区分
	Dim agintZeiKbn			'消費税区分
	Dim agintZeiRitsuKbn	'消費税率区分
    Dim agstrNewTaxRateStartDate    '新税率開始日（YYYY/MM/DD）
    Dim agintStandardTaxRateOld     '標準税率（旧）
    Dim agintStandardTaxRateNew     '標準税率（新）
    Dim agintReducedTaxRateOld      '軽減税率（旧）
    Dim agintReducedTaxRateNew      '軽減税率（新）

	Dim agstrMenuNmNew		'新ﾒﾆｭｰ名称
	Dim agintBumonCdNew		'新ﾒﾆｭｰ部門CD
	Dim agintBumonNmNew		'新ﾒﾆｭｰ部門名称
	Dim agintBaikaNew		'新売価
	Dim agintTimeNew		'新発注ﾘｰﾄﾞﾀｲﾑ
	Dim aglngGenkaNew		'新原価
	Dim agcurGenkaRateNew	'新原価率
	Dim agintABCKbnNew		'新ABC区分
	Dim agintZeiKbnNew		'新消費税区分
	Dim agintZeiRitsuKbnNew	'新消費税率区分
	Dim agintHanbaichCd	    '販売チャネルCD
    Dim agintHanbaichNm     '販売チャネル名称
    Dim agintHouzaidai      '包材代
	Dim agstrEndYear
	Dim agstrEndMonth
	Dim agstrEndDay
	Dim agstrStaYearOld
	Dim agstrStaMonthOld
	Dim agstrStaDayOld
	Dim agstrStaYearNew
	Dim agstrStaMonthNew
	Dim agstrStaDayNew
	Dim xOldDate
	Dim xNewDate
	Dim xEndDate

	dim apintRecCont
	Dim agstrDisable
	Dim apstrMenuBunruiM1()
	Dim apstrMenuBunruiM2()
	Dim apintMenuBunrui1Cnt
	Dim apintMenuBunrui2Cnt
	Dim apstrBunrui1
	Dim apstrBunrui2
	Dim apstrGBunrui1
	Dim apstrGBunrui2
	Dim apblnGBunrui
	Dim apRecipe
	Dim apRecipenew
	Dim apintPhase			'ﾌｪｰｽﾞ

	'メイン
	call asMain
	'データベース接続解除
	call cfCloseDatabase
	
sub asMain()
	
	'セッションチェック
	if not cfSessionChk then exit sub

	aglngKigyoCd = Session("wk_ComCD")				'企業コード
	
	'データベース接続
	if cfConnectDatabase=false then
		call asDisplayMsg(99)
		exit sub
	end if

	'ﾌｨｰﾙﾄﾞ用変数
	agintGyotaiCd = Request("selGyotaiCd")			'業態CD
	agintMenuCd = Request("txtMenuCd")				'ﾒﾆｭｰCD
	agstrGyotaiNm = Request("hidGyotaiNm")			'業態名称
	
	agstrMenuNm = Request("hidMenuNmOld")			'ﾒﾆｭｰ名称
	agintBumonCd = Request("selBumonCdOld")			'ﾒﾆｭｰ部門CD
	agintBaika = Request("txtBaikaOld")				'売価
	agintTime = Request("txtTimeOld")				'発注ﾘｰﾄﾞﾀｲﾑ
	if agintTime = "" then agintTime = 0
	aglngGenka = Request("txtGenkaOld")				'原価
	agcurGenkaRate = Request("txtGenkaRateOld")		'原価率
	agintABCKbn = Request("selABCKbnOld")			'ABC区分
	agintZeiKbn = Request("selZeiKbnOld")			'消費税区分
    agintZeiRitsuKbn = Request("radZeiRitsuKbnOld") '消費税率区分
	agintHanbaichCd = Request("hidHanbaichCd")	    '販売チャネルCD
    agintHanbaichNm = Request("agintHanbaichNm")	'販売チャネル名称
    agintHouzaidai = Request("txtHouzaidai")	    '包材代
	if agintHouzaidai = "" then agintHouzaidai = 0
	
	apstrBunrui1 = Request("selMenuBunrui1")		'ﾒﾆｭｰ分類1(共通)
	if apstrBunrui1="" then
		apstrBunrui1="NOSELECT"
	end if
	apstrBunrui2 = Request("selMenuBunrui2")		'ﾒﾆｭｰ分類2(共通)
	if apstrBunrui2="" then
		apstrBunrui2="NOSELECT"
	end if
	apstrGBunrui1 = Request("selMenuGBunrui1")		'ﾒﾆｭｰ分類1(業態)
	if apstrGBunrui1<>"" and apstrGBunrui1<>"NOSELECT" then
		apblnGBunrui=true
	else
		apstrGBunrui1="NOSELECT"
	end if
	apstrGBunrui2 = Request("selMenuGBunrui2")		'ﾒﾆｭｰ分類2(業態)
	if apstrGBunrui2<>"" and apstrGBunrui2<>"NOSELECT" then
		apblnGBunrui=true
	else
		apstrGBunrui2="NOSELECT"
	end if
	
	if Request("hidPhase") <> 4 and Request("hidPhase") <> 3 then
		agstrMenuNmNew = Request("hidMenuNmNew")		'ﾒﾆｭｰ名称
		agintBumonCdNew = Request("selBumonCdNew")		'ﾒﾆｭｰ部門CD
		agintBaikaNew = Request("txtBaikaNew")			'売価
		agintTimeNew = Request("txtTimeNew")			'発注ﾘｰﾄﾞﾀｲﾑ
		aglngGenkaNew = Request("txtGenkaNew")			'原価
		agcurGenkaRateNew = Request("txtGenkaRateNew")	'原価率
		agintABCKbnNew = Request("selABCKbnNew")		'ABC区分
		agintZeiKbnNew = Request("selZeiKbnNew")		'消費税区分
		agintZeiRitsuKbnNew = Request("radZeiRitsuKbnNew")		'消費税率区分
		agstrStaYearNew = Request("hidStrYearNew")
		agstrStaMonthNew = Request("hidStrMonthNew")
		agstrStaDayNew = Request("hidStrDayNew")
	else
		agstrStaMonthNew = 99
		agstrStaDayNew = 99
	end if
	
	if agintTimeNew = "" and agstrMenuNmNew <> "" then agintTimeNew = 0
	agstrEndYear = Request("hidEndYear")
	agstrEndMonth = Request("hidEndMonth")
	agstrEndDay = Request("hidEndDay")
	agstrStaYearOld = Request("hidStrYearOld")
	agstrStaMonthOld = Request("hidStrMonthOld")
	agstrStaDayOld = Request("hidStrDayOld")
	
	if Request("radBunrui")="" or Request("radBunrui")="0" then
		apblnGBunrui=true
	else
		apblnGBunrui=false
	end if
	
	xEndDate = agstrEndYear & "/" & agstrEndMonth & "/" & agstrEndDay
	xOldDate = agstrStaYearOld & "/" & agstrStaMonthOld & "/" & agstrStaDayOld
	xNewDate = agstrStaYearNew & "/" & agstrStaMonthNew & "/" & agstrStaDayNew
	if xEndDate = "/99/99" or xEndDate = "//" or isdate(xEndDate) = false then xEndDate = "9999/99/99"
	if xOldDate = "/99/99" or xOldDate = "//" or isdate(xOldDate) = false then xOldDate = "0000/00/00"
	if xNewDate = "/99/99" or xNewDate = "//" or isdate(xNewDate) = false then xNewDate = "9999/99/99"
	
	apRecipe = Request("hidRecipe")
	apRecipeNew = Request("hidRecipeNew")
	
	'フェイズ設定
	apintPhase = Request("hidPhase")

	select Case apintPhase
	Case 0
	'明細表示
		if Not(asGetZeiData) then
			call asDisplayMsg(99)
			exit sub
		end if
		call asGetMeisai
	Case 1
	'更新キャンセル時表示
		if Not(asGetZeiData) then
			call asDisplayMsg(99)
			exit sub
		end if
		call asMeisaiHTML
	Case 2,3,4
	'新規登録
		if Not(asGetZeiData) then
			call asDisplayMsg(99)
			exit sub
		end if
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
'*  更新履歴　: 2001/02/28 Ver 001 版数を001とする  by 山村
'*  更新履歴　: 2001/07/13 Ver 002 項目追加による修正  by 山村
'*  更新履歴　: 2012/04/18 Rev 12.4.18 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'*  更新履歴　: 2013/07/16 Rev 13.7.16 原価・桁数変更対応 by 原田
'*            : Rev 22.7.22  V2A9-293 販売チャネル別利益管理機能の作成について  by 白水       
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
	call csGetCookie	'クッキー取得関数の呼び出し
	call csSetCookie	'クッキーセット関数の呼び出し
%>
<script Language="JavaScript">
<!--
//ブラウザの戻るﾎﾞﾀﾝの無効化
history.forward(); 

//クッキー保存
function asjSetCookie() {
	csSetCookie("xselGenkaZeiKbn",frmKakunin.selGenkaZeiKbn.value);
}
//クッキー保存値取得
function asjGetCookie(){
	var xGenkaZeiKbn;
	xGenkaZeiKbn = csGetCookie("xselGenkaZeiKbn");
	
	if (xGenkaZeiKbn == "") {
		if (frmKakunin.selZeiKbnOld.value == 1){
			frmKakunin.selGenkaZeiKbn.value = 1;
		}else{
			frmKakunin.selGenkaZeiKbn.value = 0;
		}
	}else{
		frmKakunin.selGenkaZeiKbn.value = xGenkaZeiKbn;
	}
	
}

//更新データチェック
function ChkKakunin()
{
	//ﾒﾆｭｰ名称ブランクチェック
	<% csIsBlank "document.frmKakunin.hidMenuNmOld","ﾒﾆｭｰ名称" %>
	//ﾒﾆｭｰ名称文字数チェック
	<% csChkLength "document.frmKakunin.hidMenuNmOld",NAME_MAXLENGTH %>
	//ﾒﾆｭｰ部門ブランクチェック
	if ((document.frmKakunin.selBumonCdOld.value=='')==true){
		alert("ﾒﾆｭｰ部門が登録されている業態を選択して下さい");
		document.frmKakunin.selGyotaiCd.focus();
		return false;}
	//売価ブランクチェック
	<% csIsBlank "document.frmKakunin.txtBaikaOld","売価" %>
	//売価数値チェック
	if (csFuncIsCode(document.frmKakunin.txtBaikaOld,0)==false){return false};					
	//発注ﾘｰﾄﾞﾀｲﾑブランクチェック
	<% csIsBlank "document.frmKakunin.txtTimeOld","発注ﾘｰﾄﾞﾀｲﾑ" %>
	//発注ﾘｰﾄﾞﾀｲﾑ数値チェック
	if (csFuncIsCode(document.frmKakunin.txtTimeOld,0)==false){return false};					
	//原価ブランクチェック
	<% csIsBlank "document.frmKakunin.txtGenkaOld","原価" %>
	//原価数値チェック
	<% csIsNumeric "document.frmKakunin.txtGenkaOld" %>
	if (Number(document.frmKakunin.txtGenkaOld.value)>999999.99 || Number(document.frmKakunin.txtGenkaOld.value)<0){
		alert("原価は0～999999.99の範囲内で入力してください");
		document.frmKakunin.txtGenkaOld.focus();
		return false;}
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
		 &&document.frmKakunin.txtGenkaNew.value==''&&document.frmKakunin.txtGenkaRateNew.value==''&&document.frmKakunin.txtTimeNew.value==''
		 &&document.frmKakunin.selABCKbnNew.value==9999&&document.frmKakunin.selZeiKbnNew.value==9999)==false){			//新開始年を全角から半角へ変換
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
		//新発注ﾘｰﾄﾞﾀｲﾑブランクチェック
		<% csIsBlank "document.frmKakunin.txtTimeNew","新発注ﾘｰﾄﾞﾀｲﾑ" %>
		//新原価ブランクチェック
		<% csIsBlank "document.frmKakunin.txtGenkaNew","新原価" %>
		//新原価率ブランクチェック
		<% csIsBlank "document.frmKakunin.txtGenkaRateNew","新原価率" %>
		//新ＡＢＣ区分チェック
		if ((document.frmKakunin.selABCKbnNew.value==9999)==true){
			alert("新ＡＢＣ区分を選択して下さい");
			document.frmKakunin.selABCKbnNew.focus();
			return false;
			}
		//新消費税区分チェック
		if ((document.frmKakunin.selZeiKbnNew.value==9999)==true){
			alert("新消費税区分を選択して下さい");
			document.frmKakunin.selZeiKbnNew.focus();
			return false;
			}
		//新ﾒﾆｭｰ名称文字数チェック
		<% csChkLength "document.frmKakunin.hidMenuNmNew",NAME_MAXLENGTH %>
		//新売価数値チェック
		if (csFuncIsCode(document.frmKakunin.txtBaikaNew,0)==false){return false};
		//新発注ﾘｰﾄﾞﾀｲﾑ数値チェック
		if (csFuncIsCode(document.frmKakunin.txtTimeNew,0)==false){return false};
		//新原価数値チェック
		<% csIsNumeric "document.frmKakunin.txtGenkaNew" %>
		if (Number(document.frmKakunin.txtGenkaNew.value)>999999.99 || Number(document.frmKakunin.txtGenkaNew.value)<0){
			alert("新原価は0～999999.99の範囲内で入力してください");
			document.frmKakunin.txtGenkaNew.focus();
			return false;}
		//新原価率数値チェック
		<% csIsNumeric "document.frmKakunin.txtGenkaRateNew" %>
		if (Number(document.frmKakunin.txtGenkaRateNew.value)>999.99 || Number(document.frmKakunin.txtGenkaRateNew.value)<0){
			alert("新原価率は0～999.99の範囲内で入力してください");
			document.frmKakunin.txtGenkaRateNew.focus();
			return false;}	
	}
    //包材代数値・桁数チェック
	if (csFuncIsCode(document.frmKakunin.txtHouzaidai,0)==false){return false};
    if (Number(document.frmKakunin.txtHouzaidai.value)>99999999 || Number(document.frmKakunin.txtHouzaidai.value)<0){
        alert("包材代は0～99999999の範囲内で入力してください");
        document.frmKakunin.txtHouzaidai.focus();
        return false;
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
    <% csToHankaku "document.frmKakunin.txtHouzaidai" %>
}
//新規登録＆複写登録データチェック
function ChkShinki()
{
	<% csChkMenuCd "document.frmKakunin.txtMenuCd","ﾒﾆｭｰｺｰﾄﾞ" %>
	if (document.frmKakunin.txtMenuCd.value == 0){
		alert("メニューコードに0のみは登録できません。");
		document.frmKakunin.txtMenuCd.focus();
		return false;
	}else{
		if (ChkKakunin()==false){return false}
		return true;
	}
}
<%
call csFuncIsCode
%>

<%
//使用関数のCall（日付チェック）
call csFuncChkDate
%>

/************************************************************************
'*  関数名　　: afGetTaxRate
'*  機能概要　: 消費税率の取得
'*  引数　　　: vNewOldKbn  新旧処理区分  0:旧（現）、1:新
'*  戻り値　　: 算出した消費税率
'*  備考　　　:
'*  更新履歴　: Rev 19.10.17 No.18_015 新規作成 再計算の消費税率区分対応 by 八太
'************************************************************************/
function afGetTaxRate(vNewOldKbn)
{
    var xUseTaxRate;
    var xCompareTargetDate;
    var xNow;
    var xNowYYYY;
    var xNowMM;
    var xNowDD;
    
    var xObjYear;
    var xObjMonth;
    var xObjDay;
    var xBolReducedTaxRate;

    xUseTaxRate = 0;

    //新旧判定
    if (vNewOldKbn == 0) {
        xObjYear  = frmKakunin.hidStrYearOld;
        xObjMonth = frmKakunin.hidStrMonthOld;
        xObjDay   = frmKakunin.hidStrDayOld;
        xBolReducedTaxRate = frmKakunin.radZeiRitsuKbnOld[1].checked;
    } else {
        xObjYear  = frmKakunin.hidStrYearNew;
        xObjMonth = frmKakunin.hidStrMonthNew;
        xObjDay   = frmKakunin.hidStrDayNew;
        xBolReducedTaxRate = frmKakunin.radZeiRitsuKbnNew[1].checked;
    }

    //比較日付の取得：当日か、または予約日
    xNow = new Date();
    xNowYYYY = xNow.getFullYear();
    xNowMM   = xNow.getMonth() + 1;
    xNowMM   = ("0" + xNowMM).slice(-2);
    xNowDD   = xNow.getDate();
    xNowDD   = ("0" + xNowDD).slice(-2);
    xCompareTargetDate = xNowYYYY + "/" + xNowMM + "/" + xNowDD;
    if (!(xObjYear.value == "" && xObjMonth.value == "99" && xObjDay.value == "99")) {
        if (!csFuncChkDate(xObjYear, xObjMonth, xObjDay)) {
            return false;
        } else {
            xCompareTargetDate = xObjYear.value + "/" + xObjMonth.value + "/" + xObjDay.value;
        }
    }

    //税率の判定：比較日付と標準税率・軽減税率にて判定
    if (xCompareTargetDate < frmKakunin.hidNewTaxRateStartDate.value) {
        //旧税率
        if (xBolReducedTaxRate) {
            //軽減税率
            xUseTaxRate = frmKakunin.hidReducedTaxRateOld.value;
        } else {
            //標準税率
            xUseTaxRate = frmKakunin.hidStandardTaxRateOld.value;
        }
    } else {
        //新税率
        if (xBolReducedTaxRate) {
            //軽減税率
            xUseTaxRate = frmKakunin.hidReducedTaxRateNew.value;
        } else {
            //標準税率
            xUseTaxRate = frmKakunin.hidStandardTaxRateNew.value;
        }
    }   
    return xUseTaxRate;

}

/************************************************************************
'*  関数名　　: afKeisan
'*  機能概要　: 原価および原価率計算（現情報）
'*  引数　　　: apIdx　    0:原価計算 1:原価率計算
'*            : apZeiKbn   0:外税 1:内税 2:非課税
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: -- 新規作成
'*            : Rev 19.10.17 No.18_015 再計算の消費税率区分対応 by 八太
'************************************************************************/
function afKeisan(apIdx,apZeiKbn)
{
    var apNumber;
    var apBaika;
    var apUseTaxRate;

	//売価を税抜きにするか、税込にするか、そのままで計算に使うか
	if ((frmKakunin.selGenkaZeiKbn.value == apZeiKbn) || //「消費税区分」=「原価消費税区分」※非課税＝外税とする
		 (frmKakunin.selGenkaZeiKbn.value == 0 && apZeiKbn == 2)){
		//売価と原価の税区分はいっしょなので、そのままの値を計算に使う
		apBaika = frmKakunin.txtBaikaOld.value
	}else{
	
        //使用税率の判定
        apUseTaxRate = afGetTaxRate(0);
        if (!apUseTaxRate) {
            return;
        }

		//消費税区分："内税"で ≠「原価消費税区分」
		if (apZeiKbn==1) {
			//税抜きした売価を求める　※切り上げ
		    apBaika = Math.ceil(frmKakunin.txtBaikaOld.value / (1 + apUseTaxRate / 100));
			
		//消費税区分："外税／非課税"で ≠「原価消費税区分」
		}else{
			//税込した売価を求める　※切捨て
		    apBaika = Math.floor(frmKakunin.txtBaikaOld.value * (1 + apUseTaxRate / 100));
		}
		
	}
	if (apIdx==1) {
		frmKakunin.txtGenkaRateOld.value = "";
	}else{
		frmKakunin.txtGenkaOld.value = "";
	}

	if (apIdx==1){
		//原価率計算
		if (frmKakunin.txtGenkaOld.value!="" && frmKakunin.txtBaikaOld.value!="" && Number(frmKakunin.txtBaikaOld.value)!=0 && (Number(frmKakunin.txtGenkaRateOld.value)==0 || frmKakunin.txtGenkaRateOld.value=="")){
			apNumber=frmKakunin.txtGenkaOld.value/apBaika*100*100;
			frmKakunin.txtGenkaRateOld.value=csRoundNumber(apNumber,1,1)/100;
			if (frmKakunin.txtGenkaRateOld.value=="NaN"){
				frmKakunin.txtGenkaRateOld.value=0;}}
		if (frmKakunin.hidRecipe.value!="" && frmKakunin.txtBaikaOld.value!=""){
			apNumber=frmKakunin.hidRecipe.value/apBaika*100*100;
			frmKakunin.hidRecipeRate.value=csRoundNumber(apNumber,1,1)/100;
			if (frmKakunin.hidRecipeRate.value=="NaN"){
				frmKakunin.hidRecipeRate.value=0;}}
		idRecepiRate.innerText=frmKakunin.hidRecipeRate.value;}		
	else{
		//原価計算
		if (frmKakunin.txtGenkaRateOld.value!="" && (Number(frmKakunin.txtGenkaOld.value)==0 || frmKakunin.txtGenkaOld.value=="")){
			apNumber=apBaika*frmKakunin.txtGenkaRateOld.value;
			frmKakunin.txtGenkaOld.value=csRoundNumber(apNumber,1,1)/100;
			if (frmKakunin.txtGenkaOld.value=="NaN"){
				frmKakunin.txtGenkaOld.value=0;}}}
}

/************************************************************************
'*  関数名　　: afKeisanNew
'*  機能概要　: 原価および原価率計算（新情報）
'*  引数　　　: apIdx　    0:原価計算 1:原価率計算
'*            : apZeiKbn   0:外税 1:内税 2:非課税
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: -- 新規作成
'*            : Rev 19.10.17 No.18_015 再計算の消費税率区分対応 by 八太
'************************************************************************/
function afKeisanNew(apIdx,apZeiKbn)
{
    var apNumber;
    var apBaika;
    var apUseTaxRate;

	//売価を税抜きにするか、税込にするか、そのままで計算に使うか
	if ((frmKakunin.selGenkaZeiKbn.value == apZeiKbn) || //「消費税区分」=「原価消費税区分」※非課税＝外税とする
		 (frmKakunin.selGenkaZeiKbn.value == 0 && apZeiKbn == 2)){
		//売価と原価の税区分はいっしょなので、そのままの値を計算に使う
		apBaika = frmKakunin.txtBaikaNew.value
	}else{
	
	    //使用税率の判定
	    apUseTaxRate = afGetTaxRate(1);
	    if (!apUseTaxRate) {
	        return;
	    }

		//消費税区分："内税"で ≠「原価消費税区分」
		if (apZeiKbn==1) {
			//税抜きした売価を求める　※切り上げ
		    apBaika = Math.ceil(frmKakunin.txtBaikaNew.value / (1 + apUseTaxRate / 100));
			
		//消費税区分："外税／非課税"で ≠「原価消費税区分」
		}else{
			//税込した売価を求める　※切捨て
		    apBaika = Math.floor(frmKakunin.txtBaikaNew.value * (1 + apUseTaxRate / 100));
		}
		
	}
	if (apIdx==1) {
		frmKakunin.txtGenkaRateNew.value = "";
	}else{
		frmKakunin.txtGenkaNew.value = "";
	}
	
	if (apIdx==1){
		//原価率計算
		if (frmKakunin.txtGenkaNew.value!="" && frmKakunin.txtBaikaNew.value!="" && Number(frmKakunin.txtBaikaNew.value)!=0 && (Number(frmKakunin.txtGenkaRateNew.value)==0 || frmKakunin.txtGenkaRateNew.value=="")){
			apNumber=frmKakunin.txtGenkaNew.value/apBaika*100*100;
			frmKakunin.txtGenkaRateNew.value=csRoundNumber(apNumber,1,1)/100;
			if (frmKakunin.txtGenkaRateNew.value=="NaN"){
				frmKakunin.txtGenkaRateNew.value=0;}}
		if (frmKakunin.hidRecipeNew.value!="" && frmKakunin.txtBaikaNew.value!=""){
			apNumber=frmKakunin.hidRecipeNew.value/apBaika*100*100;
			frmKakunin.hidRecipeNewRate.value=csRoundNumber(apNumber,1,1)/100;
			if (frmKakunin.hidRecipeNewRate.value=="NaN"){
				frmKakunin.hidRecipeNewRate.value=0;}}
		idRecepiRateNew.innerText=frmKakunin.hidRecipeNewRate.value;}		
	else{
		//原価計算
		if (frmKakunin.txtGenkaRateNew.value!="" && (Number(frmKakunin.txtGenkaNew.value)==0 || frmKakunin.txtGenkaNew.value=="")){
			apNumber=apBaika*frmKakunin.txtGenkaRateNew.value;
			frmKakunin.txtGenkaNew.value=csRoundNumber(apNumber,1,1)/100;
			if (frmKakunin.txtGenkaNew.value=="NaN"){
				frmKakunin.txtGenkaNew.value=0;}}}
}
//名称セット
function afSendNm()
{
	frmKakunin.hidBumonNmOld.value=frmKakunin.selBumonCdOld[frmKakunin.selBumonCdOld.selectedIndex].text;
	frmKakunin.hidABCNmOld.value=frmKakunin.selABCKbnOld[frmKakunin.selABCKbnOld.selectedIndex].text;
	frmKakunin.hidZeiKbnNmOld.value=frmKakunin.selZeiKbnOld[frmKakunin.selZeiKbnOld.selectedIndex].text;
	frmKakunin.hidBumonNmNew.value=frmKakunin.selBumonCdNew[frmKakunin.selBumonCdNew.selectedIndex].text;
	frmKakunin.hidABCNmNew.value=frmKakunin.selABCKbnNew[frmKakunin.selABCKbnNew.selectedIndex].text;
	frmKakunin.hidZeiKbnNmNew.value=frmKakunin.selZeiKbnNew[frmKakunin.selZeiKbnNew.selectedIndex].text;
}
/*********検索実行後のコマンド画面の変更処理(検索データ有り)*************/
function CommandRedrawOK()
{
	frmCommand.hidCommandPhase.value=1;
	frmCommand.selHyoujiKensuList.value=parent.fraList.frmChgPage.selHyoujiKensuList.value;
	frmCommand.submit();
}

/*********検索実行後のコマンド画面の変更処理(検索データ無し)*************/
function CommandRedrawNone()
{
	frmCommand.hidCommandPhase.value=0;
	frmCommand.selHyoujiKensuList.value=parent.fraList.frmChgPage.selHyoujiKensuList.value;
	frmCommand.submit();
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
function setImage()
{
	var Inner;
	if ((document.frmKakunin.hidStrYearNew.value==''&&document.frmKakunin.hidStrMonthNew.value==99&&document.frmKakunin.hidStrDayNew.value==99
		 &&document.frmKakunin.hidMenuNmNew.value==''&&document.frmKakunin.selBumonCdNew.value=='NOSELECT'&&document.frmKakunin.txtBaikaNew.value==''
		 &&document.frmKakunin.txtGenkaNew.value==''&&document.frmKakunin.txtGenkaRateNew.value==''&&document.frmKakunin.txtTimeNew.value==''
		 &&document.frmKakunin.selABCKbnNew.value==9999&&document.frmKakunin.selZeiKbnNew.value==9999)==true){
		Inner="";
	}else{
		Inner="<img src='../../common/images/necessary.gif' WIDTH=41 HEIGHT=16>";
	}
	divMenuNM.innerHTML=Inner;
	divBaika.innerHTML=Inner;
	divTime.innerHTML=Inner;
	divGenkaNM.innerHTML=Inner;
	divGenkaRate.innerHTML=Inner;
	return true;
}

function jfHanei(pKbn){
	
	if (pKbn==0){
		frmKakunin.txtGenkaOld.value=frmKakunin.hidRecipe.value;
		frmKakunin.txtGenkaRateOld.value=frmKakunin.hidRecipeRate.value;}
	else{
		frmKakunin.txtGenkaNew.value=frmKakunin.hidRecipeNew.value;
		frmKakunin.txtGenkaRateNew.value=frmKakunin.hidRecipeNewRate.value;}
	
}	
function jfBunruiSet(){

    if (frmKakunin.radBunrui[1].checked==true){
        idGBunrui1.style.visibility="collapse";
        idGBunrui1.style.display="none";
        idGBunrui2.style.visibility="collapse";
        idGBunrui2.style.display="none";	
        idBunrui1.style.visibility="visible";	
        idBunrui1.style.display="";
        idBunrui2.style.visibility="visible";	
        idBunrui2.style.display="";			
    }
    else{
        idGBunrui1.style.visibility="visible";
        idGBunrui1.style.display="";
        idGBunrui2.style.visibility="visible";		
        idGBunrui2.style.display="";		
        idBunrui1.style.visibility="collapse";
        idBunrui1.style.display="none";
        idBunrui2.style.visibility="collapse";
        idBunrui2.style.display="none";
    }
}

var subWin;
	
//ポップアップ・オープンの中で呼び出し
function ajOpenSetWin() {
	
	 var url;
	 var option;
	 url = '../../gm/gmfd30/meisai.asp?ShiteiType=tenmenu';//固定
	 url = url + '&amp;TengyoCd=' + frmKakunin.selGyotaiCd.value;//店舗コード
	 url = url + '&amp;DispMenu=0';//1:店舗固定
	 url = url + '&amp;MenuCode=' + frmKakunin.txtMenuCd.value;//メニューコード
	 url = url + '&amp;MenuKbn=2';//1:店舗,2:共通
	 url = url + '&amp;BunruiKbn=0';//0:全て固定
	 url = url + '&amp;HyoujiSelect=0';//0:全件固定
	 url = url + '&amp;select1=frmKakunin.selMenuBunrui1';//メニュー分類1セレクトボックス名称
	 url = url + '&amp;select2=frmKakunin.selMenuBunrui2';//メニュー分類2セレクトボックス名称
	 option = 'width=550,height=400';
	 option = option + ',toolbar=no,menubar=no,';
	 option = option + ',status=no,location=no,resizable=yes';

	 subWin = window.open(url,'subWin',option);
}
	
//ﾎﾟｯﾌﾟｱｯﾌﾟ・ｸﾛｰｽﾞ
function asWindowClose()
{
	if (subWin!=null){
		subWin.close();
	}
}	

function afSpaceChk(txtBox)
{
    var xValue=txtBox.value;
    //半角全角スペースを削除
    while(xValue.search("[ 　]")!=-1){
        xValue=xValue.replace(" ", "").replace("　", "");
    }
    txtBox.value = xValue;
	    
    //空の場合、0を返す
    if(xValue == ''){txtBox.value=0;}
}

	//-->
	</script>
<%
end Sub
%>
<%
Function asGetZeiData
'************************************************************************
'*  関数名      : asGetZeiData()
'*  機能概要    : 消費税データ取得
'*  引数        : 無し
'*  戻り値      : True:成功、False:エラー
'*  備考        :
'*  更新履歴　　: 2010/02/12 Rev 10.2.12  新規作成 by M.Iiduka
'*              : Rev 19.10.17   No.18_015 再計算の消費税率区分対応 by 八太
'************************************************************************
Dim xSql			'SQL文
Dim xTemp()
Dim xCnt
	
	asGetZeiData = False
	
	'検索SQL
    xSql = "SELECT "
    xSql = xSql & " [新消費税開始日] "
    xSql = xSql & ",[旧消費税率] "
    xSql = xSql & ",[新消費税率] "
    xSql = xSql & ",[旧軽減税率] "
    xSql = xSql & ",[新軽減税率] "
	xSql = xSql & " FROM M_ｺﾝﾄﾛｰﾙ WHERE ID=1 "

	'検索データの取得
	select case cfMkArraySearchData(xSql,xCnt,xTemp,False)
	case SQL_NG
	'エラー時の処理
		Call csOutputLogTxt(err.number, "asGetZeiData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gmf300")
		exit function
	case SQL_DATA_NONE
	'データ無し処理
        agstrNewTaxRateStartDate = ""
        agintStandardTaxRateOld = 0
        agintStandardTaxRateNew = 0
        agintReducedTaxRateOld  = 0
        agintReducedTaxRateNew  = 0
	case SQL_SUCCESS
	'データ有り処理
        agstrNewTaxRateStartDate = xTemp(0, 0)
        agintStandardTaxRateOld  = xTemp(1, 0)
        agintStandardTaxRateNew  = xTemp(2, 0)
        agintReducedTaxRateOld   = xTemp(3, 0)
        agintReducedTaxRateNew   = xTemp(4, 0)
	end select
	
	asGetZeiData = True
	
End Function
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
'*  更新履歴　: 2001/03/14 Ver 001 版数を001とする  by 山村
'*  更新履歴　: 2001/07/13 Ver 002 項目追加による修正  by 山村
'*  更新履歴　: 2012/04/18 Rev 12.4.18 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'*            : Rev 19.9.2   No.18_015 軽減税率対応⑥売上管理 by 廣瀬
'*            : Rev 22.7.20  V2A9-293 販売チャネル別利益管理機能の作成について  by 白水       
'************************************************************************
Dim xTemp
Dim xAryTemp()
Dim xIdx

on error resume next

	
	'M_業態存在チェック
	xStr ="SELECT 業態CD FROM M_業態 "
	xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd & " AND 業態CD = " & agintGyotaiCd
	objRS.Open xStr,objConn,3

	if err<>0 then
		Call csOutputLogTxt(err.number, "asGetMeisai(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gmf300")
		call asDisplayMsg(99)
	else
		if objRS.EOF then
			call asDisplayMsg(1)
			exit sub
		end if
	end if
		
	objRS.close

	'SQL文作成
	xStr ="SELECT M_業態.業態CD, M_業態.業態名称, M_ﾒﾆｭｰ.ﾒﾆｭｰCD, M_ﾒﾆｭｰ.ﾒﾆｭｰ名称,M_ﾒﾆｭｰ.ﾒﾆｭｰ部門CD,M_ﾒﾆｭｰ.売価,M_ﾒﾆｭｰ.発注ﾘｰﾄﾞﾀｲﾑ, "
	xStr = xStr & "ﾒﾆｭｰ名称,ﾒﾆｭｰ部門CD,売価,発注ﾘｰﾄﾞﾀｲﾑ,"
	xStr = xStr & "原価,原価率,ABC区分,消費税区分,消費税率区分,ISNULL(M_ﾒﾆｭｰ.販売チャネルCD ,0) AS 販売チャネルCD,ISNULL(M_ﾒﾆｭｰ.包材代, 0) AS 包材代,"
	xStr = xStr & "終了日,予約日,新予約日,"
	xStr = xStr & "新ﾒﾆｭｰ名称,"
	xStr = xStr & "CASE WHEN 新ﾒﾆｭｰ部門CD IS NULL THEN 9999999999 ELSE 新ﾒﾆｭｰ部門CD END as 新ﾒﾆｭｰ部門CD,"
	xStr = xStr & "CASE WHEN 新売価 IS NULL THEN 9999999999 ELSE 新売価 END as 新売価,"
	xStr = xStr & "CASE WHEN 新発注ﾘｰﾄﾞﾀｲﾑ IS NULL THEN 9999999999 ELSE 新発注ﾘｰﾄﾞﾀｲﾑ END as 新発注ﾘｰﾄﾞﾀｲﾑ,"
	xStr = xStr & "CASE WHEN 新原価 IS NULL THEN 9999999999 ELSE 新原価 END as 新原価,"
	xStr = xStr & "CASE WHEN 新原価率 IS NULL THEN 9999999999 ELSE 新原価率 END as 新原価率,"
	xStr = xStr & "CASE WHEN 新ABC区分 IS NULL THEN 9999999999 ELSE 新ABC区分 END as 新ABC区分,"
	xStr = xStr & "CASE WHEN 新消費税区分 IS NULL THEN 9999999999 ELSE 新消費税区分 END as 新消費税区分,"
	xStr = xStr & "CASE WHEN 新消費税率区分 IS NULL THEN 9999999999 ELSE 新消費税率区分 END as 新消費税率区分 "
	xStr = xStr & " FROM VM_ﾒﾆｭｰ_項目追加 AS M_ﾒﾆｭｰ,M_業態"
	xStr = xStr & " WHERE M_ﾒﾆｭｰ.業態CD = M_業態.業態CD AND M_ﾒﾆｭｰ.企業CD = M_業態.企業CD " 
	xStr = xStr & " AND M_ﾒﾆｭｰ.企業CD = " & aglngKigyoCd & " AND M_ﾒﾆｭｰ.業態CD = " & agintGyotaiCd  & " AND M_ﾒﾆｭｰ.ﾒﾆｭｰCD = '" & agintMenuCd & "' "

	objRS.Open xStr,objConn,3

	if err<>0 then
		Call csOutputLogTxt(err.number, "asGetMeisai(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gmf300")
		call asDisplayMsg(99)
	else
		if objRS.EOF then
			call asDisplayMsg(2)
		else
			agstrGyotaiNm = objRS("業態名称")
			agintGyotaiCd = objRS("業態CD") 
			agintMenuCd = objRS("ﾒﾆｭｰCD")
			agstrMenuNm = objRS("ﾒﾆｭｰ名称")
			agintBumonCd = objRS("ﾒﾆｭｰ部門CD")
			agintBaika = objRS("売価")
			agintTime = objRS("発注ﾘｰﾄﾞﾀｲﾑ")
			aglngGenka = objRS("原価")			'原価
			agcurGenkaRate = objRS("原価率")		'原価率
			agintABCKbn = objRS("ABC区分")		'ABC区分
			agintZeiKbn = objRS("消費税区分")	'消費税区分
			agintZeiRitsuKbn = objRS("消費税率区分")	'消費税率区分
			agintHanbaichCd = objRS("販売チャネルCD")
            agintHouzaidai = objRS("包材代")	
			agstrMenuNmNew = objRS("新ﾒﾆｭｰ名称")
			agintBumonCdNew = objRS("新ﾒﾆｭｰ部門CD")
			if ccur(agintBumonCdNew) = 9999999999 then agintBumonCdNew = "NOSELECT"
			agintBaikaNew = objRS("新売価")
			if ccur(agintBaikaNew) = 9999999999 then agintBaikaNew = ""
			agintTimeNew = objRS("新発注ﾘｰﾄﾞﾀｲﾑ")
			if ccur(agintTimeNew) = 9999999999 then agintTimeNew = ""
			aglngGenkaNew = objRS("新原価")			'原価
			if ccur(aglngGenkaNew) = 9999999999 then aglngGenkaNew = ""
			agcurGenkaRateNew = objRS("新原価率")		'原価率
			if ccur(agcurGenkaRateNew) = 9999999999 then agcurGenkaRateNew = ""
			agintABCKbnNew = objRS("新ABC区分")		'ABC区分
			if ccur(agintABCKbnNew) = 9999999999 then agintABCKbnNew = ""
			agintZeiKbnNew = objRS("新消費税区分")	'消費税区分
			if ccur(agintZeiKbnNew) = 9999999999 then agintZeiKbnNew = ""
			agintZeiRitsuKbnNew = objRS("新消費税率区分")	'消費税率区分
			if ccur(agintZeiRitsuKbnNew) = 9999999999 then agintZeiRitsuKbnNew = ""
	
			if objRS("終了日") = "9999/99/99" then
				agstrEndYear = ""
				agstrEndMonth = 99
				agstrEndDay = 99
			else
				agstrEndYear = left(objRS("終了日"),len(objRS("終了日"))-6)
				agstrEndMonth = month(objRS("終了日"))
				agstrEndDay = day(objRS("終了日"))
			end if
			if objRS("予約日") = "0000/00/00" then
				agstrStaYearOld = ""
				agstrStaMonthOld = 99
				agstrStaDayOld = 99
			else
				agstrStaYearOld = left(objRS("予約日"),len(objRS("予約日"))-6)
				agstrStaMonthOld = month(objRS("予約日"))
				agstrStaDayOld = day(objRS("予約日"))
			end if
			if objRS("新予約日") = "9999/99/99" then
				agstrStaYearNew = ""
				agstrStaMonthNew = 99
				agstrStaDayNew = 99
			else
				agstrStaYearNew = left(objRS("新予約日"),len(objRS("新予約日"))-6)
				agstrStaMonthNew = month(objRS("新予約日"))
				agstrStaDayNew = day(objRS("新予約日"))
			end if
			objRS.close
			
			xStr = "SELECT ﾒﾆｭｰ分類CD,ﾒﾆｭｰ分類区分,Key区分 FROM M_ﾒﾆｭｰ分類選択"
			xStr = xStr & " WHERE 企業CD=" & aglngKigyoCd
			xStr = xStr &   " AND KeyCD = " & agintGyotaiCd
			xStr = xStr &   " AND Key区分 <> 1" 
			xStr = xStr &   " AND ﾒﾆｭｰCD = '" & agintMenuCd & "' "
			'検索データの取得
			select case cfMkArraySearchData(xStr,xTemp,xAryTemp,false)
			case SQL_DATA_NONE,SQL_DATA_DEL
			case SQL_NG
			'Dbエラー時処理
				Call csOutputLogTxt(err.number, "asGetMeisai(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gmf300")
				call asDisplayMsg(99)
				exit sub
			case else
				for xIdx=0 to xTemp-1
					if xAryTemp(2,xIdx)="0" then
					'共通
						if xAryTemp(1,xIdx)="1" then
							apstrGBunrui1 = apstrGBunrui1 & "," & xAryTemp(0,xIdx)
						else
							apstrGBunrui2 = apstrGBunrui2 & "," & xAryTemp(0,xIdx)
						end if
					else
					'業態
						if xAryTemp(1,xIdx)="1" then
							apstrBunrui1 = apstrBunrui1 & "," & xAryTemp(0,xIdx)
						else
							apstrBunrui2 = apstrBunrui2 & "," & xAryTemp(0,xIdx)
						end if
					end if
				next
				apstrGBunrui1=Mid(apstrGBunrui1,10)
				if apstrGBunrui1="" then
					apstrGBunrui1="NOSELECT"
				else
					apblnGBunrui=true
				end if
				apstrGBunrui2=Mid(apstrGBunrui2,10)
				if apstrGBunrui2="" then
					apstrGBunrui2="NOSELECT"
				else
					apblnGBunrui=true
				end if
				apstrBunrui1=Mid(apstrBunrui1,10)
				if apstrBunrui1="" then
					apstrBunrui1="NOSELECT"
				elseif apstrGBunrui1="NOSELECT" and apstrGBunrui2="NOSELECT" then
					apblnGBunrui=false
				end if
				apstrBunrui2=Mid(apstrBunrui2,10)
				if apstrBunrui2="" then
					apstrBunrui2="NOSELECT"
				elseif apstrGBunrui1="NOSELECT" and apstrGBunrui2="NOSELECT" then
					apblnGBunrui=false
				end if
			end select
			
			if Not(afGetRecipe) then 
				call asDisplayMsg(99)
				exit sub
			end if
			call asMeisaiHTML
			exit sub
		end if
	end if
	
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
'*            : Rev 22.7.20  V2A9-293 販売チャネル別利益管理機能の作成について  by 白水       
'************************************************************************
'HTML作成
	agstrDisable = "disabled"
	'M_業態検索
	'SQL文
	xStr = "SELECT 業態CD,業態名称 FROM M_業態 WHERE 企業CD = " & aglngKigyoCd 
	xStr = xStr & " ORDER BY 業態CD"

	'検索データの取得
	agblnResultFlg = cfMkArraySearchData(xStr,agintGyotaiCnt,agstrGyotaiData,false)
		
	select case agblnResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asDisplayMsg(1)
		exit sub
	case SQL_NG
	'Dbエラー時処理
		Call csOutputLogTxt(err.number, "asShinkiHTML(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gmf300")
		call asDisplayMsg(99)
		exit sub
	end select
	
	if  Not(afGetMst) then exit sub
    
    'M_販売チャネル　データ取得
    if cfGetHanbaichData(aglngKigyoCd,agintHanbaichTotalData,agstrHanbaichData) = false then
    exit sub
    end if

	call asHTML_HEADDER
	
	cgstrSecondValueNm	= "valMenuBumon"							'ﾒﾆｭｰ部門リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtMenuBumon"								'ﾒﾆｭｰ部門リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntMenuBumon"							'ﾒﾆｭｰ部門リスト組織上位毎カウント JAVA格納配列名
	call csMoveArray(agstrGyotaiData,cgintFirst)					'配列セット(業態)
	call csMoveArray(agstrBumonData,cgintSecond)					'配列セット(ﾒﾆｭｰ部門)
	call csMakeSecondArray(agblnResultFlg,agintGyotaiCnt,0,2,0,1)	'Java配列セット
	call csChgSecondListValue
	
		cgstrSecondValueNm	= "valMenuBumonNew"						'ﾒﾆｭｰ部門リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtMenuBumonNew"							'ﾒﾆｭｰ部門リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntMenuBumonNew"							'ﾒﾆｭｰ部門リスト組織上位毎カウント JAVA格納配列名
	call csMoveArray(agstrGyotaiData,cgintFirst)					'配列セット(業態)
	call csMoveArray(agstrBumonData,cgintSecond)					'配列セット(ﾒﾆｭｰ部門)
	call csMakeSecondArray(agblnResultFlg,agintGyotaiCnt,0,2,0,1)	'Java配列セット
	call csChgSecondListValue

%>
<body OnLoad="CommandRedrawNone(); setImage();frmKakunin.selGyotaiCd.focus();jfBunruiSet();asjGetCookie();
			  csChgSecondListValue(frmKakunin.selBumonCdOld,frmKakunin.selGyotaiCd.selectedIndex,'<%=agintBumonCd%>',false,false,valMenuBumon,txtMenuBumon,cntMenuBumon);
			  csChgSecondListValue(frmKakunin.selBumonCdNew,frmKakunin.selGyotaiCd.selectedIndex,'<%=agintBumonCdNew%>',false,true,valMenuBumonNew,txtMenuBumonNew,cntMenuBumonNew);">
	
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center">
		<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
			<input type="hidden" name="hidPhase">
			<table WIDTH="720px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
			<tr HEIGHT="26px">
				<td width="14%" bgcolor="<% = MASTER_TABLE_TITLE %>">
					<font color="white">業態名称</font></td>
				<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>"colspan="2">
					<select size="1" id="List" name="selGyotaiCd" style="WIDTH:230px" 
					onchange="csChgSecondListValue(frmKakunin.selBumonCdOld,frmKakunin.selGyotaiCd.selectedIndex,null,false,false,valMenuBumon,txtMenuBumon,cntMenuBumon);
							  csChgSecondListValue(frmKakunin.selBumonCdNew,frmKakunin.selGyotaiCd.selectedIndex,null,false,true,valMenuBumonNew,txtMenuBumonNew,cntMenuBumonNew);">
<%
				call csMakeList(agstrGyotaiData,0,1,agintGyotaiCd,false,agintGyotaiCnt)
%>
					</select>
					<input type="hidden" name="hidGyotaiNm" value="<%= agstrGyotaiNM %>"></td></tr>
			<tr HEIGHT="26px">
				<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ﾒﾆｭｰｺｰﾄﾞ</font></td>
				<td noWrap HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>"colspan="2">
					<input name="txtMenuCd" style="text-align:right" value="<%=agintMenuCd%>" style="HEIGHT: 22px; WIDTH: 110px" maxlength="14">
					<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr> 
<%
				call asCommonHTML()
%>			
			<p>	
			<table align="center" border="0" cellPadding="0" cellSpacing="2" width="350px" HEIGHT="26px">
			<tr>
				<td NOWRAP align="center">
					<input type="button" value="登録" style="HEIGHT: 25px; WIDTH: 110px" 
					onclick="frmKakunin.hidPhase.value=8;
                             frmKakunin.hidHanbaichCd.value=frmKakunin.selHanbaichCd.value;
                             frmKakunin.hidHanbaichNm.value=frmKakunin.selHanbaichCd[frmKakunin.selHanbaichCd.selectedIndex].text;
                             frmKakunin.hidGyotaiNm.value=frmKakunin.selGyotaiCd[frmKakunin.selGyotaiCd.selectedIndex].text;
						     afSendNm();if (ChkShinki()){frmKakunin.submit();}" id="button1" name="btnTouroku"></td>
				<td NOWRAP align="center">
					<input type="button" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1" 
					onclick="reset();setImage();jfBunruiSet();asjGetCookie();
						     csChgSecondListValue(frmKakunin.selBumonCdOld,frmKakunin.selGyotaiCd.selectedIndex,'<%=agintBumonCd%>',false,false,valMenuBumon,txtMenuBumon,cntMenuBumon);
							 csChgSecondListValue(frmKakunin.selBumonCdNew,frmKakunin.selGyotaiCd.selectedIndex,'<%=agintBumonCdNew%>',false,true,valMenuBumonNew,txtMenuBumonNew,cntMenuBumonNew);"></td></tr>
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
Sub asMeisaiHTML()
'************************************************************************
'*  関数名　　: asMeisaiHTML
'*  版数　　　: 001
'*  機能概要　: 明細表示時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/10 Ver 001 版数を001とする  by 山村
'*　　　　　　: 2001/02/28 Ver 002 複写登録ﾎﾞﾀﾝ追加 by 山村
'*            : 17.07.06 No.17_035  店舗メニューマスタ削除機能の本部利用可(s-693) by 藤本
'*            : Rev 22.7.20  V2A9-293 販売チャネル別利益管理機能の作成について  by 白水       
'************************************************************************
	
	agstrDisable = ""
	
	if Not(afGetMst) then exit sub

    'M_販売チャネル　データ取得
    if cfGetHanbaichData(aglngKigyoCd,agintHanbaichTotalData,agstrHanbaichData) = false then
    exit sub
    end if

	'HTML作成
	call asHTML_HEADDER
%>
<body onLoad="CommandRedrawOK();frmKakunin.hidMenuNmOld.focus();setImage();jfBunruiSet();asjGetCookie();">
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center">
		<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
			<input type="hidden" name="hidPhase">
			<table WIDTH="720px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
			<tr HEIGHT="26px">
				<td width="14%" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">業態コード</font></td>
				<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>"colspan="2">&nbsp;<label><% = agintGyotaiCd %></label>
					<input type="hidden" name="selGyotaiCd" value="<% = agintGyotaiCd %>"></td></tr>
			<tr HEIGHT="26px">
				<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">業態名称</font></td>
				<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">&nbsp;<label><% = agstrGyotaiNm %></label>
					<input type="hidden" name="hidGyotaiNm" value="<% = agstrGyotaiNm %>"></td></tr>
			<tr HEIGHT="26px">
				<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ﾒﾆｭｰｺｰﾄﾞ</font></td>
				<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">&nbsp;<label><% = agintMenuCd %></label>
					<input type="hidden" name="txtMenuCd" value="<% = agintMenuCd %>"></td></tr>
<%
			call asCommonHTML()
%>			
			<p>
			<table align="center" border="0" cellPadding="0" cellSpacing="2" width="370px" HEIGHT="26px">
			<tr HEIGHT="26px">
				<td align="center">
					<input type="button" value="更新" name="btnKoushin" style="HEIGHT: 25px; WIDTH: 110px" 
					onclick="frmKakunin.hidPhase.value=9;
                             frmKakunin.hidHanbaichCd.value=frmKakunin.selHanbaichCd.value;
                             frmKakunin.hidHanbaichNm.value=frmKakunin.selHanbaichCd[frmKakunin.selHanbaichCd.selectedIndex].text;
                             afSendNm();if (ChkKakunin()){frmKakunin.submit();}" 
					id="button1" name="btnKoushin"></td>
				<td align="center">
					<input type="button" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="resReset" onclick="reset();setImage();jfBunruiSet();asjGetCookie();"></td>
				<td align="center">
					<input type="button" value="削除" style="HEIGHT: 25px; WIDTH: 110px" 
					onclick="frmKakunin.hidPhase.value=7;
                             frmKakunin.hidHanbaichCd.value=frmKakunin.selHanbaichCd.value;
                             frmKakunin.hidHanbaichNm.value=frmKakunin.selHanbaichCd[frmKakunin.selHanbaichCd.selectedIndex].text;
                             afSendNm();frmKakunin.submit();" 
					id="button2" name="btnDelete"></td>
				<td align="center">
					<input type="button" value="複写登録" style="HEIGHT: 25px; WIDTH: 110px" 
					onclick="frmKakunin.action='meisai.asp';frmKakunin.hidPhase.value=4;
                             frmKakunin.hidHanbaichCd.value=frmKakunin.selHanbaichCd.value;
                             frmKakunin.hidHanbaichNm.value=frmKakunin.selHanbaichCd[frmKakunin.selHanbaichCd.selectedIndex].text;
                             frmKakunin.submit();" id="button2" name="btnCopyAdd"></td></tr>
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
function afGetMst()
'************************************************************************
'*  関数名　　: afGetMst
'*  版数　　　: 001
'*  機能概要　: マスタ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/08/29 Ver 001 版数を001とする  by 山村
'*  更新履歴　: 2010/12/06 Ver 002 複写時に業態選択後のメニュー部門が表示されないのを修正  by　東嶋
'*  更新履歴　: 2010/12/09 Rev 10.12.09 更新時、ﾒﾆｭｰ部門が絞り込まれない不具合対応 by M.Iiduka
'************************************************************************
Dim xSql	'SQL

	afGetMst=false
	
	xStr = "SELECT ﾒﾆｭｰ部門CD,ﾒﾆｭｰ部門名称,業態CD FROM M_ﾒﾆｭｰ部門 WHERE 企業CD = " & aglngKigyoCd 
	'業態が選択されていない場合(※新規画面時は除く)
	if agintGyotaiCd<>"NOSELECT" and agintGyotaiCd<>"" and CStr(apintPhase)<>"2" and CStr(apintPhase)<>"3" and CStr(apintPhase)<>"4" then
		xStr = xStr & " AND 業態CD = " & agintGyotaiCd  
	end if
	xStr = xStr & " ORDER BY 業態CD,ﾒﾆｭｰ部門CD"

	'検索データの取得
	agblnResultFlg = cfMkArraySearchData(xStr,agintBumonCnt,agstrBumonData,false)
		
	select case agblnResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asDisplayMsg(7)
		exit function
	case SQL_NG
	'Dbエラー時処理
		Call csOutputLogTxt(err.number, "afGetMst(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gmf300")
		call asDisplayMsg(99)
		exit function
	end select


	'ﾒﾆｭｰ分類
	xSql = " SELECT ﾒﾆｭｰ分類CD,ﾒﾆｭｰ分類名称 FROM M_ﾒﾆｭｰ分類"
	xSql = xSql & " WHERE 企業CD= " & aglngKigyoCd 
	xSql = xSql & "   AND ﾒﾆｭｰ分類区分=1" 
	xSql = xSql & " ORDER BY ﾒﾆｭｰ分類CD"

	'検索データの取得
	select case cfMkArraySearchData(xSql,apintMenuBunrui1Cnt,apstrMenuBunruiM1,false)
	case SQL_DATA_NONE,SQL_DATA_DEL
	case SQL_NG
	'Dbエラー時処理
		Call csOutputLogTxt(err.number, "afGetMst(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gmf300")
		call asDisplayMsg(99)
		exit Function
	end select
	'ﾒﾆｭｰ分類
	xSql = " SELECT ﾒﾆｭｰ分類CD,ﾒﾆｭｰ分類名称 FROM M_ﾒﾆｭｰ分類"
	xSql = xSql & " WHERE 企業CD= " & aglngKigyoCd 
	xSql = xSql & "   AND ﾒﾆｭｰ分類区分=2" 
	xSql = xSql & " ORDER BY ﾒﾆｭｰ分類CD"

	'検索データの取得
	select case cfMkArraySearchData(xSql,apintMenuBunrui2Cnt,apstrMenuBunruiM2,false)
	case SQL_DATA_NONE,SQL_DATA_DEL
	case SQL_NG
	'Dbエラー時処理
		Call csOutputLogTxt(err.number, "afGetMst(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gmf300")
		call asDisplayMsg(2)
		exit Function
	end select

	afGetMst=true
	
end function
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
'*  更新履歴　: 2001/01/10 Ver 001 版数を001とする  by 山村
'*  更新履歴　: 2001/07/13 Ver 002 項目追加による修正  by 山村
'*  更新履歴　: 2002/10/23 Ver 003 新・旧追加  by 宮城
'*  更新履歴　: 2010/02/12 Rev 10.2.12 原価/原価率税抜き計算機能追加 by M.Iiduka
'*  更新履歴　: 2012/04/18 Rev 12.4.18 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'*  更新履歴　: 2013/07/16 Rev 13.7.16 原価・桁数変更対応 by 原田
'*            : Rev 19.9.2   No.18_015 軽減税率対応⑥売上管理 by 廣瀬
'*            : Rev 19.10.17 No.18_015 軽減税率対応⑥売上管理 by 八太
'*            : Rev 22.7.20  V2A9-293 販売チャネル別利益管理機能の作成について  by 白水       
'************************************************************************
Dim apintIdx2
Dim xChecked(1)
Dim xDisable(1)
Dim xGenkaRate
Dim xGenkaRateNew
Dim xZeiRitsuKbnOldChecked(1)
Dim xZeiRitsuKbnNewChecked(1)

	if apblnGBunrui=true then
		xChecked(0)="checked"
		xChecked(1)=""
	else
		xChecked(1)="checked"
		xChecked(0)=""
	end if
	
	if apRecipe="" then
		xDisable(0)="disabled"
	else
		xDisable(0)=""
		if ccur(agintBaika)<>0 then
			xGenkaRate=cfRoundFormatNumber(ccur(apRecipe)/ccur(agintBaika)*100,2)
		end if
	end if
	if apRecipenew="" then
		xDisable(1)="disabled"
	else
		xDisable(1)=""
		if ccur(agintBaikaNew)<>0 then
			xGenkaRateNew=cfRoundFormatNumber(ccur(apRecipenew)/ccur(agintBaikaNew)*100,2)
		end if
	end if
    
	if agintZeiRitsuKbn="0" then
		xZeiRitsuKbnOldChecked(0)="checked"
		xZeiRitsuKbnOldChecked(1)=""
	else
		xZeiRitsuKbnOldChecked(1)="checked"
		xZeiRitsuKbnOldChecked(0)=""
	end if
    
	if agintZeiRitsuKbnNew="0" then
		xZeiRitsuKbnNewChecked(0)="checked"
		xZeiRitsuKbnNewChecked(1)=""
	else
		xZeiRitsuKbnNewChecked(1)="checked"
		xZeiRitsuKbnNewChecked(0)=""
	end if
    
%>
		<tr height="23px">
			<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" align="left">
				<font color="white">分類設定区分</font></td>
			<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2" align="left">
				<input type="radio" name="radBunrui" value="0" onclick="jfBunruiSet();" <%=xChecked(0)%>>業態
				<input type="radio" name="radBunrui" value="1" onclick="jfBunruiSet();" <%=xChecked(1)%>>共通</td></tr>
		<tr id="idGBunrui1">
			<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">ﾒﾆｭｰ分類1</font></td>
			<td NOWRAP align="center" bgcolor="<% = MASTER_TABLE_FIELD %>" width="70%">
				<select size="4" id="idselGBunrui1" name="selMenuGBunrui1" style="WIDTH:100%" ALIGN="center" multiple>
<%				call csMultiList(apstrMenuBunruiM1,0,1,apstrGBunrui1,"選択なし",apintMenuBunrui1Cnt)%>
				</select></td>
			<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" rowspan="2" valign="center" align="center" >
				<input type="button" name="btnSettei" onclick="" value="設定" style="width:80px" disabled>
		</tr>				
		<tr id="idGBunrui2">
			<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">ﾒﾆｭｰ分類2</font></td>
			<td NOWRAP align="center" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select size="4" id="idselGBunrui2" name="selMenuGBunrui2" style="WIDTH:100%" ALIGN="center" multiple>
<%				call csMultiList(apstrMenuBunruiM2,0,1,apstrGBunrui2,"選択なし",apintMenuBunrui2Cnt)%>
				</select></td></tr>		
		<tr id="idBunrui1">
			<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">ﾒﾆｭｰ分類1</font></td>
			<td NOWRAP align="center" bgcolor="<% = MASTER_TABLE_FIELD %>" width="70%">
				<select size="4" id="idselBunrui1" name="selMenuBunrui1" style="WIDTH:100%" ALIGN="center" multiple>
<%				call csMultiList(apstrMenuBunruiM1,0,1,apstrBunrui1,"共通に準ずる",apintMenuBunrui1Cnt)%>
				</select></td>
			<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" rowspan="2" valign="center" align="center">
				<input type="button" name="btnSettei" value="設定" style="width:80px" onclick="ajOpenSetWin();">
		</tr>				
		<tr id="idBunrui2">
			<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">ﾒﾆｭｰ分類2</font></td>
			<td NOWRAP align="center" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select size="4" id="idselBunrui2" name="selMenuBunrui2" style="WIDTH:100%" ALIGN="center" multiple>
<%				call csMultiList(apstrMenuBunruiM2,0,1,apstrBunrui2,"共通に準ずる",apintMenuBunrui2Cnt)%>
				</select></td></tr>
		<tr HEIGHT="26px">
			<td width="14%" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">販売チャネル</font></td>
			<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>"colspan="2">
				<select size="1" id="HanbaichList" name="selHanbaichCd" style="WIDTH:230px">
<%
				call csMakeList(agstrHanbaichData,0,1,agintHanbaichCd,true,agintHanbaichTotalData)
%>
				</select>
                <input type="hidden" name="hidHanbaichNm" value="<%= agintHanbaichNm %>">
                <input type="hidden" name="hidHanbaichCd" value="<%= agintHanbaichCd %>"></td></tr>
		<tr HEIGHT="26px">
			<td width="14%" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">包材代</font></td>
			<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>"colspan="2">
			    <input name="txtHouzaidai" value="<% = agintHouzaidai %>" style="HEIGHT: 22px; WIDTH: 80px;text-align:right" maxlength="8" onblur="afToHankaku();
                                                                                                                                                   afSpaceChk(frmKakunin.txtHouzaidai);">
            </td></tr>
		<tr HEIGHT="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">終了日</font>
				<input type="hidden" name="hidDate" value="<%=cstr(YEAR(DATEADD("D",180,NOW))) & CSTR(RIGHT("00" & MONTH(DATEADD("D",180,NOW)),2)) & CSTR(DAY(DATEADD("D",180,NOW)))%>"></td>
			<td noWrap HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
				<input type ="text" name="hidEndYear" style="WIDTH: 40px" style="text-align:right" maxlength="4" value="<%=agstrEndYear%>">年
				<select size="1" name="hidEndMonth" style="WIDTH: 40px">
				<option value="99" >&nbsp;</option>
<%	for apintIdx2 = 1 to 12%>
<%		if cint(apintIdx2) = cint(agstrEndMonth) then%>
				<option value="<%=right("00" & apintIdx2,2)%>" selected><%=apintIdx2 %></option>
<%		else%>
				<option value="<%=right("00" & apintIdx2,2)%>"><%=apintIdx2 %></option>
<%		end if%>
<%	next %>
			    </select>月
			    <select size ="1" name="hidEndDay" style="WIDTH: 40px">
			    <option value="99">&nbsp;</option>
<%	for apintIdx2 = 1 to 31%>
<%		if cint(apintIdx2) = cint(agstrEndDay) then%>
				<option value="<%=right("00" & apintIdx2,2)%>" selected><%=apintIdx2 %></option>
<%		else%>
				<option value="<%=right("00" & apintIdx2,2)%>"><%=apintIdx2 %></option>
<%		end if%>
<%	next %>
			    </select>日</td></tr>
			</table>
	<table WIDTH="720px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr HEIGHT="26px">
	   <td noWrap width="14%" bgcolor="<% = MASTER_TABLE_TITLE %>">&nbsp</td>
	   <td width="38%" bgcolor="<% = MASTER_TABLE_TITLE %>" align="center"><font color="white">現情報</font></td>
	   <td width="10%" bgcolor="<% = MASTER_TABLE_TITLE %>" align="center">
            <input type="hidden" name="hidRecipe" value="<% = apRecipe %>">
            <input type="hidden" name="hidRecipeNew" value="<% = apRecipeNew %>">
            <input type="hidden" name="hidRecipeRate" value="<% = xGenkaRate %>">
            <input type="hidden" name="hidRecipeNewRate" value="<% = xGenkaRateNew %>">
	   <input <%=agstrDisable%> type="button" name="btnCopy" value="コピー⇒" style="width:70px" onclick="
			frmKakunin.hidMenuNmNew.value=frmKakunin.hidMenuNmOld.value;
			frmKakunin.selBumonCdNew.value=frmKakunin.selBumonCdOld.value;
			frmKakunin.txtBaikaNew.value=frmKakunin.txtBaikaOld.value;
			frmKakunin.txtTimeNew.value=frmKakunin.txtTimeOld.value;
			frmKakunin.txtGenkaNew.value=frmKakunin.txtGenkaOld.value;
			frmKakunin.txtGenkaRateNew.value=frmKakunin.txtGenkaRateOld.value;
			frmKakunin.selABCKbnNew.value=frmKakunin.selABCKbnOld.value;
			frmKakunin.selZeiKbnNew.value=frmKakunin.selZeiKbnOld.value;
			frmKakunin.radZeiRitsuKbnNew[1].checked = frmKakunin.radZeiRitsuKbnOld[1].checked;
			frmKakunin.radZeiRitsuKbnNew[0].checked = frmKakunin.radZeiRitsuKbnOld[0].checked;
			setImage();"></td>
	   <td bgcolor="<% = MASTER_TABLE_TITLE %>" align="center"><font color="white">新情報</font></td></tr>				
	</table> 
	<table WIDTH="720px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr HEIGHT="26px">
		<td width="14%" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">予約日</font></td>
		<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
			<input type ="text" name="hidStrYearOld" style="WIDTH: 40px" style="text-align:right" maxlength="4" value="<%=agstrStaYearOld%>">年
			<select size="1" name="hidStrMonthOld" style="WIDTH: 40px">
			<option value="99" >&nbsp;</option>
<%	for apintIdx2 = 1 to 12%>
<%		if cint(apintidx2) = cint(agstrStaMonthOld) then%>
				<option value="<%=right("00" & apintIdx2,2)%>" selected><%=apintIdx2 %></option>
<%		else%>
				 <option value="<%=right("00" & apintIdx2,2)%>"><%=apintIdx2 %></option>
<%		end if%>
<%	next %>
           </select>月
           <select size ="1" name="hidStrDayOld" style="WIDTH: 40px">
             <option value="99">&nbsp;</option>
<%	for apintIdx2 = 1 to 31%>
<%		if cint(apintidx2) = cint(agstrStaDayOld) then%>
				<option value="<%=right("00" & apintIdx2,2)%>" selected><%=apintIdx2 %></option>
<%		else%>
				 <option value="<%=right("00" & apintIdx2,2)%>"><%=apintIdx2 %></option>
<%		end if%>
<%	next %>
           </select>日</td>
       <td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
			<input <%=agstrDisable%> type ="text" name="hidStrYearNew" style="WIDTH: 40px" style="text-align:right" maxlength="4" value="<%=agstrStaYearNew%>" onblur="setImage();">年
			<select <%=agstrDisable%> size="1" name="hidStrMonthNew" style="WIDTH: 40px" onchange="setImage();">
			<option value="99" >&nbsp;</option>
<%	for apintIdx2 = 1 to 12%>
<%		if cint(apintidx2) = cint(agstrStaMonthNew) then%>
				<option value="<%=right("00" & apintIdx2,2)%>" selected><%=apintIdx2 %></option>
<%		else%>
				 <option value="<%=right("00" & apintIdx2,2)%>"><%=apintIdx2 %></option>
<%		end if%>
<%	next %>
           </select>月
           <select <%=agstrDisable%> size ="1" name="hidStrDayNew" style="WIDTH: 40px" onchange="setImage();">
             <option value="99">&nbsp;</option>
<%	for apintIdx2 = 1 to 31%>
<%		if cint(apintidx2) = cint(agstrStaDayNew) then%>
				<option value="<%=right("00" & apintIdx2,2)%>" selected><%=apintIdx2 %></option>
<%		else%>
				 <option value="<%=right("00" & apintIdx2,2)%>"><%=apintIdx2 %></option>
<%		end if%>
<%	next %>
           </select>日<a id="divYoyaku"></a></td>
	</tr>
	<tr HEIGHT="26px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ﾒﾆｭｰ名称</font></td>
		<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
		   <input name="hidMenuNmOld" value="<% = agstrMenuNm %>" style="HEIGHT: 22px; WIDTH:245px" maxlength="<%=NAME_MAXLENGTH%>">
		   <img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td>
		<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
		   <input <%=agstrDisable%> name="hidMenuNmNew"  onchange="setImage();" value="<% = agstrMenuNmNew %>" style="HEIGHT: 22px; WIDTH:245px" maxlength="<%=NAME_MAXLENGTH%>">
		   <a id="divMenuNM"></a></td></tr>  
	<tr HEIGHT="26px" >  
		<td bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">ﾒﾆｭｰ部門名称</font></td>
		<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
			<select size="1" id="BumonListOld" name="selBumonCdOld" style="WIDTH:220px">
<%
		call csMakeList(agstrBumonData,0,1,agintBumonCd,false,agintBumonCnt)
%>
			</select>
			<input type="hidden" name="hidBumonNmOld"></td>
		<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
			<select <%=agstrDisable%> size="1"  onchange="setImage();" id="BumonListNew" name="selBumonCdNew" style="WIDTH:220px">
<%
		call csMakeList(agstrBumonData,0,1,agintBumonCdNew,true,agintBumonCnt)
%>
			</select><a id="divBumon"></a>
			<input type="hidden" name="hidBumonNmNew"></td></tr>
	<tr HEIGHT="26px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">発注ﾘｰﾄﾞﾀｲﾑ</font></td>
		<td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
			<input name="txtTimeOld" value="<% = agintTime %>" style="HEIGHT: 22px; WIDTH: 80px;text-align:right" maxlength="1" onblur="afToHankaku();">
			<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td>
		<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
			<input <%=agstrDisable%> name="txtTimeNew"  onchange="setImage();" value="<% = agintTimeNew %>" style="HEIGHT: 22px; WIDTH: 80px;text-align:right" maxlength="1" onblur="afToHankaku();">
			<a id="divTime"></a></td>
	</tr>    
	<tr HEIGHT="26px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="14%"><font color="white">売価</font></td>
		<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" width="27%">
			<input name="txtBaikaOld" value="<% = agintBaika %>" style="HEIGHT: 22px; WIDTH: 80px;text-align:right" maxlength="6" onblur="afToHankaku();">
			<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" align="center" width="16%"><input type="button" name="btnHanei" value="ﾚｼﾋﾟ原価反映" style="width:90px" <%=xDisable(0)%> onclick="jfHanei(0);"></td>
		<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" width="27%">
			<input <%=agstrDisable%> name="txtBaikaNew"  onchange="setImage();" value="<% = agintBaikaNew %>" style="HEIGHT: 22px; WIDTH: 80px;text-align:right" maxlength="6" onblur="afToHankaku();">
			<a id="divBaika"></a></td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" align="center" width="16%"><input type="button" name="btnNewHanei" value="ﾚｼﾋﾟ原価反映" style="width:90px" <%=xDisable(1)%> onclick="jfHanei(1);"></td>
	</tr>    
	<tr HEIGHT="26px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">原価</font>
			<select name="selGenkaZeiKbn" size="1" onchange="">
				<option value="0">税抜</option>
				<option value="1">税込</option>
			</select>
		</td>
		<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input name="txtGenkaOld" value="<% = formatnumber(aglngGenka,2,-1,0,0) %>" style="HEIGHT: 22px; WIDTH: 80px;text-align:right" maxlength="9" onblur="afToHankaku();">
			<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">
			<input type="button" name="btnGenkaOld" value="再計算" onclick="afKeisan(0,selZeiKbnOld.value);asjSetCookie();" style="FONT-SIZE: 8pt; HEIGHT: 22px; WIDTH: 50px;"></td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" align="right">&nbsp;<%=apRecipe%></td>
		<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<%if aglngGenkaNew = "" then%>
			<input <%=agstrDisable%> name="txtGenkaNew" onchange="setImage();" value="" style="HEIGHT: 22px; WIDTH: 80px;text-align:right" maxlength="9" onblur="afToHankaku();">
			<%else%>
			<input <%=agstrDisable%> name="txtGenkaNew" onchange="setImage();" value="<% = formatnumber(aglngGenkaNew,2,-1,0,0) %>" style="HEIGHT: 22px; WIDTH: 80px;text-align:right" maxlength="9" onblur="afToHankaku();">
			<%end if%>
			<a id="divGenkaNM"></a>
			<input type="button" name="btnGenkaNew" value="再計算" onclick="afKeisanNew(0,selZeiKbnNew.value);asjSetCookie();" style="FONT-SIZE: 8pt; HEIGHT: 22px; WIDTH: 50px;"></td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" align="right">&nbsp;<%=apRecipeNew%></td>
	</tr>    
	<tr HEIGHT="26px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">原価率</font></td>
		<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<%if agcurGenkaRate = "" then%>
			<input name="txtGenkaRateOld" value="" style="HEIGHT: 22px; WIDTH: 80px;text-align:right" maxlength="6" onblur="afToHankaku();">
			<%else%>
			<input name="txtGenkaRateOld" value="<% = formatnumber(agcurGenkaRate,2,-1,0,-1) %>" style="HEIGHT: 22px; WIDTH: 80px;text-align:right" maxlength="6" onblur="afToHankaku();">
			<%end if%>
			<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">
			<input type="button" name="btnGenkaRitsuOld" value="再計算" onclick="afKeisan(1,selZeiKbnOld.value);asjSetCookie();" style="FONT-SIZE: 8pt; HEIGHT: 22px; WIDTH: 50px;"></td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" align="right" id="idRecepiRate">&nbsp;<%=xGenkaRate%></td>
		<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<%if agcurGenkaRateNew = "" then%>
			<input <%=agstrDisable%> name="txtGenkaRateNew" onchange="setImage();" value="" style="HEIGHT: 22px; WIDTH: 80px;text-align:right" maxlength="6" onblur="afToHankaku();">
			<%else%>
			<input <%=agstrDisable%> name="txtGenkaRateNew" onchange="setImage();" value="<% = formatnumber(agcurGenkaRateNew,2,-1,0,-1) %>" style="HEIGHT: 22px; WIDTH: 80px;text-align:right" maxlength="6" onblur="afToHankaku();">
			<%end if%>
			<a id="divGenkaRate"></a>
			<input type="button" name="btnGenkaRitsuNew" value="再計算" onclick="afKeisanNew(1,selZeiKbnNew.value);asjSetCookie();" style="FONT-SIZE: 8pt; HEIGHT: 22px; WIDTH: 50px;"></td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" align="right" id="idRecepiRateNew">&nbsp;<%=xGenkaRateNew%></td>
	</tr>
	<input type="hidden" name="hidNewTaxRateStartDate" value=<%=agstrNewTaxRateStartDate%>>
	<input type="hidden" name="hidStandardTaxRateOld" value=<%=agintStandardTaxRateOld%>>
	<input type="hidden" name="hidStandardTaxRateNew" value=<%=agintStandardTaxRateNew%>>
	<input type="hidden" name="hidReducedTaxRateOld" value=<%=agintReducedTaxRateOld%>>
	<input type="hidden" name="hidReducedTaxRateNew" value=<%=agintReducedTaxRateNew%>>
    <tr bgcolor="<% = MASTER_TABLE_FIELD %>">  
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ＡＢＣ区分</font></td>  
		<td colspan="2"><select name="selABCKbnOld" size="1">  
<%	select case  agintABCKbn
	case "1"
%>			<option value="0">商品別集計</option>
			<option value="1" selected>単価別集計</option>	<%
	case else
%>			<option value="0" selected>商品別集計</option>
			<option value="1">単価別集計</option>				<%
	end select
%>		<input type="hidden" name="hidABCNmOld"></td>
		<td colspan="2"><select <%=agstrDisable%> name="selABCKbnNew" size="1" onchange="setImage();">
			<option value="9999"></option>
<%	select case  agintABCKbnNew
	case "1"
%>			<option value="0">商品別集計</option>
			<option value="1" selected>単価別集計</option>	<%
	case "0"
%>			<option value="0" selected>商品別集計</option>
			<option value="1">単価別集計</option>				<%
	case else
%>			<option value="0">商品別集計</option>
			<option value="1">単価別集計</option>				<%
	end select
%>		</select><a id="divAbc"></a>
		<input type="hidden" name="hidABCNmNew"></td></tr>
    <tr bgcolor="<% = MASTER_TABLE_FIELD %>">  
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">消費税区分</font></td>  
		<td colspan="2"><select name="selZeiKbnOld" size="1">  
<%	select case CStr(agintZeiKbn)
	case "0"
%>			<option value="0" selected>外税</option>
			<option value="1">内税</option>
			<option value="2">非課税</option>					<%
	case "1"
%>			<option value="0">外税</option>
			<option value="1" selected>内税</option>
			<option value="2">非課税</option>					<%
	case "2"
%>			<option value="0">外税</option>
			<option value="1">内税</option>				
			<option value="2" selected>非課税</option>					<%
	case else
%>			<option value="0">外税</option>
			<option value="1" selected>内税</option>				
			<option value="2">非課税</option>					<%
	end select
%>		<input type="hidden" name="hidZeiKbnNmOld"></td>
		<td colspan="2"><select <%=agstrDisable%> name="selZeiKbnNew" size="1" onchange="setImage();">
			<option value="9999"></option>
<%	select case CStr(agintZeiKbnNew)
	case "0"
%>			<option value="0" selected>外税</option>
			<option value="1">内税</option>
			<option value="2">非課税</option>					<%
	case "1"
%>			<option value="0">外税</option>
			<option value="1" selected>内税</option>
			<option value="2">非課税</option>					<%
	case "2"
%>			<option value="0">外税</option>
			<option value="1">内税</option>				
			<option value="2" selected>非課税</option>					<%
	case else
%>			<option value="0">外税</option>
			<option value="1">内税</option>				
			<option value="2">非課税</option>					<%
	end select
%>		</select><a id="divZei"></a>
		<input type="hidden" name="hidZeiKbnNmNew"></td></tr>
    <tr>
    <td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" align="left">
		<font color="white">消費税率区分</font></td>
	<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2" align="left">
		<input type="radio" name="radZeiRitsuKbnOld" value="1" <%=xZeiRitsuKbnOldChecked(1)%>>標準税率
		<input type="radio" name="radZeiRitsuKbnOld" value="0" <%=xZeiRitsuKbnOldChecked(0)%>>軽減税率</td>
	<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2" align="left">
		<input <%=agstrDisable%> type="radio" name="radZeiRitsuKbnNew" value="1" <%=xZeiRitsuKbnNewChecked(1)%>>標準税率
		<input <%=agstrDisable%> type="radio" name="radZeiRitsuKbnNew" value="0" <%=xZeiRitsuKbnNewChecked(0)%>>軽減税率</td></tr>
	</table>
<%
end sub
%>

<%
function afGetRecipe
Dim xSql
Dim xIdx
Dim xCnt
Dim xRecepi()
Dim xGenka
Dim xGenkaNew
Dim xCommonGenka
Dim xKbn

Dim xKihon()
Dim xTemp

Dim xYoyaku
Dim xNewYoyaku

Const COL_KIHON=0
Const COL_SYOKUZAI=1
Const COL_SU=2
Const COL_OLDNEW=3
Const COL_KBN=4
Const COL_HAN=5
Const COL_GEN=6
Const COL_BAI=7
Const COL_KAISHI=8
Const COL_KAISHI1=9
Const COL_KAISHI2=12

	afGetRecipe=false

	xSql = "SELECT"
	xSql = xSql & " WK_ﾚｼﾋﾟ.基本食材CD,WK_ﾚｼﾋﾟ.食材CD,WK_ﾚｼﾋﾟ.使用数量,WK_ﾚｼﾋﾟ.新旧区分,WK_ﾚｼﾋﾟ.ﾚｼﾋﾟ区分"
	xSql = xSql & ",M_企業食材.半製品区分,M_企業食材.半製品原価,M_企業食材.調理倍率,M_企業食材.新仕入先開始日"
	xSql = xSql & ",新単価開始日,店舗旧売価,店舗新売価,新新単価開始日,新店舗旧売価,新店舗新売価"
	xSql = xSql & " FROM (SELECT * FROM M_ﾚｼﾋﾟ"
	xSql = xSql &       " WHERE 企業CD=" & aglngKigyoCd
	xSql = xSql &         " AND 業態CD=" & agintGyotaiCd
	xSql = xSql &         " AND ﾒﾆｭｰ区分=0"
	xSql = xSql &         " AND ﾒﾆｭｰCD='" & agintMenuCd & "') WK_ﾚｼﾋﾟ"
	xSql = xSql & " LEFT JOIN M_基本食材"
	xSql = xSql &   " ON WK_ﾚｼﾋﾟ.企業CD=M_基本食材.企業CD"
	xSql = xSql &  " AND WK_ﾚｼﾋﾟ.基本食材CD=M_基本食材.基本食材CD"
	xSql = xSql & " LEFT JOIN M_企業食材"
	xSql = xSql &   " ON WK_ﾚｼﾋﾟ.企業CD=M_企業食材.企業CD"
	xSql = xSql &  " AND WK_ﾚｼﾋﾟ.食材CD=M_企業食材.企業食材CD"
	xSql = xSql & " LEFT JOIN VM_企業業態食材"
	xSql = xSql &   " ON WK_ﾚｼﾋﾟ.企業CD=VM_企業業態食材.企業CD"
	xSql = xSql &  " AND WK_ﾚｼﾋﾟ.業態CD=VM_企業業態食材.業態CD"
	xSql = xSql &  " AND WK_ﾚｼﾋﾟ.食材CD=VM_企業業態食材.企業食材CD"
	xSql = xSql & " ORDER BY WK_ﾚｼﾋﾟ.ﾚｼﾋﾟ区分,WK_ﾚｼﾋﾟ.新旧区分 DESC"
	
	select case cfMkArraySearchData(xSql,xCnt,xRecepi,false)
	case SQL_DATA_NONE,SQL_DATA_DEL
	case SQL_NG
	'Dbエラー時処理
		Call csOutputLogTxt(err.number, "afGetRecipe(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gmf300")
		exit function
	case else
		xGenka=0
		xGenkaNew=0
		xCommonGenka=0
		xKbn=xRecepi(COL_KBN,0)
		if agstrStaYearOld="" then
			xYoyaku="0000/00/00"
		else
			xYoyaku=Format(agstrStaYearOld & "/" & agstrStaMonthOld & "/" & agstrStaDayOld,"yyyy/mm/dd")
		end if
		if agstrStaYearNew="" then
			xNewYoyaku="9999/99/99"
		else
			xNewYoyaku=Format(agstrStaYearNew & "/" & agstrStaMonthNew & "/" & agstrStaDayNew,"yyyy/mm/dd")
		end if
		for xIdx=0 to xCnt-1
			if cstr(xRecepi(COL_KBN,xIdx))<>cstr(xKbn) then exit for
			if cstr(xRecepi(COL_OLDNEW,xIdx))="0" then
			'新旧計算済ﾁｪｯｸ(計算済みなら共通設定は無視)
				if cstr(apRecipeNew)<>"" and cstr(apRecipe)<>"" then exit for
			end if
			if xRecepi(COL_SYOKUZAI,xIdx)="" then
			'基本食材のみの設定
				xSql = "SELECT TOP 1"
				xSql = xSql & " WK_基本食材.基本食材CD,VM_企業業態食材.企業食材CD,0,0,0"
				xSql = xSql & ",0,WK_基本食材.標準単価,M_基本食材選択.調理倍率,VM_企業業態食材.新仕入先開始日"
				xSql = xSql & ",新単価開始日,店舗旧売価,店舗新売価,新新単価開始日,新店舗旧売価,新店舗新売価"
				xSql = xSql & " FROM (SELECT * FROM M_基本食材"
				xSql = xSql &       " WHERE 企業CD=" & aglngKigyoCd
				xSql = xSql &         " AND 基本食材CD='" & xRecepi(COL_KIHON,xIdx) & "') WK_基本食材"
				xSql = xSql & " LEFT JOIN M_基本食材選択"
				xSql = xSql &   " ON WK_基本食材.企業CD=M_基本食材選択.企業CD"
				xSql = xSql &  " AND WK_基本食材.基本食材CD=M_基本食材選択.基本食材CD"
				xSql = xSql & " LEFT JOIN (SELECT * FROM VM_企業業態食材"
				xSql = xSql &            " WHERE 企業CD=" & aglngKigyoCd
				xSql = xSql &              " AND 業態CD=" & agintGyotaiCd & ") VM_企業業態食材"
				xSql = xSql &   " ON M_基本食材選択.企業CD=VM_企業業態食材.企業CD"
				xSql = xSql &  " AND M_基本食材選択.企業食材CD=VM_企業業態食材.企業食材CD"
				xSql = xSql & " ORDER BY M_基本食材選択.優先順位,VM_企業業態食材.企業食材CD"
	
				select case cfMkArraySearchData(xSql,xTemp,xKihon,false)
				case SQL_DATA_NONE,SQL_DATA_DEL
				case SQL_NG
				'Dbエラー時処理
					Call csOutputLogTxt(err.number, "afGetRecipe(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gmf300")
					exit function
				case else
					if IsNull(xKihon(COL_SYOKUZAI,0)) then
					'紐付く食材無し
						select case cstr(xRecepi(COL_OLDNEW,xIdx))
						case "0" '共通
							xGenka=ccur(xGenka)+cfRoundFormatNumber(ccur(xKihon(COL_GEN,0))*ccur(xRecepi(COL_SU,xIdx)),0)
							xGenkaNew=cfRoundFormatNumber(ccur(xGenkaNew)+ccur(xKihon(COL_GEN,0))*ccur(xRecepi(COL_SU,xIdx)),0)
						case "1" '旧
							xGenka=ccur(xGenka)+cfRoundFormatNumber(ccur(xKihon(COL_GEN,0))*ccur(xRecepi(COL_SU,xIdx)),0)
						case "2" '新
							if xNewYoyaku<>"9999/99/99" then
								xGenkaNew=cfRoundFormatNumber(ccur(xGenkaNew)+ccur(xKihon(COL_GEN,0))*ccur(xRecepi(COL_SU,xIdx)),0)
							end if
						end select
					else
						select case cstr(xRecepi(COL_OLDNEW,xIdx))
						case "0" '共通
							if xYoyaku<xKihon(COL_KAISHI,0) then
							'旧仕入先
								if xYoyaku<xKihon(COL_KAISHI1,0) then
								'旧店舗旧売価
									xGenka=ccur(xGenka)+cfRoundFormatNumber(cfRoundFormatNumber(ccur(xKihon(COL_KAISHI1+1,0))/ccur(xKihon(COL_BAI,0)),2)*ccur(xRecepi(COL_SU,xIdx)),0)
								else
								'旧店舗新売価
									xGenka=ccur(xGenka)+cfRoundFormatNumber(ccur(xKihon(COL_KAISHI1+2,0))/ccur(xKihon(COL_BAI,0))*ccur(xRecepi(COL_SU,xIdx)),0)
								end if
							else
								if xYoyaku<xKihon(COL_KAISHI2,0) then
								'新店舗旧売価
									xGenka=ccur(xGenka)+cfRoundFormatNumber(cfRoundFormatNumber(ccur(xKihon(COL_KAISHI2+1,0))/ccur(xKihon(COL_BAI,0)),2)*ccur(xRecepi(COL_SU,xIdx)),0)
								else
								'新店舗新売価
									xGenka=ccur(xGenka)+cfRoundFormatNumber(ccur(xKihon(COL_KAISHI2+2,0))/ccur(xKihon(COL_BAI,0))*ccur(xRecepi(COL_SU,xIdx)),0)
								end if
							end if
							
							if xNewYoyaku<>"9999/99/99" then
								if xNewYoyaku<xKihon(COL_KAISHI,0) then
								'旧仕入先
									if xNewYoyaku<xKihon(COL_KAISHI1,0) then
									'旧店舗旧売価
										xGenkaNew=ccur(xGenka)+cfRoundFormatNumber(cfRoundFormatNumber(ccur(xKihon(COL_KAISHI1+1,0))/ccur(xKihon(COL_BAI,0)),2)*ccur(xRecepi(COL_SU,xIdx)),0)
									else
									'旧店舗新売価
										xGenkaNew=ccur(xGenka)+cfRoundFormatNumber(ccur(xKihon(COL_KAISHI1+2,0))/ccur(xKihon(COL_BAI,0))*ccur(xRecepi(COL_SU,xIdx)),0)
									end if
								else
									if xNewYoyaku<xKihon(COL_KAISHI2,0) then
									'新店舗旧売価
										xGenkaNew=ccur(xGenka)+cfRoundFormatNumber(cfRoundFormatNumber(ccur(xKihon(COL_KAISHI2+1,0))/ccur(xKihon(COL_BAI,0)),2)*ccur(xRecepi(COL_SU,xIdx)),0)
									else
									'新店舗新売価
										xGenkaNew=ccur(xGenka)+cfRoundFormatNumber(ccur(xKihon(COL_KAISHI2+2,0))/ccur(xKihon(COL_BAI,0))*ccur(xRecepi(COL_SU,xIdx)),0)
									end if
								end if
							end if
						case "1" '旧
							if xYoyaku<xKihon(COL_KAISHI,0) then
							'旧仕入先
								if xYoyaku<xKihon(COL_KAISHI1,0) then
								'旧店舗旧売価
									xGenka=ccur(xGenka)+cfRoundFormatNumber(cfRoundFormatNumber(ccur(xKihon(COL_KAISHI1+1,0))/ccur(xKihon(COL_BAI,0)),2)*ccur(xRecepi(COL_SU,xIdx)),0)
								else
								'旧店舗新売価
									xGenka=ccur(xGenka)+cfRoundFormatNumber(ccur(xKihon(COL_KAISHI1+2,0))/ccur(xKihon(COL_BAI,0))*ccur(xRecepi(COL_SU,xIdx)),0)
								end if
							else
								if xYoyaku<xKihon(COL_KAISHI2,0) then
								'新店舗旧売価
									xGenka=ccur(xGenka)+cfRoundFormatNumber(cfRoundFormatNumber(ccur(xKihon(COL_KAISHI2+1,0))/ccur(xKihon(COL_BAI,0)),2)*ccur(xRecepi(COL_SU,xIdx)),0)
								else
								'新店舗新売価
									xGenka=ccur(xGenka)+cfRoundFormatNumber(ccur(xKihon(COL_KAISHI2+2,0))/ccur(xKihon(COL_BAI,0))*ccur(xRecepi(COL_SU,xIdx)),0)
								end if
							end if
						case "2" '新
							if xNewYoyaku<>"9999/99/99" then
								if xNewYoyaku<xKihon(COL_KAISHI,0) then
								'旧仕入先
									if xNewYoyaku<xKihon(COL_KAISHI1,0) then
									'旧店舗旧売価
										xGenkaNew=ccur(xGenka)+cfRoundFormatNumber(cfRoundFormatNumber(ccur(xKihon(COL_KAISHI1+1,0))/ccur(xKihon(COL_BAI,0)),2)*ccur(xRecepi(COL_SU,xIdx)),0)
									else
									'旧店舗新売価
										xGenkaNew=ccur(xGenka)+cfRoundFormatNumber(ccur(xKihon(COL_KAISHI1+2,0))/ccur(xKihon(COL_BAI,0))*ccur(xRecepi(COL_SU,xIdx)),0)
									end if
								else
									if xNewYoyaku<xKihon(COL_KAISHI2,0) then
									'新店舗旧売価
										xGenkaNew=ccur(xGenka)+cfRoundFormatNumber(cfRoundFormatNumber(ccur(xKihon(COL_KAISHI2+1,0))/ccur(xKihon(COL_BAI,0)),2)*ccur(xRecepi(COL_SU,xIdx)),0)
									else
									'新店舗新売価
										xGenkaNew=ccur(xGenka)+cfRoundFormatNumber(ccur(xKihon(COL_KAISHI2+2,0))/ccur(xKihon(COL_BAI,0))*ccur(xRecepi(COL_SU,xIdx)),0)
									end if
								end if
							end if
						end select
					end if
				end select
			else
			'企業食材指定時		
				if cstr(xRecepi(COL_HAN,xIdx))="1" then
				'半製品
					select case cstr(xRecepi(COL_OLDNEW,xIdx))
					case "0" '共通
						xGenka=ccur(xGenka)+cfRoundFormatNumber(ccur(xRecepi(COL_GEN,xIdx))/ccur(xRecepi(COL_BAI,xIdx))*ccur(xRecepi(COL_SU,xIdx)),0)
						xGenkaNew=cfRoundFormatNumber(ccur(xGenkaNew)+ccur(xRecepi(COL_GEN,xIdx))/ccur(xRecepi(COL_BAI,xIdx))*ccur(xRecepi(COL_SU,xIdx)),0)
					case "1" '旧
						xGenka=ccur(xGenka)+cfRoundFormatNumber(ccur(xRecepi(COL_GEN,xIdx))/ccur(xRecepi(COL_BAI,xIdx))*ccur(xRecepi(COL_SU,xIdx)),0)
					case "2" '新
						if xNewYoyaku<>"9999/99/99" then
							xGenkaNew=cfRoundFormatNumber(ccur(xGenkaNew)+ccur(xRecepi(COL_GEN,xIdx))/ccur(xRecepi(COL_BAI,xIdx))*ccur(xRecepi(COL_SU,xIdx)),0)
						end if
					end select
				else
					select case cstr(xRecepi(COL_OLDNEW,xIdx))
					case "0" '共通
						if xYoyaku<xRecepi(COL_KAISHI,xIdx) then
						'旧仕入先
							if xYoyaku<xRecepi(COL_KAISHI1,xIdx) then
							'旧店舗旧売価
								xGenka=ccur(xGenka)+cfRoundFormatNumber(cfRoundFormatNumber(ccur(xRecepi(COL_KAISHI1+1,xIdx))/ccur(xRecepi(COL_BAI,xIdx)),2)*ccur(xRecepi(COL_SU,xIdx)),0)
							else
							'旧店舗新売価
								xGenka=ccur(xGenka)+cfRoundFormatNumber(ccur(xRecepi(COL_KAISHI1+2,xIdx))/ccur(xRecepi(COL_BAI,xIdx))*ccur(xRecepi(COL_SU,xIdx)),0)
							end if
						else
							if xYoyaku<xRecepi(COL_KAISHI2,xIdx) then
							'新店舗旧売価
								xGenka=ccur(xGenka)+cfRoundFormatNumber(cfRoundFormatNumber(ccur(xRecepi(COL_KAISHI2+1,xIdx))/ccur(xRecepi(COL_BAI,xIdx)),2)*ccur(xRecepi(COL_SU,xIdx)),0)
							else
							'新店舗新売価
								xGenka=ccur(xGenka)+cfRoundFormatNumber(ccur(xRecepi(COL_KAISHI2+2,xIdx))/ccur(xRecepi(COL_BAI,xIdx))*ccur(xRecepi(COL_SU,xIdx)),0)
							end if
						end if
						
						if xNewYoyaku<>"9999/99/99" then
							if xNewYoyaku<xRecepi(COL_KAISHI,xIdx) then
							'旧仕入先
								if xNewYoyaku<xRecepi(COL_KAISHI1,xIdx) then
								'旧店舗旧売価
									xGenkaNew=ccur(xGenka)+cfRoundFormatNumber(cfRoundFormatNumber(ccur(xRecepi(COL_KAISHI1+1,xIdx))/ccur(xRecepi(COL_BAI,xIdx)),2)*ccur(xRecepi(COL_SU,xIdx)),0)
								else
								'旧店舗新売価
									xGenkaNew=ccur(xGenka)+cfRoundFormatNumber(ccur(xRecepi(COL_KAISHI1+2,xIdx))/ccur(xRecepi(COL_BAI,xIdx))*ccur(xRecepi(COL_SU,xIdx)),0)
								end if
							else
								if xNewYoyaku<xRecepi(COL_KAISHI2,xIdx) then
								'新店舗旧売価
									xGenkaNew=ccur(xGenka)+cfRoundFormatNumber(cfRoundFormatNumber(ccur(xRecepi(COL_KAISHI2+1,xIdx))/ccur(xRecepi(COL_BAI,xIdx)),2)*ccur(xRecepi(COL_SU,xIdx)),0)
								else
								'新店舗新売価
									xGenkaNew=ccur(xGenka)+cfRoundFormatNumber(ccur(xRecepi(COL_KAISHI2+2,xIdx))/ccur(xRecepi(COL_BAI,xIdx))*ccur(xRecepi(COL_SU,xIdx)),0)
								end if
							end if
						end if
					case "1" '旧
						if xYoyaku<xRecepi(COL_KAISHI,xIdx) then
						'旧仕入先
							if xYoyaku<xRecepi(COL_KAISHI1,xIdx) then
							'旧店舗旧売価
								xGenka=ccur(xGenka)+cfRoundFormatNumber(cfRoundFormatNumber(ccur(xRecepi(COL_KAISHI1+1,xIdx))/ccur(xRecepi(COL_BAI,xIdx)),2)*ccur(xRecepi(COL_SU,xIdx)),0)
							else
							'旧店舗新売価
								xGenka=ccur(xGenka)+cfRoundFormatNumber(ccur(xRecepi(COL_KAISHI1+2,xIdx))/ccur(xRecepi(COL_BAI,xIdx))*ccur(xRecepi(COL_SU,xIdx)),0)
							end if
						else
							if xYoyaku<xRecepi(COL_KAISHI2,xIdx) then
							'新店舗旧売価
								xGenka=ccur(xGenka)+cfRoundFormatNumber(cfRoundFormatNumber(ccur(xRecepi(COL_KAISHI2+1,xIdx))/ccur(xRecepi(COL_BAI,xIdx)),2)*ccur(xRecepi(COL_SU,xIdx)),0)
							else
							'新店舗新売価
								xGenka=ccur(xGenka)+cfRoundFormatNumber(ccur(xRecepi(COL_KAISHI2+2,xIdx))/ccur(xRecepi(COL_BAI,xIdx))*ccur(xRecepi(COL_SU,xIdx)),0)
							end if
						end if
					case "2" '新
						if xNewYoyaku<>"9999/99/99" then
							if xNewYoyaku<xRecepi(COL_KAISHI,xIdx) then
							'旧仕入先
								if xNewYoyaku<xRecepi(COL_KAISHI1,xIdx) then
								'旧店舗旧売価
									xGenkaNew=ccur(xGenka)+cfRoundFormatNumber(cfRoundFormatNumber(ccur(xRecepi(COL_KAISHI1+1,xIdx))/ccur(xRecepi(COL_BAI,xIdx)),2)*ccur(xRecepi(COL_SU,xIdx)),0)
								else
								'旧店舗新売価
									xGenkaNew=ccur(xGenka)+cfRoundFormatNumber(ccur(xRecepi(COL_KAISHI1+2,xIdx))/ccur(xRecepi(COL_BAI,xIdx))*ccur(xRecepi(COL_SU,xIdx)),0)
								end if
							else
								if xNewYoyaku<xRecepi(COL_KAISHI2,xIdx) then
								'新店舗旧売価
									xGenkaNew=ccur(xGenka)+cfRoundFormatNumber(cfRoundFormatNumber(ccur(xRecepi(COL_KAISHI2+1,xIdx))/ccur(xRecepi(COL_BAI,xIdx)),2)*ccur(xRecepi(COL_SU,xIdx)),0)
								else
								'新店舗新売価
									xGenkaNew=ccur(xGenka)+cfRoundFormatNumber(ccur(xRecepi(COL_KAISHI2+2,xIdx))/ccur(xRecepi(COL_BAI,xIdx))*ccur(xRecepi(COL_SU,xIdx)),0)
								end if
							end if
						end if
					end select
				end if
			end if
			
			select case cstr(xRecepi(COL_OLDNEW,xIdx))
			case "1" '旧
				apRecipe=ccur(apRecipe)+ccur(xGenka)
			case "2" '新
				apRecipeNew=ccur(apRecipeNew)+ccur(xGenkaNew)
			end select
		next
		if apRecipe="" then 
			apRecipe=xGenka
		end if
		if apRecipeNew="" and xNewYoyaku<>"9999/99/99" then 
			apRecipeNew=xGenkaNew
		end if
	end select
	
	afGetRecipe=true
	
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
'*  更新履歴　: 2012/04/18 Rev 12.4.18 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'*            : Rev 19.9.2   No.18_015 軽減税率対応⑥売上管理 by 廣瀬
'*            : Rev 22.7.20  V2A9-293 販売チャネル別利益管理機能の作成について  by 白水       
'************************************************************************
	dim xTemp

on error resume next

	'M_企業存在チェック
	xStr ="SELECT 企業CD FROM M_企業 WHERE 企業CD = " & aglngKigyoCd 
	if cfGetSearchData(xStr,xTemp,false) <> SQL_SUCCESS then
		Response.Redirect ("../../common/errorselect.asp?errorCd=2")
		exit sub
	end if
	'M_業態存在チェック
	xStr ="SELECT 業態CD FROM M_業態 "
	xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd & " AND 業態CD = "  & agintGyotaiCd
	if cfGetSearchData(xStr,xTemp,false) <> SQL_SUCCESS then
		Response.Redirect ("../../common/errorselect.asp?errorCd=2")
		exit sub
	end if
	'M_ﾒﾆｭｰ部門存在チェック
	xStr ="SELECT ﾒﾆｭｰ部門CD FROM M_ﾒﾆｭｰ部門 "
	xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd & " AND ﾒﾆｭｰ部門CD = "  & agintBumonCd
	if cfGetSearchData(xStr,xTemp,false) <> SQL_SUCCESS then
		Response.Redirect ("../../common/errorselect.asp?errorCd=2")
		exit sub
	end if


	'SQL文作成
	xStr ="SELECT ﾒﾆｭｰ名称 FROM M_ﾒﾆｭｰ"
	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd & " AND 業態CD = " & agintGyotaiCd  & " AND ﾒﾆｭｰCD = '" & agintMenuCd & "' "

	objRS.Open xStr,objConn,3,3
	
	if err<>0 then
		Call csOutputLogTxt(err.number, "asKoushinHTML(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gmf300")
		call asDisplayMsg(9)
	else	
		if objRS.EOF then
			'データがすでに削除さている時の処理
			call asDisplayMsg(2)	
		else
    	    objConn.BeginTrans

			if agintBaikaNew = "" then agintBaikaNew = "null"
			if agintTimeNew = "" then agintTimeNew = "null"
			if aglngGenkaNew = "" then aglngGenkaNew = "null"
			if agcurGenkaRateNew = "" then agcurGenkaRateNew = "null"
			if agintBumonCdNew = "NOSELECT" or agintBumonCdNew = "" then agintBumonCdNew = "null"
			if agintABCKbnNew = "9999" or agintABCKbnNew = "" then agintABCKbnNew = "null"
			if agintZeiKbnNew = "9999" or agintZeiKbnNew = "" then agintZeiKbnNew = "null"
			if agintZeiRitsuKbnNew = "9999" or agintZeiRitsuKbnNew = "" then agintZeiRitsuKbnNew = "null"
			
        	'SQL文(M_ﾒﾆｭｰ)
			xStr = " UPDATE M_ﾒﾆｭｰ SET" & _
				   " ﾒﾆｭｰ名称 = '" & agstrMenuNm & "'" & _
				   ",ﾒﾆｭｰ部門CD = " & agintBumonCd & _
				   ",売価 = " & agintBaika & _
				   ",発注ﾘｰﾄﾞﾀｲﾑ = " & agintTime & _
				   ",原価 = " & aglngGenka & _
				   ",原価率 = " & agcurGenkaRate & _
				   ",ABC区分 = " & agintABCKbn & _
				   ",消費税区分 = " & agintZeiKbn & _
				   ",消費税率区分 = " & agintZeiRitsuKbn & _
				   ",終了日 = '" & xEndDate & "'" & _
				   ",予約日 = '" & xOldDate & "'" & _
				   ",新予約日 = '" & xNewDate & "'" & _
				   ",新ﾒﾆｭｰ名称 = '" & agstrMenuNmNew & "'" & _
				   ",新ﾒﾆｭｰ部門CD = " & agintBumonCdNew & _
				   ",新売価 = " & agintBaikaNew & _
				   ",新発注ﾘｰﾄﾞﾀｲﾑ = " & agintTimeNew & _
				   ",新原価 = " & aglngGenkaNew & _
				   ",新原価率 = " & agcurGenkaRateNew & _
				   ",新ABC区分 = " & agintABCKbnNew & _
				   ",新消費税区分 = " & agintZeiKbnNew & _
				   ",新消費税率区分 = " & agintZeiRitsuKbnNew & _
				   ",ﾕｰｻﾞID = '" & Session("LogonID") & "'" & _
				   ",更新日付 = '" & cfSetDatetime() & "'" & _
				   " WHERE 企業CD = " & aglngKigyoCd & _
				   " AND 業態CD = " & agintGyotaiCd & _
				   " AND ﾒﾆｭｰCD = '" & agintMenuCd & "' "	
			
			objConn.EXECUTE xStr,apintRecCont

			'HTML作成
			if err<>0 then
				objConn.RollbackTrans
                'ﾒｯｾｰｼﾞ表示
				Call csOutputLogTxt(err.number, "asKoushinHTML(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gmf300")
				CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				call asDisplayMsg(99)
				exit sub
			else
				CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			end if
			

        	'SQL文(M_ﾒﾆｭｰ_販売チャネル)
			xStr = " MERGE INTO M_ﾒﾆｭｰ_販売チャネル AS A " & _
                   "    USING " & _
                   "    (SELECT " & _
                   "         " & aglngKigyoCd & " AS 企業CD " & _
                   "        ," & agintGyotaiCd & " AS 業態CD " & _
                   "        ,'" & agintMenuCd & "' AS ﾒﾆｭｰCD " & _
                   "        ," & agintHanbaichCd & " AS 販売チャネルCD " & _
                   "        ," & agintHouzaidai & " AS 包材代 "  & _
                   "        ,'" & Session("LogonID") & "' AS ﾕｰｻﾞID "& _
                   "        ,'" & cfSetDatetime() & "' AS 更新日付 " & _
                   "    ) AS B " & _
                   "    ON " & _
                   "    ( " & _
                   "       A.企業CD = B.企業CD " & _
                   "       AND A.業態CD = B.業態CD " & _
                   "       AND A.ﾒﾆｭｰCD = B.ﾒﾆｭｰCD " & _
                   "    ) " & _
                   "    WHEN MATCHED THEN " & _
                   "        UPDATE SET " & _
                   "             販売チャネルCD = B.販売チャネルCD " & _
                   "            ,包材代 = B.包材代 " & _
                   "            ,ﾕｰｻﾞID = B.ﾕｰｻﾞID " & _
                   "            ,更新日付 = B.更新日付 " & _
                   "    WHEN NOT MATCHED THEN " & _
                   "        INSERT ( " & _
                   "            企業CD " & _
                   "            , 業態CD " & _
                   "            , ﾒﾆｭｰCD " & _
                   "            , 販売チャネルCD " & _
                   "            , 包材代 " & _
                   "            , ﾕｰｻﾞID " & _
                   "            , 更新日付 " & _
                   "        ) " & _
                   "        VALUES " & _
                   "        ( " & _
                   "             B.企業CD " & _
                   "            ,B.業態CD " & _
                   "            ,B.ﾒﾆｭｰCD " & _
                   "            ,B.販売チャネルCD " & _
                   "            ,B.包材代 " & _
                   "            ,B.ﾕｰｻﾞID " & _
                   "            ,B.更新日付 " & _
                   "        ); "

			objConn.EXECUTE xStr,apintRecCont
		    		
            if err<>0 then
   		        objConn.RollbackTrans
                'ﾒｯｾｰｼﾞ表示
				Call csOutputLogTxt(err.number, "asKoushinHTML(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gmf300")
				CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				call asDisplayMsg(99)
				exit sub
			else
				CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			end if
			
			if Not(afInsMenuBunrui) then
   		        objConn.RollbackTrans
                exit sub
			end if
			
			call asDisplayMsg(6)

	        objConn.CommitTrans

		end if
	end if
		
End sub
%>

<%
function afInsMenuBunrui

Dim xBunrui
Dim xIdx
Dim xBunruiKbn
Dim xKeyKbn		
on error resume next

	afInsMenuBunrui=false
	
    'Key区分=0のﾒﾆｭｰ分類を削除
    If Not afDelMenuBunrui(0) Then
        Exit Function
    End If
	
	for xBunruiKbn=1 to 2
		'ﾒﾆｭｰ分類1
		if apblnGBunrui=true then
		'業態
			if xBunruiKbn=1 then
				xBunrui = Split(apstrGBunrui1,",")
			else
				xBunrui = Split(apstrGBunrui2,",")
			end if
			xKeyKbn=0
		else
			if xBunruiKbn=1 then
			
                'Key区分=2のﾒﾆｭｰ分類を削除
                If Not afDelMenuBunrui(2) Then
                    Exit Function
                End If
				
				xBunrui = Split(apstrBunrui1,",")
			else
				xBunrui = Split(apstrBunrui2,",")
			end if
			xKeyKbn=2
		end if
					
		for xIdx=0 to ubound(xBunrui)
			if xBunrui(xIdx)<>"NOSELECT" then
				xStr = "INSERT INTO M_ﾒﾆｭｰ分類選択 ("
				xStr = xStr & " 企業CD,ﾒﾆｭｰ分類区分,ﾒﾆｭｰ分類CD,Key区分,KeyCD,ﾒﾆｭｰCD,ﾕｰｻﾞID,更新日付)"
				xStr = xStr & " VALUES ("
				xStr = xStr & aglngKigyoCd & "," & xBunruiKbn & "," & xBunrui(xIdx) & "," & xKeyKbn & "," & agintGyotaiCd & ",'" & agintMenuCd
				xStr = xStr & "','" & Session("LogonID") & "'"
				xStr = xStr & ",'" & cfSetDatetime() & "')"
					
				objConn.EXECUTE xStr,apintRecCont
					
				if err<>0 then
					Call csOutputLogTxt(err.number, "afInsMenuBunrui(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gmf300")
					CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
					call asDisplayMsg(99)
					exit function
                Else
                    Call csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,False)
				end if
					
			end if
		next
	next
		
	afInsMenuBunrui=true

end function


Function afDelMenuBunrui(ByVal vKeyKubun)
'************************************************************************
'*  関数名　　: afDelMenuBunrui() 
'*  版数　　　: 001
'*  機能概要　: [M_ﾒﾆｭｰ分類選択]の削除
'*  引数　　　: vKeyKubun : Key区分
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : Rev 17.7.6 新規作成 ( No.17_035  店舗メニューマスタ削除機能の本部利用可(s-693) ) by 藤本
'************************************************************************
on error resume next
    afDelMenuBunrui = False

	xStr = "DELETE FROM M_ﾒﾆｭｰ分類選択"
	xStr = xStr & " WHERE 企業CD=" & aglngKigyoCd
	xStr = xStr &   " AND Key区分 = " & vKeyKubun
	xStr = xStr &   " AND KeyCD=" & agintGyotaiCd
	xStr = xStr &   " AND ﾒﾆｭｰCD = '" & agintMenuCd	& "' "
			
	objConn.EXECUTE xStr,apintRecCont
	
	if err<>0 then
		Call csOutputLogTxt(err.number, "afDelMenuBunrui(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gmf300")
		CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(99)
		exit function
    Else
		Call csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,False)
	end if

    afDelMenuBunrui = True

End Function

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
'*  更新履歴　: 2012/04/18 Rev 12.4.18 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'************************************************************************
Dim xTemp

on error resume next
    objConn.BeginTrans


	'SQL文作成(M_ﾒﾆｭｰ)
	xStr ="DELETE FROM M_ﾒﾆｭｰ WHERE 企業CD = " & aglngKigyoCd & " AND 業態CD = " & agintGyotaiCd & " AND ﾒﾆｭｰCD = '" & agintMenuCd & "' "

	'データ削除
	objConn.execute xStr,apintRecCont
	
    if err<>0 then
   	    objConn.RollbackTrans
		'ﾒｯｾｰｼﾞ表示
        Call csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,False)
		Call csOutputLogTxt(err.number, "asDelHTML(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gmf300")
		call asDisplayMsg(99)
		Exit Sub
	else
		CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end if

    'SQL文作成(M_ﾒﾆｭｰ_販売チャネル)
	xStr ="DELETE FROM M_ﾒﾆｭｰ_販売チャネル WHERE 企業CD = " & aglngKigyoCd & " AND 業態CD = " & agintGyotaiCd & " AND ﾒﾆｭｰCD = '" & agintMenuCd & "' "

	'データ削除
	objConn.execute xStr,apintRecCont

	if err<>0 then
   	    objConn.RollbackTrans
        Call csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,False)
		Call csOutputLogTxt(err.number, "asDelHTML(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gmf300")
		call asDisplayMsg(99)
		Exit Sub
	Else
	    Call csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,False)
	end if
		
	'M_ﾒﾆｭｰ分類選択 削除
    If Not afDelMenuBunrui(0) Then
        objConn.RollbackTrans
        Exit Sub
    End If
	
	Call asDisplayMsg(5)
	objConn.CommitTrans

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
'*  更新履歴　: 2012/04/18 Rev 12.4.18 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'*            : Rev 19.9.2   No.18_015 軽減税率対応⑥売上管理 by 廣瀬
'*            : Rev 22.7.20  V2A9-293 販売チャネル別利益管理機能の作成について  by 白水       
'************************************************************************
	dim xTemp

on error resume next

	'M_企業存在チェック
	xStr ="SELECT 企業CD FROM M_企業 WHERE 企業CD = " & aglngKigyoCd 
	if cfGetSearchData(xStr,xTemp,false) <> SQL_SUCCESS then
		Response.Redirect ("../../common/errorselect.asp?errorCd=2")
		exit sub
	end if
	'M_業態存在チェック
	xStr ="SELECT 業態CD FROM M_業態 "
	xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd & " AND 業態CD = "  & agintGyotaiCd
	if cfGetSearchData(xStr,xTemp,false) <> SQL_SUCCESS then
		Response.Redirect ("../../common/errorselect.asp?errorCd=2")
		exit sub
	end if
	'M_ﾒﾆｭｰ部門存在チェック
	xStr ="SELECT ﾒﾆｭｰ部門CD FROM M_ﾒﾆｭｰ部門 "
	xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd & " AND ﾒﾆｭｰ部門CD = "  & agintBumonCd
	if cfGetSearchData(xStr,xTemp,false) <> SQL_SUCCESS then
		Response.Redirect ("../../common/errorselect.asp?errorCd=2")
		exit sub
	end if

	'データ重複チェック
	xStr ="SELECT ﾒﾆｭｰCD FROM M_ﾒﾆｭｰ" 
	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd & " AND 業態CD = " & agintGyotaiCd  & " AND ﾒﾆｭｰCD = '" & agintMenuCd & "' "

	objRS.Open xStr,objConn

	if err<>0 then
		Call csOutputLogTxt(err.number, "asTourokuHTML(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gmf300")
		call asDisplayMsg(9)
	else	
		if not(objRS.EOF) then
			call asDisplayMsg(3)
			exit sub
		end if
	end if
	
	objRS.Close
	if agintBaikaNew = "" then agintBaikaNew = "null"
	if agintTimeNew = "" then agintTimeNew = "null"
	if aglngGenkaNew = "" then aglngGenkaNew = "null"
	if agcurGenkaRateNew = "" then agcurGenkaRateNew = "null"
	if agintBumonCdNew = "NOSELECT" or agintBumonCdNew = "" then agintBumonCdNew = "null"
	if agintABCKbnNew = "9999" or agintABCKbnNew = "" then agintABCKbnNew = "null"
	if agintZeiKbnNew = "9999" or agintZeiKbnNew = "" then agintZeiKbnNew = "null"
	if agintZeiRitsuKbnNew = "9999" or agintZeiRitsuKbnNew = "" then agintZeiRitsuKbnNew = "null"
	
	objConn.BeginTrans

    'SQL文(M_ﾒﾆｭｰ)
	xStr =" INSERT INTO M_ﾒﾆｭｰ (企業CD,業態CD,ﾒﾆｭｰCD,ﾒﾆｭｰCDX," & _
		 " ﾒﾆｭｰ名称,ﾒﾆｭｰ部門CD,売価,発注ﾘｰﾄﾞﾀｲﾑ,原価,原価率,ABC区分,消費税区分,消費税率区分," & _
		 " 終了日,予約日,新予約日," & _
		 " 新ﾒﾆｭｰ名称,新ﾒﾆｭｰ部門CD,新売価,新発注ﾘｰﾄﾞﾀｲﾑ,新原価,新原価率,新ABC区分,新消費税区分,新消費税率区分," & _
		 " ﾕｰｻﾞID,更新日付) VALUES ( " & aglngKigyoCd & _
		 "," & agintGyotaiCd & ",'" & agintMenuCd & "','" & agintMenuCd & "'" & _
		 ",'" & agstrMenuNm & "'," & agintBumonCd & "," & agintBaika & "," & agintTime & _
		 "," & aglngGenka & "," & agcurGenkaRate & "," & agintABCKbn & "," & agintZeiKbn & "," & agintZeiRitsuKbn &_
		 ",'" & xEndDate & "','" & xOldDate & "','" & xNewDate & "'" & _
		 ",'" & agstrMenuNmNew & "'," & agintBumonCdNew & "," & agintBaikaNew & "," & agintTimeNew & _
		 "," & aglngGenkaNew & "," & agcurGenkaRateNew & "," & agintABCKbnNew & "," & agintZeiKbnNew & "," & agintZeiRitsuKbnNew &_
		 ",'" & Session("LogonID") & "'" & _
		 ",'" & cfSetDatetime() & "'" & ")"
		
	'SQL実行
	objConn.EXECUTE xStr,apintRecCont
	
	if err<>0 then
        objConn.RollbackTrans
	   'ﾒｯｾｰｼﾞ表示
		Call csOutputLogTxt(err.number, "asTourokuHTML(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gmf300")
		CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(99)
		Exit Sub
	else
		CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end if

    'SQL文作成(M_ﾒﾆｭｰ_販売チャネル)
	xStr =" INSERT INTO M_ﾒﾆｭｰ_販売チャネル (企業CD,業態CD,ﾒﾆｭｰCD,販売チャネルCD,包材代,ﾕｰｻﾞID,更新日付) VALUES ( " & _
		  aglngKigyoCd & "," & agintGyotaiCd & ",'" & agintMenuCd & "'," & agintHanbaichCd & "," & agintHouzaidai & _
		 ",'" & Session("LogonID") & "'" & _
		 ",'" & cfSetDatetime() & "'" & ")"

	'SQL実行
	objConn.EXECUTE xStr,apintRecCont

	if err<>0 then
        objConn.RollbackTrans
	    'ﾒｯｾｰｼﾞ表示
		Call csOutputLogTxt(err.number, "asTourokuHTML(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gmf300")
		CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(99)
		Exit Sub
	else
		CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end if
	
	'M_ﾒﾆｭｰ分類選択 登録
	If Not(afInsMenuBunrui) Then 
        objConn.RollbackTrans
        Exit Sub
	end if
	
	Call asDisplayMsg(4)
	objConn.CommitTrans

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
'*  更新履歴　: 2001/03/13 Ver 001 版数を001とする  by 山村
'*            : Rev 22.7.20  V2A9-293 販売チャネル別利益管理機能の作成について  by 白水       
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
	case 1
		apstrMsg = "業態コード「" & agintGyotaiCd & "」は、他のユーザによりデータが削除されています"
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
		apstrMsg = "メニュー部門マスタが登録されていません"
	case 99
		apstrMsg = "データベースエラー(管理者に問い合わせてください)"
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
				<font color="red"><strong><%=apstrMsg%></strong></font>
<%
	if apintMsgCd=3 then
%>
				<form action="meisai.asp" method="post" target="fraMeisai" id="form1" name="form1">
					<input type="hidden" name="hidPhase" value="3">
					<input type="hidden" name="txtMenuCd" value="<% = agintMenuCd %>">
					<input type="hidden" name="selGyotaiCd" value="<% = agintGyotaiCd %>">
					<input type="hidden" name="hidMenuNm" value="<% = agstrMenuNm %>">
                    <input type="hidden" name="hidHanbaichCd" value="<% = agintHanbaichCd %>">
                    <input type="hidden" name="txtHouzaidai" value="<% = agintHouzaidai %>">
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

