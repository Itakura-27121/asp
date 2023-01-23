<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************	
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../gm/common/getChannel.asp"-->
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 店舗メニューマスタの明細表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/09/13 Ver 001 版数を001とする  by 山村
'*  更新履歴　　　: 2009/05/29 Ver 9.5.29 入力チェック部バグ修正  by 大庭
'*  更新履歴　　　: 2012/04/18 Rev 12.4.18 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'*                : Rev 17.7.6   No.17_035  店舗メニューマスタ削除機能の本部利用可(s-693) by 藤本
'*                : Rev 19.9.2   No.18_015 軽減税率対応⑥売上管理 by 廣瀬
'*                : Rev 22.10.20 V2A9-439メニューマスタ（店舗メニューマスタ）の分類リストレイアウトくずれ/オーダブック作成支援のエラー改修 by大隈
'*                : Rev 23.1.20  V2A9-293 販売チャネル別利益管理機能の作成について  by 白水
'************************************************************************
Const NAME_MAXLENGTH = "50"

	Dim agintIndx 			'カウンタ
	Dim apstrSelected(3)	'選択用配列
	Dim aglngTotalData		'検索データ総数
	Dim agintResultFlg		'検索結果フラグ
	Dim agstrTenpoData()	'検索結果データ
	Dim agintTenpoCnt		'検索データ総数
	Dim agstrBumonData()	'検索結果データ
	Dim agintBumonCnt		'検索データ総数
	Dim agblnResultFlg		'検索結果
	Dim aglngKigyoCd		'企業コード
	Dim agstrHanbaichData()	        '検索結果データ(販売チャネル)
	Dim agintHanbaichTotalData		'検索データ総数(販売チャネル)

	'ﾌｨｰﾙﾄﾞ用変数
	Dim aglngTenpoCd			'店舗CD
	Dim apGyotaiCd				'業態CD
	Dim agintMenuCd				'ﾒﾆｭｰCD
	Dim agstrTenpoNm			'店舗名称
	Dim agstrMenuNm				'ﾒﾆｭｰ名称
	Dim agintBumonCd			'ﾒﾆｭｰ部門CD
	Dim agintBumonNm			'ﾒﾆｭｰ部門名称
	Dim agintBaika				'売価
	Dim aglngGenka				'原価
	Dim agcurGenkaRate			'原価率
	Dim agintHachuReadTime		'発注ﾘｰﾄﾞﾀｲﾑ
	Dim agintZeiKubn			'消費税区分
	Dim agintZeiRitsuKubn		'消費税率区分
	Dim apStrBunruiNm1			'分類区分1
	Dim apStrBunruiNm2			'分類区分2
	Dim agstrMenuNmNew			'新ﾒﾆｭｰ名称
	Dim agintBumonCdNew			'新ﾒﾆｭｰ部門CD
	Dim agintBumonNmNew			'新ﾒﾆｭｰ部門名称
	Dim agintBaikaNew			'新売価
	Dim aglngGenkaNew			'新原価
	Dim agcurGenkaRateNew		'新原価率
	Dim agintHachuReadTimeNew	'新発注ﾘｰﾄﾞﾀｲﾑ
	Dim agintZeiKubnNew			'新消費税区分
	Dim agintZeiRitsuKubnNew	'新消費税区分
	Dim apintBunruiSetteiKbnCd	'分類設定区分CD
	Dim apStrMenuBunruiCd1		'ﾒﾆｭｰ分類店舗CD1
	Dim apStrMenuBunruiCd2		'ﾒﾆｭｰ分類店舗CD2
	Dim apStrMenuBunruiCd1_Common'ﾒﾆｭｰ分類共通CD1
	Dim apStrMenuBunruiCd2_Common'ﾒﾆｭｰ分類共通CD2
	Dim apstrMenuBunruiArray1()	'選択用配列
	Dim apstrMenuBunruiArray2()	'選択用配列
	Dim apstrMenuBunruiArrayCnt1'検索データ総数
	Dim apstrMenuBunruiArrayCnt2'検索データ総数
	Dim agintHanbaichCd	    '販売チャネルCD
    Dim agintHanbaichNm         '販売チャネル名称
    Dim agintHouzaidai          '包材代
	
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
	
	Dim apintRecCont
	Dim apBunruiListValue
	Dim apLngRecipePrice'ﾚｼﾋﾟ原価
	Dim apLngRecipePriceNew'新ﾚｼﾋﾟ原価
	Dim apLngRecipePriceRitu'ﾚｼﾋﾟ原価率
	Dim apLngRecipePriceRituNew'新ﾚｼﾋﾟ原価率
	
	Dim agstrDisable		'使用可能・不可を設定
	Dim agstrVisible		'表示・非表示を設定
	Dim apintPhase			'ﾌｪｰｽﾞ
	
	Dim xIdx
	
	Dim agTimerFirst		'処理開始基点秒数（性能調査用）
	Dim agBuffer			'文字列バッファ（性能調査用）
	Const USE_TIMER = False	'性能調査有効フラグ

	call asTimerHtmlCommentStart

	'メイン
	call asMain
	call asTimerHtmlCommentEnd
	
sub asMain()
'Response.Write "★★★てすと中★★★"
'Response.End

	'セッションチェック
	if not cfSessionChk then exit sub
	asTimeCheckPoint("セッションチェック後")

	aglngKigyoCd = Session("wk_ComCD")			'企業コード
	apGyotaiCd = Request("hidGyotaiCd")			'業態CD
	'ﾌｨｰﾙﾄﾞ用変数
	aglngTenpoCd = Request("selTenpoCd")			'店舗CD
	
	agintMenuCd = Request("txtMenuCd")				'ﾒﾆｭｰCD
	agstrTenpoNm = Request("hidTenpoNm")			'店舗名称
	
	agstrMenuNm = Request("hidMenuNmOld")			'ﾒﾆｭｰ名称
	agintBumonCd = Request("selBumonCdOld")			'ﾒﾆｭｰ部門CD
	agintBumonNm = Request("hidBumonNm")			'ﾒﾆｭｰ部門名称
	agintBaika = Request("txtBaikaOld")				'売価
	aglngGenka = Request("txtGenkaOld")				'原価
	agcurGenkaRate = Request("txtGenkaRateOld")		'原価率
	agintHachureadTime = Request("txtHachuReadOld")	'発注ﾘｰﾄﾞﾀｲﾑ
	agintZeiKubn = Request("selZeiKubnOld")			'消費税区分
	agintZeiRitsuKubn = Request("radZeiRitsuKubnOld")	'消費税率区分
	apintBunruiSetteiKbnCd = Request("radKeyKubn")	'分類設定区分
	agintHanbaichCd = Request("hidHanbaichCd")	    '販売チャネルCD
    agintHanbaichNm = Request("agintHanbaichNm")	'販売チャネル名称
    agintHouzaidai = Request("txtHouzaidai")	    '包材代
	if agintHouzaidai = "" then agintHouzaidai = 0
	
	if apintBunruiSetteiKbnCd = "1" Then
		apStrMenuBunruiCd1 = Request("selBunruiList11")	'ﾒﾆｭｰ分類1
		apStrMenuBunruiCd2 = Request("selBunruiList21")	'ﾒﾆｭｰ分類2
		apStrMenuBunruiCd1_Common = "NOSELECT"	'ﾒﾆｭｰ分類1
		apStrMenuBunruiCd2_Common = "NOSELECT"	'ﾒﾆｭｰ分類2
	Else
		apStrMenuBunruiCd1 = "NOSELECT"
		apStrMenuBunruiCd2 = "NOSELECT"
		apStrMenuBunruiCd1_Common = Request("selBunruiList11")
		apStrMenuBunruiCd2_Common = Request("selBunruiList21")
	End If

	if Request("hidPhase") = 4 Then '複写作成
		if apintBunruiSetteiKbnCd = "1" Then
			apStrMenuBunruiCd1 = Request("selBunruiList11")	'ﾒﾆｭｰ分類1
			apStrMenuBunruiCd2 = Request("selBunruiList21")	'ﾒﾆｭｰ分類2
			apStrMenuBunruiCd1_Common = "NOSELECT"	'ﾒﾆｭｰ分類1
			apStrMenuBunruiCd2_Common = "NOSELECT"	'ﾒﾆｭｰ分類2
		Else
			apStrMenuBunruiCd1 = "NOSELECT"
			apStrMenuBunruiCd2 = "NOSELECT"
			apStrMenuBunruiCd1_Common = Request("selBunruiList12")
			apStrMenuBunruiCd2_Common = Request("selBunruiList22")
		End If
	End If	
	
	if Request("hidPhase") <> 4 and Request("hidPhase") <> 3 then
		agstrMenuNmNew = Request("hidMenuNmNew")			'ﾒﾆｭｰ名称
		agintBumonCdNew = Request("selBumonCdNew")			'ﾒﾆｭｰ部門CD
		agintBaikaNew = Request("txtBaikaNew")				'売価
		aglngGenkaNew = Request("txtGenkaNew")				'原価
		agcurGenkaRateNew = Request("txtGenkaRateNew")		'原価率
		agintHachureadTimeNew = Request("txtHachuReadNew")	'新発注ﾘｰﾄﾞﾀｲﾑ
		agintZeiKubnNew = Request("selZeiKubnNew")
		agintZeiRitsuKubnNew = Request("radZeiRitsuKubnNew")
		agstrStaYearNew = Request("hidStrYearNew")
		agstrStaMonthNew = Request("hidStrMonthNew")
		agstrStaDayNew = Request("hidStrDayNew")
	else
		agstrStaMonthNew = 99
		agstrStaDayNew = 99
		agintZeiKubnNew = 1
		agintZeiRitsuKubnNew = 1
	end if
	
	'データベース接続
	if cfConnectDatabase=false then
		call asDisplayMsg(99)
		exit sub
	end if
	asTimeCheckPoint("データベース接続後")

	'SQL文
	xStr = " SELECT ﾒﾆｭｰ分類CD,ﾒﾆｭｰ分類名称 FROM M_ﾒﾆｭｰ分類" & _
		   " WHERE 企業CD = " & aglngKigyoCd & _
		   " AND ﾒﾆｭｰ分類区分 = 1 " & _
		   " ORDER BY ﾒﾆｭｰ分類CD"
				   
	'検索データの取得
	agintResultFlg = cfMkArraySearchData(xStr,apstrMenuBunruiArrayCnt1,apstrMenuBunruiArray1,false)
	select case agintResultFlg
		case SQL_NG
		'DBエラー時処理
			call asDisplayMsg(9)
			exit sub
	end select	
	asTimeCheckPoint("ﾒﾆｭｰ分類１取得後")

	'SQL文
	xStr = " SELECT ﾒﾆｭｰ分類CD,ﾒﾆｭｰ分類名称 FROM M_ﾒﾆｭｰ分類" & _
		   " WHERE 企業CD = " & aglngKigyoCd & _
		   " AND ﾒﾆｭｰ分類区分 = 2 " & _
		   " ORDER BY ﾒﾆｭｰ分類CD"
				   
	'検索データの取得
	agintResultFlg = cfMkArraySearchData(xStr,apstrMenuBunruiArrayCnt2,apstrMenuBunruiArray2,false)
	select case agintResultFlg
		case SQL_NG
		'DBエラー時処理
			call asDisplayMsg(9)
			exit sub
	end select	
	asTimeCheckPoint("ﾒﾆｭｰ分類２取得後")
	
	agstrEndYear = Request("hidEndYear")
	agstrEndMonth = Request("hidEndMonth")
	agstrEndDay = Request("hidEndDay")
	agstrStaYearOld = Request("hidStrYearOld")
	agstrStaMonthOld = Request("hidStrMonthOld")
	agstrStaDayOld = Request("hidStrDayOld")
	
	If Request("hidRecipePrice") = "" Then'ﾚｼﾋﾟ原価
		apLngRecipePrice = 0
	Else
		apLngRecipePrice = Request("hidRecipePrice")
	End If
	
	If Request("hidRecipePriceNew") = "" Then'新ﾚｼﾋﾟ原価	
		apLngRecipePriceNew = 0
	Else
		apLngRecipePriceNew = Request("hidRecipePriceNew")	
	End If
	
	If Request("hidRecipePriceRitu") = "" Then'ﾚｼﾋﾟ原価率
		apLngRecipePriceRitu = 0
	Else
		apLngRecipePriceRitu = Request("hidRecipePriceRitu")
	End If
	
	If Request("hidRecipePriceRituNew") = "" Then'新ﾚｼﾋﾟ原価率
		apLngRecipePriceRituNew = 0
	Else
		apLngRecipePriceRituNew = Request("hidRecipePriceRituNew")
	End If
	
	xEndDate = agstrEndYear & "/" & agstrEndMonth & "/" & agstrEndDay
	xOldDate = agstrStaYearOld & "/" & agstrStaMonthOld & "/" & agstrStaDayOld
	xNewDate = agstrStaYearNew & "/" & agstrStaMonthNew & "/" & agstrStaDayNew
	if xEndDate = "/99/99" or xEndDate = "//" or isdate(xEndDate) = false then xEndDate = "9999/99/99"
	if xOldDate = "/99/99" or xOldDate = "//" or isdate(xOldDate) = false then xOldDate = "0000/00/00"
	if xNewDate = "/99/99" or xNewDate = "//" or isdate(xNewDate) = false then xNewDate = "9999/99/99"	'フェイズ設定
	
	apintPhase = Request("hidPhase")

	asTimeCheckPoint("サブルーチン呼び出し前")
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
	asTimeCheckPoint("サブルーチン呼び出し後")
	
	'データベース接続解除
	call cfCloseDatabase	
	asTimeCheckPoint("データベース接続解除後")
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
'*            : Rev 23.1.20  V2A9-293 販売チャネル別利益管理機能の作成について  by 白水
'************************************************************************

dim xIdx
%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
	<STYLE type="text/css">
	<!--
	.vb { visibility: visible; } /* 表示する */ 
	.hd { visibility: hidden; } /* 表示しない */ 
	-->
	</STYLE>
	</head>
<%
	call csRoundNumber
	call cfFmtPoint
%>
	<script Language="JavaScript">
	<!--
	//ブラウザの戻るﾎﾞﾀﾝの無効化
	history.forward(); 
	
	//ポップアップ・オープン
	function afOpenPopUp(){
	var xTempo;
	var xMenu;

		if(document.frmKakunin.selTenpoCd.value=="")
		{xTempo=0;}
		else{xTempo=document.frmKakunin.selTenpoCd.value;}
		
		xMenu =document.frmKakunin.txtMenuCd.value;
			
		ajOpenSetWin(xTempo, xMenu)
	}
	
	var subWin;
	
	//ポップアップ・オープンの中で呼び出し
	function ajOpenSetWin(apintTenpoCd, apintMenuCd) {
	
		 var url;
		 var option;
//		 url = '../../gm/gmfd30/meisai.asp?ShiteiType=tenmenu';//固定
//		 url = url + '&amp;TengyoCd=' + apintTenpoCd;//店舗コード
//		 url = url + '&amp;DispMenu=1';//1:店舗固定
//		 url = url + '&amp;MenuCode=' + apintMenuCd;//メニューコード
//		 url = url + '&amp;MenuKbn=2';//1:店舗,2:共通
//		 url = url + '&amp;BunruiKbn=0';//0:全て固定
//		 url = url + '&amp;HyoujiSelect=0';//0:全件固定
//		 url = url + '&amp;select1=frmKakunin.selBunruiList12';//メニュー分類1セレクトボックス名称
//		 url = url + '&amp;select2=frmKakunin.selBunruiList22';//メニュー分類2セレクトボックス名称
//		 option = 'width=550,height=400';
//		 option = option + ',toolbar=no,menubar=no,';
//		 option = option + ',status=no,location=no,resizable=yes';

//		 subWin = window.open(url,'subWin',option);
		 
		 var option;

		 option = 'width=550,height=400';
		 option = option + ',toolbar=no,menubar=no,';
		 option = option + ',status=no,location=no,resizable=yes';

		document.frmBunruiSettei.TengyoCd.value=apintTenpoCd;
		document.frmBunruiSettei.MenuCode.value=apintMenuCd;
		document.frmBunruiSettei.select1.value='frmKakunin.' + frmKakunin.selBunruiList12.name;
		document.frmBunruiSettei.select2.value='frmKakunin.' + frmKakunin.selBunruiList22.name;

		 subWin = window.open('','subWin',option);
		 window.document.frmBunruiSettei.submit();

	}
	
	//ﾎﾟｯﾌﾟｱｯﾌﾟ・ｸﾛｰｽﾞ
	function asWindowClose()
	{
		if (subWin!=null){
			subWin.close();
		}
	}
	
 function afUpdateFunction(){
	if (subWin!=null){
		if (subWin.closed == false) {
			subWin.closeFunction();
			subWin=null;
		}
	} 
 }
	
	//更新データチェック
	function ChkKakunin()
	{
		//ﾒﾆｭｰ分類ブランク(選択なし)チェック
		if(idTenpoBunrui1.style.visibility=="visible")
		{//分類設定区分・店舗のとき
			if (document.frmKakunin.selBunruiList11.value == "")
			{alert("ﾒﾆｭｰ分類を選択してください");
			document.frmKakunin.selBunruiList11.focus();
			return false;}

			if (document.frmKakunin.selBunruiList21.value == "")
			{alert("ﾒﾆｭｰ分類を選択してください");
			document.frmKakunin.selBunruiList21.focus();
			return false;}
		}else{
			//分類設定区分・共通のとき
			if (document.frmKakunin.selBunruiList12.value == "")
			{alert("ﾒﾆｭｰ分類を選択してください");
			document.frmKakunin.selBunruiList12.focus();
			return false;}
		
			if (document.frmKakunin.selBunruiList22.value == "")
			{alert("ﾒﾆｭｰ分類を選択してください");
			document.frmKakunin.selBunruiList22.focus();
			return false;}
		}
		if ((document.frmKakunin.hidStrYearOld.value==''&&document.frmKakunin.hidStrMonthOld.value==99&&document.frmKakunin.hidStrDayOld.value==99)==false){
			if ((document.frmKakunin.hidEndYear.value==''&&document.frmKakunin.hidEndMonth.value==99&&document.frmKakunin.hidEndDay.value==99)==false){
				//対象年月日（終了日,現予約日）大小比較チェック
				if (csFuncDatecompare(frmKakunin.hidStrYearOld,frmKakunin.hidStrMonthOld,frmKakunin.hidStrDayOld,frmKakunin.hidEndYear,frmKakunin.hidEndMonth,frmKakunin.hidEndDay)==false){
					alert("終了日は現ﾒﾆｭｰの予約日以降に設定して下さい");
					return false;
				}
			}
		}

		if ((document.frmKakunin.hidStrYearNew.value==''&&document.frmKakunin.hidStrMonthNew.value==99&&document.frmKakunin.hidStrDayNew.value==99)==false){
			if ((document.frmKakunin.hidEndYear.value==''&&document.frmKakunin.hidEndMonth.value==99&&document.frmKakunin.hidEndDay.value==99)==false){
				//対象年月日（終了日,新予約日）大小比較チェック
				if (csFuncDatecompare(frmKakunin.hidStrYearNew,frmKakunin.hidStrMonthNew,frmKakunin.hidStrDayNew,frmKakunin.hidEndYear,frmKakunin.hidEndMonth,frmKakunin.hidEndDay)==false){
					alert("終了日は新ﾒﾆｭｰの予約日以降に設定して下さい");
					return false;
				}
			}
		}
		//ﾒﾆｭｰ名称ブランクチェック
		<% csIsBlank "document.frmKakunin.hidMenuNmOld","ﾒﾆｭｰ名称" %>
		//ﾒﾆｭｰ名称文字数チェック
		<% csChkLength "document.frmKakunin.hidMenuNmOld",NAME_MAXLENGTH %>
		//発注ﾘｰﾄﾞﾀｲﾑ数値チェック
		if (csFuncIsCode(document.frmKakunin.txtHachuReadOld,0)==false){return false};
		//発注ﾘｰﾄﾞﾀｲﾑ・ブランクチェック
		<% csIsBlank "document.frmKakunin.txtHachuReadOld","発注ﾘｰﾄﾞﾀｲﾑ" %>
		//売価ブランクチェック
		<% csIsBlank "document.frmKakunin.txtBaikaOld","売価" %>
		//売価数値チェック
		if (csFuncIsCode(document.frmKakunin.txtBaikaOld,0)==false){return false};					
		//ﾒﾆｭｰ部門ブランクチェック
		<% csIsBlank "document.frmKakunin.selBumonCdOld","ﾒﾆｭｰ部門名称" %>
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
			 &&document.frmKakunin.txtGenkaNew.value==''&&document.frmKakunin.txtGenkaRateNew.value=='')==false){			                                            //税区分をﾁｪｯｸ対象からはずす20090529
//			 &&document.frmKakunin.txtGenkaNew.value==''&&document.frmKakunin.txtGenkaRateNew.value==''&&document.frmKakunin.selZeiKubnNew.value=='1')==false){			//新開始年を全角から半角へ変換


			
					
			if ((document.frmKakunin.hidStrYearNew.value==''&&document.frmKakunin.hidStrMonthNew.value==99&&document.frmKakunin.hidStrDayNew.value==99)==true){
				alert("新予約日を設定して下さい")
				document.frmKakunin.hidStrYearNew.focus();
				return false;
			}
			<% csToHankaku "document.frmKakunin.hidStrYearNew" %>
			//新開始年数値チェック
			<% csIsCode "document.frmKakunin.hidStrYearNew" %>
			//新開始日チェック
			<% csChkDate "document.frmKakunin.hidStrYearNew","document.frmKakunin.hidStrMonthNew","document.frmKakunin.hidStrDayNew"%>
			//予約日はシステム+180日以降エラー
			if (afNengetuChk(document.frmKakunin.hidStrYearNew.value,document.frmKakunin.hidStrMonthNew.value,document.frmKakunin.hidStrDayNew.value)==false){
				document.frmKakunin.hidStrYearNew.focus();
				return false;
			}
			if ((document.frmKakunin.hidStrYearOld.value==''&&document.frmKakunin.hidStrMonthOld.value==99&&document.frmKakunin.hidStrDayOld.value==99)==false){
				//対象年月日（現予約日,新予約日）大小比較チェック
				if (csFuncDatecompare(frmKakunin.hidStrYearOld,frmKakunin.hidStrMonthOld,frmKakunin.hidStrDayOld,frmKakunin.hidStrYearNew,frmKakunin.hidStrMonthNew,frmKakunin.hidStrDayNew)==false){
					alert("新ﾒﾆｭｰの予約日は現ﾒﾆｭｰの予約日以降に設定して下さい");
					return false;
				}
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
			//発注ﾘｰﾄﾞﾀｲﾑ・ブランクチェック
			<% csIsBlank "document.frmKakunin.txtHachuReadNew","発注ﾘｰﾄﾞﾀｲﾑ" %>
			//発注ﾘｰﾄﾞﾀｲﾑ数値チェック
			if (csFuncIsCode(document.frmKakunin.txtHachuReadNew,0)==false){return false};
			//新売価数値チェック
			if (csFuncIsCode(document.frmKakunin.txtBaikaNew,0)==false){return false};					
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
		<% csToHankaku "document.frmKakunin.txtHachuReadOld" %>
		<% csToHankaku "document.frmKakunin.txtBaikaOld" %>
		<% csToHankaku "document.frmKakunin.txtGenkaRateOld" %>
		<% csToHankaku "document.frmKakunin.txtGenkaNew" %>
		<% csToHankaku "document.frmKakunin.txtHachuReadNew" %>
		<% csToHankaku "document.frmKakunin.txtBaikaNew" %>
		<% csToHankaku "document.frmKakunin.txtGenkaRateNew" %>
        <% csToHankaku "document.frmKakunin.txtHouzaidai" %>
        }
	
	//新規登録＆複写登録データチェック
	function ChkShinki()
	{
		//ﾒﾆｭｰ分類ブランク(選択なし)チェック
		if(idTenpoBunrui1.style.visibility=="visible")
		{//分類設定区分・店舗のとき
			if (document.frmKakunin.selBunruiList11.value == "")
			{alert("ﾒﾆｭｰ分類を選択してください");
			document.frmKakunin.selBunruiList11.focus();
			return false;}

			if (document.frmKakunin.selBunruiList21.value == "")
			{alert("ﾒﾆｭｰ分類を選択してください");
			document.frmKakunin.selBunruiList21.focus();
			return false;}
		}else{	
			//分類設定区分・共通のとき
			if (document.frmKakunin.selBunruiList12.value == "")
			{alert("ﾒﾆｭｰ分類を選択してください");
			document.frmKakunin.selBunruiList12.focus();
			return false;}
		
			if (document.frmKakunin.selBunruiList22.value == "")
			{alert("ﾒﾆｭｰ分類を選択してください");
			document.frmKakunin.selBunruiList22.focus();
			return false;}}
					
		//ﾒﾆｭｰCDチェック
		<% csChkMenuCd "document.frmKakunin.txtMenuCd","ﾒﾆｭｰｺｰﾄﾞ" %>
		if (document.frmKakunin.txtMenuCd.value == 0){
			alert("メニューコードに0のみは登録できません。");
			document.frmKakunin.txtMenuCd.focus();
			return false;
		}
		
		if (ChkKakunin()==false){return false}
		
		if ((document.frmKakunin.hidStrYearOld.value==''&&document.frmKakunin.hidStrMonthOld.value==99&&document.frmKakunin.hidStrDayOld.value==99)==false){
			if ((document.frmKakunin.hidEndYear.value==''&&document.frmKakunin.hidEndMonth.value==99&&document.frmKakunin.hidEndDay.value==99)==false){
				//対象年月日（終了日,現予約日）大小比較チェック
				if (csFuncDatecompare(frmKakunin.hidStrYearOld,frmKakunin.hidStrMonthOld,frmKakunin.hidStrDayOld,frmKakunin.hidEndYear,frmKakunin.hidEndMonth,frmKakunin.hidEndDay)==false){
					alert("終了日は現ﾒﾆｭｰの予約日以降に設定して下さい");
					return false;
				}
			}
		}
		return true;
	}
	
	<%call csFuncIsCode%>
	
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
	
	//日付大小ﾁｪｯｸ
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
			apNumber=frmKakunin.txtBaikaOld.value*frmKakunin.txtGenkaRateOld.value;
				frmKakunin.txtGenkaOld.value=csRoundNumber(apNumber,1,1)/100;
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
					apNumber=frmKakunin.txtBaikaNew.value*frmKakunin.txtGenkaRateNew.value;
				frmKakunin.txtGenkaNew.value=csRoundNumber(apNumber,1,1)/100;
				if (frmKakunin.txtGenkaNew.value=="NaN"){
					frmKakunin.txtGenkaNew.value=0;}}}
}
	
	function afRecipeKeisan()
	{
		var apNumber

		//原価率計算
		if (document.frmKakunin.txtBaikaOld.value!="" && Number(document.frmKakunin.txtBaikaOld.value)!=0){
			if(document.frmKakunin.hidRecipePrice.value!="" && Number(document.frmKakunin.hidRecipePrice.value)!=0){
				apNumber=frmKakunin.hidRecipePrice.value/frmKakunin.txtBaikaOld.value*100*100;
				idRecipePriceRitu.innerText=csRoundNumber(apNumber,1,1)/100;
				frmKakunin.hidRecipePriceRitu.value=csRoundNumber(apNumber,1,1)/100;
				idRecipePriceRitu.innerText=cfFmtPoint(idRecipePriceRitu.innerText,2);
				document.frmKakunin.btnRecipOld.disabled=false;//ボタンを使用可
				
			}else{
				document.frmKakunin.btnRecipOld.disabled=true;//ボタンを使用不可
				idRecipePrice.style.visibility = "hidden";//原価非表示
				idRecipePriceRitu.style.visibility = "hidden";//原価率非表示
			}
			if (idRecipePriceRitu.innerText=="NaN"){
				idRecipePriceRitu.innerText=0.00;}
		}
	}	
	
	function afRecipeKeisanNew()
	{
		var apNumber
		//原価率計算
		if ( document.frmKakunin.txtBaikaNew.value!="" && Number(document.frmKakunin.txtBaikaNew.value)!=0){
			if(document.frmKakunin.hidRecipePriceNew.value!="" && Number(document.frmKakunin.hidRecipePriceNew.value)!=0){
				apNumber=frmKakunin.hidRecipePriceNew.value/document.frmKakunin.txtBaikaNew.value*100*100;
				idRecipePriceRituNew.innerText=csRoundNumber(apNumber,1,1)/100;
				frmKakunin.hidRecipePriceRituNew.value=csRoundNumber(apNumber,1,1)/100;
				idRecipePriceRituNew.innerText=cfFmtPoint(idRecipePriceRituNew.innerText,2);
				document.frmKakunin.btnRecipNew.disabled=false;//ボタンを使用可

			}else{
				document.frmKakunin.btnRecipNew.disabled=true;//ボタンを使用不可
				idRecipePriceNew.style.visibility = "hidden";//原価非表示
				idRecipePriceRituNew.style.visibility = "hidden";//原価率非表示
			}
			
			if (idRecipePriceRituNew.innerText=="NaN"){
				idRecipePriceRituNew.innerText=0.00;}
		}else{
			document.frmKakunin.btnRecipNew.disabled=true;//ボタンを使用不可
			idRecipePriceNew.style.visibility = "hidden";//原価非表示
			idRecipePriceRituNew.style.visibility = "hidden";//原価率非表示
		}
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
		divHachu.innerHTML=Inner;
		divBaika.innerHTML=Inner;
		divGenkaNM.innerHTML=Inner;
		divGenkaRate.innerHTML=Inner;
		return true;
	}
	
	function ajMenuKbn()//店舗・共通ボタン時
	{
		if (frmKakunin.radKeyKubn[1].checked==true){
		idTenpoBunrui1.style.visibility="collapse";
		idTenpoBunrui1.style.display="none";
		idTenpoBunrui2.style.visibility="collapse";
		idTenpoBunrui2.style.display="none";	
		idKyoutuBunrui1.style.visibility="visible";	
		idKyoutuBunrui1.style.display="";
		idKyoutuBunrui2.style.visibility="visible";	
		idKyoutuBunrui2.style.display="";
		document.frmKakunin.btnKakunin1.disabled=false;
		document.frmKakunin.btnKakunin2.disabled=false;
		
		}
		else{
		idTenpoBunrui1.style.visibility="visible";
		idTenpoBunrui1.style.display="";
		idTenpoBunrui2.style.visibility="visible";		
		idTenpoBunrui2.style.display="";		
		idKyoutuBunrui1.style.visibility="collapse";
		idKyoutuBunrui1.style.display="none";
		idKyoutuBunrui2.style.visibility="collapse";
		idKyoutuBunrui2.style.display="none";
		document.frmKakunin.btnKakunin1.disabled=true;
		document.frmKakunin.btnKakunin2.disabled=true;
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
'*            : Rev 17.7.6 No.17_035  店舗メニューマスタ削除機能の本部利用可(s-693) by 藤本
'*            : Rev 19.9.2   No.18_015 軽減税率対応⑥売上管理 by 廣瀬
'*            : Rev 23.1.20  V2A9-293 販売チャネル別利益管理機能の作成について  by 白水
'************************************************************************
Dim xTemp
on error resume next
	
	'M_店舗存在チェック
	xStr ="SELECT 店舗CD FROM M_店舗 "
	xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = " & aglngTenpoCd
	
	objRS.Open xStr,objConn
	asTimeCheckPoint("M_店舗存在チェック後")

	if err<>0 then
		asHTMLComment(xStr)
		call asDisplayMsg(9901)
		objRS.close
		exit sub
	else
		if objRS.EOF then
			call asDisplayMsg(1)
			objRS.close
			exit sub
		end if
	end if
	objRS.close

	'SQL文作成
	xStr ="SELECT M_店舗.店舗CD, M_店舗.店舗名称,ﾒﾆｭｰCD," 
	xStr = xStr & "ﾒﾆｭｰ名称,ﾒﾆｭｰ部門CD,売価,原価,原価率,発注ﾘｰﾄﾞﾀｲﾑ,消費税区分,消費税率区分,"
	xStr = xStr & "終了日,予約日,新予約日,ISNULL(M_店舗ﾒﾆｭｰ.販売チャネルCD ,0) AS 販売チャネルCD,ISNULL(M_店舗ﾒﾆｭｰ.包材代, 0) AS 包材代,"
	xStr = xStr & "新ﾒﾆｭｰ名称,"
	xStr = xStr & "CASE WHEN 新ﾒﾆｭｰ部門CD IS NULL THEN 9999999999 ELSE 新ﾒﾆｭｰ部門CD END as 新ﾒﾆｭｰ部門CD,"
	xStr = xStr & "CASE WHEN 新売価 IS NULL THEN 9999999999 ELSE 新売価 END as 新売価,"
	xStr = xStr & "CASE WHEN 新原価 IS NULL THEN 9999999999 ELSE 新原価 END as 新原価,"
	xStr = xStr & "CASE WHEN 新原価率 IS NULL THEN 9999999999 ELSE 新原価率 END as 新原価率, "
'	xStr = xStr & "CASE WHEN 新発注ﾘｰﾄﾞﾀｲﾑ IS NULL THEN 0 ELSE 新発注ﾘｰﾄﾞﾀｲﾑ END as 新発注ﾘｰﾄﾞﾀｲﾑ, "
'	xStr = xStr & "CASE WHEN 新消費税区分 IS NULL THEN 9 ELSE 新消費税区分 END as 新消費税区分 "
'	xStr = xStr & "CASE WHEN 新消費税率区分 IS NULL THEN 9 ELSE 新消費税率区分 END as 新消費税率区分 "	
	xStr = xStr & "CASE WHEN 新予約日 = '9999/99/99' THEN 9999999999 ELSE 新発注ﾘｰﾄﾞﾀｲﾑ END as 新発注ﾘｰﾄﾞﾀｲﾑ, "
	xStr = xStr & "isnull(新消費税区分,1) as 新消費税区分, "	
	xStr = xStr & "isnull(新消費税率区分,1) as 新消費税率区分 "	
	xStr = xStr & "FROM VM_店舗ﾒﾆｭｰ_項目追加 AS M_店舗ﾒﾆｭｰ,M_店舗 "
	xStr = xStr & "WHERE M_店舗ﾒﾆｭｰ.店舗CD = M_店舗.店舗CD AND M_店舗ﾒﾆｭｰ.企業CD = M_店舗.企業CD " 
	xStr = xStr & "AND M_店舗ﾒﾆｭｰ.企業CD = " & aglngKigyoCd & " AND M_店舗ﾒﾆｭｰ.店舗CD = " & aglngTenpoCd  & " AND M_店舗ﾒﾆｭｰ.ﾒﾆｭｰCD = '" & agintMenuCd & "' "

	objRS.Open xStr,objConn
	asTimeCheckPoint("店舗情報取得後")

	if err<>0 then
		asHTMLComment(xStr)
		call asDisplayMsg(9902)
		objRS.close
		exit sub
	else
		if objRS.EOF then
			call asDisplayMsg(2)
			objRS.close
			exit sub
		else
			agstrTenpoNm = objRS("店舗名称")
			aglngTenpoCd = objRS("店舗CD") 
			agintMenuCd = objRS("ﾒﾆｭｰCD")
			agstrMenuNm = objRS("ﾒﾆｭｰ名称")
			agintBumonCd = objRS("ﾒﾆｭｰ部門CD")
			agintBaika = objRS("売価")
			aglngGenka = objRS("原価")			'原価
			agcurGenkaRate = objRS("原価率")	'原価率
			agintHachuReadTime = objRS("発注ﾘｰﾄﾞﾀｲﾑ")'発注ﾘｰﾄﾞﾀｲﾑ
			agintZeiKubn = objRS("消費税区分")		'消費税区分
			agintZeiRitsuKubn = objRS("消費税率区分")	'消費税率区分
			agintHanbaichCd = objRS("販売チャネルCD")
            agintHouzaidai = objRS("包材代")	
			
			agstrMenuNmNew = objRS("新ﾒﾆｭｰ名称")
			agintBumonCdNew = objRS("新ﾒﾆｭｰ部門CD")
			if ccur(agintBumonCdNew) = 9999999999 then agintBumonCdNew = "NOSELECT"
			agintBaikaNew = objRS("新売価")
			if ccur(agintBaikaNew) = 9999999999 then agintBaikaNew = ""
			aglngGenkaNew = objRS("新原価")			'原価
			if ccur(aglngGenkaNew) = 9999999999 then aglngGenkaNew = ""
			agcurGenkaRateNew = objRS("新原価率")		'原価率
			if ccur(agcurGenkaRateNew) = 9999999999 then agcurGenkaRateNew = ""
			agintHachuReadTimeNew = objRS("新発注ﾘｰﾄﾞﾀｲﾑ")'新発注ﾘｰﾄﾞﾀｲﾑ
			if ccur(agintHachuReadTimeNew) = 9999999999 then agintHachuReadTimeNew = ""
			agintZeiKubnNew = objRS("新消費税区分")		'新消費税区分
			if ccur(agintZeiKubnNew) = 9 then agintZeiKubnNew = ""
			agintZeiRitsuKubnNew = objRS("新消費税率区分")		'新消費税率区分
			if ccur(agintZeiRitsuKubnNew) = 9 then agintZeiRitsuKubnNew = ""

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
			
			xStr = " SELECT 業態CD FROM M_店舗" & _
				   " WHERE 企業CD = " & aglngKigyoCd & _
				   " AND 店舗CD = " & aglngTenpoCd
			
			Select Case cfGetSearchData(xStr,apGyotaiCd,false)
			case SQL_NG
				asHTMLComment(xStr)
				call asDisplayMsg(9903)
				exit sub
			case SQL_DATA_NONE
				call asDisplayMsg(1)
				exit sub
			end select	
			asTimeCheckPoint("業態コード取得後")

			Call asGetListDate()
			asTimeCheckPoint("Call asGetListDate()後")
			'ﾚｼﾋﾟ原価取得
			Call asGetRecipePrice
			asTimeCheckPoint("Call asGetRecipePrice後")
			
			call asMeisaiHTML
		end if
	end if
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
'*  更新履歴　: 2001/01/10 Ver 001 版数を001とする  by 山村
'*　　　　　　: 2001/02/28 Ver 002 複写登録ﾎﾞﾀﾝ追加 by 山村
'*　　　　　　: 2002/01/11 Rev 1.1.1 店舗メニュー部門が存在しないときのバグ修正
'*            : Rev 17.7.6 No.17_035  店舗メニューマスタ削除機能の本部利用可(s-693) by 藤本
'*            : Rev 23.1.20  V2A9-293 販売チャネル別利益管理機能の作成について  by 白水
'************************************************************************
	
	agstrDisable = ""
	agstrVisible = "class='vb'"
	
'***** Rev 1.1.1 Begin 2002/01/11 By J.Y 「Left Join → Inner Join」
	xStr = "SELECT ﾒﾆｭｰ部門CD," & _
		   "ﾒﾆｭｰ部門名称,店舗CD " & _
		   "FROM M_店舗ﾒﾆｭｰ部門 " & _
		   "WHERE 企業CD = " & aglngKigyoCd & _
		   " AND 店舗CD = " & aglngTenpoCd & _
		   " ORDER BY 店舗CD,ﾒﾆｭｰ部門CD"
'***** Rev 1.1.1 End

	'検索データの取得
	agblnResultFlg = cfMkArraySearchData(xStr,agintBumonCnt,agstrBumonData,false)
		
	select case agblnResultFlg
'	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
'		call asDisplayMsg(7)
'		exit sub
	case SQL_NG
	'Dbエラー時処理
		asHTMLComment(xStr)
		call asDisplayMsg(9904)
		exit sub
	end select

    'M_販売チャネル　データ取得
    if cfGetHanbaichData(aglngKigyoCd,agintHanbaichTotalData,agstrHanbaichData) = false then
    exit sub
    end if

	'HTML作成
	call asHTML_HEADDER

%>
<body onLoad="frmKakunin.hidMenuNmOld.focus();setImage();ajMenuKbn();afRecipeKeisan();afRecipeKeisanNew();">
	<table BORDER="0" CELLSPACING="1" CELLPADDING="1" align="center" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center">
		<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
			<input type="hidden" name="hidPhase">
			<table WIDTH="570px" HEIGHT="20px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
			<tr>
				<td width=18% bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">店舗コード</font></td>
				<td  noWrap colspan="2" HEIGHT="19px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = aglngTenpoCd %></label>
					<input type="hidden" name="selTenpoCd" value="<% = aglngTenpoCd %>"></td></tr>
			<tr>
				<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">店舗名称</font></td>
				<td noWrap colspan="2" HEIGHT="19px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = agstrTenpoNm %></label>
					<input type="hidden" name="hidTenpoNm" value="<% = agstrTenpoNm %>"></td></tr>
			<tr>
				<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ﾒﾆｭｰｺｰﾄﾞ</font></td>
				<td noWrap colspan="2" HEIGHT="19px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = agintMenuCd %></label>
					<input type="hidden" name="txtMenuCd" value="<% = agintMenuCd %>"></td></tr>
<%
				call asCommonHTML()
%>			
			<!--<P>--><FONT size="1"><BR>
			<table align="center" border="0" cellPadding="1" cellSpacing="1" width="370px" HEIGHT="26px">
				<td align="center">
					<input type="button" value="更新" name="btnKoushin" style="HEIGHT: 25px; WIDTH: 110px"  
					id="button1" name="btnKoushin" onclick="afUpdateFunction();
                                                            frmKakunin.hidHanbaichCd.value=frmKakunin.selHanbaichCd.value;
                                                            frmKakunin.hidHanbaichNm.value=frmKakunin.selHanbaichCd[frmKakunin.selHanbaichCd.selectedIndex].text;
                                                            frmKakunin.hidPhase.value=9;afSendNm();if (ChkKakunin()){frmKakunin.submit();}"></td>
				<td align="center">
					<input type="button" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="resReset" onclick="reset();setImage();"></td>
				<td align="center">
					<input type="button" value="削除" style="HEIGHT: 25px; WIDTH: 110px" 
					onclick="frmKakunin.hidPhase.value=7;
                             frmKakunin.hidHanbaichCd.value=frmKakunin.selHanbaichCd.value;
                             frmKakunin.hidHanbaichNm.value=frmKakunin.selHanbaichCd[frmKakunin.selHanbaichCd.selectedIndex].text;
                             afSendNm();frmKakunin.submit();" 
					id="button2" name="btnDelete" ></td>
				<td align="center">
					<input type="button" value="複写登録" style="HEIGHT: 25px; WIDTH: 110px" 
					onclick="afUpdateFunction();
                             frmKakunin.hidHanbaichCd.value=frmKakunin.selHanbaichCd.value;
                             frmKakunin.hidHanbaichNm.value=frmKakunin.selHanbaichCd[frmKakunin.selHanbaichCd.selectedIndex].text;
                             frmKakunin.action='meisai.asp';frmKakunin.hidPhase.value=4;frmKakunin.submit();" id="button2" name="btnCopyAdd"></td></tr>
			</table>
		</form>
		<form action="command.asp" method="post" name="frmCommand" target="fraCommand" onsubmit="return false">
			<input type="hidden" name="hidCommandPhase">
			<input type="hidden" name="selHyoujiKensuList">
		</form>
		<form action="../../gm/gmfd30/meisai.asp" method="post" name="frmBunruiSettei" target="subWin" onsubmit="return false">
			<input type="hidden" name="ShiteiType" value="tenmenu">
			<input type="hidden" name="TengyoCd">
			<input type="hidden" name="DispMenu" value="1">
			<input type="hidden" name="MenuCode">
			<input type="hidden" name="MenuKbn" value="2">
			<input type="hidden" name="BunruiKbn" value="0">
			<input type="hidden" name="HyoujiSelect" value="0">
			<input type="hidden" name="select1">
			<input type="hidden" name="select2">
		</form>
		</td></tr>
	</table>
</body>
</html>
<%
End sub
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
'*  更新履歴　: 2012/04/18 Rev 12.4.18 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'*            : Rev 23.1.20  V2A9-293 販売チャネル別利益管理機能の作成について  by 白水
'************************************************************************
'HTML作成

	agstrDisable = "disabled"
	agstrVisible = "class='hd'"
	
	if apintPhase = 2 Then'初期値
		apintBunruiSetteiKbnCd = "1"
		apStrMenuBunruiCd1 = "NOSELECT"
		apStrMenuBunruiCd2 = "NOSELECT"
		apStrMenuBunruiCd1_Common = "NOSELECT"
		apStrMenuBunruiCd2_Common = "NOSELECT"
		agintZeiKubn = 1
		agintZeiKubnNew = 1
	End If
	
	'M_店舗検索
	'SQL文
	xStr = "SELECT 店舗CD,店舗名称 FROM M_店舗 " & _
		   "WHERE 企業CD = " & aglngKigyoCd & " AND 店舗区分 = 0 " & _
		   "ORDER BY 店舗CD"

	'検索データの取得
	agblnResultFlg = cfMkArraySearchData(xStr,agintTenpoCnt,agstrTenpoData,false)
		
	select case agblnResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asDisplayMsg(1)
		exit sub
	case SQL_NG
	'Dbエラー時処理
		asHTMLComment(xStr)
		call asDisplayMsg(9905)
		exit sub
	end select
	
	'M_ﾒﾆｭｰ部門
	xStr = "SELECT ﾒﾆｭｰ部門CD," & _
		   "ﾒﾆｭｰ部門名称,M_店舗.店舗CD " & _
		   "FROM M_店舗ﾒﾆｭｰ部門 LEFT JOIN M_店舗 ON " & _
		   "M_店舗.企業CD=M_店舗ﾒﾆｭｰ部門.企業CD AND M_店舗.店舗CD = M_店舗ﾒﾆｭｰ部門.店舗CD " & _
		   "WHERE M_店舗ﾒﾆｭｰ部門.企業CD = " & aglngKigyoCd & " AND 店舗区分 = 0 " & _
		   "ORDER BY M_店舗ﾒﾆｭｰ部門.店舗CD,ﾒﾆｭｰ部門CD"

	'検索データの取得
	agblnResultFlg = cfMkArraySearchData(xStr,agintBumonCnt,agstrBumonData,false)

	select case agblnResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asDisplayMsg(7)
		exit sub
	case SQL_NG
	'Dbエラー時処理
		asHTMLComment(xStr)
		call asDisplayMsg(9906)
		exit sub
	end select
	
    'M_販売チャネル　データ取得
    if cfGetHanbaichData(aglngKigyoCd,agintHanbaichTotalData,agstrHanbaichData) = false then
    exit sub
    end if

	'HTML作成
	call asHTML_HEADDER
	
	cgstrSecondValueNm	= "valMenuBumon"							'ﾒﾆｭｰ部門リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtMenuBumon"								'ﾒﾆｭｰ部門リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntMenuBumon"							'ﾒﾆｭｰ部門リスト組織上位毎カウント JAVA格納配列名
	call csMoveArray(agstrTenpoData,cgintFirst)						'配列セット(店舗)
	call csMoveArray(agstrBumonData,cgintSecond)					'配列セット(ﾒﾆｭｰ部門)
	call csMakeSecondArray(agblnResultFlg,agintTenpoCnt,0,2,0,1)	'Java配列セット
	call csChgSecondListValue	
	

%>
	<body OnLoad="frmKakunin.selTenpoCd.focus();ajMenuKbn();setImage();
				csChgSecondListValue(frmKakunin.selBumonCdOld,frmKakunin.selTenpoCd.selectedIndex,'<%=agintBumonCd%>',false,false,valMenuBumon,txtMenuBumon,cntMenuBumon);
				csChgSecondListValue(frmKakunin.selBumonCdNew,frmKakunin.selTenpoCd.selectedIndex,'<%=agintBumonCdNew%>',false,true,valMenuBumon,txtMenuBumon,cntMenuBumon);"
				onunload="asWindowClose();">
		<table BORDER="0" CELLSPACING="1" CELLPADDING="1" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
			<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
				<input type="hidden" name="hidPhase">
				<table WIDTH="570px" HEIGHT="19px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
				<tr HEIGHT="19px">
					<td width="16%" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">店舗名称</font></td>
					<td colspan="2" HEIGHT="19px" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<select size="1" id="List" name="selTenpoCd" style="WIDTH:215px" 
						onchange="csChgSecondListValue(frmKakunin.selBumonCdOld,frmKakunin.selTenpoCd.selectedIndex,'<%=agintBumonCd%>',false,false,valMenuBumon,txtMenuBumon,cntMenuBumon);
								  csChgSecondListValue(frmKakunin.selBumonCdNew,frmKakunin.selTenpoCd.selectedIndex,'<%=agintBumonCdNew%>',false,true,valMenuBumon,txtMenuBumon,cntMenuBumon);">
					<%
					call csMakeList(agstrTenpoData,0,1,aglngTenpoCd,false,agintTenpoCnt)
					%>
						</select>
						<input type="hidden" name="hidTenpoNm" value="<%= agstrTenpoNm %>"></td>
				<tr HEIGHT="19px">
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ﾒﾆｭｰｺｰﾄﾞ</font></td>
					<td colspan="2" HEIGHT="19px" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="txtMenuCd" style="text-align:right" value="<%=agintMenuCd%>" style="HEIGHT: 22px; WIDTH: 110px" maxlength="14">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr> 
					<%
					call asCommonHTML()
					%>			
				<!--<P>--><FONT size="1"><BR>
				<table align="center" border="0" cellPadding="1" cellSpacing="1" width="350px" HEIGHT="26px">
				<tr>
					<td NOWRAP align="center">
						<input type="button" value="登録" style="HEIGHT: 25px; WIDTH: 110px" 
						onclick="frmKakunin.hidPhase.value=8;
                                 frmKakunin.hidHanbaichCd.value=frmKakunin.selHanbaichCd.value;
                                 frmKakunin.hidHanbaichNm.value=frmKakunin.selHanbaichCd[frmKakunin.selHanbaichCd.selectedIndex].text;
                                 frmKakunin.hidTenpoNm.value=frmKakunin.selTenpoCd[frmKakunin.selTenpoCd.selectedIndex].text;
							     afSendNm();if (ChkShinki()){frmKakunin.submit();}" id="button1" name="btnTouroku"></td>
					<td NOWRAP align="center">
						<input type="button" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1" 
						onclick="reset();setImage();
							     csChgSecondListValue(frmKakunin.selBumonCdOld,frmKakunin.selTenpoCd.selectedIndex,
								 '<%=agintBumonCd%>',false,false,valMenuBumon,txtMenuBumon,cntMenuBumon);
								 csChgSecondListValue(frmKakunin.selBumonCdNew,frmKakunin.selTenpoCd.selectedIndex,
								 '<%=agintBumonCdNew%>',false,true,valMenuBumon,txtMenuBumon,cntMenuBumon);"></td></tr>
				</table>
				<input type="hidden" name="hidVisible" value="<%=agstrVisible%>">
			</form>
			<form action="command.asp" method="post" name="frmCommand" target="fraCommand" onsubmit="return false">
				<input type="hidden" name="hidCommandPhase">
				<input type="hidden" name="selHyoujiKensuList">
			</form>
			<form action="../../gm/gmfd30/meisai.asp" method="post" name="frmBunruiSettei" target="subWin" onsubmit="return false">
				<input type="hidden" name="ShiteiType" value="tenmenu">
				<input type="hidden" name="TengyoCd">
				<input type="hidden" name="DispMenu" value="1">
				<input type="hidden" name="MenuCode">
				<input type="hidden" name="MenuKbn" value="2">
				<input type="hidden" name="BunruiKbn" value="0">
				<input type="hidden" name="HyoujiSelect" value="0">
				<input type="hidden" name="select1">
				<input type="hidden" name="select2">
			</form>
			</td></tr>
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
'*  更新履歴　: 2001/01/10 Ver 001 版数を001とする  by 山村
'*  更新履歴　: 2001/07/13 Ver 002 項目追加による修正  by 山村
'*  更新履歴　: 2013/07/16 Rev 13.7.16 原価・桁数変更対応 by 原田
'*            : Rev 19.9.2   No.18_015 軽減税率対応⑥売上管理 by 廣瀬
'*            : Rev 23.1.20  V2A9-293 販売チャネル別利益管理機能の作成について  by 白水
'************************************************************************
Dim apintIdx2
Dim xIndex
Dim xZeiRitsuKubnOldChecked(1) 
Dim xZeiRitsuKubnNewChecked(1) 

	apstrSelected(apintBunruiSetteiKbnCd) = "checked"
    
	if agintZeiRitsuKubn="0" then
		xZeiRitsuKubnOldChecked(0)="checked"
		xZeiRitsuKubnOldChecked(1)=""
	else
		xZeiRitsuKubnOldChecked(1)="checked"
		xZeiRitsuKubnOldChecked(0)=""
	end if
    
	if agintZeiRitsuKubnNew="0" then
		xZeiRitsuKubnNewChecked(0)="checked"
		xZeiRitsuKubnNewChecked(1)=""
	else
		xZeiRitsuKubnNewChecked(1)="checked"
		xZeiRitsuKubnNewChecked(0)=""
	end if

	'HTML作成
%>
		<tr>
			<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">分類設定区分</font></td>
			<td NOWRAP colspan="2" bgcolor="<% = MASTER_TABLE_FIELD %>">
			  <input type="radio" name="radKeyKubn" value="1" <% = apstrSelected(1) %> onclick="ajMenuKbn();//ajInnerHTML(0);">店舗
			  <input type="radio" name="radKeyKubn" value="2" <% = apstrSelected(2) %> onclick="ajMenuKbn();//ajInnerHTML(0);">共通
		</td></tr>

		<!--店舗 -->
		<tr id ="idTenpoBunrui1">
			<td width="18%" NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" id="idBunruiNm11">
				<font color="white">メニュー分類1</font>
			</td>
			<td width="67%" NOWRAP align="center" bgcolor="<% = MASTER_TABLE_FIELD %>" id="idBunrui11">
			    <select Multiple size="4" id="BunruiList11" name="selBunruiList11" style="WIDTH:100%" ALIGN="center">
<%
	call csMultiList(apstrMenuBunruiArray1, 0, 1, apStrMenuBunruiCd1, "選択なし", apstrMenuBunruiArrayCnt1)
%>				</select></td>
			<td width="15%" rowspan="2"  bgcolor="<% = MASTER_TABLE_FIELD %>" align="center" id="idBtnKakunin1">
				<input <%=agstrDisable%> type="button" name="btnKakunin1" value="設定" style="width:90%">
			</td>
		</tr>
		<tr id ="idTenpoBunrui2">
			<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" id="idBunruiNm21">
				<font color="white">メニュー分類2</font>
			</td>
			<td NOWRAP align="center" bgcolor="<% = MASTER_TABLE_FIELD %>" id="idBunrui21">
			    <select Multiple size="4" id="BunruiList21" name="selBunruiList21" style="WIDTH:100%" ALIGN="center">
<%					
	call csMultiList(apstrMenuBunruiArray2, 0, 1, apStrMenuBunruiCd2, "選択なし", apstrMenuBunruiArrayCnt2)
%>				</select>
			</td>
		</tr>

		<!--共通 -->
		<tr id ="idKyoutuBunrui1">
			<td width="18%" NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>"  id="idBunruiNm12">
				<font color="white">メニュー分類1</font>
			</td>
			<td width="67%" NOWRAP align="center" bgcolor="<% = MASTER_TABLE_FIELD %>" id="idBunrui12">
			    <select Multiple size="4" id="BunruiList12" name="selBunruiList12" style="WIDTH:100%" ALIGN="center">
<%			
	call csMultiList(apstrMenuBunruiArray1, 0, 1, apStrMenuBunruiCd1_Common, "共通に準ずる", apstrMenuBunruiArrayCnt1)
%>				</select>
			</td>
			<td width="15%" rowspan="2"  bgcolor="<% = MASTER_TABLE_FIELD %>" align="center" id="idBtnKakunin2">
				<input <%=agstrDisable%> type="button" name="btnKakunin2" value="設定" style="width:90%"
				 onclick="afOpenPopUp();">
			</td>
		</tr>
		<tr id ="idKyoutuBunrui2">
			<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>"  id="idBunruiNm22">
				<font color="white">メニュー分類2</font>
			</td>
			<td NOWRAP align="center" bgcolor="<% = MASTER_TABLE_FIELD %>" id="idBunrui22">
			    <select Multiple size="4" id="BunruiList22" name="selBunruiList22" style="WIDTH:100%" ALIGN="center">
<%	
	call csMultiList(apstrMenuBunruiArray2, 0, 1, apStrMenuBunruiCd2_Common, "共通に準ずる", apstrMenuBunruiArrayCnt2)
%>				</select>
			</td>
		</tr>
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">販売チャネル</font>
			</td>
			<td colspan = "2" noWrap HEIGHT="20px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select size="1" id="HanbaichList" name="selHanbaichCd" style="WIDTH:215px">
<%
	            call csMakeList(agstrHanbaichData,0,1,agintHanbaichCd,true,agintHanbaichTotalData)
%>				
				</select>
                <input type="hidden" name="hidHanbaichNm" value="<%= agintHanbaichNm %>">
                <input type="hidden" name="hidHanbaichCd" value="<%= agintHanbaichCd %>">
			</td>
		</tr>
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">包材代</font>
			</td>
			<td colspan = "2" noWrap HEIGHT="20px" bgcolor="<% = MASTER_TABLE_FIELD %>">
                <input name="txtHouzaidai" value="<% = agintHouzaidai %>" style="HEIGHT: 22px; WIDTH: 80px;text-align:right" maxlength="8" onblur="afToHankaku();
                                                                                                                                                   afSpaceChk(frmKakunin.txtHouzaidai);">
			</td>
		</tr>
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">終了日</font>
<%
	Dim dateLimit
	Dim strDateLimit
	dateLimit = DateAdd("D",180,Date)
	strDateLimit = CStr(Year(dateLimit)) & Right("00" & Month(dateLimit),2) & Right("00" & Day(dateLimit),2)
%>				<input type="hidden" name="hidDate" value="<% =strDateLimit %>">
			</td>
			<td noWrap colspan="2" HEIGHT="20px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="3">
				<input type ="text" name="hidEndYear" style="WIDTH: 40px" style="text-align:right"
				 maxlength="4" value="<%=agstrEndYear%>">年
				<select size="1" name="hidEndMonth" style="WIDTH: 40px">
					<option value="99" >&nbsp;</option>
<%
	for apintIdx2 = 1 to 12
		if cint(apintIdx2) = cint(agstrEndMonth) then
%>					<option value="<%=right("00" & apintIdx2,2)%>" selected><%=apintIdx2 %></option>
<%		else
%>					<option value="<%=right("00" & apintIdx2,2)%>"><%=apintIdx2 %></option>
<%		end if
	next
%>				</select>月
				<select size ="1" name="hidEndDay" style="WIDTH: 40px">
					<option value="99">&nbsp;</option>
<%
	for apintIdx2 = 1 to 31
		if cint(apintIdx2) = cint(agstrEndDay) then
%>					<option value="<%=right("00" & apintIdx2,2)%>" selected><%=apintIdx2 %></option>
<%		else
%>					<option value="<%=right("00" & apintIdx2,2)%>"><%=apintIdx2 %></option>
<%		end if
	next
%>				</select>日
			</td>
		</tr>
	</table>
	<table WIDTH="570px" HEIGHT="20px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0"
	 bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>"
	 bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>"
	 bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<tr>
			<td noWrap width="18%" HEIGHT="20px" bgcolor="<% = MASTER_TABLE_TITLE %>">&nbsp</td>
			<td width="34%" HEIGHT="20px" bgcolor="<% = MASTER_TABLE_TITLE %>" align="center"><font color="white">現情報</font></td>
			<td width="14%" HEIGHT="20px" bgcolor="<% = MASTER_TABLE_TITLE %>" align="center">
				<input <%=agstrDisable%> type="button" name="btnCopy" onclick="
					frmKakunin.hidStrYearNew.value=frmKakunin.hidStrYearOld.value;
					frmKakunin.hidStrMonthNew.value=frmKakunin.hidStrMonthOld.value;
					frmKakunin.hidStrDayNew.value=frmKakunin.hidStrDayOld.value;	   
					frmKakunin.hidMenuNmNew.value=frmKakunin.hidMenuNmOld.value;
					frmKakunin.selBumonCdNew.value=frmKakunin.selBumonCdOld.value;
					frmKakunin.txtHachuReadNew.value=frmKakunin.txtHachuReadOld.value;
					frmKakunin.txtBaikaNew.value=frmKakunin.txtBaikaOld.value;
					frmKakunin.txtGenkaNew.value=frmKakunin.txtGenkaOld.value;
					frmKakunin.txtGenkaRateNew.value=frmKakunin.txtGenkaRateOld.value;
					frmKakunin.selZeiKubnNew.value=frmKakunin.selZeiKubnOld.value;
					frmKakunin.radZeiRitsuKubnNew[1].checked = frmKakunin.radZeiRitsuKubnOld[1].checked;
					frmKakunin.radZeiRitsuKubnNew[0].checked = frmKakunin.radZeiRitsuKubnOld[0].checked;
					setImage();" 
					value="コピー⇒" style="width:70px">
					</td>
			<td width="34%" HEIGHT="20px" bgcolor="<% = MASTER_TABLE_TITLE %>" align="center"><font color="white">新情報</font></td>
		</tr>
	</table> 
	<table WIDTH="570px" HEIGHT="20px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<tr>
			<td width="16%" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">予約日</font></td>
			<td width="42%" colspan = "2" noWrap width="41%" HEIGHT="20px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<input type ="text" name="hidStrYearOld" style="WIDTH: 40px" style="text-align:right" maxlength="4" value="<%=agstrStaYearOld%>">年
				<select size="1" name="hidStrMonthOld" style="WIDTH: 40px">
					<option value="99" >&nbsp;</option>
<%
	for apintIdx2 = 1 to 12
		if cint(apintidx2) = cint(agstrStaMonthOld) then
%>					<option value="<%=right("00" & apintIdx2,2)%>" selected><%=apintIdx2 %></option>
<%		else
%>					<option value="<%=right("00" & apintIdx2,2)%>"><%=apintIdx2 %></option>
<%		end if
	next
%>				</select>月
				<select size ="1" name="hidStrDayOld" style="WIDTH: 40px">
					<option value="99">&nbsp;</option>
<%
	for apintIdx2 = 1 to 31
		if cint(apintidx2) = cint(agstrStaDayOld) then
%>					<option value="<%=right("00" & apintIdx2,2)%>" selected><%=apintIdx2 %></option>
<%		else
%>					<option value="<%=right("00" & apintIdx2,2)%>"><%=apintIdx2 %></option>
<%		end if
	next
%>				</select>日
			</td>
			<td width="42%" noWrap colspan = "2" width="40%" HEIGHT="20px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="3">
				<input <%=agstrDisable%> type ="text" name="hidStrYearNew" style="WIDTH: 40px" style="text-align:right"
				 maxlength="4" value="<%=agstrStaYearNew%>" onblur="setImage();">年
				<select <%=agstrDisable%> size="1" name="hidStrMonthNew" style="WIDTH: 40px" onchange="setImage();">
					<option value="99" >&nbsp;</option>
<%
	for apintIdx2 = 1 to 12
		if cint(apintidx2) = cint(agstrStaMonthNew) then
%>					<option value="<%=right("00" & apintIdx2,2)%>" selected><%=apintIdx2 %></option>
<%		else
%>					<option value="<%=right("00" & apintIdx2,2)%>"><%=apintIdx2 %></option>
<%		end if
	next
%>				</select>月
				<select <%=agstrDisable%> size ="1" name="hidStrDayNew" style="WIDTH: 40px" onchange="setImage();">
					<option value="99">&nbsp;</option>
<%
	for apintIdx2 = 1 to 31
		if cint(apintidx2) = cint(agstrStaDayNew) then
%>					<option value="<%=right("00" & apintIdx2,2)%>" selected><%=apintIdx2 %></option>
<%		else
%>					<option value="<%=right("00" & apintIdx2,2)%>"><%=apintIdx2 %></option>
<%		end if
	next
%>				</select>日<a id="divYoyaku"></a>
			</td>
		</tr>
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">ﾒﾆｭｰ名称</font>
			</td>
			<td colspan = "2" noWrap HEIGHT="20px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<input name="hidMenuNmOld" value="<% = agstrMenuNm %>" style="HEIGHT: 22px; WIDTH:160px"
				 maxlength="<% = NAME_MAXLENGTH %>">
				<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">
			</td>
			<td noWrap colspan = "2" HEIGHT="20px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<input <%=agstrDisable%> name="hidMenuNmNew" value="<% = agstrMenuNmNew %>" style="HEIGHT: 22px; WIDTH:160px"
				 maxlength="<% = NAME_MAXLENGTH %>" onchange="setImage();">
				<a id="divMenuNM"></a>
			</td>
		</tr>
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">ﾒﾆｭｰ部門名称</font>
			</td>
			<td colspan = "2" noWrap HEIGHT="20px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select size="1" id="BumonListOld" name="selBumonCdOld" style="WIDTH:160px">
<%
	call csMakeList(agstrBumonData,0,1,agintBumonCd,false,agintBumonCnt)
%>				</select>
				<input type="hidden" name="hidBumonNmOld">
			</td>
			<td noWrap colspan = "2" HEIGHT="20px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select <%=agstrDisable%> size="1" id="BumonListNew" name="selBumonCdNew" style="WIDTH:160px" onchange="setImage();">
<%
	call csMakeList(agstrBumonData,0,1,agintBumonCdNew,true,agintBumonCnt)
%>				</select><a id="divBumon"></a>
				<input type="hidden" name="hidBumonNmNew">
			</td>
		</tr>
		<tr HEIGHT="20px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">発注リードタイム</font>
			</td>
			<td colspan = "2" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
				<input name="txtHachuReadOld" value="<% = agintHachuReadTime %>"
				 style="HEIGHT: 22px; WIDTH: 80px;text-align:right" maxlength="1" onblur="afToHankaku();">
				<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">
			</td>
			<td noWrap colspan = "2" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<input <%=agstrDisable%> name="txtHachuReadNew" value="<% = agintHachuReadTimeNew %>"  onchange="setImage();" style="HEIGHT: 22px; WIDTH: 80px;text-align:right" maxlength="1" onblur="afToHankaku()">
				<a id="divHachu"></a>
			</td>
		</tr>
		<tr HEIGHT="22px">
			<td WIDTH="18%" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">売価</font>
			</td>
			<td WIDTH="25%" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
				<input name="txtBaikaOld" value="<% = agintBaika %>" style="HEIGHT: 22px; WIDTH: 80px;text-align:right"
				 maxlength="6" onblur="afToHankaku();afKeisan(0);afKeisan(1);afRecipeKeisan();">
				<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">
			</td>
			<td WIDTH="16%" bgcolor="<% = MASTER_TABLE_FIELD %>" align="center">
				<input <%=agstrDisable%> type="button" name="btnRecipOld" STYLE="width: 80px; font-size: 9pt;" onclick="
					frmKakunin.txtGenkaOld.value=frmKakunin.hidRecipePrice.value;
					frmKakunin.txtGenkaRateOld.value=idRecipePriceRitu.innerText;"
				value="ﾚｼﾋﾟ原価反映" style="width:70px">
			</td>
			<td WIDTH="25%" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
				<input <%=agstrDisable%> name="txtBaikaNew" value="<% = agintBaikaNew %>" onchange="setImage();"
				 style="HEIGHT: 22px; WIDTH: 80px;text-align:right" maxlength="6"
				 onblur="afToHankaku();afKeisanNew(0);afKeisanNew(1);afRecipeKeisanNew();">
				<a id="divBaika"></a>
			</td>
			<td WIDTH="16%" bgcolor="<% = MASTER_TABLE_FIELD %>" align="center">
				<input <%=agstrDisable%> type="button" name="btnRecipNew" STYLE="width: 80px; font-size: 9pt;" onclick="
					frmKakunin.txtGenkaNew.value=frmKakunin.hidRecipePriceNew.value;
					frmKakunin.txtGenkaRateNew.value=idRecipePriceRituNew.innerText;"
				value="ﾚｼﾋﾟ原価反映" style="width:70px">
			</td>
		</tr>
		<tr HEIGHT="20px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">原価</font>
			</td>
			<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
				<input name="txtGenkaOld" value="<% = formatnumber(aglngGenka,2,-1,0,0) %>" style="HEIGHT: 22px; WIDTH: 80px;text-align:right"
				 maxlength="9" onblur="afToHankaku();afKeisan(1);afRecipeKeisan();">
				<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">
			</td>
			<td bgcolor="<% = MASTER_TABLE_FIELD %>" style="text-align:right">&nbsp;<label <%=agstrVisible%> id="idRecipePrice"><% = cfChgKingaku(apLngRecipePrice) %></label>
					<input type="hidden" name="hidRecipePrice" value="<% = apLngRecipePrice %>"></td>
			<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<%if aglngGenkaNew <> "" then%>
					<input <%=agstrDisable%> name="txtGenkaNew" value="<% = formatnumber(aglngGenkaNew,2,-1,0,0) %>" onchange="setImage();" style="HEIGHT: 22px; WIDTH: 80px;text-align:right" maxlength="9"  onblur="afToHankaku();afKeisanNew(1);afRecipeKeisan();">
				<%else%>
					<input <%=agstrDisable%> name="txtGenkaNew" value=""  onchange="setImage();" style="HEIGHT: 22px; WIDTH: 80px;text-align:right" maxlength="9"  onblur="afToHankaku();afKeisanNew(1);afRecipeKeisan();">
				<%end if%>
				<a id="divGenkaNM"></a></td>
			<td bgcolor="<% = MASTER_TABLE_FIELD %>" style="text-align:right">&nbsp;<label <%=agstrVisible%> id="idRecipePriceNew"><% = cfChgKingaku(apLngRecipePriceNew) %></label>
				<input type="hidden" name="hidRecipePriceNew" value="<% = apLngRecipePriceNew %>"></td>
		</tr>
		<tr HEIGHT="20px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">原価率</font></td>
			<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
				<input name="txtGenkaRateOld" value="<% = formatnumber(agcurGenkaRate,2,-1,0,-1) %>" style="HEIGHT: 22px; WIDTH: 80px;text-align:right" maxlength="6" onblur="afToHankaku();afKeisan(0);">
				<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td>
			<td bgcolor="<% = MASTER_TABLE_FIELD %>" style="text-align:right">&nbsp;<label id="idRecipePriceRitu" <%=agstrVisible%>><% = formatnumber(apLngRecipePriceRitu,2,-1,0,-1) %></label>
				<input type="hidden" name="hidRecipePriceRitu" value="<% = apLngRecipePriceRitu %>"></td>
			<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
				<%if agcurGenkaRateNew <> "" then%>
					<input <%=agstrDisable%> name="txtGenkaRateNew" value="<% = formatnumber(agcurGenkaRateNew,2,-1,0,-1) %>" onchange="setImage();" style="HEIGHT: 22px; WIDTH: 80px;text-align:right" maxlength="6" onblur="afToHankaku();afKeisanNew(0);">
				<%else%>
					<input <%=agstrDisable%> name="txtGenkaRateNew" value=""  onchange="setImage();" style="HEIGHT: 22px; WIDTH: 80px;text-align:right" maxlength="6" onblur="afToHankaku();afKeisanNew(0);afRecipeKeisan();">
				<%end if%>
				<a id="divGenkaRate"></a></td>
			<td bgcolor="<% = MASTER_TABLE_FIELD %>" style="text-align:right">&nbsp;<label id="idRecipePriceRituNew" <%=agstrVisible%>><% = formatnumber(apLngRecipePriceRituNew,2,-1,0,-1) %></label>
				<input type="hidden" name="hidRecipePriceRituNew" value="<% = apLngRecipePriceRituNew %>"></td>
		</tr>
		<tr HEIGHT="20px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">消費税区分</font>
			</td>
			<td colspan = "2" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select size="1" name="selZeiKubnOld" style="WIDTH: 70px">
<%
					erase apstrSelected '配列削除
					apstrSelected(agintZeiKubn)="selected"
%>					<option value="0"<%=apstrSelected(0)%>>外税</option>
					<option value="1"<%=apstrSelected(1)%>>内税</option>
					<option value="2"<%=apstrSelected(2)%>>非課税</option>
				</select>
	       	<td colspan = "2" noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select <%=agstrDisable%> size="1" name="selZeiKubnNew" style="WIDTH: 70px">
<%
					erase apstrSelected '配列削除
					apstrSelected(agintZeiKubnNew)="selected"
%>					<option value="0"<%=apstrSelected(0)%>>外税 </option>
					<option value="1"<%=apstrSelected(1)%>>内税 </option>
					<option value="2"<%=apstrSelected(2)%>>非課税 </option>
				</select>
			</td>
		</tr>
        <tr>
        <td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" align="left">
		    <font color="white">消費税率区分</font></td>
	    <td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2" align="left">
		    <input type="radio" name="radZeiRitsuKubnOld" value="1" <%=xZeiRitsuKubnOldChecked(1)%>>標準税率
		    <input type="radio" name="radZeiRitsuKubnOld" value="0" <%=xZeiRitsuKubnOldChecked(0)%>>軽減税率</td>
	    <td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2" align="left">
		    <input <%=agstrDisable%> type="radio" name="radZeiRitsuKubnNew" value="1" <%=xZeiRitsuKubnNewChecked(1)%>>標準税率
		    <input <%=agstrDisable%> type="radio" name="radZeiRitsuKubnNew" value="0" <%=xZeiRitsuKubnNewChecked(0)%>>軽減税率</td>
        </tr>
	</table>
<%
end sub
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
'*            : Rev 23.1.20  V2A9-293 販売チャネル別利益管理機能の作成について  by 白水
'************************************************************************
Dim xTemp
Dim Gyotai 

on error resume next

	if not(afChkMaster) then exit sub
	
	xStr ="SELECT 業態CD FROM M_店舗" 
	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = " & aglngTenpoCd 	
	Select Case cfGetSearchData(xStr,Gyotai,false)
	case SQL_NG
		asHTMLComment(xStr)
		call asDisplayMsg(9906)
		exit sub
	case SQL_DATA_NONE
		call asDisplayMsg(1)
		exit sub
	end select

	'データ重複チェック
	xStr ="SELECT ﾒﾆｭｰCD FROM M_店舗ﾒﾆｭｰ" 
	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = " & aglngTenpoCd 
	xStr = xStr & " AND ﾒﾆｭｰCD = '" & Request("txtMenuCd") & "' "
	objRS.Open xStr,objConn

	if err<>0 then
		asHTMLComment(xStr)
		call asDisplayMsg(9907)
		objRS.Close
		exit sub
	else	
		if not(objRS.EOF) then
			call asDisplayMsg(3)
			objRS.Close
			exit sub
		end if
	end if
	
	objRS.Close
	
	objConn.BeginTrans
	
	if agintBaikaNew = "" then agintBaikaNew = "null"
	if aglngGenkaNew = "" then aglngGenkaNew = "null"
	if agcurGenkaRateNew = "" then agcurGenkaRateNew = "null"
	if agintBumonCdNew = "NOSELECT" OR agintBumonCdNew = "" then agintBumonCdNew = "null"
	if agintHachuReadTime = "" then agintHachuReadTime = 0
	if agintHachuReadTimeNew = "" then agintHachuReadTimeNew = 0
	if agintZeiKubnNew = "" OR agintZeiKubnNew = "" then agintZeiKubnNew = 1
	if agintZeiRitsuKubnNew = "9" OR agintZeiRitsuKubnNew = "" then agintZeiRitsuKubnNew = "1"

	'M_店舗ﾒﾆｭｰの登録
	xStr=" INSERT INTO M_店舗ﾒﾆｭｰ (企業CD,店舗CD,業態CD,ﾒﾆｭｰCD," & _
		 " ﾒﾆｭｰ名称,ﾒﾆｭｰ部門CD,売価,原価,原価率,発注ﾘｰﾄﾞﾀｲﾑ,消費税区分,消費税率区分,終了日," & _
		 " 予約日,新予約日,新ﾒﾆｭｰ名称,新ﾒﾆｭｰ部門CD,新売価,新原価,新原価率," & _
		 " 新発注ﾘｰﾄﾞﾀｲﾑ,新消費税区分,新消費税率区分," & _
		 " ﾕｰｻﾞID,更新日付) VALUES ( " & aglngKigyoCd & "," & aglngTenpoCd & _
		 "," & Gyotai & ",'" & agintMenuCd & "','" & agstrMenuNm & "'" & _
		 "," & agintBumonCd & "," & agintBaika & "," & aglngGenka & "," & agcurGenkaRate & _
		 "," & agintHachuReadTime & "," & agintZeiKubn & "," & agintZeiRitsuKubn & ",'" & xEndDate & "','" & xOldDate  & _
		 "','" & xNewDate  & "','" & agstrMenuNmNew & "'," & agintBumonCdNew & _
		 "," & agintBaikaNew & "," & aglngGenkaNew & "," & agcurGenkaRateNew & _
		 "," & agintHachuReadTimeNew & "," & agintZeiKubnNew & "," & agintZeiRitsuKubnNew & _
		 ",'" & Session("LogonID") & "'" & _
		 ",'" & cfSetDatetime() & "'" & ")"
		 
	'SQL実行
	objConn.EXECUTE xStr,apintRecCont
	
	if err<>0 then
	'ﾒｯｾｰｼﾞ表示
		CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		objConn.RollbackTrans
		asHTMLComment(xStr)
		call asDisplayMsg(9908)
		Exit Sub
	else
		CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end if

    'SQL文作成(M_店舗ﾒﾆｭｰ_販売チャネル)
			xStr = " MERGE INTO M_店舗ﾒﾆｭｰ_販売チャネル AS A " & _
                   "    USING " & _
                   "    (SELECT " & _
                   "         " & aglngKigyoCd & " AS 企業CD " & _
                   "        ," & apGyotaiCd & " AS 業態CD " & _
                   "        ," & aglngTenpoCd & " AS 店舗CD " & _
                   "        ," & clng(right(agintBumonCd,4)) & " AS ﾒﾆｭｰ部門CD " & _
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
                   "       AND A.店舗CD = B.店舗CD " & _
                   "       AND A.ﾒﾆｭｰ部門CD = B.ﾒﾆｭｰ部門CD " & _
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
                   "            , 店舗CD " & _
                   "            , ﾒﾆｭｰ部門CD " & _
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
                   "            ,B.店舗CD " & _
                   "            ,B.ﾒﾆｭｰ部門CD " & _
                   "            ,B.ﾒﾆｭｰCD " & _
                   "            ,B.販売チャネルCD " & _
                   "            ,B.包材代 " & _
                   "            ,B.ﾕｰｻﾞID " & _
                   "            ,B.更新日付 " & _
                   "        ); "

	'SQL実行
	objConn.EXECUTE xStr,apintRecCont
    
    if err<>0 then
	'ﾒｯｾｰｼﾞ表示
		CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		objConn.RollbackTrans
		asHTMLComment(xStr)
		call asDisplayMsg(9928)
		Exit Sub
	else
		CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end if

	Call AsKosin_MenuBunruiSentakuM(Gyotai)
	
	objConn.CommitTrans
	Call asDisplayMsg(4)
	
End sub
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
'*            : Rev 23.1.20  V2A9-293 販売チャネル別利益管理機能の作成について  by 白水
'************************************************************************
Dim xTemp

on error resume next
	
	if not(afChkMaster) then exit sub

	'SQL文作成
	xStr ="SELECT ﾒﾆｭｰCD FROM M_店舗ﾒﾆｭｰ" 
	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = " & aglngTenpoCd
	xStr = xStr & " AND ﾒﾆｭｰCD = '" & Request("txtMenuCd") & "' "
	
	objRS.Open xStr,objConn,3,3

	if err<>0 then
		asHTMLComment(xStr)
		call asDisplayMsg(9909)
	else	
		if objRS.EOF then
			'データがすでに削除さている時の処理
			call asDisplayMsg(2)	
		else
			if agintBaikaNew = "" then agintBaikaNew = "null"
			if aglngGenkaNew = "" then aglngGenkaNew = "null"
			if agcurGenkaRateNew = "" then agcurGenkaRateNew = "null"
			if agintBumonCdNew = "NOSELECT" OR agintBumonCdNew = "" then agintBumonCdNew = "null"
			if agintHachuReadTimeNew = "" then agintHachuReadTimeNew = 0
	        if agintZeiRitsuKubnNew = "9" OR agintZeiRitsuKubnNew = "" then agintZeiRitsuKubnNew = "null"
			
			if xNewDate = "9999/99/99" then
				 agintZeiKubnNew = 1
                 agintZeiRitsuKubnNew = 1
			End If
			
			objConn.BeginTrans
	
				xStr = " UPDATE M_店舗ﾒﾆｭｰ SET" & _
				   " ﾒﾆｭｰ名称 = '" & agstrMenuNm & "'" & _
				   ",ﾒﾆｭｰ部門CD = " & clng(right(agintBumonCd,4)) & _
				   ",売価 = " & agintBaika & _
				   ",原価 = " & aglngGenka & _
				   ",原価率 = " & agcurGenkaRate & _
				   ",発注ﾘｰﾄﾞﾀｲﾑ = " & agintHachuReadTime & _
				   ",消費税区分 = " & agintZeiKubn & _	
				   ",消費税率区分 = " & agintZeiRitsuKubn & _				   
				   ",終了日 = '" & xEndDate & "'" & _
				   ",予約日 = '" & xOldDate & "'" & _
				   ",新予約日 = '" & xNewDate & "'" & _
				   ",新ﾒﾆｭｰ名称 = '" & agstrMenuNmNew & "'" & _
				   ",新ﾒﾆｭｰ部門CD = " & agintBumonCdNew & _
				   ",新売価 = " & agintBaikaNew & _
				   ",新原価 = " & aglngGenkaNew & _
				   ",新原価率 = " & agcurGenkaRateNew & _
				   ",新発注ﾘｰﾄﾞﾀｲﾑ = " & agintHachuReadTimeNew & _
				   ",新消費税区分 = " & agintZeiKubnNew & _				   
				   ",新消費税率区分 = " & agintZeiRitsuKubnNew & _				   
				   ",ﾕｰｻﾞID = '" & Session("LogonID") & "'" & _
				   ",更新日付 = '" & cfSetDatetime() & "'" & _
				   " WHERE 企業CD = " & aglngKigyoCd & _
				   " AND 店舗CD = " & aglngTenpoCd & _
				   " AND ﾒﾆｭｰCD = '" & agintMenuCd & "' "
			
			objConn.EXECUTE xStr,apintRecCont

			'HTML作成
			if err<>0 then
			'ﾒｯｾｰｼﾞ表示
				CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				objConn.RollbackTrans
				asHTMLComment(xStr)
				call asDisplayMsg(9910)
				Exit Sub
			else
				CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			end if

            'SQL文(M_店舗ﾒﾆｭｰ_販売チャネル)
			xStr = " MERGE INTO M_店舗ﾒﾆｭｰ_販売チャネル AS A " & _
                   "    USING " & _
                   "    (SELECT " & _
                   "         " & aglngKigyoCd & " AS 企業CD " & _
                   "        ," & apGyotaiCd & " AS 業態CD " & _
                   "        ," & aglngTenpoCd & " AS 店舗CD " & _
                   "        ," & clng(right(agintBumonCd,4)) & " AS ﾒﾆｭｰ部門CD " & _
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
                   "       AND A.店舗CD = B.店舗CD " & _
                   "       AND A.ﾒﾆｭｰ部門CD = B.ﾒﾆｭｰ部門CD " & _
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
                   "            , 店舗CD " & _
                   "            , ﾒﾆｭｰ部門CD " & _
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
                   "            ,B.店舗CD " & _
                   "            ,B.ﾒﾆｭｰ部門CD " & _
                   "            ,B.ﾒﾆｭｰCD " & _
                   "            ,B.販売チャネルCD " & _
                   "            ,B.包材代 " & _
                   "            ,B.ﾕｰｻﾞID " & _
                   "            ,B.更新日付 " & _
                   "        ); "

			objConn.EXECUTE xStr,apintRecCont

			'HTML作成
			if err<>0 then
			'ﾒｯｾｰｼﾞ表示
				CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				objConn.RollbackTrans
				asHTMLComment(xStr)
				call asDisplayMsg(9929)
				Exit Sub
			else
				CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			end if
		end if
	end if
	
	Call AsKosin_MenuBunruiSentakuM(apGyotaiCd)
	
	objConn.CommitTrans
	call asDisplayMsg(6)
	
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
'*  更新履歴　: 2012/04/18 Rev 12.4.18 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'*            : Rev 17.7.6   No.17_035  店舗メニューマスタ削除機能の本部利用可(s-693) by 藤本
'*            : Rev 23.1.20  V2A9-293 販売チャネル別利益管理機能の作成について  by 白水
'************************************************************************
dim xTemp
dim objRS2
on error resume next

	objConn.BeginTrans

	'SQL文作成(M_店舗ﾒﾆｭｰ)
	xStr = "DELETE FROM M_店舗ﾒﾆｭｰ" & _
		   " WHERE 企業CD = " & aglngKigyoCd & _
		   " AND 店舗CD = " & aglngTenpoCd & _
		   " AND ﾒﾆｭｰCD = '" & Request("txtMenuCd") & "' "

	'データ削除
	objConn.execute xStr,apintRecCont
	if err<>0 then
		Call csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,False)
		objConn.RollbackTrans
		asHTMLComment(xStr)
		call asDisplayMsg(9911)
		Exit Sub
	else
		Call csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,False)
	end if
	
	'SQL文(M_店舗ﾒﾆｭｰ_販売チャネル)
	xStr = "DELETE FROM M_店舗ﾒﾆｭｰ_販売チャネル" & _
		   " WHERE 企業CD = " & aglngKigyoCd & _
		   " AND 店舗CD = " & aglngTenpoCd & _
		   " AND ﾒﾆｭｰCD = '" & Request("txtMenuCd") & "' "

	'データ削除
	objConn.execute xStr,apintRecCont
	if err<>0 then
		Call csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,False)
		objConn.RollbackTrans
		asHTMLComment(xStr)
		call asDisplayMsg(9930)
		Exit Sub
	else
		Call csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,False)
	end if
	
    xStr = " DELETE FROM M_ﾒﾆｭｰ分類選択 " & _
           " WHERE 企業CD = " & aglngKigyoCd & _
           " AND Key区分 = 1" & _
           " AND KeyCD = " & aglngTenpoCd & _
           " AND ﾒﾆｭｰCD = '" & Request("txtMenuCd") & "' "

    'データ削除
    objConn.Execute xStr,apintRecCont
    If ERR <> 0 Then
		Call csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,False)
        objConn.RollbackTrans
        asHTMLComment(xStr)
        Call asDisplayMsg(9912)
        Exit Sub
    Else
		Call csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,False)
    End If
    
	objConn.CommitTrans
	call asDisplayMsg(5)
End sub
%>

<%
function afChkMaster()
'************************************************************************
'*  関数名　　: afChkMaster
'*  版数　　　: 001
'*  機能概要　: データ更新時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/09/13 Ver 001 版数を001とする  by 山村
'*  更新履歴　: 2012/04/18 Rev 12.4.18 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'************************************************************************
Dim xTempArray()
Dim xTemp
Dim xblnResult

	afChkMaster = false
	'M_企業存在チェック
	xStr ="SELECT 企業CD FROM M_企業 WHERE 企業CD = " & aglngKigyoCd 
	xblnResult = cfMkArraySearchData(xStr,xTemp,xTempArray,false)
	select case xblnResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asDisplayMsg(8)
		exit function
	case SQL_NG
	'Dbエラー時処理
		asHTMLComment(xStr)
		call asDisplayMsg(9913)
		exit function
	end select
	
	'M_店舗存在チェック
	xStr ="SELECT 店舗CD FROM M_店舗 "
	xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = "  & aglngTenpoCd
	xblnResult = cfMkArraySearchData(xStr,xTemp,xTempArray,false)
	select case xblnResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asDisplayMsg(1)
		exit function
	case SQL_NG
	'Dbエラー時処理
		asHTMLComment(xStr)
		call asDisplayMsg(9914)
		exit function
	end select

	'M_ﾒﾆｭｰ部門存在チェック
	xStr ="SELECT ﾒﾆｭｰ部門CD FROM M_店舗ﾒﾆｭｰ部門 "
	xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd & " AND ﾒﾆｭｰ部門CD = "  & clng(right(agintBumonCd,4))
	xblnResult = cfMkArraySearchData(xStr,xTemp,xTempArray,false)
	select case xblnResult
'	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
'		call asDisplayMsg(9)
'		exit function
	case SQL_NG
	'Dbエラー時処理
		asHTMLComment(xStr)
		call asDisplayMsg(9915)
		exit function
	end select

	afChkMaster = true

end function
%>

<%
Sub AsKosin_MenuBunruiSentakuM(apGyotaiCd)
on error resume next
Dim  xMenuBunruiKubn
Dim xLngMenuBunruiCd
Dim xIdx

	'M_ﾒﾆｭｰ分類選択の登録
	select case apintBunruiSetteiKbnCd
	
		case 1'店舗
			xStr = " DELETE FROM M_ﾒﾆｭｰ分類選択" & _
				   " WHERE 企業CD = " & aglngKigyoCd & _
				   " AND Key区分 = 1" & _
				   " AND KeyCD = " & aglngTenpoCd & _
				   " AND ﾒﾆｭｰCD = '" & agintMenuCd & "' "

			objConn.EXECUTE xStr,apintRecCont
			
			if err<>0 then
			'ﾒｯｾｰｼﾞ表示
				CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				objConn.RollbackTrans
				asHTMLComment(xStr)
				call asDisplayMsg(9916)
				exit sub
			else
				CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			end if
			
			if apStrMenuBunruiCd1 <> "NOSELECT" then
				xLngMenuBunruiCd = Split(apStrMenuBunruiCd1,",")
				
				for xIdx = 0 to Ubound(xLngMenuBunruiCd)	
				
					xStr = " INSERT INTO M_ﾒﾆｭｰ分類選択(企業CD, ﾒﾆｭｰ分類区分"
					xStr = xStr & " , ﾒﾆｭｰ分類CD, Key区分, KeyCD, ﾒﾆｭｰCD, ﾕｰｻﾞID, 更新日付)"
					xStr = xStr & " VALUES(" & aglngKigyoCd & ",1," & xLngMenuBunruiCd(xIdx)
					xStr = xStr & " ," & apintBunruiSetteiKbnCd & "," & aglngTenpoCd & ",'" & agintMenuCd & "'"
					xStr = xStr & ",'" & Session("LogonID") & "','" & cfSetDatetime() & "')"

					'SQL実行
					objConn.EXECUTE xStr,apintRecCont
							
					if err<>0 then
					'ﾒｯｾｰｼﾞ表示
						CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
						objConn.RollbackTrans
						asHTMLComment(xStr)
						call asDisplayMsg(9917)
						exit sub
					else
						CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
					end if
				next
			end if
			
			if apStrMenuBunruiCd2 <> "NOSELECT" then
				xLngMenuBunruiCd = Split(apStrMenuBunruiCd2,",")
				
				for xIdx = 0 to Ubound(xLngMenuBunruiCd)	
				
					xStr = " INSERT INTO M_ﾒﾆｭｰ分類選択(企業CD, ﾒﾆｭｰ分類区分"
					xStr = xStr & " , ﾒﾆｭｰ分類CD, Key区分, KeyCD, ﾒﾆｭｰCD, ﾕｰｻﾞID, 更新日付)"
					xStr = xStr & " VALUES(" & aglngKigyoCd & ",2," & xLngMenuBunruiCd(xIdx)
					xStr = xStr & " ," & apintBunruiSetteiKbnCd & "," & aglngTenpoCd & ",'" & agintMenuCd & "'"
					xStr = xStr & ",'" & Session("LogonID") & "','" & cfSetDatetime() & "')"

					'SQL実行
					objConn.EXECUTE xStr,apintRecCont
							
					if err<>0 then
					'ﾒｯｾｰｼﾞ表示
						CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
						objConn.RollbackTrans
						asHTMLComment(xStr)
						call asDisplayMsg(9918)
					else
						CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
					end if
				next
			end if

		Case 2'共通
			xStr = " DELETE FROM M_ﾒﾆｭｰ分類選択" & _
				   " WHERE 企業CD = " & aglngKigyoCd & _
				   " AND Key区分 = 1" & _
				   " AND KeyCD = " & aglngTenpoCd & _
				   " AND ﾒﾆｭｰCD = '" & agintMenuCd & "' "

			objConn.EXECUTE xStr,apintRecCont
			
			if err<>0 then
			'ﾒｯｾｰｼﾞ表示
				CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				objConn.RollbackTrans
				asHTMLComment(xStr)
				call asDisplayMsg(9919)
				exit sub
			else
				CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			end if
					
			if apStrMenuBunruiCd1_Common <> "NOSELECT" then
			
				xStr = " DELETE FROM M_ﾒﾆｭｰ分類選択" & _
					   " WHERE 企業CD = " & aglngKigyoCd & _
					   " AND Key区分 = 2" & _
					   " AND KeyCD = " & apGyotaiCd & _
					   " AND ﾒﾆｭｰCD = '" & agintMenuCd & "' " & _
					   " AND ﾒﾆｭｰ分類区分 = 1"
					   
				objConn.EXECUTE xStr,apintRecCont
			
				if err<>0 then
				'ﾒｯｾｰｼﾞ表示
					CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
					objConn.RollbackTrans
					asHTMLComment(xStr)
					call asDisplayMsg(9920)
					Exit Sub
				else
					Call csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				end if
			
				xLngMenuBunruiCd = Split(apStrMenuBunruiCd1_Common,",")
				for xIdx = 0 to Ubound(xLngMenuBunruiCd)	
				
					xStr = " INSERT INTO M_ﾒﾆｭｰ分類選択(企業CD, ﾒﾆｭｰ分類区分"
					xStr = xStr & " , ﾒﾆｭｰ分類CD, Key区分, KeyCD, ﾒﾆｭｰCD, ﾕｰｻﾞID, 更新日付)"
					xStr = xStr & " VALUES(" & aglngKigyoCd & ",1," & xLngMenuBunruiCd(xIdx)
					xStr = xStr & " ," & apintBunruiSetteiKbnCd & "," & apGyotaiCd & ",'" & agintMenuCd & "'"
					xStr = xStr & ",'" & Session("LogonID") & "','" & cfSetDatetime() & "')"

					'SQL実行
					objConn.EXECUTE xStr,apintRecCont
							
					if err<>0 then
					'ﾒｯｾｰｼﾞ表示
						CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
						objConn.RollbackTrans
						asHTMLComment(xStr)
						call asDisplayMsg(9921)
						exit sub
					else
						Call csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
					end if
				next
			End If	
			
			if apStrMenuBunruiCd2_Common <> "NOSELECT" then
			
				xStr = " DELETE FROM M_ﾒﾆｭｰ分類選択" & _
					   " WHERE 企業CD = " & aglngKigyoCd & _
					   " AND Key区分 = 2" & _
					   " AND KeyCD = " & apGyotaiCd & _
					   " AND ﾒﾆｭｰCD = '" & agintMenuCd & "' " & _
					   " AND ﾒﾆｭｰ分類区分 = 2"
					   
				objConn.EXECUTE xStr,apintRecCont
			
				if err<>0 then
				'ﾒｯｾｰｼﾞ表示
					CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
					objConn.RollbackTrans
					asHTMLComment(xStr)
					call asDisplayMsg(9922)
					Exit Sub
				else
					Call csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				end if
			
				xLngMenuBunruiCd = Split(apStrMenuBunruiCd2_Common,",")
				for xIdx = 0 to Ubound(xLngMenuBunruiCd)	
				
					xStr = " INSERT INTO M_ﾒﾆｭｰ分類選択(企業CD, ﾒﾆｭｰ分類区分"
					xStr = xStr & " , ﾒﾆｭｰ分類CD, Key区分, KeyCD, ﾒﾆｭｰCD, ﾕｰｻﾞID, 更新日付)"
					xStr = xStr & " VALUES(" & aglngKigyoCd & ",2," & xLngMenuBunruiCd(xIdx)
					xStr = xStr & " ," & apintBunruiSetteiKbnCd & "," & apGyotaiCd & ",'" & agintMenuCd & "'"
					xStr = xStr & ",'" & Session("LogonID") & "','" & cfSetDatetime() & "')"

					'SQL実行
					objConn.EXECUTE xStr,apintRecCont
							
					if err<>0 then
					'ﾒｯｾｰｼﾞ表示
						CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
						objConn.RollbackTrans
						asHTMLComment(xStr)
						call asDisplayMsg(9923)
						exit sub
					else
						Call csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
					end if
				next
			End If				
	end select
End Sub
%>

<%
Sub asGetListDate()
'************************************************************************
'*  関数名　　: asGetListDate
'*  版数　　　: 001
'*  機能概要　: ﾌｨｰﾙﾄﾞデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/07/07 Ver 001 版数を001とする  by T.Tanaka
'*  更新履歴　: 2012/04/18 Rev 12.4.18 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'************************************************************************
on error resume next
				
	'SQL文作成
	xStr = " SELECT * FROM M_ﾒﾆｭｰ分類選択" & _
		   " WHERE 企業CD = " & aglngKigyoCd & _
		   " AND Key区分 = 1" & _
		   " AND KeyCD = " & aglngTenpoCd  & _
		   " AND ﾒﾆｭｰCD = '" & agintMenuCd & "' "

	objRS.Open xStr,objConn

	if err<>0 then
		asHTMLComment(xStr)
		call asDisplayMsg(9924)
		exit sub
	else
		if Not(objRS.EOF) then
			apintBunruiSetteiKbnCd = "1"
			objRS.close
		else
			objRS.close
			xStr = " SELECT * FROM M_ﾒﾆｭｰ分類選択" & _
				   " WHERE 企業CD = " & aglngKigyoCd & _
				   " AND Key区分 = 2" & _
				   " AND KeyCD = " & apGyotaiCd  & _
				   " AND ﾒﾆｭｰCD = '" & agintMenuCd & "' "

			objRS.Open xStr,objConn
			if Not(objRS.EOF) then
				apintBunruiSetteiKbnCd = "2"
				objRS.close
			Else
				apintBunruiSetteiKbnCd = "1"
				objRS.close
			End If
		end if
	end if
	
	Select Case apintBunruiSetteiKbnCd
		Case 1'店舗
			xStr = " SELECT ﾒﾆｭｰ分類区分,ﾒﾆｭｰ分類CD FROM M_ﾒﾆｭｰ分類選択" & _
				   " WHERE 企業CD = " & aglngKigyoCd & _
				   " AND Key区分 = 1" & _
				   " AND KeyCd = " & aglngTenpoCd & _
				   " AND ﾒﾆｭｰCD = '" & agintMenuCd & "' "
	
			objRS.Open xStr,objConn
			apStrMenuBunruiCd1 = ""
			apStrMenuBunruiCd2 = ""
			Do Until objRS.EOF

				if objRS("ﾒﾆｭｰ分類区分") = "1" then
					If Not apStrMenuBunruiCd1 = "" Then
						apStrMenuBunruiCd1 = apStrMenuBunruiCd1 & ","
					End If
					apStrMenuBunruiCd1 = apStrMenuBunruiCd1 & objRS("ﾒﾆｭｰ分類CD")
				Else
					If Not apStrMenuBunruiCd2 = "" Then
						apStrMenuBunruiCd2 = apStrMenuBunruiCd2 & ","
					End If	 
					apStrMenuBunruiCd2 = apStrMenuBunruiCd2 & objRS("ﾒﾆｭｰ分類CD")
				End If
				objRS.MoveNext
			Loop
			objRS.Close
		Case 2
		
			xStr = " SELECT ﾒﾆｭｰ分類区分,ﾒﾆｭｰ分類CD FROM M_ﾒﾆｭｰ分類選択" & _
				   " WHERE 企業CD = " & aglngKigyoCd & _
				   " AND Key区分 = 2" & _
				   " AND KeyCd = " & apGyotaiCd & _
				   " AND ﾒﾆｭｰCD = '" & agintMenuCd & "' "
	
			objRS.Open xStr,objConn
			apStrMenuBunruiCd1_Common = ""
			apStrMenuBunruiCd2_Common = ""
			Do Until objRS.EOF

				if objRS("ﾒﾆｭｰ分類区分") = "1" then
					If Not apStrMenuBunruiCd1_Common = "" Then
						apStrMenuBunruiCd1_Common = apStrMenuBunruiCd1_Common & ","
					End If
					apStrMenuBunruiCd1_Common = apStrMenuBunruiCd1_Common & objRS("ﾒﾆｭｰ分類CD")
				Else
					If Not apStrMenuBunruiCd2 = "" Then
						apStrMenuBunruiCd2_Common = apStrMenuBunruiCd2_Common & ","
					End If	 
					apStrMenuBunruiCd2_Common = apStrMenuBunruiCd2_Common & objRS("ﾒﾆｭｰ分類CD")
				End If
				objRS.MoveNext
			Loop
			objRS.Close
	End Select
	
	if apStrMenuBunruiCd1 = "" Then apStrMenuBunruiCd1 = "NOSELECT"
	if apStrMenuBunruiCd2 = "" Then apStrMenuBunruiCd2 = "NOSELECT"
	if apStrMenuBunruiCd1_Common = "" Then apStrMenuBunruiCd1_Common = "NOSELECT"
	if apStrMenuBunruiCd2_Common = "" Then apStrMenuBunruiCd2_Common = "NOSELECT"
end sub
%>

<%
function asGetRecipePrice
'************************************************************************
'*  関数名　　: asGetRecipePrice
'*  版数　　　: 001
'*  機能概要　: ﾚｼﾋﾟ情報取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/07/07 Ver 001 版数を001とする 
'*  更新履歴　: 2012/04/18 Rev 12.4.18 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'************************************************************************
Const KEY_RECIPEKAISOU	= 0	'ﾚｼﾋﾟ階層
Const KEY_KIHONSHOKUCD	= 1	'基本食材CD
Const KEY_KIGYOSHOKUCD	= 2	'企業食材CD
Const KEY_SIYOUSUURYO	= 3	'使用数量
Const KEY_CHORIBAIRITU	= 4	'調理倍率
Const KEY_YUUSENJUNNI	= 5	'優先順位
Const KEY2_KIHONSHOKUCD	= 0	'基本食材CD
Const KEY2_KIGYOSHOKUCD	= 1	'企業食材CD
Const KEY2_CHORI		= 2	'調理倍率
Const KEY2_BAIKA		= 3	'売価
Const KIHON		= 1	'基本食材（旧ﾒﾆｭｰ）
Const KIGYO		= 2	'企業食材（旧ﾒﾆｭｰ）
Const KIHONNEW	= 3	'基本食材（新ﾒﾆｭｰ）
Const KIGYONEW	= 4	'企業食材（新ﾒﾆｭｰ）
Dim xSql		'SQL文
Dim xRecCont	'処理レコード数
Dim xRecipeTbl()	'一時ﾚｼﾋﾟテーブル
Dim xBaikaTbl()		'一時食材売価テーブル
Dim xBaikaTblNew()	'一時食材売価テーブル
Dim xIdx			'一時INDEX
Dim xIdx2			'一時INDEX
Dim xKihonShokuCd	'一時基本食材CD
Dim xKihonShokuCdNew'一時基本食材CD
Dim xBaika			'一時売価
Dim xChori			'一時調理倍率
Dim xSuuryo			'一時使用数量
Dim apstrYoyakubi	'予約日（食材売価の判定基準用）
Dim apstrYoyakubiNew'新予約日（食材売価の判定基準用）
Dim apUseRecipe		'旧ﾒﾆｭｰの使用ﾚｼﾋﾟ情報
					'(1:M_店舗ﾚｼﾋﾟで新旧区分=1、3:M_店舗ﾚｼﾋﾟで新旧区分=0、4:M_ﾚｼﾋﾟで新旧区分=1、6:M_ﾚｼﾋﾟで新旧区分=0）
Dim apUseRecipeNew	'新ﾒﾆｭｰの使用ﾚｼﾋﾟ情報
					'(2:M_店舗ﾚｼﾋﾟで新旧区分=2、3:M_店舗ﾚｼﾋﾟで新旧区分=0、5:M_ﾚｼﾋﾟで新旧区分=2、6:M_ﾚｼﾋﾟで新旧区分=0）
Dim apstrShokuCd(4)	'食材CDリスト
	apstrShokuCd(KIHON) = ""
	apstrShokuCd(KIGYO) = ""
	apstrShokuCd(KIHONNEW) = ""
	apstrShokuCd(KIGYONEW) = ""
	
	'★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★
	'検索対象ﾚｼﾋﾟのチェックと、基本食材CD,企業食材CD,使用数量,調理倍率,優先順位（M_基本食材選択）情報取得
	apUseRecipe = 0
	apUseRecipeNew = 0
	xSql = "SELECT (CASE 新旧区分 WHEN 1 THEN 1 WHEN 2 THEN 2 ELSE 3 END) AS ﾚｼﾋﾟ階層,M_店舗ﾚｼﾋﾟ.基本食材CD"
	xSql = xSql & ",(CASE M_店舗ﾚｼﾋﾟ.食材CD WHEN '' THEN 企業食材CD ELSE 食材CD END) AS 企業食材CD"
	xSql = xSql & ",使用数量"
	xSql = xSql & ",(CASE M_店舗ﾚｼﾋﾟ.食材CD WHEN '' THEN 調理倍率 ELSE NULL END) AS 調理倍率"
	xSql = xSql & ",(CASE M_店舗ﾚｼﾋﾟ.食材CD WHEN '' THEN 優先順位 ELSE NULL END) AS 優先順位"
	xSql = xSql & " FROM M_店舗ﾚｼﾋﾟ"
	xSql = xSql & " LEFT JOIN (SELECT * FROM M_基本食材選択 WHERE 企業CD = " & aglngKigyoCd & ") AS W_基本食材選択"
	xSql = xSql & " ON M_店舗ﾚｼﾋﾟ.企業CD = W_基本食材選択.企業CD AND M_店舗ﾚｼﾋﾟ.基本食材CD = W_基本食材選択.基本食材CD"
	xSql = xSql & " WHERE M_店舗ﾚｼﾋﾟ.企業CD = " & aglngKigyoCd
	xSql = xSql & " AND 店舗CD = " & aglngTenpoCd
	xSql = xSql & " AND ﾒﾆｭｰCD = '" & agintMenuCd & "'"
	xSql = xSql & " AND ﾒﾆｭｰ区分=0"
	xSql = xSql & " "
	xSql = xSql & "UNION "
	xSql = xSql & "SELECT (CASE 新旧区分 WHEN 1 THEN 4 WHEN 2 THEN 5 ELSE 6 END) AS ﾚｼﾋﾟ階層,M_ﾚｼﾋﾟ.基本食材CD"
	xSql = xSql & ",(CASE M_ﾚｼﾋﾟ.食材CD WHEN '' THEN 企業食材CD ELSE 食材CD END) AS 企業食材CD"
	xSql = xSql & ",使用数量"
	xSql = xSql & ",(CASE M_ﾚｼﾋﾟ.食材CD WHEN '' THEN 調理倍率 ELSE NULL END) AS 調理倍率"
	xSql = xSql & ",(CASE M_ﾚｼﾋﾟ.食材CD WHEN '' THEN 優先順位 ELSE NULL END) AS 優先順位"
	xSql = xSql & " FROM M_ﾚｼﾋﾟ"
	xSql = xSql & " LEFT JOIN (SELECT * FROM M_基本食材選択 WHERE 企業CD = " & aglngKigyoCd & ") AS W_基本食材選択"
	xSql = xSql & " ON M_ﾚｼﾋﾟ.企業CD = W_基本食材選択.企業CD AND M_ﾚｼﾋﾟ.基本食材CD = W_基本食材選択.基本食材CD"
	xSql = xSql & " WHERE M_ﾚｼﾋﾟ.企業CD = " & aglngKigyoCd
	xSql = xSql & " AND 業態CD = " & apGyotaiCd
	xSql = xSql & " AND ﾒﾆｭｰCD = '" & agintMenuCd & "'"
	xSql = xSql & " AND ﾒﾆｭｰ区分=0 AND ﾚｼﾋﾟ区分=1"
	xSql = xSql & " ORDER BY 1,2,優先順位"
	
	select case cfMkArraySearchData(xSql,xRecCont,xRecipeTbl,False)
	case SQL_NG
	'エラー時の処理
		asHTMLComment(xSql)
		call asDisplayMsg(9925)
		exit function
	case SQL_DATA_NONE
	'データ無し処理
		'asHTMLComment(xSql)
		'asHTMLComment("レシピが存在しない")
		exit function
	end select
	
	'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
	'検索対象ﾚｼﾋﾟ階層の判定と食材CDリストの取得
	xKihonShokuCd = 0
	xKihonShokuCdNew = 0
	for xIdx = 0 to UBound(xRecipeTbl,2)
		select case xRecipeTbl(KEY_RECIPEKAISOU,xIdx)
		case 1
			if apUseRecipe = 0 or apUseRecipe = 1 then
				apUseRecipe = 1
				if IsNull(xRecipeTbl(KEY_KIGYOSHOKUCD,xIdx)) then
					apstrShokuCd(KIHON) = apstrShokuCd(KIHON) & "'" & xRecipeTbl(KEY_KIHONSHOKUCD,xIdx) & "',"
				else
					if xRecipeTbl(KEY_KIHONSHOKUCD,xIdx) = "" then
						apstrShokuCd(KIGYO) = apstrShokuCd(KIGYO) & "'" & xRecipeTbl(KEY_KIGYOSHOKUCD,xIdx) & "',"
					else
						if xRecipeTbl(KEY_KIHONSHOKUCD,xIdx) <> xKihonShokuCd then
							xKihonShokuCd = xRecipeTbl(KEY_KIHONSHOKUCD,xIdx)
							apstrShokuCd(KIGYO) = apstrShokuCd(KIGYO) & "'" & xRecipeTbl(KEY_KIGYOSHOKUCD,xIdx) & "',"
						end if
					end if
				end if
			end if
		case 2
			if apUseRecipeNew = 0 or apUseRecipeNew = 2 then
				apUseRecipeNew = 2
				if IsNull(xRecipeTbl(KEY_KIGYOSHOKUCD,xIdx)) then
					apstrShokuCd(KIHONNEW) = apstrShokuCd(KIHONNEW) & "'" & xRecipeTbl(KEY_KIHONSHOKUCD,xIdx) & "',"
				else
					if xRecipeTbl(KEY_KIHONSHOKUCD,xIdx) = "" then
						apstrShokuCd(KIGYONEW) = apstrShokuCd(KIGYONEW) & "'" & xRecipeTbl(KEY_KIGYOSHOKUCD,xIdx) & "',"
					else
						if xRecipeTbl(KEY_KIHONSHOKUCD,xIdx) <> xKihonShokuCdNew then
							xKihonShokuCdNew = xRecipeTbl(KEY_KIHONSHOKUCD,xIdx)
							apstrShokuCd(KIGYONEW) = apstrShokuCd(KIGYONEW) & "'" & xRecipeTbl(KEY_KIGYOSHOKUCD,xIdx) & "',"
						end if
					end if
				end if
			end if
		case 3
			if (apUseRecipe > 0 and apUseRecipe < 3) and (apUseRecipeNew > 0 and apUseRecipeNew < 3) then
				exit for
			end if
			if apUseRecipe = 0 or apUseRecipe = 3 then
				apUseRecipe = 3
				if IsNull(xRecipeTbl(KEY_KIGYOSHOKUCD,xIdx)) then
					apstrShokuCd(KIHON) = apstrShokuCd(KIHON) & "'" & xRecipeTbl(KEY_KIHONSHOKUCD,xIdx) & "',"
				else
					if xRecipeTbl(KEY_KIHONSHOKUCD,xIdx) = "" then
						apstrShokuCd(KIGYO) = apstrShokuCd(KIGYO) & "'" & xRecipeTbl(KEY_KIGYOSHOKUCD,xIdx) & "',"
					else
						if xRecipeTbl(KEY_KIHONSHOKUCD,xIdx) <> xKihonShokuCd then
							xKihonShokuCd = xRecipeTbl(KEY_KIHONSHOKUCD,xIdx)
							apstrShokuCd(KIGYO) = apstrShokuCd(KIGYO) & "'" & xRecipeTbl(KEY_KIGYOSHOKUCD,xIdx) & "',"
						end if
					end if
				end if
			end if
			if apUseRecipeNew = 0 or apUseRecipeNew = 3 then
				apUseRecipeNew = 3
				if IsNull(xRecipeTbl(KEY_KIGYOSHOKUCD,xIdx)) then
					apstrShokuCd(KIHONNEW) = apstrShokuCd(KIHONNEW) & "'" & xRecipeTbl(KEY_KIHONSHOKUCD,xIdx) & "',"
				else
					if xRecipeTbl(KEY_KIHONSHOKUCD,xIdx) = "" then
						apstrShokuCd(KIGYONEW) = apstrShokuCd(KIGYONEW) & "'" & xRecipeTbl(KEY_KIGYOSHOKUCD,xIdx) & "',"
					else
						if xRecipeTbl(KEY_KIHONSHOKUCD,xIdx) <> xKihonShokuCdNew then
							xKihonShokuCdNew = xRecipeTbl(KEY_KIHONSHOKUCD,xIdx)
							apstrShokuCd(KIGYONEW) = apstrShokuCd(KIGYONEW) & "'" & xRecipeTbl(KEY_KIGYOSHOKUCD,xIdx) & "',"
						end if
					end if
				end if
			end if
		case 4
			if (apUseRecipe > 0 and apUseRecipe < 4) and (apUseRecipeNew > 0 and apUseRecipeNew < 4) then
				exit for
			end if
			if apUseRecipe = 0 or apUseRecipe = 4 then
				apUseRecipe = 4
				if IsNull(xRecipeTbl(KEY_KIGYOSHOKUCD,xIdx)) then
					apstrShokuCd(KIHON) = apstrShokuCd(KIHON) & "'" & xRecipeTbl(KEY_KIHONSHOKUCD,xIdx) & "',"
				else
					if xRecipeTbl(KEY_KIHONSHOKUCD,xIdx) = "" then
						apstrShokuCd(KIGYO) = apstrShokuCd(KIGYO) & "'" & xRecipeTbl(KEY_KIGYOSHOKUCD,xIdx) & "',"
					else
						if xRecipeTbl(KEY_KIHONSHOKUCD,xIdx) <> xKihonShokuCd then
							xKihonShokuCd = xRecipeTbl(KEY_KIHONSHOKUCD,xIdx)
							apstrShokuCd(KIGYO) = apstrShokuCd(KIGYO) & "'" & xRecipeTbl(KEY_KIGYOSHOKUCD,xIdx) & "',"
						end if
					end if
				end if
			end if
		case 5
			if (apUseRecipe > 0 and apUseRecipe < 5) and (apUseRecipeNew > 0 and apUseRecipeNew < 5) then
				exit for
			end if
			if apUseRecipeNew = 0 or apUseRecipeNew = 5 then
				apUseRecipeNew = 5
				if IsNull(xRecipeTbl(KEY_KIGYOSHOKUCD,xIdx)) then
					apstrShokuCd(KIHONNEW) = apstrShokuCd(KIHONNEW) & "'" & xRecipeTbl(KEY_KIHONSHOKUCD,xIdx) & "',"
				else
					if xRecipeTbl(KEY_KIHONSHOKUCD,xIdx) = "" then
						apstrShokuCd(KIGYONEW) = apstrShokuCd(KIGYONEW) & "'" & xRecipeTbl(KEY_KIGYOSHOKUCD,xIdx) & "',"
					else
						if xRecipeTbl(KEY_KIHONSHOKUCD,xIdx) <> xKihonShokuCdNew then
							xKihonShokuCdNew = xRecipeTbl(KEY_KIHONSHOKUCD,xIdx)
							apstrShokuCd(KIGYONEW) = apstrShokuCd(KIGYONEW) & "'" & xRecipeTbl(KEY_KIGYOSHOKUCD,xIdx) & "',"
						end if
					end if
				end if
			end if
		case 6
			if (apUseRecipe > 0 and apUseRecipe < 6) and (apUseRecipeNew > 0 and apUseRecipeNew < 6) then
				exit for
			end if
			if apUseRecipe = 0 or apUseRecipe = 6 then
				apUseRecipe = 6
				if IsNull(xRecipeTbl(KEY_KIGYOSHOKUCD,xIdx)) then
					apstrShokuCd(KIHON) = apstrShokuCd(KIHON) & "'" & xRecipeTbl(KEY_KIHONSHOKUCD,xIdx) & "',"
				else
					if xRecipeTbl(KEY_KIHONSHOKUCD,xIdx) = "" then
						apstrShokuCd(KIGYO) = apstrShokuCd(KIGYO) & "'" & xRecipeTbl(KEY_KIGYOSHOKUCD,xIdx) & "',"
					else
						if xRecipeTbl(KEY_KIHONSHOKUCD,xIdx) <> xKihonShokuCd then
							xKihonShokuCd = xRecipeTbl(KEY_KIHONSHOKUCD,xIdx)
							apstrShokuCd(KIGYO) = apstrShokuCd(KIGYO) & "'" & xRecipeTbl(KEY_KIGYOSHOKUCD,xIdx) & "',"
						end if
					end if
				end if
			end if
			if apUseRecipeNew = 0 or apUseRecipeNew = 6 then
				apUseRecipeNew = 6
				if IsNull(xRecipeTbl(KEY_KIGYOSHOKUCD,xIdx)) then
					apstrShokuCd(KIHONNEW) = apstrShokuCd(KIHONNEW) & "'" & xRecipeTbl(KEY_KIHONSHOKUCD,xIdx) & "',"
				else
					if xRecipeTbl(KEY_KIHONSHOKUCD,xIdx) = "" then
						apstrShokuCd(KIGYONEW) = apstrShokuCd(KIGYONEW) & "'" & xRecipeTbl(KEY_KIGYOSHOKUCD,xIdx) & "',"
					else
						if xRecipeTbl(KEY_KIHONSHOKUCD,xIdx) <> xKihonShokuCdNew then
							xKihonShokuCdNew = xRecipeTbl(KEY_KIHONSHOKUCD,xIdx)
							apstrShokuCd(KIGYONEW) = apstrShokuCd(KIGYONEW) & "'" & xRecipeTbl(KEY_KIGYOSHOKUCD,xIdx) & "',"
						end if
					end if
				end if
			end if
		end select
	next
	asTimeCheckPoint("検索対象ﾚｼﾋﾟのチェック後")
	
	for xIdx = 1 to 4
		if apstrShokuCd(xIdx) <> "" then
			apstrShokuCd(xIdx) = Left(apstrShokuCd(xIdx), Len(apstrShokuCd(xIdx)) - 1)
		end if
	next
	
	'★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★
	'調理倍率,売価の取得（旧メニュー）
	'asHTMLComment("apstrShokuCd(KIHON)=(" & apstrShokuCd(KIHON) & ")")
	'asHTMLComment("apstrShokuCd(KIGYO)=(" & apstrShokuCd(KIGYO) & ")")
	'予約日取得
	if agstrStaYearOld = "" then
		apstrYoyakubi = Format(now,"yyyy/mm/dd")
	else
		apstrYoyakubi = agstrStaYearOld & "/" & agstrStaMonthOld & "/" & agstrStaDayOld
	end if
	xSql = ""
	if apstrShokuCd(KIHON) <> "" then
		xSql = xSql & "SELECT 基本食材CD,NULL AS 企業食材CD,1 AS 調理倍率,標準単価 AS 売価"
		xSql = xSql & " FROM M_基本食材"
		xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd
		xSql = xSql & " AND 基本食材CD IN (" & apstrShokuCd(KIHON) & ")"
		if apstrShokuCd(KIGYO) <> "" then
			xSql = xSql & " "
			xSql = xSql & "UNION "
		end if
	end if
	if apstrShokuCd(KIGYO) <> "" then
		xSql = xSql & "SELECT NULL AS 基本食材CD,企業食材CD,調理倍率"
		xSql = xSql & ",(CASE 半製品区分 WHEN 1 THEN 半製品原価 ELSE"
		xSql = xSql & "(CASE WHEN 新仕入先開始日>'" & apstrYoyakubi & "'"
		xSql = xSql & " THEN (CASE WHEN 新単価開始日>'" & apstrYoyakubi & "' THEN 店舗旧売価 ELSE 店舗新売価 END)"
		xSql = xSql & " ELSE (CASE WHEN 新新単価開始日>'" & apstrYoyakubi & "' THEN 新店舗旧売価 ELSE 新店舗新売価 END)"
		xSql = xSql & "END) END) 売価"
		xSql = xSql & " FROM VM_企業店舗食材"
		xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd
		xSql = xSql & " AND 店舗CD = " & aglngTenpoCd
		xSql = xSql & " AND 企業食材CD IN (" & apstrShokuCd(KIGYO) & ")"
	end if
	
	if xSql <> "" then
		select case cfMkArraySearchData(xSql,xRecCont,xBaikaTbl,False)
		case SQL_NG
		'エラー時の処理
			asHTMLComment(xSql)
			call asDisplayMsg(9926)
			exit function
		case SQL_DATA_NONE
		'データ無し処理
			'asHTMLComment(xSql)
			'食材が店舗で使用可能でない？
			exit function
		end select
		asTimeCheckPoint("調理倍率,売価の取得（旧メニュー）後")
	end if
	
	'★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★
	'調理倍率,売価の取得（新メニュー）
	'asHTMLComment("apstrShokuCd(KIHONNEW)=(" & apstrShokuCd(KIHONNEW) & ")")
	'asHTMLComment("apstrShokuCd(KIGYONEW)=(" & apstrShokuCd(KIGYONEW) & ")")
	'新予約日取得
	if agstrStaYearNew = "" or apUseRecipeNew = 0 then
		apstrYoyakubiNew = ""
		apUseRecipeNew = 0
	else
		apstrYoyakubiNew = agstrStaYearNew & "/" & agstrStaMonthNew & "/" & agstrStaDayNew
		
		xSql = ""
		if apstrShokuCd(KIHONNEW) <> "" then
			xSql = xSql & "SELECT 基本食材CD,NULL AS 企業食材CD,1 AS 調理倍率,標準単価 AS 売価"
			xSql = xSql & " FROM M_基本食材"
			xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd
			xSql = xSql & " AND 基本食材CD IN (" & apstrShokuCd(KIHONNEW) & ")"
			if apstrShokuCd(KIGYONEW) <> "" then
				xSql = xSql & " "
				xSql = xSql & "UNION "
			end if
		end if
		if apstrShokuCd(KIGYONEW) <> "" then
			xSql = xSql & "SELECT NULL AS 基本食材CD,企業食材CD,調理倍率"
			xSql = xSql & ",(CASE 半製品区分 WHEN 1 THEN 半製品原価 ELSE"
			xSql = xSql & "(CASE WHEN 新仕入先開始日>'" & apstrYoyakubiNew & "'"
			xSql = xSql & " THEN (CASE WHEN 新単価開始日>'" & apstrYoyakubiNew & "' THEN 店舗旧売価 ELSE 店舗新売価 END)"
			xSql = xSql & " ELSE (CASE WHEN 新新単価開始日>'" & apstrYoyakubiNew & "' THEN 新店舗旧売価 ELSE 新店舗新売価 END)"
			xSql = xSql & "END) END) 売価"
			xSql = xSql & " FROM VM_企業店舗食材"
			xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd
			xSql = xSql & " AND 店舗CD = " & aglngTenpoCd
			xSql = xSql & " AND 企業食材CD IN (" & apstrShokuCd(KIGYONEW) & ")"
		end if
		
		if xSql <> "" then
			select case cfMkArraySearchData(xSql,xRecCont,xBaikaTblNew,False)
			case SQL_NG
			'エラー時の処理
				asHTMLComment(xSql)
				call asDisplayMsg(9927)
				exit function
			case SQL_DATA_NONE
			'データ無し処理
				'asHTMLComment(xSql)
				'食材が店舗で使用可能でない？
				exit function
			end select
		end if
		asTimeCheckPoint("調理倍率,売価の取得（新メニュー）後")
	end if
	
	'★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★
	'ﾚｼﾋﾟ原価、新ﾚｼﾋﾟ原価の計算
	'asHTMLComment("apUseRecipe=" & apUseRecipe & ", apUseRecipeNew=" & apUseRecipeNew)
	'(売価/調理倍率)*使用数量=金額、SUM(金額)=ﾚｼﾋﾟ原価
	xKihonShokuCd = ""
	xKihonShokuCdNew = ""
	apLngRecipePrice = 0
	apLngRecipePriceNew = 0
	for xIdx = 0 to UBound(xRecipeTbl,2)
		if apUseRecipe = xRecipeTbl(KEY_RECIPEKAISOU,xIdx) then
			xBaika = 0
			xSuuryo = 0
			xChori = 1
			if xRecipeTbl(KEY_KIHONSHOKUCD,xIdx) = "" or xKihonShokuCd <> xRecipeTbl(KEY_KIHONSHOKUCD,xIdx) then
				xKihonShokuCd = xRecipeTbl(KEY_KIHONSHOKUCD,xIdx)
				xSuuryo = xRecipeTbl(KEY_SIYOUSUURYO,xIdx)
				if IsNull(xRecipeTbl(KEY_KIGYOSHOKUCD,xIdx)) then
					for xIdx2 = 0 to UBound(xBaikaTbl,2)
						'基本食材CD
						if xRecipeTbl(KEY_KIHONSHOKUCD,xIdx) = xBaikaTbl(KEY2_KIHONSHOKUCD,xIdx2) then
							xBaika = xBaikaTbl(KEY2_BAIKA,xIdx2)
							if Not(IsNull(xBaikaTbl(KEY2_CHORI,xIdx2))) and xBaikaTbl(KEY2_CHORI,xIdx2) > 0 then
								xChori = xBaikaTbl(KEY2_CHORI,xIdx2)
							else
								xChori = 1
							end if
							exit for
						end if
					next
				else
					for xIdx2 = 0 to UBound(xBaikaTbl,2)
						'企業食材CD
						if xRecipeTbl(KEY_KIGYOSHOKUCD,xIdx) = xBaikaTbl(KEY2_KIGYOSHOKUCD,xIdx2) then
							xKihonShokuCd = xRecipeTbl(KEY_KIHONSHOKUCD,xIdx)
							xBaika = xBaikaTbl(KEY2_BAIKA,xIdx2)
							if Not(IsNull(xRecipeTbl(KEY_CHORIBAIRITU,xIdx))) and xRecipeTbl(KEY_CHORIBAIRITU,xIdx) > 0 then
								xChori = xRecipeTbl(KEY_CHORIBAIRITU,xIdx)
							elseif Not(IsNull(xBaikaTbl(KEY2_CHORI,xIdx2))) and xBaikaTbl(KEY2_CHORI,xIdx2) > 0 then
								xChori = xBaikaTbl(KEY2_CHORI,xIdx2)
							else
								xChori = 1
							end if
						end if
					next
				end if
				'asHTMLComment("旧：KIHONSHOKUCD=" & xRecipeTbl(KEY_KIHONSHOKUCD,xIdx) _
				' & " KIGYOSHOKUCD=" & xRecipeTbl(KEY_KIGYOSHOKUCD,xIdx) _
				' & " xBaika=" & xBaika _
				' & " xSuuryo=" & xSuuryo _
				' & " xChori=" & xChori _
				' & " CLng(xBaika * xSuuryo / xChori)=" & CLng(xBaika * xSuuryo / xChori))
				apLngRecipePrice = apLngRecipePrice + CLng(xBaika * xSuuryo / xChori)
			end if
		end if
		if apUseRecipeNew = xRecipeTbl(KEY_RECIPEKAISOU,xIdx) then
			xBaika = 0
			xSuuryo = 0
			xChori = 1
			if xRecipeTbl(KEY_KIHONSHOKUCD,xIdx) = "" or xKihonShokuCdNew <> xRecipeTbl(KEY_KIHONSHOKUCD,xIdx) then
				xKihonShokuCdNew = xRecipeTbl(KEY_KIHONSHOKUCD,xIdx)
				xSuuryo = xRecipeTbl(KEY_SIYOUSUURYO,xIdx)
				if IsNull(xRecipeTbl(KEY_KIGYOSHOKUCD,xIdx)) then
					for xIdx2 = 0 to UBound(xBaikaTblNew,2)
						'基本食材CD
						if xRecipeTbl(KEY_KIHONSHOKUCD,xIdx) = xBaikaTblNew(KEY2_KIHONSHOKUCD,xIdx2) then
							xBaika = xBaikaTblNew(KEY2_BAIKA,xIdx2)
							if Not(IsNull(xBaikaTblNew(KEY2_CHORI,xIdx2))) and xBaikaTblNew(KEY2_CHORI,xIdx2) > 0 then
								xChori = xBaikaTblNew(KEY2_CHORI,xIdx2)
							else
								xChori = 1
							end if
							exit for
						end if
					next
				else
					for xIdx2 = 0 to UBound(xBaikaTblNew,2)
						'企業食材CD
						if xRecipeTbl(KEY_KIGYOSHOKUCD,xIdx) = xBaikaTblNew(KEY2_KIGYOSHOKUCD,xIdx2) then
							xKihonShokuCdNew = xRecipeTbl(KEY_KIHONSHOKUCD,xIdx)
							xBaika = xBaikaTblNew(KEY2_BAIKA,xIdx2)
							if Not(IsNull(xRecipeTbl(KEY_CHORIBAIRITU,xIdx))) and xRecipeTbl(KEY_CHORIBAIRITU,xIdx) > 0 then
								xChori = xRecipeTbl(KEY_CHORIBAIRITU,xIdx)
							elseif Not(IsNull(xBaikaTblNew(KEY2_CHORI,xIdx2))) and xBaikaTblNew(KEY2_CHORI,xIdx2) > 0 then
								xChori = xBaikaTblNew(KEY2_CHORI,xIdx2)
							else
								xChori = 1
							end if
						end if
					next
				end if
				'asHTMLComment("新：KIHONSHOKUCD=" & xRecipeTbl(KEY_KIHONSHOKUCD,xIdx) _
				' & " KIGYOSHOKUCD=" & xRecipeTbl(KEY_KIGYOSHOKUCD,xIdx) _
				' & " xBaika=" & xBaika _
				' & " xSuuryo=" & xSuuryo _
				' & " xChori=" & xChori _
				' & " CLng(xBaika * xSuuryo / xChori)=" & CLng(xBaika * xSuuryo / xChori))
				apLngRecipePriceNew = apLngRecipePriceNew + CLng(xBaika * xSuuryo / xChori)
			end if
		end if
	next
	
	asTimeCheckPoint("ﾚｼﾋﾟ原価、新ﾚｼﾋﾟ原価の計算完了")
End function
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
'*            : Rev 23.1.20  V2A9-293 販売チャネル別利益管理機能の作成について  by 白水
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
	case 1
		apstrMsg = "店舗コード「" & aglngTenpoCd & "」は、データが削除されています"
	case 2
		apstrMsg = "メニューコード「" & agintMenuCd & "」は、データが削除されています"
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
	case 99
		apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	case else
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
		<table BORDER="0" CELLSPACING="1" CELLPADDING="1" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
				<center>
				<font color="red"><strong><%=apstrMsg%></strong></font><!--<%=apintMsgCd%>-->
			<%
			if apintMsgCd=3 then
			%>
				<form action="meisai.asp" method="post" target="fraMeisai" id="form1" name="form1">
					<input type="hidden" name="hidPhase" value="3">
					<input type="hidden" name="txtMenuCd" value="<% = agintMenuCd %>">
					<input type="hidden" name="selTenpoCd" value="<% = aglngTenpoCd %>">
					<input type="hidden" name="hidMenuNm" value="<% = agstrMenuNm %>">
					<input type="hidden" name="apstrMenuBunruiArray1" value="<% = apstrMenuBunruiArray1 %>">
					<input type="hidden" name="apstrMenuBunruiArray2" value="<% = apstrMenuBunruiArray2 %>">
                    <input type="hidden" name="hidHanbaichCd" value="<% = agintHanbaichCd %>">
					<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1"></form>
			<%
			end if
			%>
				</center></td></tr>
		</table>
		<!--<%=Err.Number%>:<%=Err.Description%>-->
	</body>
	
	</html>
<% 
End sub

sub asTimerHtmlCommentStart
	if USE_TIMER then
		agTimerFirst = Timer
		agBuffer = vbCRLF & "<!-- Timer : 計測START -->"
	end if
end sub
sub asTimeCheckPoint(apMsg)
Dim apTime
	if USE_TIMER then
		apTime = Timer - agTimerFirst
		agBuffer = agBuffer & vbCRLF & "<!-- Timer : " & Right("         " & FormatNumber(apTime,2),9) & " : " & apMsg & " -->"
	end if
end sub
sub asTimerHtmlCommentEnd
	if USE_TIMER then
		agBuffer = agBuffer & vbCRLF & "<!-- Timer : 計測END -->" & vbCRLF
		Response.Write agBuffer
	end if
end sub
Sub asHTMLComment(xMsg)
	Response.Write vbCRLF & "<!--" & xMsg & "-->"
End sub
%>

<script Language="JavaScript">
<!--
	//ブラウザの戻るﾎﾞﾀﾝの無効化
	history.forward(); 
-->
</script>