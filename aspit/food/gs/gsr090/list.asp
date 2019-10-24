<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="./apcommon.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->
<%
'************************************************************************
'*  ファイル名      : list.asp
'*  版数            : 001
'*  機能概要        : 検索条件を表示
'*  備考            :
'*  更新履歴        : 2001/04/16 Ver 001 版数を001とする  by 田中
'*                  : 2006/09/27 Ver 6.9.27 検索条件追加 ActiveReport2.0化 FC対応 by T.Yoshimura
'*                  : 2009/03/04 Ver 9.3.4  イートアンド対応 by 北原
'*          		: 2010/04/07 Rev 10.4.7 FCｼﾞｰ機能追加、SVR対応、帳票SVF化　by 田中
'*　　　　　　　　　: 2010/12/21 Rev 10.12.21 仕入先別、店舗/仕入先別出力を追加　by 神田
'*					: 2012/12/25 Rev 12.12.25 帳票のポップアップ機能追加　by 渡邉
'*					: 2018/09/18 Rev 12.12.20 No.18_037 レスポンス改善(s-867)　by 松尾み
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = PURCHASE_STYLESHEET %>">
<title>食材別仕入表(店舗単位)</title>
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
	history.forward();
-->
</script>
</head>

<%
'グローバル定数定義
Const COL1_WIDTH = "80px"
Const COL2_WIDTH = "250px"
Const COL3_WIDTH = "80px"
Const COL4_WIDTH = "175px"
'Const COL5_WIDTH = "80px"
'agstrFCZeeData用
Const IDXZ_KigyoCd = 0		'企業CD
Const IDXZ_KigyoCd2 = 2		'企業CD2
'agarrTenpoDataTbl用
Const IDXT_KigyoCd = 0		'企業CD
Const IDXT_KigyoCd2 = 3		'企業CD2
Const IDXT_KigyoTenpoCd = 1	'企業店舗CD
Const IDXT_TenpoNm = 2		'店舗名称
'agstrDaibunruiData用
Const IDXD_KigyoCd = 0		'企業CD
Const IDXD_BunruiCd = 1		'大分類CD
Const IDXD_BunruiNm = 2		'大分類名称
'agstrShiiresakiData用
Const IDXS_KigyoCd = 0		'企業CD
Const IDXS_ShiireCdNm = 1	'仕入先CD.仕入先略称
Const IDXS_ShiireNm = 2		'仕入先略称
Const IDXS_ForOrder = 3		'ForOrder(仕入先CD)

'グローバル変数定義
Dim aglngKigyoCd		'引継企業CD
Dim aglngTenpoCd		'引継店舗CD
Dim agStartDay			'月度初日
Dim agEndDay			'月度最終日
Dim agboolBumonFlg		'部門存在フラグ
Dim agboolKingkuKbnFlg	'金額表示区分フラグ

Dim aglngKigyoCnt			'企業検索結果データ
Dim agstrKigyoData()		'企業検索データ総数
Dim agstrKigyoResult
Dim agarrTenpoDataTbl()		'検索結果(店舗)データ
Dim aglngTenpoCnt			'検索結果(店舗)件数
Dim agstrTenpoData
Dim agstrDaibunruiData()	'検索結果(大分類)データ
Dim aglngDaibunruiCnt		'検索結果(大分類)件数
Dim agstrShiiresakiData()	'検索結果(仕入先)データ
Dim aglngShiiresakiCnt		'検索結果(仕入先)件数
Dim apstrKitenbi			'基点日
	
Dim apstrSvrUserId			'SVRﾕｰｻﾞID(ﾛｸﾞｵﾝﾕｰｻﾞID)
Dim agintFlg				'フラグ

	Call asMain()
	
Sub asMain
'************************************************************************
'*  関数名      : Sub asMain()
'*  版数        : 001
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2006/09/27 Ver 6.9.27 検索条件追加 ActiveReport2.0化 FC対応 by T.Yoshimura
'*              : 2009/03/04 Ver 9.3.4  イートアンド対応 by 北原
'************************************************************************
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ １．セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ２．Session変数取得
	aglngKigyoCd = Session("wk_ComCD")
	aglngTenpoCd = Session("wk_BrcCD")
	apstrSvrUserId = Session("LogonId")
	agintFlg = SESSION("WK_COMTYPE")
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ３．DB接続
	If Not(cfConnectDatabase) Then
		Call asErrorHTML(99)
		Exit Sub
	End If
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ４．月度初日、月度最終日取得
	If Not(afGet_Kessan()) Then
		Call cfCloseDatabase
		Exit Sub
	End If
	
	'M_企業を検索し、データを配列に格納
	If (SESSION("PROCID") = "GSR091" or SESSION("PROCID") = "GSR092") Then
		If Not(afGetKigyoM()) Then
			Call cfCloseDatabase
			Exit Sub
		End If
	End If

	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ５．本部ユーザの場合→M_店舗を検索し、データを配列に格納
	If agintFlg <> 4 Then
		If Not(afGet_TenpoM()) Then
			Call cfCloseDatabase
			Exit Sub
		End If
	End If
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ６．部門存在チェック
	If Not(afGet_BumonM()) Then
		Call cfCloseDatabase
		Exit Sub
	End If
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ７．M_大分類を検索し、データを配列に格納
	If Not(afGet_DaibunruiM()) Then
		Call cfCloseDatabase
		Exit Sub
	End If
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ８．M_企業仕入先を検索し、データを配列に格納
	If Not(afGet_ShiiresakiM()) Then
		Call cfCloseDatabase
		Exit Sub
	End If

	call csOpenTenpoSubWinS_multiChk()
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ９９９．画面出力
	Call asMakeHTML
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ９９．DB接続解除
	Call cfCloseDatabase
	
End Sub


Sub asMakeHTML
'************************************************************************
'*  関数名      : Sub asMakeHTML()
'*  版数        : 001
'*  機能概要    : HTML作成処理
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2006/09/27 Ver 6.9.27 検索条件追加 ActiveReport2.0化 FC対応 by T.Yoshimura
'*              : 2009/03/04 Ver 9.3.4  イートアンド対応 by 北原
'************************************************************************
Dim xIdx				'一時INDEX
Dim xCols1				'一時値(仕入日のcolspan)
Dim xCols7				'一時値(仕入先名のcolspan)
Dim xCols8				'一時値(食材コードのcolspan)

Dim aplngYear_First		'年始め
Dim aplngYear_Last		'年終わり
Dim apintYear_From		'仕入日Fromの年
Dim apintMonth_From		'仕入日Fromの月
Dim apintDay_From		'仕入日Fromの日
Dim apintYear_To		'仕入日Toの年
Dim apintMonth_To		'仕入日Toの月
Dim apintDay_To			'仕入日Toの日

	If agintFlg <> 4 Then
		xCols1 = 4
		xCols7 = 4
		xCols8 = 4
	Else
		xCols7 = 2
		xCols8 = 2
		If agboolBumonFlg Then
			xCols1 = 2
		Else
			xCols1 = 2
		End If
	End If
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ 年月算出
	aplngYear_First = DatePart("yyyy",dateadd("yyyy",-2,now))
	aplngYear_Last = DatePart("yyyy",dateadd("yyyy",2,now))
	apintYear_From = CInt(Left(agStartDay,4))
	apintMonth_From = CInt(Mid(agStartDay,6,2))
	apintDay_From = CInt(Right(agStartDay,2))
	apintYear_To = CInt(Left(agEndDay,4))
	apintMonth_To = CInt(Mid(agEndDay,6,2))
	apintDay_To = CInt(Right(agEndDay,2))
	
	'FC区分=1の存在ﾁｪｯｸ
	if afFCCheck=false then exit sub
	'第１・２コンボボックス作成
	If (SESSION("PROCID") = "GSR091" or SESSION("PROCID") = "GSR092") Then
		cgstrSecondValueNm	= "valTenpo"					'リストボックスVALUE JavaScript格納配列名
		cgstrSecondTextNm = "txtTenpo"						'リストボックスTEXT JavaScript格納配列名
		cgstrSecondCountNm	= "cntTenpo"					'リストカウント JavaScript格納配列名
		call csMoveArray(agstrKigyoData,cgintFirst)			'配列セット（第１コンボボックス用：企業）
		call csMoveArray(agarrTenpoDataTbl,cgintSecond)		'配列セット(第２コンボボックス：店舗)
		if Session("PROCID") = "GSR091" then
			call csMakeSecondArray(SQL_SUCCESS,aglngKigyoCnt,IDXZ_KigyoCd,IDXT_KigyoCd,IDXT_KigyoTenpoCd,IDXT_TenpoNm)	'配列セット
		else
			call csMakeSecondArray(SQL_SUCCESS,aglngKigyoCnt,IDXZ_KigyoCd2,IDXT_KigyoCd2,IDXT_KigyoTenpoCd,IDXT_TenpoNm)	'配列セット
		end if

		cgstrSecondValueNm	= "valBunrui"					'リストボックスVALUE JavaScript格納配列名
		cgstrSecondTextNm = "txtBunrui"						'リストボックスTEXT JavaScript格納配列名
		cgstrSecondCountNm	= "cntBunrui"					'リストカウント JavaScript格納配列名
		call csMoveArray(agstrKigyoData,cgintFirst)			'配列セット（第１コンボボックス用：企業）
		call csMoveArray(agstrDaibunruiData,cgintSecond)	'配列セット(第２コンボボックス：大分類)
		if Session("PROCID") = "GSR091" then
			call csMakeSecondArray(SQL_SUCCESS,aglngKigyoCnt,IDXZ_KigyoCd,IDXD_KigyoCd,IDXD_BunruiCd,IDXD_BunruiNm)	'配列セット
		else
			call csMakeSecondArray(SQL_SUCCESS,aglngKigyoCnt,IDXZ_KigyoCd2,IDXD_KigyoCd,IDXD_BunruiCd,IDXD_BunruiNm)	'配列セット
		end if
		cgstrSecondValueNm	= "valShiire"					'リストボックスVALUE JavaScript格納配列名
		cgstrSecondTextNm = "txtShiire"						'リストボックスTEXT JavaScript格納配列名
		cgstrSecondCountNm	= "cntShiire"					'リストカウント JavaScript格納配列名
		call csMoveArray(agstrKigyoData,cgintFirst)			'配列セット（第１コンボボックス用：企業）
		call csMoveArray(agstrShiiresakiData,cgintSecond)	'配列セット(第２コンボボックス：仕入先)
		if Session("PROCID") = "GSR091" then
			call csMakeSecondArray(SQL_SUCCESS,aglngKigyoCnt,IDXZ_KigyoCd,IDXS_KigyoCd,IDXS_ForOrder,IDXS_ShiireNm)	'配列セット
		else
			call csMakeSecondArray(SQL_SUCCESS,aglngKigyoCnt,IDXZ_KigyoCd2,IDXS_KigyoCd,IDXS_ForOrder,IDXS_ShiireNm)	'配列セット
		end if
		'JavaScript関数csChgSecondListValue生成
		Call csChgSecondListValue
		'agstrKigyoData(IDXZ_KigyoCd,1) = aglngKigyoCd
	End If
	
	call csGetCookie	'クッキー取得関数の呼び出し
	call csSetCookie	'クッキー設定関数の呼び出し
%>
<SCRIPT LANGUAGE="JavaScript">
<!--
//プレビューボタン押下時チェック処理
function afPreview_Chk()
{
	//仕入日(From,To)妥当チェック
	<% csChkDate "frmSearch.ShiireFrom_Year", _
				 "frmSearch.ShiireFrom_Month", _
				 "frmSearch.ShiireFrom_Day" %>
	<% csChkDate "frmSearch.ShiireTo_Year", _
				 "frmSearch.ShiireTo_Month", _
				 "frmSearch.ShiireTo_Day" %>
	
	//仕入日(From,To)大小比較チェック
	<% csDatecompare "frmSearch.ShiireFrom_Year", _
					 "frmSearch.ShiireFrom_Month", _
					 "frmSearch.ShiireFrom_Day", _
					 "frmSearch.ShiireTo_Year", _
					 "frmSearch.ShiireTo_Month", _
					 "frmSearch.ShiireTo_Day" %>
	// 仕入日From・Toの曜日名を取得
	var youbi = new Array("日","月","火","水","木","金","土");
	// From
	var yyyy = frmSearch.ShiireFrom_Year.value;
	var mm = frmSearch.ShiireFrom_Month.value;
	var dd = frmSearch.ShiireFrom_Day.value;
	var youbiFrom = youbi[new Date(yyyy,mm-1,dd).getDay()];
	// To
	var yyyy = frmSearch.ShiireTo_Year.value;
	var mm = frmSearch.ShiireTo_Month.value;
	var dd = frmSearch.ShiireTo_Day.value;
	var youbiTo = youbi[new Date(yyyy,mm-1,dd).getDay()];
	var kikan = frmSearch.ShiireFrom_Year.value + '年';
	kikan = kikan + frmSearch.ShiireFrom_Month.value + '月';
	kikan = kikan + frmSearch.ShiireFrom_Day.value + '日('+ youbiFrom + ')';
	kikan = kikan + '～';
	kikan = kikan + frmSearch.ShiireTo_Year.value + '年';
	kikan = kikan + frmSearch.ShiireTo_Month.value + '月';
	kikan = kikan + frmSearch.ShiireTo_Day.value + '日('+ youbiTo + ')';
	frmSearch.hidKikan.value = kikan;
	
	// 設定値の取得
<%
	If agintFlg <> 4 Then
%>	var apintTani = afGetRadioSelectedValue(frmSearch.radTani_T, 0);
	var apintChikukei = afGetRadioSelectedValue(frmSearch.rdoChiku, 0);
	var apintSougokei = afGetRadioSelectedValue(frmSearch.rdoGokei, 0);
<%
	Else
%>	var apintTani = 0;
	var apintChikukei = 1;
	var apintSougokei = 3;
<%
	End If
	
	If agintFlg <> 4 or agboolBumonFlg Then
%>	var apintMeisai = afGetRadioSelectedValue(frmSearch.rdoMeisai, 0);
<%
	Else
%>	var apintMeisai = 0;
<%
	End If
	
	If agintFlg <> 4 and agboolKingkuKbnFlg Then
%>	var apintKingakuKbn = afGetRadioSelectedValue(frmSearch.rdoKingakuKbn, 0);
<%
	Else
%>	var apintKingakuKbn = 0;
<%
	End If
%>	var apintShiirekei = afGetRadioSelectedValue(frmSearch.rdoShiirekei, 0);
	if (apintSougokei==3 && apintChikukei==1 && apintMeisai==3){
		alert("表示単位は全て無は選択できません");
		return false;
	}
	if (frmSearch.selDaibunruiList.value==""){
		alert("大分類を選択してください");
		return false;
	}
	if (frmSearch.selTenpoList.value==""){
		alert("店舗を選択してください");
		return false;
	}
	if (frmSearch.selShiiresakiList.value==""){
		alert("仕入先を選択してください");
		return false;
	}
	var xintPop       = frmSearch.hidPop.value;
	
	// Cookieに値の設定
	csSetCookie("DefaultTani", apintTani);
	csSetCookie("DefaultChikukei", apintChikukei);
	csSetCookie("DefaultSougokei", apintSougokei);
	csSetCookie("DefaultMeisai", apintMeisai);
	csSetCookie("DefaultShiirekei", apintShiirekei);
	csSetCookie("DefaultKingakuKbn", apintKingakuKbn);
	csSetCookie("DefaultPop"       , xintPop);
	return true;
}

//ラジオボタンの選択値取得
function afGetRadioSelectedValue(radioButton, intDefault)
{
	var apIdx;
	for (apIdx = 0; apIdx < radioButton.length; apIdx++) {
		if (radioButton[apIdx].checked) {
			return radioButton[apIdx].value;
		}
	}
	return intDefault;
}

// デフォルト値の設定
function asGetDefaultValue()
{
	var apIdx;
	// Cookieより値の取得
	var apintTani = csGetCookie("DefaultTani");
	var apintChikukei = csGetCookie("DefaultChikukei");
	var apintSougokei = csGetCookie("DefaultSougokei");
	var apintMeisai = csGetCookie("DefaultMeisai");
	var apintShiirekei = csGetCookie("DefaultShiirekei");
	var apintKingakuKbn = csGetCookie("DefaultKingakuKbn");
	var apstrChikulbl = new Array('地区計','業態計');
	var xintPop       = csGetCookie("DefaultPop");
	
	// 規定値
	if (apintTani=="") {apintTani=0};
	if (apintChikukei=="") {apintChikukei=0};
<%
	If (SESSION("PROCID") = "GSR091" or SESSION("PROCID") = "GSR092") Then
%>	if (apintSougokei=="") {apintSougokei=0};
<%
	Else
%>	if (apintSougokei=="") {apintSougokei=1};
<%
	End If
%>	if (apintMeisai=="") {apintMeisai=0};
	if (apintShiirekei=="") {apintShiirekei=0};
	if (apintKingakuKbn=="") {apintKingakuKbn=0};
	if (xintPop       == "") {xintPop = 0};
	
	// 取得値の設定
<%
	If agintFlg <> 4 Then
%>	//出力単位
	for (apIdx = 0; apIdx < frmSearch.radTani_T.length; apIdx++) {
		if (frmSearch.radTani_T[apIdx].value == apintTani) {
			frmSearch.radTani_T[apIdx].checked = true;
			idChikukei.innerText=apstrChikulbl[apIdx];
		}
	}
	//地区計
	for (apIdx = 0; apIdx < frmSearch.rdoChiku.length; apIdx++) {
		if (frmSearch.rdoChiku[apIdx].value == apintChikukei) {
			frmSearch.rdoChiku[apIdx].checked = true;
		}
	}
	//総合計
	for (apIdx = 0; apIdx < frmSearch.rdoGokei.length; apIdx++) {
		if (frmSearch.rdoGokei[apIdx].value == apintSougokei) {
			frmSearch.rdoGokei[apIdx].checked = true;
		}
	}
<%
	End If
	
	If agintFlg <> 4 or agboolBumonFlg Then
%>	//明細
	for (apIdx = 0; apIdx < frmSearch.rdoMeisai.length; apIdx++) {
		if (frmSearch.rdoMeisai[apIdx].value == apintMeisai) {
			frmSearch.rdoMeisai[apIdx].checked = true;
		}
	}
<%
	End If
	
	If agintFlg <> 4 and agboolKingkuKbnFlg Then
%>	//金額表示区分
	for (apIdx = 0; apIdx < frmSearch.rdoKingakuKbn.length; apIdx++) {
		if (frmSearch.rdoKingakuKbn[apIdx].value == apintKingakuKbn) {
			frmSearch.rdoKingakuKbn[apIdx].checked = true;
		}
	}
<%
	End If
%>	//仕入先別集計
	for (apIdx = 0; apIdx < frmSearch.rdoShiirekei.length; apIdx++) {
		if (frmSearch.rdoShiirekei[apIdx].value == apintShiirekei) {
			frmSearch.rdoShiirekei[apIdx].checked = true;
		}
	}
	// ポップアップ確認
	if (frmSearch.chkPop != undefined) {
		if (xintPop == 0) {	
			frmSearch.chkPop.checked = false;
			frmSearch.chkPop.value = xintPop;
			frmSearch.hidPop.value=0;
		} else {
			frmSearch.chkPop.checked = true;
			frmSearch.chkPop.value = xintPop;
			frmSearch.hidPop.value=1;
		} 
	}
}

//曜日名表示(仕入日From)
function afGetYoubiFrom()
{
	<% csGetDayname "document.frmSearch.ShiireFrom_Year", _
					"document.frmSearch.ShiireFrom_Month", _
					"document.frmSearch.ShiireFrom_Day","YoubiFrom" %>
	return true;
}

//曜日名表示(仕入日To)
function afGetYoubiTo()
{
	<% csGetDayname "document.frmSearch.ShiireTo_Year", _
					"document.frmSearch.ShiireTo_Month", _
					"document.frmSearch.ShiireTo_Day","YoubiTo" %>
	return true;
}
<%
	If (SESSION("PROCID") = "GSR091" or SESSION("PROCID") = "GSR092") Then
%>
// FCジー企業変更
function ajChgZeeKigyoCd(xIdxFcZee)
{
	csChgSecondListValue(frmSearch.selTenpoList,xIdxFcZee,null,false,true,valTenpo,txtTenpo,cntTenpo);
	for (var apIdx = 0; apIdx < frmSearch.selTenpoList.length; apIdx++) {
		frmSearch.selTenpoList[apIdx].selected = false;
	}
	frmSearch.selTenpoList[0].selected = true;
	
	csChgSecondListValue(frmSearch.selDaibunruiList,xIdxFcZee,null,false,true,valBunrui,txtBunrui,cntBunrui);
	for (var apIdx = 0; apIdx < frmSearch.selDaibunruiList.length; apIdx++) {
		frmSearch.selDaibunruiList[apIdx].selected = false;
	}
	frmSearch.selDaibunruiList[0].selected = true;
	
	csChgSecondListValue(frmSearch.selShiiresakiList,xIdxFcZee,null,false,true,valShiire,txtShiire,cntShiire);
	for (var apIdx = 0; apIdx < frmSearch.selShiiresakiList.length; apIdx++) {
		frmSearch.selShiiresakiList[apIdx].selected = false;
	}
	frmSearch.selShiiresakiList[0].selected = true;
	if (xIdxFcZee == 0) {
		frmSearch.rdoGokei[1].disabled = false;
		frmSearch.rdoGokei[2].disabled = false;
		//frmSearch.selTenpoList.disabled = true;
		frmSearch.selDaibunruiList.disabled = true;
	} else {
		if (frmSearch.rdoGokei[1].checked || frmSearch.rdoGokei[2].checked) {
			frmSearch.rdoGokei[0].checked = true;
		}
		frmSearch.rdoGokei[1].disabled = true;
		frmSearch.rdoGokei[2].disabled = true;
		//frmSearch.selTenpoList.disabled = false;
		frmSearch.selDaibunruiList.disabled = false;
	}
}
<%
	End If
%>
// 入力リセットボタン押下処理
function afReset()
{
	frmSearch.reset();
	afInitialize();
}

// 初期化処理
function afInitialize()
{
	afGetYoubiFrom();
	afGetYoubiTo();
	asGetDefaultValue();
<%
	If (SESSION("PROCID") = "GSR091" or SESSION("PROCID") = "GSR092") Then
		Response.Write vbTab & "ajChgZeeKigyoCd(0);"
	End If
%>	document.frmSearch.ShiireFrom_Year.focus();
}

//店舗検索ウィンドウclose
function afjWinClose(){
	if(window.subWin){
		window.subWin.close();
	}
}

// 店舗検索ボタン押下時処理
function asOnClickSearchTenpo(vKigyoCd, vKitenbi,vFCkbn)
{
	afjWinClose();
	if(vFCkbn == 3){
		var jKigyouCd = ''
	}
	else{
		var jKigyouCd = frmSearch.selKigyo.options[frmSearch.selKigyo.selectedIndex].value
	}
	if (jKigyouCd == 0) {
		jKigyouCd = ''
	}
	csOpenTenpoSubWinS_multiChk('frmSearch.selTenpoList', vKigyoCd, vKitenbi, 9, vFCkbn, jKigyouCd, undefined, 12)
}

//add sta Rev 10.12.21
function afChangeShukei(jValue)
{
var jIdx
var jValue
var jInHtml
	for (jIdx = 0; jIdx < frmSearch.rdoMeisai.length; jIdx++){
		if (frmSearch.rdoMeisai[jIdx].checked==true){
			jValue = frmSearch.rdoMeisai[jIdx].value;
		}
	}
	if (jValue < 4) {
		jInHtml = ''
		jInHtml = jInHtml + '<table width="230px" border="0" CELLSPACING="0" CELLPADDING="0"><tr><td align="left">'
		jInHtml = jInHtml + '	<input type="radio" name="rdoShiirekei" value="0" checked>有'
		jInHtml = jInHtml + '	<input type="radio" name="rdoShiirekei" value="1">有(自社仕入先CD優先)'
		jInHtml = jInHtml + '	<input type="radio" name="rdoShiirekei" value="2">無'
		jInHtml = jInHtml + '</td></tr></table>'
		idShukei.innerHTML = '仕入先別集計';
		idRdoShukei.innerHTML = jInHtml;
	}else{
		jInHtml = ''
		jInHtml = jInHtml + '<table width="230px" border="0" CELLSPACING="0" CELLPADDING="0"><tr><td align="left">'
		jInHtml = jInHtml + '	<input type="radio" name="rdoShiirekei" value="0" checked>有'
		jInHtml = jInHtml + '	<input type="radio" name="rdoShiirekei" value="2">無'
		jInHtml = jInHtml + '</td></tr></table>'
		idShukei.innerHTML = '部門別集計';
		idRdoShukei.innerHTML = jInHtml;
	}
}
//add end Rev 10.12.21

// ポップアップ確認処理
function afPopChk()
{	
	// ポップアップ確認
	if (frmSearch.hidPop.value==1){
		return false;
	}
	return true;
}

-->
</script>
<body onload="afInitialize();afChangeShukei();asGetDefaultValue();" onunload="afjWinClose();">
	<center>
	<form action="meisai.asp" method="post" name="frmSearch" target="fraMeisai" onsubmit="return false">
		<table border="1" CELLSPACING="1" CELLPADDING="1"
		 BORDERCOLOR="<% = PURCHASE_TABLE_BORDERCOLOR %>"
		 BORDERCOLORDARK="<% = PURCHASE_TABLE_BORDERCOLORDARK %>"
		 BORDERCOLORLIGHT="<% = PURCHASE_TABLE_BORDERCOLORLIGHT %>">
		<!-- @@@@@@@@@@@@@@@@@@@@@@@@@@ 仕入日 @@@@@@@@@@@@@@@@@@@@@@@@@@ -->
		<tr>
			<td WIDTH="<% =COL1_WIDTH %>" BGCOLOR="<% = PURCHASE_TABLE_TITLE %>" NOWRAP>
				<font color="white">仕入日</font>
			</td>
			<td colspan="<% =xCols1 %>" BGCOLOR="<% = PURCHASE_TABLE_FIELD %>" NOWRAP>
<%
	'長くなるのでサブルーチン呼び出し
	Call asMakeHTML_DateFromTo(aplngYear_First,aplngYear_Last,False, _
		apintYear_From,apintMonth_From,apintDay_From, _
		apintYear_To,apintMonth_To,apintDay_To, _
		"ShiireFrom_Year","ShiireFrom_Month","ShiireFrom_Day","YoubiFrom","afGetYoubiFrom()", _
		"ShiireTo_Year","ShiireTo_Month","ShiireTo_Day","YoubiTo","afGetYoubiTo()")
%>				<input type="hidden" name="hidKikan">
			</td>
		</tr>
		<!-- @@@@@@@@@@@@@@@@@@@@@@@@@@ 出力単位 @@@@@@@@@@@@@@@@@@@@@@@@@@ -->
<%
	If agintFlg <> 4 Then
		'本部起動時は表示
%>		<tr>
			<td WIDTH="<% =COL1_WIDTH %>" BGCOLOR="<% = PURCHASE_TABLE_TITLE %>" NOWRAP>
				<font color="white">出力単位</font>
			</td>
			<td colspan="<% =xCols7 %>" BGCOLOR="<% = PURCHASE_TABLE_FIELD %>" NOWRAP>
				<input type="radio" name="radTani_T" value="0" onclick="idChikukei.innerText='地区計'" checked>地区別
				<input type="radio" name="radTani_T" value="1" onclick="idChikukei.innerText='業態計'">業態別
			</td>
		</tr>
<%
	Else
		'店舗起動時は非表示
%>		<input type="hidden" name="radTani_T" value="0">
<%
	End If
%>		<!-- @@@@@@@@@@@@@@@@@@@@@@@@@@ 明細 @@@@@@@@@@@@@@@@@@@@@@@@@@ -->
<%
	If agintFlg <> 4 Then
		If agboolBumonFlg Then%>
		<tr>
<%			'本部起動かつ部門が存在する場合
%>			<td WIDTH="<% =COL1_WIDTH %>" BGCOLOR="<% = PURCHASE_TABLE_TITLE %>" NOWRAP>
				<font color="white">明細単位</font>
			</td>
			<td colspan="<% =xCols7 %>" BGCOLOR="<% = PURCHASE_TABLE_FIELD %>" NOWRAP>
				<input type="radio" name="rdoMeisai" value="0" onclick="afChangeShukei();" checked>店舗
				<input type="radio" name="rdoMeisai" value="1" onclick="afChangeShukei();">部門
				<input type="radio" name="rdoMeisai" value="4" onclick="afChangeShukei();">仕入先
				<input type="radio" name="rdoMeisai" value="2" onclick="afChangeShukei();">店舗/部門
				<input type="radio" name="rdoMeisai" value="5" onclick="afChangeShukei();">店舗/仕入先
				<input type="radio" name="rdoMeisai" value="3" onclick="afChangeShukei();">無
			</td>
		</tr>
<%
		Else%>
		<tr>
<%			'本部起動で部門が存在しない場合
%>			<td WIDTH="<% =COL1_WIDTH %>" BGCOLOR="<% = PURCHASE_TABLE_TITLE %>" NOWRAP>
				<font color="white">明細</font>
			</td>
			<td colspan="<% =xCols7 %>" BGCOLOR="<% = PURCHASE_TABLE_FIELD %>" NOWRAP>
				<input type="radio" name="rdoMeisai" value="0" onclick="afChangeShukei();" checked>店舗
				<input type="radio" name="rdoMeisai" value="4" onclick="afChangeShukei();">仕入先
				<input type="radio" name="rdoMeisai" value="5" onclick="afChangeShukei();">店舗/仕入先
				<input type="radio" name="rdoMeisai" value="3" onclick="afChangeShukei();">無
			</td>
		</tr>
<%
		End If
	Else
		If agboolBumonFlg Then
			'店舗起動かつ部門が存在する場合
%>		<tr>
			<td WIDTH="<% =COL1_WIDTH %>" BGCOLOR="<% = PURCHASE_TABLE_TITLE %>" NOWRAP>
				<font color="white">明細単位</font>
			</td>
			<td colspan="2" BGCOLOR="<% = PURCHASE_TABLE_FIELD %>" NOWRAP>
				<input type="radio" name="rdoMeisai" value="0" onclick="afChangeShukei();" checked>店舗
				<input type="radio" name="rdoMeisai" value="1" onclick="afChangeShukei();">部門
				<input type="radio" name="rdoMeisai" value="4" onclick="afChangeShukei();">仕入先
				<input type="radio" name="rdoMeisai" value="2" onclick="afChangeShukei();">店舗/部門
				<input type="radio" name="rdoMeisai" value="5" onclick="afChangeShukei();">店舗/仕入先
			</td>
		</tr>
<%
		Else
			'店舗起動で部門が存在しない場合は非表示
%>		<input type="hidden" name="rdoMeisai" value="0">
<%
		End If
	End If
%>		<!-- @@@@@@@@@@@@@@@@@@@@@@@@@@ 地区計/仕入先別集計 @@@@@@@@@@@@@@@@@@@@@@@@@@ -->
<%
	If agintFlg <> 4 Then
		'本部起動時は表示
%>		<tr>
			<td WIDTH="<% =COL1_WIDTH %>" BGCOLOR="<% = PURCHASE_TABLE_TITLE %>" NOWRAP>
				<font color="white" id="idChikukei">地区計</font>
			</td>
			<td WIDTH="<% =COL2_WIDTH %>" BGCOLOR="<% = PURCHASE_TABLE_FIELD %>" NOWRAP>
				<input type="radio" name="rdoChiku" value="0" checked>有
				<input type="radio" name="rdoChiku" value="1">無
			</td>
			<td WIDTH="<% =COL3_WIDTH %>" BGCOLOR="<% = PURCHASE_TABLE_TITLE %>" NOWRAP>
				<font color="white" id="idShukei">仕入先別集計</font>
			</td>
			<td colspan="2" BGCOLOR="<% = PURCHASE_TABLE_FIELD %>" NOWRAP>
				<div id="idRdoShukei">
				<input type="radio" name="rdoShiirekei" value="0" checked>有
				<input type="radio" name="rdoShiirekei" value="1">有(自社仕入先CD優先)
				<input type="radio" name="rdoShiirekei" value="2">無
				</div>
			</td>
		</tr>
<%
	Else
		'店舗起動時は地区計非表示
%>		<input type="hidden" name="rdoChiku" value="1">
		<tr>
			<td WIDTH="<% =COL1_WIDTH %>" BGCOLOR="<% = PURCHASE_TABLE_TITLE %>" NOWRAP>
				<font color="white" id="idShukei">仕入先別集計</font>
			</td>
			<td colspan="2" BGCOLOR="<% = PURCHASE_TABLE_FIELD %>" NOWRAP>
				<div id="idRdoShukei">
				<input type="radio" name="rdoShiirekei" value="0" checked>有
				<input type="radio" name="rdoShiirekei" value="1">有(自社仕入先CD優先)
				<input type="radio" name="rdoShiirekei" value="2">無
				</div>
			</td>
		</tr>
<%
	End If
%>		<!-- @@@@@@@@@@@@@@@@@@@@@@@@@@ 合計/金額表示区分 @@@@@@@@@@@@@@@@@@@@@@@@@@ -->
<%
	If agintFlg <> 4 Then
		'本部起動時
		If (SESSION("PROCID") = "GSR091" or SESSION("PROCID") = "GSR092") Then
%>		<tr>
			<td WIDTH="<% =COL1_WIDTH %>" BGCOLOR="<% = PURCHASE_TABLE_TITLE %>" NOWRAP>
				<font color="white">合計</font>
			</td>
<%
		If agboolKingkuKbnFlg Then
			'本部起動かつ店舗金額利用の店舗が存在する場合
%>			<td WIDTH="<% =COL2_WIDTH %>" BGCOLOR="<% = PURCHASE_TABLE_FIELD %>" NOWRAP>
<%
			else
%>
			<td colspan="4" BGCOLOR="<% = PURCHASE_TABLE_FIELD %>" NOWRAP>
<%
			end if
%>
				<input type="radio" name="rdoGokei" value="0" checked>企業
				<input type="radio" name="rdoGokei" value="2">企業/総合計
				<input type="radio" name="rdoGokei" value="1">総合計
				<input type="radio" name="rdoGokei" value="3">無
			</td>
<%
		Else
%>		<tr>
			<td WIDTH="<% =COL1_WIDTH %>" BGCOLOR="<% = PURCHASE_TABLE_TITLE %>" NOWRAP>
				<font color="white">総合計</font>
			</td>
<%
			if agboolKingkuKbnFlg then
%>
			<td WIDTH="<% =COL2_WIDTH %>" BGCOLOR="<% = PURCHASE_TABLE_FIELD %>" NOWRAP>
<%
			else
%>
			<td colspan="4" BGCOLOR="<% = PURCHASE_TABLE_FIELD %>" NOWRAP>
<%
			end if
%>
				<input type="radio" name="rdoGokei" value="1" checked>有
				<input type="radio" name="rdoGokei" value="3">無
			</td>
<%
		End If
		If agboolKingkuKbnFlg Then
			'本部起動かつ店舗金額利用の店舗が存在する場合
%>			<td WIDTH="<% =COL3_WIDTH %>" BGCOLOR="<% = PURCHASE_TABLE_TITLE %>" NOWRAP>
				<font color="white">金額表示区分</font>
			</td>
			<td colspan="2" BGCOLOR="<% = PURCHASE_TABLE_FIELD %>" NOWRAP>
				<input type="radio" value="0" name="rdoKingakuKbn" checked>本部仕入金額
				<input type="radio" value="1" name="rdoKingakuKbn">店舗仕入金額
			</td>
<%
		Else
			If SESSION("PROCID") = "GSR091" Then
				'ジー起動の場合、非表示で店舗仕入金額固定
%>			<input type="hidden" name="rdoKingakuKbn" value="1">
<%
			else

				'本部起動で店舗金額利用の店舗が存在しない場合、非表示で本部金額固定
%>			<input type="hidden" name="rdoKingakuKbn" value="0">
<%
			End If
		End If
%>		</tr>
<%
	Else
		'店舗起動時
%>		<input type="hidden" name="rdoGokei" value="3">
		<input type="hidden" name="rdoKingakuKbn" value="1">
<%
	End If
%>		<!-- @@@@@@@@@@@@@@@@@@@@@@@@@@ 企業(E) @@@@@@@@@@@@@@@@@@@@@@@@@@ -->
<%
	If SESSION("PROCID") = "GSR091" Then
%>		<tr>
			<td WIDTH="<% =COL1_WIDTH %>" BGCOLOR="<% = PURCHASE_TABLE_TITLE %>" NOWRAP>
				<font color="white">企業(R)</font>
			</td>
			<td colspan="4" BGCOLOR="<% = PURCHASE_TABLE_FIELD %>" NOWRAP>
				<select name="selKigyo" style="width:100%" onchange="ajChgZeeKigyoCd(this.selectedIndex)">
			<%
			call csMakeList(agstrKigyoData,0,1,null,false,aglngKigyoCnt)
			%>	
				</select>
			</td>
		</tr>

<%
	Elseif SESSION("PROCID") = "GSR092" then
%>		<tr>
			<td WIDTH="<% =COL1_WIDTH %>" BGCOLOR="<% = PURCHASE_TABLE_TITLE %>" NOWRAP>
				<font color="white">企業(E)</font>
			</td>
			<td colspan="4" BGCOLOR="<% = PURCHASE_TABLE_FIELD %>" NOWRAP>
				<select name="selKigyo" style="width:100%" onchange="ajChgZeeKigyoCd(this.selectedIndex)">
			<%
			call csMakeList(agstrKigyoData,0,1,null,false,aglngKigyoCnt)
			%>	
				</select>
			</td>
		</tr>

<%
	Else
%>		<input type="hidden" name="selKigyo" value="">
<%
	End If
%>		<!-- @@@@@@@@@@@@@@@@@@@@@@@@@@ 食材大分類名/店舗名 @@@@@@@@@@@@@@@@@@@@@@@@@@ -->
		<tr ALIGN="MIDDLE">
			<td WIDTH="<% =COL1_WIDTH %>" BGCOLOR="<% = PURCHASE_TABLE_TITLE %>" NOWRAP>
				<font color="white">食材大分類名</font>
			</td>
<%
	If agintFlg <> 4 Then
		'本部起動時
%>			<td WIDTH="<% =COL2_WIDTH %>" BGCOLOR="<% = PURCHASE_TABLE_FIELD %>" NOWRAP>
<%
	Else
%>			<td colspan="2" BGCOLOR="<% = PURCHASE_TABLE_FIELD %>" NOWRAP>
<%
	End If
%>				<select size="3" name="selDaibunruiList" style="WIDTH:100%" align="left" multiple>
<%
	If not(SESSION("PROCID") = "GSR091" or SESSION("PROCID") = "GSR092") Then
		Response.Write vbTab & vbTab & vbTab & vbTab & vbTab
		Response.Write "<option value=""NOSELECT"" selected>選択なし</option>" & vbCRLF
		For xIdx=0 To UBound(agstrDaibunruiData,2)
			Response.Write vbTab & vbTab & vbTab & vbTab & vbTab
			Response.Write "<option value=""" & agstrDaibunruiData(IDXD_BunruiCd,xIdx) & """>"
			Response.Write agstrDaibunruiData(IDXD_BunruiNm,xIdx) & "</option>" & vbCRLF
		Next
	End If
%>				</select>
			</td>
<%
	If agintFlg <> 4 Then
		'本部起動の場合に表示。ただし、FCジー企業表示がある場合、企業(E)の選択に応じ切り替え。そうでなければ固定。
%>			<td WIDTH="<% =COL3_WIDTH %>" BGCOLOR="<% = PURCHASE_TABLE_TITLE %>" NOWRAP>
				<font color="white">店舗名</font>
			</td>
			<td colspan="2" BGCOLOR="<% = PURCHASE_TABLE_FIELD %>" valign="middle" NOWRAP>
				<select size="3" name="selTenpoList" style="WIDTH:220px" align="left" multiple>
				<%'通常起動時%>
				<option value="NOSELECT" selected>選択無し</option>
				<%For xIdx=0 To aglngTenpoCnt-1%>
				<option value="<% = agarrTenpoDataTbl(0,xIdx)%>"><% = agarrTenpoDataTbl(1,xIdx) %></option>
				<%Next%>
				</select>
<%		If SESSION("PROCID") = "GSR090" Then %>
				<input type="button" name="btnTenpo" value="店舗検索" style="HEIGHT:22px; WIDTH:60px;" onclick="afjWinClose();csOpenTenpoSubWinS_multiChk('frmSearch.selTenpoList',<%=aglngKigyoCd%>,'<%=apstrKitenbi%>',9,0);">
<%		ElseIf SESSION("PROCID") = "GSR091" Then %>
				<input type="button" name="btnTenpo" value="店舗検索" style="HEIGHT:22px; WIDTH:60px;"onclick="asOnClickSearchTenpo(<%=aglngKigyoCd%>,'<%=apstrKitenbi%>',1)" style="WIDTH:65px">
<%		ElseIf SESSION("PROCID") = "GSR092" Then %>
				<input type="button" name="btnTenpo" value="店舗検索" style="HEIGHT:22px; WIDTH:60px;"onclick="asOnClickSearchTenpo(<%=aglngKigyoCd%>,'<%=apstrKitenbi%>',2)" style="WIDTH:65px">
<%		ElseIf SESSION("PROCID") = "GSR093" Then %>
				<input type="button" name="btnTenpo" value="店舗検索" style="HEIGHT:22px; WIDTH:60px;"onclick="asOnClickSearchTenpo(<%=aglngKigyoCd%>,'<%=apstrKitenbi%>',3)" style="WIDTH:65px">
<%		End If %>
			</td>
<%
	Else
%>		<input type="hidden" name="selTenpoList" value="<% = aglngTenpoCd %>">
<%
	End If
%>		<!-- @@@@@@@@@@@@@@@@@@@@@@@@@@ 仕入先名 @@@@@@@@@@@@@@@@@@@@@@@@@@ -->
		<tr>
			<td WIDTH="<% =COL1_WIDTH %>" BGCOLOR="<% = PURCHASE_TABLE_TITLE %>" NOWRAP>
				<font color="white">仕入先名</font>
			</td>
			<td colspan="<% =xCols7 %>" BGCOLOR="<% = PURCHASE_TABLE_FIELD %>" NOWRAP>
				<select size="3" name="selShiiresakiList" style="WIDTH:100%" align="left" multiple>
<%
	If not(SESSION("PROCID") = "GSR091" or SESSION("PROCID") = "GSR092") Then
		Response.Write vbTab & vbTab & vbTab & vbTab & vbTab
		Response.Write "<option value=""NOSELECT"" selected>選択なし</option>" & vbCRLF
		If aglngShiiresakiCnt > 0 Then
			For xIdx=0 To UBound(agstrShiiresakiData,2)
				Response.Write vbTab & vbTab & vbTab & vbTab & vbTab
				Response.Write "<option value=""" & agstrShiiresakiData(IDXS_ShiireCdNm,xIdx) & """>"
				Response.Write agstrShiiresakiData(IDXS_ShiireNm,xIdx)
				Response.Write "</option>"
				Response.Write vbCRLF
			Next
		End If
	End If
%>				</select>
			</td>
		</tr>
		<!-- @@@@@@@@@@@@@@@@@@@@@@@@@@ 食材コード @@@@@@@@@@@@@@@@@@@@@@@@@@ -->
		<tr>
			<td WIDTH="<% =COL1_WIDTH %>" BGCOLOR="<% = PURCHASE_TABLE_TITLE %>" NOWRAP>
				<font color="white">食材コード</font>
			</td>
			<td colspan="<% =xCols8 %>" BGCOLOR="<% = PURCHASE_TABLE_FIELD %>" NOWRAP>
				<input type="text" name="txtCodeFrom" maxlength="13" style="WIDTH:120px">
				～
				<input type="text" name="txtCodeTo" maxlength="13" style="WIDTH:120px">
			</td>
		</tr>
		<!-- @@@@@@@@@@@@@@@@@@@@@@@@@@ 食材名称 @@@@@@@@@@@@@@@@@@@@@@@@@@ -->
			<tr>
			<td WIDTH="<% =COL1_WIDTH %>" BGCOLOR="<% = PURCHASE_TABLE_TITLE %>" NOWRAP>
				<font color="white">食材名称</font>
			</td>
<%
	If agintFlg <> 4 Then
		'本部起動時
%>			<td colspan="2" BGCOLOR="<% = PURCHASE_TABLE_FIELD %>" style="border-right:none" NOWRAP>
				＊<input type="text" name="txtName" maxlength="50" style="WIDTH:230px">＊
			</td>
			<td WIDTH="<% =COL4_WIDTH %>" BGCOLOR="<% = PURCHASE_TABLE_FIELD %>" style="border-left:none">&nbsp;</td>
<%
	Else
%>			<td WIDTH="360px" BGCOLOR="<% = PURCHASE_TABLE_FIELD %>" NOWRAP>
				＊<input type="text" name="txtName" maxlength="50" style="WIDTH:230px">＊
			</td>
<%
	End If
%>			<td BGCOLOR="<% = PURCHASE_TABLE_FIELD %>" ALIGN="center" NOWRAP>
				<input type="button" value="入力リセット" style="HEIGHT:22px; WIDTH:80px" name="btnReset" onclick="afReset();afjWinClose();afChangeShukei();asGetDefaultValue();">
			</td>
		</tr>
		
	<%'----- 出力方法(hidPop = 0:通常 1:ポップアップ) -----%>	
	<input type="hidden" name="hidPop" value="0">
	<tr>
		<td nowrap WIDTH="90px" bgcolor="<% = PURCHASE_TABLE_TITLE %>">
			<font color="white">出力方法</font>
		</td>
		<td nowrap WIDTH="250px" colspan="4" bgcolor="<% = PURCHASE_TABLE_FIELD %>">
			<label for="chkPop_0">
				<input type="checkbox" name="chkPop" id="chkPop_0" onclick="if(chkPop.checked==true){frmSearch.hidPop.value=1}else{frmSearch.hidPop.value=0};">ポップアップ
			</label>
		</td>
	</tr>
		
		
		</table>
	</form>
	</center>
</body>
</html>
	<%

end sub


Sub asMakeHTML_DateFromTo(aplngYear_First,aplngYear_Last,xFlgNewLine, _
		apintYear_From,apintMonth_From,apintDay_From, _
		apintYear_To,apintMonth_To,apintDay_To, _
		xYearFromNm,xMonthFromNm,xDayFromNm,xYoubiFromNm,xOnChangeFrom, _
		xYearToNm,xMonthToNm,xDayToNm,xYoubiToNm,xOnChangeTo)
'************************************************************************
'*  関数名      : Sub asMakeHTML_DateFromTo()
'*  版数        : 001
'*  機能概要    : HTML作成処理サブルーチン（年月日のselect作成）
'*  引数        : aplngYear_First   : 年始め
'*              : aplngYear_Last    : 年終わり
'*              : xFlgNewLine       : 改行の要/不要
'*              : apintYear_From    : 年月日Fromの年
'*              : apintMonth_From   : 年月日Fromの月
'*              : apintDay_From     : 年月日Fromの日
'*              : apintYear_To      : 年月日Toの年
'*              : apintMonth_To     : 年月日Toの月
'*              : apintDay_To       : 年月日Toの日
'*              : xYearFromNm       : Fromの年のselectタグのname名称
'*              : xMonthFromNm      : Fromの月のselectタグのname名称
'*              : xDayFromNm        : Fromの日のselectタグのname名称
'*              : xYoubiFromNm      : Fromの曜日のfontタグのid名称
'*              : xOnChangeFrom     : Fromのselectタグのonchangeアトリビュートに指定するJavaScript関数名
'*              : xYearToNm         : Toの年のselectタグのname名称
'*              : xMonthToNm        : Toの月のselectタグのname名称
'*              : xDayToNm          : Toの日のselectタグのname名称
'*              : xYoubiToNm        : Toの曜日のfontタグのid名称
'*              : xOnChangeTo       : Toのselectタグのonchangeアトリビュートに指定するJavaScript関数名
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2006/09/27 Ver 6.9.27 検索条件追加 ActiveReport2.0化 FC対応 by T.Yoshimura
'************************************************************************
Dim xIdx				'一時INDEX
%>				<select size="1" name="<% =xYearFromNm %>" style="HEIGHT: 20px; WIDTH: 55px" onChange="<% =xOnChangeFrom %>">
<%
	For xIdx=aplngYear_First To aplngYear_Last
		Response.Write vbTab & vbTab & vbTab & vbTab & vbTab
		If xIdx = apintYear_From Then		'算出した仕入日Fromの年
			Response.Write "<option value=""" & xIdx & """ selected>" & xIdx & "</option>" & vbCRLF
		Else
			Response.Write "<option value=""" & xIdx & """>" & xIdx & "</option>" & vbCRLF
		End If
	Next
%>				</select>年
				<select size="1" name="<% =xMonthFromNm %>" style="HEIGHT: 20px; WIDTH: 40px" onChange="<% =xOnChangeFrom %>">
<%
	For xIdx=1 To 12
		Response.Write vbTab & vbTab & vbTab & vbTab & vbTab
		If xIdx = apintMonth_From Then		'算出した仕入日Fromの月
			Response.Write "<option value=""" & Right("0" & xIdx,2) & """ selected>" & xIdx & "</option>" & vbCRLF
		Else
			Response.Write "<option value=""" & Right("0" & xIdx,2) & """>" & xIdx & "</option>" & vbCRLF
		End If
	Next
%>				</select>月
				<select size="1" name="<% =xDayFromNm %>" style="HEIGHT: 20px; WIDTH: 40px" onChange="<% =xOnChangeFrom %>">
<%
	For xIdx=1 To 31
		Response.Write vbTab & vbTab & vbTab & vbTab & vbTab
		If xIdx = apintDay_From Then		'算出した仕入日Fromの日
			Response.Write "<option value=""" & Right("0" & xIdx,2) & """ selected>" & xIdx & "</option>" & vbCRLF
		Else
			Response.Write "<option value=""" & Right("0" & xIdx,2) & """>" & xIdx & "</option>" & vbCRLF
		End If
	Next
%>				</select>日
				<font id="<% =xYoubiFromNm %>"></font>&nbsp;～　
<%
	If xFlgNewLine Then
		Response.Write vbTab & vbTab & vbTab & vbTab & "<br>" & vbCRLF
	End If
%>				<select size="1" name="<% =xYearToNm %>" style="HEIGHT: 20px; WIDTH: 55px" onChange="<% =xOnChangeTo %>">
<%
	For xIdx=aplngYear_First To aplngYear_Last
		Response.Write vbTab & vbTab & vbTab & vbTab & vbTab
		If xIdx = apintYear_To Then		'算出した仕入日Toの年
			Response.Write "<option value=""" & xIdx & """ selected>" & xIdx & "</option>" & vbCRLF
		Else
			Response.Write "<option value=""" & xIdx & """>" & xIdx & "</option>" & vbCRLF
		End If
	Next
%>				</select>年
				<select size="1" name="<% =xMonthToNm %>" style="HEIGHT: 20px; WIDTH: 40px" onChange="<% =xOnChangeTo %>">
<%
	For xIdx=1 To 12
		Response.Write vbTab & vbTab & vbTab & vbTab & vbTab
		If xIdx = apintMonth_To Then		'算出した仕入日Toの月
			Response.Write "<option value=""" & Right("0" & xIdx,2) & """ selected>" & xIdx & "</option>" & vbCRLF
		Else
			Response.Write "<option value=""" & Right("0" & xIdx,2) & """>" & xIdx & "</option>" & vbCRLF
		End If
	Next
%>				</select>月
				<select size="1" name="<% =xDayToNm %>" style="HEIGHT: 20px; WIDTH: 40px" onChange="<% =xOnChangeTo %>">
<%
	For xIdx=1 To 31
		Response.Write vbTab & vbTab & vbTab & vbTab & vbTab
		If xIdx = apintDay_To Then		'算出した仕入日Toの日
			Response.Write "<option value=""" & Right("0" & xIdx,2) & """ selected>" & xIdx & "</option>" & vbCRLF
		Else
			Response.Write "<option value=""" & Right("0" & xIdx,2) & """>" & xIdx & "</option>" & vbCRLF
		End If
	Next
%>				</select>日
				<font id="<% =xYoubiToNm %>"></font>
<%
End Sub


Function afGet_Kessan()
'************************************************************************
'*  関数名      : Function afGet_Kessan()
'*  版数        : 001
'*  機能概要    : 月度初日、月度最終日取得
'*  引数        : 無し
'*  戻り値      : True:成功、False:エラー発生
'*  備考        : 
'*  更新履歴    : 2001/04/23 Ver 001 版数を001とする  by 田中
'*				: 2018/09/18 Rev 12.12.20 No.18_037 レスポンス改善(s-867)　by 松尾み
'************************************************************************
Dim xSql
Dim xintKessan			'決算日
Dim xResult
Dim xDate

	afGet_Kessan = False
	
	'M_企業より決算日を取得
	'SQL文
	xSql = "SELECT 決算日 FROM M_企業 WITH(NOLOCK) WHERE 企業CD=" & aglngKigyoCd
	
	'検索データの取得
	xResult = cfGetSearchData(xSql,xintKessan,False)
	If xResult <> SQL_SUCCESS Then
		'asHTMLComment(xSql)
		Call asErrorHTML(0)
		Exit Function
	Else
		If CInt(xintKessan)=0 Then
			'asHTMLComment(xSql)
			Call asErrorHTML(0)
			Exit Function
		End If
	End If
	xDate = cfSetDatetime()
	If CInt(Mid(xDate,9,2)) > CInt(xintKessan) Then
		Call csGetGetudoDate(Left(xDate,7), CInt(xintKessan), 0, agStartDay, agEndDay)
	Else
		Call csGetGetudoDate(Left(xDate,7), CInt(xintKessan), 1, agStartDay, agEndDay)
	End If
	
	afGet_Kessan = True
	
End Function

function afGetKigyoM()
'************************************************************************
'*  関数名　　	: afGetKigyoM() 
'*  版数　　　	: 001
'*  機能概要　	: 検索条件の企業データ取得
'*  引数　　　	: 無し
'*  戻り値　　	: True : 成功  False : 失敗
'*  備考　　　	: 
'*  更新履歴　  : 2010/04/02 Ver 001 版数を001とする by Tanaka
'************************************************************************
	Dim xSql 
	Dim aplngIndex
				
	afGetKigyoM = false	'戻値初期化
	
	'企業配列取得
	select case Session("PROCID")
		case "GSR091"
			agstrKigyoResult = cfGetKigyoR(aglngKigyoCd, apstrKitenbi, "", aglngKigyoCnt, agstrKigyoData, false)
		case "GSR092"
			agstrKigyoResult = cfGetKigyoE(aglngKigyoCd, apstrKitenbi, "", aglngKigyoCnt, agstrKigyoData, false)
	end select

	select case agstrKigyoResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML()
		exit function
	case SQL_NG
	'Dbエラー時処理
		call csOutputLogTxt(err.number, "afGetKigyoM(list.asp):" & err.Description , "Error",Session("PROCID"))
		agintError = SQL_NG
		call asErrorHTML()
		exit function
	case SQL_SUCCESS
	end select
		
	afGetKigyoM = true	'戻値セット
	
end function

Function afGet_TenpoM()
'************************************************************************
'*  関数名      : function afGet_TenpoM()
'*  版数        : 001
'*  機能概要    : 検索条件の店舗データ取得
'*  引数        : 無し
'*  戻り値      : True:成功、False:エラー発生
'*  備考        : 
'*  更新履歴    : 2001/04/16 Ver 001 版数を001とする  by 田中
'*          　  : 2009/03/04 Ver 9.3.4 閉店店舗対応   by 北原
'*				: 2018/09/18 Rev 12.12.20 No.18_037 レスポンス改善(s-867)　by 松尾み
'************************************************************************
Dim xSql
Dim xResult
Dim xIdx
Dim xTo
Dim xToday
Dim xGatsudo
Dim xTemp
Dim xTempData()
	
	afGet_TenpoM = False

	'本日月度の最終日取得(決算日より求める)
	xToday = format(cfSetdatetime(),"yyyy/mm/dd")			'日付取得
	
	xSql = " SELECT 決算日,月度ﾌﾗｸﾞ FROM M_企業 WITH(NOLOCK) WHERE 企業CD=" & aglngKigyoCd
	select case cfMkArraySearchData(xSql,xTemp,xTempData,false)
	case SQL_NG
	'エラー
		call asErrorHTML(99)
		call csOutputLogTxt(err.number, "afGet_TenpoM(list.asp):" & err.Description & "【SQL】" & xSql, "Error","GSR090")
		exit function
	end select

	call csGetGetudo(xToday,xTempData(0,0),xTempData(1,0),xGatsudo)	'月度取得
	call csGetGetudoDate(xGatsudo,xTempData(0,0),xTempData(1,0),apstrKitenbi,xTo)
	
	Dim agintResult
	'SQL文作成
	select case SESSION("PROCID")
	case "GSR090"
		agintResult = cfGetTenpo(aglngKigyoCd, apstrKitenbi, "", aglngTenpoCnt, agarrTenpoDataTbl, false)
	case "GSR091" 
		agintResult = cfGetTenpoR(aglngKigyoCd, apstrKitenbi, "", aglngTenpoCnt, agarrTenpoDataTbl, false)
	case "GSR092" 
		agintResult = cfGetTenpoE(aglngKigyoCd, apstrKitenbi, "", aglngTenpoCnt, agarrTenpoDataTbl, false)
	case "GSR093" 
		agintResult = cfGetTenpoSVR(aglngKigyoCd, apstrSvrUserId, apstrKitenbi, "", aglngTenpoCnt, agarrTenpoDataTbl, false)
	end select	
	select case agintResult
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGet_TenpoM(list.asp):" & err.Description, "Error","gsr090")
			call asErrorHTML(99)
			Exit Function
		Case SQL_DATA_NONE,SQL_DATA_DEL
			call asErrorHTML(2)
			Exit Function
	End Select
	
	select case SESSION("PROCID")
	case "GSR093" 
		'全取得企業CD+店舗CDのCSVを生成
		agstrTenpoData = ""
		For xIdx = 0 To aglngTenpoCnt - 1
			If agstrTenpoData <> "" Then
				agstrTenpoData = agstrTenpoData & ","
			End If
			agstrTenpoData = agstrTenpoData & "'" & Trim(CStr(agarrTenpoDataTbl(0,xIdx))) & "'"
		Next
	end select	

	afGet_TenpoM = True
	
end function

Function afGet_BumonM()
'************************************************************************
'*  関数名      : Function afGet_BumonM()
'*  版数        : 001
'*  機能概要    : 部門マスタ存在チェック
'*  引数        : 無し
'*  戻り値      : True:成功、False:エラー発生
'*  備考        : 
'*  更新履歴    : 2003/09/19 Ver 001 版数を001とする  by 山村
'*          　  : 2009/03/09 Ver 9.3.4 FC対応         by 北原
'*				: 2018/09/18 Rev 12.12.20 No.18_037 レスポンス改善(s-867)　by 松尾み
'************************************************************************
Dim xSql
Dim xTemp
Dim xResult
	
	afGet_BumonM = False
	
	'SQL文
	select case SESSION("PROCID")
	case "GSR090"
		xSql = "Select 企業CD from M_部門 WITH(NOLOCK) where 企業CD=" & aglngKigyoCd 
	case "GSR091"
		xSql = "Select M_部門.企業CD from M_部門 WITH(NOLOCK)" 
		xSql = xSql & " INNER JOIN M_店舗 WITH(NOLOCK)" 	
		xSql = xSql & " on (M_部門.企業CD = M_店舗.企業CD" 	
		xSql = xSql & " and M_部門.店舗CD = M_店舗.店舗CD)" 	
		xSql = xSql & " WHERE M_店舗.FCｵｰﾅｰ企業CD=" & aglngKigyoCd
	case "GSR092"
		xSql = "Select M_部門.企業CD from M_部門 WITH(NOLOCK)" 
		xSql = xSql & " INNER JOIN M_店舗 WITH(NOLOCK)" 	
		xSql = xSql & " on (M_部門.企業CD = M_店舗.企業CD" 	
		xSql = xSql & " and M_部門.店舗CD = M_店舗.店舗CD)" 	
		xSql = xSql & " WHERE M_店舗.企業CD=" & aglngKigyoCd
		xSql = xSql & " OR    M_店舗.FCｻﾞｰ企業CD=" & aglngKigyoCd
	case "GSR093"
		xSql = "Select M_部門.企業CD from M_部門 WITH(NOLOCK)" 
		xSql = xSql & " INNER JOIN M_店舗 WITH(NOLOCK)" 	
		xSql = xSql & " on (M_部門.企業CD = M_店舗.企業CD" 	
		xSql = xSql & " and M_部門.店舗CD = M_店舗.店舗CD)" 	
		xSql = xSql & " WHERE RIGHT('0000000' + CONVERT(Varchar, M_店舗.企業CD), 8)"
		xSql = xSql & "       + RIGHT('000' + CONVERT(Varchar, M_店舗.店舗CD), 4) IN (" & agstrTenpoData & ")"

	end select
	
	'検索データの取得
	xResult = cfGetSearchData(xSql,xTemp,False)
	Select Case xResult
	Case SQL_DATA_NONE
	'データ無し処理
		agboolBumonFlg=False
	Case SQL_NG
	'DBエラー時処理
		asHTMLComment(xSql)
		call asErrorHTML(99)
		call csOutputLogTxt(err.number, "afGet_BumonM(list.asp):" & err.Description & "【SQL】" & xSql, "Error","GSR090")
		Exit Function
	Case Else
		agboolBumonFlg=True
	End Select
	
	afGet_BumonM = True
	
End Function


Function afGet_DaibunruiM()
'************************************************************************
'*  関数名      : Function afGet_DaibunruiM()
'*  版数        : 001
'*  機能概要    : 検索条件の大分類データ取得
'*  引数        : 無し
'*  戻り値      : True:成功、False:エラー発生
'*  備考        : 
'*  更新履歴    : 2001/04/16 Ver 001 版数を001とする  by 田中
'*				: 2018/09/18 Rev 12.12.20 No.18_037 レスポンス改善(s-867)　by 松尾み
'************************************************************************
Dim xSql
Dim xResult
	
	afGet_DaibunruiM = False
	
	'SQL文
	select case SESSION("PROCID")
	case "GSR090"
	'SQL文
		xSql = "SELECT (CASE M_大分類.企業CD WHEN " & aglngKigyoCd & " THEN 0 ELSE M_大分類.企業CD END) AS 企業CD"
		xSql = xSql & ",大分類CD,大分類名称 FROM M_大分類 WITH(NOLOCK)"
		xSql = xSql & " LEFT JOIN M_店舗 WITH(NOLOCK) ON M_店舗.企業CD=M_大分類.企業CD"
		xSql = xSql & " WHERE M_大分類.企業CD=" & aglngKigyoCd
		xSql = xSql & " GROUP BY M_大分類.企業CD,大分類CD,大分類名称"
		xSql = xSql & " ORDER BY 企業CD,大分類CD"
	case "GSR091"
		xSql = "SELECT M_大分類.企業CD"
		xSql = xSql & ",大分類CD,大分類名称 FROM M_大分類 WITH(NOLOCK)"
		xSql = xSql & " LEFT JOIN M_店舗 WITH(NOLOCK) ON M_店舗.企業CD=M_大分類.企業CD"
		xSql = xSql & " WHERE M_店舗.FCｵｰﾅｰ企業CD=" & aglngKigyoCd
		xSql = xSql & " GROUP BY M_大分類.企業CD,大分類CD,大分類名称"
		xSql = xSql & " ORDER BY 企業CD,大分類CD"
	case "GSR092"
		xSql = "SELECT (CASE M_大分類.企業CD WHEN " & aglngKigyoCd & " THEN 0 ELSE M_大分類.企業CD END) AS 企業CD"
		xSql = xSql & ",大分類CD,大分類名称 FROM M_大分類 WITH(NOLOCK)"
		xSql = xSql & " LEFT JOIN M_店舗 WITH(NOLOCK) ON M_店舗.企業CD=M_大分類.企業CD"
		xSql = xSql & " WHERE M_大分類.企業CD=" & aglngKigyoCd
		xSql = xSql & " OR M_店舗.FCｻﾞｰ企業CD=" & aglngKigyoCd
		xSql = xSql & " GROUP BY M_大分類.企業CD,大分類CD,大分類名称"
		xSql = xSql & " ORDER BY 企業CD,大分類CD"
	case "GSR093"
		xSql = "SELECT CASE WHEN M_店舗.企業CD = " & aglngKigyoCd
		xSql = xSql & " THEN 0"
		xSql = xSql & " ELSE M_店舗.企業CD"
		xSql = xSql & " END AS 企業CD"
		xSql = xSql & ",M_大分類.大分類CD"
		xSql = xSql & ",M_大分類.大分類名称"
		xSql = xSql & " FROM M_大分類 WITH(NOLOCK)"
		xSql = xSql & " INNER JOIN"
		xSql = xSql & " M_店舗 WITH(NOLOCK)"
		xSql = xSql & " ON M_大分類.企業CD = M_店舗.企業CD"
		xSql = xSql & " WHERE RIGHT('0000000' + CONVERT(Varchar, M_店舗.企業CD), 8)"
		xSql = xSql & "       + RIGHT('000' + CONVERT(Varchar, M_店舗.店舗CD), 4) IN (" & agstrTenpoData & ")"
		xSql = xSql & " GROUP BY"
		xSql = xSql & "       CASE WHEN M_店舗.企業CD = " & aglngKigyoCd
		xSql = xSql & "            THEN 0"
		xSql = xSql & "            ELSE M_店舗.企業CD"
		xSql = xSql & "        END"
		xSql = xSql & "     , 大分類CD"
		xSql = xSql & "     , 大分類名称"
		xSql = xSql & " ORDER BY"
		xSql = xSql & "       CASE WHEN M_店舗.企業CD = " & aglngKigyoCd
		xSql = xSql & "            THEN 0"
		xSql = xSql & "            ELSE M_店舗.企業CD"
		xSql = xSql & "        END"
		xSql = xSql & "     , 大分類CD"
	end select
	'検索データの取得
	'Call asHTMLDEBUGtextarea("M_大分類検索", xSql, 60, 8, True)
	xResult = cfMkArraySearchData(xSql,aglngDaibunruiCnt,agstrDaibunruiData,False)
	Select Case xResult
	Case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
	'検索データ総数設定
		'asHTMLComment(xSql)
		call asErrorHTML(1)
		Exit Function
	Case SQL_NG
	'DBエラー時処理
	'検索データ総数設定
		asHTMLComment(xSql)
		call asErrorHTML(99)
		call csOutputLogTxt(err.number, "afGet_DaibunruiM(list.asp):" & err.Description & "【SQL】" & xSql, "Error","GSR090")
		Exit Function
	End Select
	
	afGet_DaibunruiM = True
	
End Function
'FC区分の存在ﾁｪｯｸ
Function afFCCheck
Dim xSql
	afFCCheck = false

	select case  SESSION("PROCID")
	case "GSR090"
		xSql = ""
		xSql = xSql & " SELECT FC区分 FROM M_店舗 WITH(NOLOCK)"
		xSql = xSql & " WHERE M_店舗.企業CD=" & SESSION("Wk_ComCD")
		xSql = xSql & " AND  FC区分=1"

		objConn.CommandTimeout = SQL_TIMEOUT
		objRS.Open xSQL,objConn,3

		if objRS.EOF = true then
			agboolKingkuKbnFlg = 0'金額表示無
		else
			agboolKingkuKbnFlg = 1'金額表示有
		end if

		objRS.Close
	case "GSR091"
		agboolKingkuKbnFlg = 0'金額表示無
	case "GSR092" 
		xSql = ""
		xSql = xSql & " SELECT FC区分 FROM M_店舗 WITH(NOLOCK)"
		xSql = xSql & " WHERE (M_店舗.FCｻﾞｰ企業CD=" & SESSION("Wk_ComCD")
		xSql = xSql & " AND FC区分=1)"
		xSql = xSql & " OR (M_店舗.企業CD=" & SESSION("Wk_ComCD")
		xSql = xSql & " AND  FC区分=1)"

		objConn.CommandTimeout = SQL_TIMEOUT
		objRS.Open xSQL,objConn,3
	
		if objRS.EOF = true then
			agboolKingkuKbnFlg = 0'金額表示無
		else
			agboolKingkuKbnFlg = 1'金額表示有
		end if

		objRS.Close
	case "GSR093"
		xSql = ""
		xSql = xSql & " SELECT FC区分 FROM M_店舗 WITH(NOLOCK)"
		xSql = xSql & " WHERE RIGHT('0000000' + CONVERT(Varchar, M_店舗.企業CD), 8)"
		xSql = xSql & "       + RIGHT('000' + CONVERT(Varchar, M_店舗.店舗CD), 4) IN (" & agstrTenpoData & ")"
		xSql = xSql & " AND  FC区分=1"

		objConn.CommandTimeout = SQL_TIMEOUT
		objRS.Open xSQL,objConn,3

		if objRS.EOF = true then
			agboolKingkuKbnFlg = 0'金額表示無
		else
			agboolKingkuKbnFlg = 1'金額表示有
		end if

		objRS.Close
	end select

	afFCCheck = true
end Function

Function afGet_ShiiresakiM()
'************************************************************************
'*  関数名      : Function afGet_ShiiresakiM()
'*  版数        : 001
'*  機能概要    : 検索条件の仕入先データ取得
'*  引数        : 無し
'*  戻り値      : True:成功、False:エラー発生
'*  備考        : 
'*  更新履歴    : 2001/04/16 Ver 001 版数を001とする  by 田中
'*				: 2018/09/18 Rev 12.12.20 No.18_037 レスポンス改善(s-867)　by 松尾み
'************************************************************************
Dim xSql
Dim xResult
	
	afGet_ShiiresakiM = False
	
	'SQL文
	select case SESSION("PROCID")
	case "GSR090"
		xSql = "SELECT (CASE M_企業仕入先.企業CD WHEN " & aglngKigyoCd & " THEN 0 ELSE M_企業仕入先.企業CD END) AS 企業CD"
		xSql = xSql & ",CONVERT(varchar,仕入先CD) + '.' + 仕入先略称"
		xSql = xSql & ",仕入先略称"
		xSql = xSql & ",仕入先CD AS ForOrder"
		xSql = xSql & " FROM M_企業仕入先 WITH(NOLOCK)"
		xSql = xSql & " INNER JOIN M_店舗 WITH(NOLOCK)"
		xSql = xSql & " ON M_店舗.企業CD=M_企業仕入先.企業CD"
		xSql = xSql & " WHERE M_店舗.企業CD=" & aglngKigyoCd
		xSql = xSql & " GROUP BY M_企業仕入先.企業CD,仕入先CD,仕入先略称"
		xSql = xSql & " ORDER BY 企業CD,ForOrder"
	case "GSR091"
		xSql = "(SELECT 0 AS 企業CD,CONVERT(varchar,仕入先CD) + '.' + 仕入先略称,仕入先略称,仕入先CD AS ForOrder"
		xSql = xSql & " FROM M_企業仕入先 WITH(NOLOCK)"
		xSql = xSql & " INNER JOIN M_店舗 WITH(NOLOCK)"
		xSql = xSql & " ON M_店舗.企業CD=M_企業仕入先.企業CD"
		xSql = xSql & " WHERE M_店舗.FCｵｰﾅｰ企業CD=" & aglngKigyoCd
		xSql = xSql & " GROUP BY 仕入先CD,仕入先略称"
		xSql = xSql & ")"
		xSql = xSql & " UNION"
		xSql = xSql & "(SELECT"
		xSql = xSql & " M_企業仕入先.企業CD"
		xSql = xSql & ",CONVERT(varchar,仕入先CD) + '.' + 仕入先略称"
		xSql = xSql & ",仕入先略称"
		xSql = xSql & ",仕入先CD AS ForOrder"
		xSql = xSql & " FROM M_企業仕入先 WITH(NOLOCK)"
		xSql = xSql & " INNER JOIN M_店舗 WITH(NOLOCK)"
		xSql = xSql & " ON M_店舗.企業CD=M_企業仕入先.企業CD"
		xSql = xSql & " WHERE M_店舗.FCｵｰﾅｰ企業CD=" & aglngKigyoCd
		xSql = xSql & " GROUP BY M_企業仕入先.企業CD,仕入先CD,仕入先略称"
		xSql = xSql & ")"
		xSql = xSql & " ORDER BY 企業CD,ForOrder"
	case "GSR092"
		xSql = "(SELECT -99 AS 企業CD,CONVERT(varchar,仕入先CD) + '.' + 仕入先略称,仕入先略称,仕入先CD AS ForOrder"
		xSql = xSql & " FROM M_企業仕入先 WITH(NOLOCK)"
		xSql = xSql & " INNER JOIN M_店舗 WITH(NOLOCK)"
		xSql = xSql & " ON M_店舗.企業CD=M_企業仕入先.企業CD"
		xSql = xSql & " WHERE M_店舗.企業CD=" & aglngKigyoCd
		xSql = xSql & " OR M_店舗.FCｻﾞｰ企業CD=" & aglngKigyoCd
		xSql = xSql & " GROUP BY 仕入先CD,仕入先略称"
		xSql = xSql & ")"
		xSql = xSql & " UNION"
		xSql = xSql & "(SELECT"
		xSql = xSql & " (CASE M_企業仕入先.企業CD WHEN " & aglngKigyoCd & " THEN 0 ELSE M_企業仕入先.企業CD END) AS 企業CD"
		xSql = xSql & ",CONVERT(varchar,仕入先CD) + '.' + 仕入先略称"
		xSql = xSql & ",仕入先略称"
		xSql = xSql & ",仕入先CD AS ForOrder"
		xSql = xSql & " FROM M_企業仕入先 WITH(NOLOCK)"
		xSql = xSql & " INNER JOIN M_店舗 WITH(NOLOCK)"
		xSql = xSql & " ON M_店舗.企業CD=M_企業仕入先.企業CD"
		xSql = xSql & " WHERE M_店舗.企業CD=" & aglngKigyoCd
		xSql = xSql & " OR M_店舗.FCｻﾞｰ企業CD=" & aglngKigyoCd
		xSql = xSql & " GROUP BY M_企業仕入先.企業CD,仕入先CD,仕入先略称"
		xSql = xSql & ")"
		xSql = xSql & " ORDER BY 企業CD,ForOrder"
	case "GSR093"
		xSql = "SELECT 0 AS Dummy"	'配列の数をGSR190にそろえる為
		xSql = xSql & ",CONVERT(varchar,仕入先CD) + '.' + 仕入先略称"
		xSql = xSql & ",仕入先略称"
		xSql = xSql & ",仕入先CD AS ForOrder"
		xSql = xSql & " FROM M_企業仕入先 WITH(NOLOCK)"
		xSql = xSql & " INNER JOIN M_店舗 WITH(NOLOCK)"
		xSql = xSql & " ON M_店舗.企業CD=M_企業仕入先.企業CD"
		xSql = xSql & " WHERE RIGHT('0000000' + CONVERT(Varchar, M_店舗.企業CD), 8)"
		xSql = xSql & "       + RIGHT('000' + CONVERT(Varchar, M_店舗.店舗CD), 4) IN (" & agstrTenpoData & ")"
		xSql = xSql & " GROUP BY 仕入先CD,仕入先略称"
		xSql = xSql & " ORDER BY ForOrder"

	end select
	
	'検索データの取得
	xResult = cfMkArraySearchData(xSql,aglngShiiresakiCnt,agstrShiiresakiData,False)
	Select Case xResult
	Case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
	'検索データ総数設定
		'asHTMLComment(xSql)
		call asErrorHTML(3)
		Exit Function
	Case SQL_NG
	'DBエラー時処理
	'検索データ総数設定
		asHTMLComment(xSql)
		call asErrorHTML(99)
		call csOutputLogTxt(err.number, "afGet_ShiiresakiM(list.asp):" & err.Description & "【SQL】" & xSql, "Error","GSR090")
		Exit Function
	End Select
	
	afGet_ShiiresakiM = True
	
End Function


Sub asErrorHTML(pErr)
'************************************************************************
'*  関数名      : asErrorHTML()
'*  版数        : 001
'*  機能概要    : DBエラー時のHTML文作成
'*  引数        : pErr:メッセージCD
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2001/04/16 Ver 001 版数を001とする  by 田中
'************************************************************************
	If afIsDebug() Then
		Call asDisplayMsg(pErr)
		Exit Sub
	End If
%>
	<script language="JavaScript">
	<!--
	function afDATA_NONE_HTML()
	{
		top.location.href = "error.asp?errorCd=<% = pErr %>";
	}
	-->
	</script>
	<body onload="afDATA_NONE_HTML();">
	</body>
</html>
<%
End Sub


Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名      : asDisplayMsg()
'*  版数        : 001
'*  機能概要    : メッセージ表示HTML文作成（開発時のみ利用）
'*  引数        : apintMsgCd:メッセージCD
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2006/09/27 Ver 6.9.27 検索条件追加 ActiveReport2.0化 FC対応 by T.Yoshimura
'************************************************************************
Dim apstrMsg

	apstrMsg = afGetMessage(apintMsgCd)
	
%>
<body>
	<table WIDTH="100%" HEIGHT="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<tr>
		<td NOWRAP ALIGN="center">
			<font color="red"><strong><%=apstrMsg%></strong></font><!--<%=apintMsgCd%>-->
		</td>
	</tr>
	</table>
</body>
<!-- <% =Err.Number %> : <% =Err.Description %> -->
</html>
<%
End Sub
%>
