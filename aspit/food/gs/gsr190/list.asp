<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="./apcommon.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->
<%
'************************************************************************
'*  ファイル名      : list.asp
'*  版数            : 001
'*  機能概要        : 検索条件を表示
'*  備考            :
'*  更新履歴        : 2006/08/27 Ver 001 初版登録  by 山村
'*                  : 2009/03/03 Ver 9.3.3  イートアンド対応 by 北原
'*          		: 2010/04/02 Rev 10.4.2 FCｼﾞｰ機能追加、SVR対応、帳票SVF化　by 田中
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = PURCHASE_STYLESHEET %>">
<title>食材別仕入表(仕入先単位)</title>
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
	history.forward();
//-->
</script>
</head>

<%
'グローバル定数定義
Const COL1_WIDTH = "90px"
Const COL2_WIDTH = "230px"
Const COL3_WIDTH = "90px"
Const COL4_WIDTH = "200px"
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
'*  更新履歴    : 2006/09/27 Ver 6.9.27 新規作成 by 山村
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
	If (SESSION("PROCID") = "GSR191" or SESSION("PROCID") = "GSR192") Then
		If Not(afGetKigyoM()) Then
			Call cfCloseDatabase
			Exit Sub
		End If
	End If

	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ５．本部ユーザの場合→M_店舗を検索し、データを配列に格納
	If Not(afGet_TenpoM()) Then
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
'*  更新履歴    : 2006/09/27 Ver 6.9.27 新規作成 by 山村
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
	If (SESSION("PROCID") = "GSR191" or SESSION("PROCID") = "GSR192") Then
		cgstrSecondValueNm	= "valTenpo"					'リストボックスVALUE JavaScript格納配列名
		cgstrSecondTextNm = "txtTenpo"						'リストボックスTEXT JavaScript格納配列名
		cgstrSecondCountNm	= "cntTenpo"					'リストカウント JavaScript格納配列名
		call csMoveArray(agstrKigyoData,cgintFirst)			'配列セット（第１コンボボックス用：企業）
		call csMoveArray(agarrTenpoDataTbl,cgintSecond)		'配列セット(第２コンボボックス：店舗)
		if Session("PROCID") = "GSR191" then
			call csMakeSecondArray(SQL_SUCCESS,aglngKigyoCnt,IDXZ_KigyoCd,IDXT_KigyoCd,IDXT_KigyoTenpoCd,IDXT_TenpoNm)	'配列セット
		else
			call csMakeSecondArray(SQL_SUCCESS,aglngKigyoCnt,IDXZ_KigyoCd2,IDXT_KigyoCd2,IDXT_KigyoTenpoCd,IDXT_TenpoNm)	'配列セット
		end if

		cgstrSecondValueNm	= "valBunrui"					'リストボックスVALUE JavaScript格納配列名
		cgstrSecondTextNm = "txtBunrui"						'リストボックスTEXT JavaScript格納配列名
		cgstrSecondCountNm	= "cntBunrui"					'リストカウント JavaScript格納配列名
		call csMoveArray(agstrKigyoData,cgintFirst)			'配列セット（第１コンボボックス用：企業）
		call csMoveArray(agstrDaibunruiData,cgintSecond)	'配列セット(第２コンボボックス：大分類)
		if Session("PROCID") = "GSR191" then
			call csMakeSecondArray(SQL_SUCCESS,aglngKigyoCnt,IDXZ_KigyoCd,IDXD_KigyoCd,IDXD_BunruiCd,IDXD_BunruiNm)	'配列セット
		else
			call csMakeSecondArray(SQL_SUCCESS,aglngKigyoCnt,IDXZ_KigyoCd2,IDXD_KigyoCd,IDXD_BunruiCd,IDXD_BunruiNm)	'配列セット
		end if
		cgstrSecondValueNm	= "valShiire"					'リストボックスVALUE JavaScript格納配列名
		cgstrSecondTextNm = "txtShiire"						'リストボックスTEXT JavaScript格納配列名
		cgstrSecondCountNm	= "cntShiire"					'リストカウント JavaScript格納配列名
		call csMoveArray(agstrKigyoData,cgintFirst)			'配列セット（第１コンボボックス用：企業）
		call csMoveArray(agstrShiiresakiData,cgintSecond)	'配列セット(第２コンボボックス：仕入先)
		if Session("PROCID") = "GSR191" then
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
<script Language="JavaScript">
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
	If (SESSION("PROCID") = "GSR191" or SESSION("PROCID") = "GSR192") Then
%>	var apintMeisai = afGetRadioSelectedValue(frmSearch.rdoMeisai, 0);
	var apintSyukeiKbn = afGetRadioSelectedValue(frmSearch.rdoGokei, 0);
<%
	End If
	
	If agboolKingkuKbnFlg Then
%>	var apintKingakuKbn = afGetRadioSelectedValue(frmSearch.rdoKingakuKbn, 0);
<%
	Else
%>	var apintKingakuKbn = 0;
<%
	End If
%>	var apintShiirekei = afGetRadioSelectedValue(frmSearch.rdoShiirekei, 0);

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
	
	// Cookieに値の設定
<%	
	If (SESSION("PROCID") = "GSR191" or SESSION("PROCID") = "GSR192") Then
%>
	csSetCookie("DefaultMeisai", apintMeisai);
	csSetCookie("DefaultSyukeiKbn", apintSyukeiKbn);
<%
	End If
%>
	csSetCookie("DefaultShiirekei", apintShiirekei);
	csSetCookie("DefaultKingakuKbn", apintKingakuKbn);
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
	var apintMeisai = csGetCookie("DefaultMeisai");
	var apintShiirekei = csGetCookie("DefaultShiirekei");
	var apintKingakuKbn = csGetCookie("DefaultKingakuKbn");
	var apintSyukeiKbn = csGetCookie("DefaultSyukeiKbn");
	
	// 規定値
	if (apintMeisai=="") {apintMeisai=0};
	if (apintShiirekei=="") {apintShiirekei=0};
	if (apintKingakuKbn=="") {apintKingakuKbn=0};
	if (apintSyukeiKbn=="") {apintSyukeiKbn=0};
	
	// 取得値の設定

<%
	If (SESSION("PROCID") = "GSR191" or SESSION("PROCID") = "GSR192") Then
%>
	//明細
	for (apIdx = 0; apIdx < frmSearch.rdoMeisai.length; apIdx++) {
		if (frmSearch.rdoMeisai[apIdx].value == apintMeisai) {
			frmSearch.rdoMeisai[apIdx].checked = true;
		}
	}
	frmSearch.rdoGokei[apintSyukeiKbn].checked = true;
<%	
	end if
%>
<%	
	If agboolKingkuKbnFlg Then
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
	If (SESSION("PROCID") = "GSR191" or SESSION("PROCID") = "GSR192") Then
%>
// FCジー企業変更
function ajChgZeeKigyoCd(xIdxFcZee)
{
	csChgSecondListValue(frmSearch.selTenpoList,xIdxFcZee,"NOSELECT",false,true,valTenpo,txtTenpo,cntTenpo);

	// 店舗セレクトボックスを『選択無し』のみ選択状態にする
	var i
	for (i = 0; i < frmSearch.selTenpoList.length - 1; i++) {
		if (frmSearch.selTenpoList.options[i].value == "NOSELECT") {
			frmSearch.selTenpoList.options[i].selected = true;
		} else {
			frmSearch.selTenpoList.options[i].selected = false;
		}
	}

	csChgSecondListValue(frmSearch.selDaibunruiList,xIdxFcZee,"NOSELECT",false,true,valBunrui,txtBunrui,cntBunrui);
	frmSearch.selDaibunruiList[0].selected = true;
	
	csChgSecondListValue(frmSearch.selShiiresakiList,xIdxFcZee,"NOSELECT",false,true,valShiire,txtShiire,cntShiire);
	
	frmSearch.selShiiresakiList[0].selected = true;
	if (xIdxFcZee == 0) {
		frmSearch.selDaibunruiList.disabled = true;
	} else {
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
	If (SESSION("PROCID") = "GSR191" or SESSION("PROCID") = "GSR192") Then
		Response.Write vbTab & "ajChgZeeKigyoCd(0);"
		Response.Write vbTab & "ajRadioCtl();"
	End If
%>	document.frmSearch.ShiireFrom_Year.focus();
}

function ajRadioCtl()
{
	if (frmSearch.rdoMeisai[1].checked==true){
		frmSearch.rdoGokei[0].checked=true;
		frmSearch.rdoGokei[1].disabled=true;}
	else{
		frmSearch.rdoGokei[1].disabled=false;}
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
//-->
</script>

<body onload="afInitialize();" onunload="afjWinClose();">
	<center>
	<form action="meisai.asp" method="post" name="frmSearch" target="fraMeisai" onsubmit="return false">
		<table border="1" CELLSPACING="1" CELLPADDING="1" BORDERCOLOR="<% = PURCHASE_TABLE_BORDERCOLOR %>" BORDERCOLORDARK="<% = PURCHASE_TABLE_BORDERCOLORDARK %>" BORDERCOLORLIGHT="<% = PURCHASE_TABLE_BORDERCOLORLIGHT %>">
		<tr>
			<td WIDTH="<% =COL1_WIDTH %>" BGCOLOR="<% = PURCHASE_TABLE_TITLE %>" NOWRAP>
				<font color="white">仕入日</font>
			</td>
<%
		If agintFlg <> 4 Then
%>			<td colspan="<% =xCols1 %>" BGCOLOR="<% = PURCHASE_TABLE_FIELD %>" NOWRAP>
<%
		Else			
%>			<td WIDTH="450px" colspan="<% =xCols1 %>" BGCOLOR="<% = PURCHASE_TABLE_FIELD %>" NOWRAP>
<%
		End If
%>	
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
<%
	If (SESSION("PROCID") = "GSR191" or SESSION("PROCID") = "GSR192") Then
	'FCザー本部起動の場合
%>
		<tr>
			<td WIDTH="<% =COL3_WIDTH %>" BGCOLOR="<% = PURCHASE_TABLE_TITLE %>" NOWRAP>
				<font color="white">明細単位</font>
			</td>
			<td BGCOLOR="<% = PURCHASE_TABLE_FIELD %>" NOWRAP>
				<input type="radio" name="rdoMeisai" value="0" checked onclick="ajRadioCtl();">食材
				<input type="radio" name="rdoMeisai" value="1" onclick="ajRadioCtl();">企業
			</td>
			<td WIDTH="<% =COL3_WIDTH %>" BGCOLOR="<% = PURCHASE_TABLE_TITLE %>" NOWRAP>
				<font color="white">集計区分</font>
			</td>
			<td colspan="2" BGCOLOR="<% = PURCHASE_TABLE_FIELD %>" NOWRAP>
				<input type="radio" name="rdoGokei" value="0" checked>企業単位
				<input type="radio" name="rdoGokei" value="1">全企業
			</td>
		</tr>
<%
	End If
%>		<tr>
			<td WIDTH="<% =COL3_WIDTH %>" BGCOLOR="<% = PURCHASE_TABLE_TITLE %>" NOWRAP>
				<font color="white">優先出力コード</font>
			</td>
<%
		If agintFlg <> 4 Then
%>			<td colspan="4" BGCOLOR="<% = PURCHASE_TABLE_FIELD %>" NOWRAP>		
<%
		Else			
%>			<td colspan="2" BGCOLOR="<% = PURCHASE_TABLE_FIELD %>" NOWRAP>
<%
		End If
%>  			<input type="radio" name="rdoShiirekei" value="0" checked>仕入先コード
				<input type="radio" name="rdoShiirekei" value="1">自社仕入先コード
			</td>
		</tr>
<%
		If (agboolKingkuKbnFlg AND SESSION("PROCID") <> "GSR191") Then
			'本部起動かつ店舗金額利用の店舗が存在する場合
%>		<tr>
			<td WIDTH="<% =COL3_WIDTH %>" BGCOLOR="<% = PURCHASE_TABLE_TITLE %>" NOWRAP>
				<font color="white">金額表示区分</font>
			</td>
	<%
			If agintFlg <> 4 Then
	%>
				<td colspan="4" BGCOLOR="<% = PURCHASE_TABLE_FIELD %>" NOWRAP>
	<%
			Else			
	%>			<td colspan="2" BGCOLOR="<% = PURCHASE_TABLE_FIELD %>" NOWRAP>
	<%
			End If
%>              <input type="radio" value="0" name="rdoKingakuKbn" checked>本部仕入金額
				<input type="radio" value="1" name="rdoKingakuKbn">店舗仕入金額
			</td>
<%
		Else
		If SESSION("PROCID") = "GSR191" Then
			'ジー起動の場合、非表示で店舗仕入金額固定
%>			<input type="hidden" name="rdoKingakuKbn" value="1">
<%
		else

			'本部・ｻﾞｰ・ＳＶＲ起動で店舗金額利用の店舗が存在しない場合、非表示で本部金額固定
%>			<input type="hidden" name="rdoKingakuKbn" value="0">
<%
		End If	
	end if
%>		</tr>
<%
	If SESSION("PROCID") = "GSR191" Then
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
	Elseif SESSION("PROCID") = "GSR192" then
		'FCザー本部起動の場合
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
%>		<input type="hidden" name="selKigyo" value>
<%
	End If
%>		<tr>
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
	call csMakeList(agstrDaibunruiData,1,2,"NOSELECT",true,aglngDaibunruiCnt)
%>				</select>
			</td>
<%	
	If agintFlg <> 4 Then	
'本部起動の場合に表示。ただし、FCジー企業表示がある場合、企業(E)の選択に応じ切り替え。そうでなければ固定。
%>			<td WIDTH="<% =COL3_WIDTH %>" BGCOLOR="<% = PURCHASE_TABLE_TITLE %>" NOWRAP>
				<font color="white">店舗名</font>
			</td>
			<td colspan="2" align="middle" BGCOLOR="<% = PURCHASE_TABLE_FIELD %>" NOWRAP>
				<select size="3" name="selTenpoList" style="WIDTH:78%" align="left" multiple>
				<%'通常起動時%>
				<option value="NOSELECT" selected>選択無し</option>
				<%For xIdx=0 To aglngTenpoCnt-1%>
				<option value="<% = agarrTenpoDataTbl(0,xIdx)%>"><% = agarrTenpoDataTbl(1,xIdx) %></option>
				<%Next%>
				</select>
<%		If SESSION("PROCID") = "GSR190" Then %>
				<input type="button" name="btnTenpo" value="店舗検索" style="HEIGHT:22px; WIDTH:60px;" onclick="afjWinClose();csOpenTenpoSubWinS_multiChk('frmSearch.selTenpoList',<%=aglngKigyoCd%>,'<%=apstrKitenbi%>',9,0);">
<%		ElseIf SESSION("PROCID") = "GSR191" Then %>
				<input type="button" name="btnTenpo" value="店舗検索" style="HEIGHT:22px; WIDTH:60px;"onclick="asOnClickSearchTenpo(<%=aglngKigyoCd%>,'<%=apstrKitenbi%>',1)" style="WIDTH:65px">
<%		ElseIf SESSION("PROCID") = "GSR192" Then %>
				<input type="button" name="btnTenpo" value="店舗検索" style="HEIGHT:22px; WIDTH:60px;"onclick="asOnClickSearchTenpo(<%=aglngKigyoCd%>,'<%=apstrKitenbi%>',2)" style="WIDTH:65px">
<%		ElseIf SESSION("PROCID") = "GSR193" Then %>
				<input type="button" name="btnTenpo" value="店舗検索" style="HEIGHT:22px; WIDTH:60px;"onclick="asOnClickSearchTenpo(<%=aglngKigyoCd%>,'<%=apstrKitenbi%>',3)" style="WIDTH:65px">
<%		End If %>
			</td>
<%
	Else
%>		<input type="hidden" name="selTenpoList" value="<% = aglngTenpoCd %>">
<%
	End If
%>		</tr>
		<tr>
			<td WIDTH="<% =COL1_WIDTH %>" BGCOLOR="<% = PURCHASE_TABLE_TITLE %>" NOWRAP>
				<font color="white">仕入先名</font>
			</td>
			<td colspan="<% =xCols7 %>" BGCOLOR="<% = PURCHASE_TABLE_FIELD %>" NOWRAP>
				<select size="3" name="selShiiresakiList" style="WIDTH:100%" align="left" multiple>
<%
	If not(SESSION("PROCID") = "GSR191" or SESSION("PROCID") = "GSR192") Then
			call csMakeList(agstrShiiresakiData,3,2,"NOSELECT",true,aglngShiiresakiCnt)
	End If
%>				</select>
			</td>
		</tr>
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
		<tr>
		<td WIDTH="<% =COL1_WIDTH %>" BGCOLOR="<% = PURCHASE_TABLE_TITLE %>" NOWRAP>
			<font color="white">食材名称</font>
		</td>
<%	
	If agintFlg <> 4 Then	
%>		
		<td colspan="2" BGCOLOR="<% = PURCHASE_TABLE_FIELD %>" style="border-right:none" NOWRAP>
			＊<input type="text" name="txtName" maxlength="50" style="WIDTH:230px">＊
		</td>
		<td WIDTH="<% =COL4_WIDTH %>" BGCOLOR="<% = PURCHASE_TABLE_FIELD %>" style="border-left:none">&nbsp;</td>
<%
	Else
%>		<td BGCOLOR="<% = PURCHASE_TABLE_FIELD %>" style="border-right:none" NOWRAP>
			＊<input type="text" name="txtName" maxlength="50" style="WIDTH:230px">＊
		</td>
<%
	End If
%>	
		<td BGCOLOR="<% = PURCHASE_TABLE_FIELD %>" NOWRAP>
			<input type="button" value="入力リセット" style="HEIGHT:22px; WIDTH:80px" name="btnReset" onclick="afReset();afjWinClose();">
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
'************************************************************************
Dim xSql
Dim xintKessan			'決算日
Dim xResult
Dim xDate

	afGet_Kessan = False
	
	'M_企業より決算日を取得
	'SQL文
	xSql = "SELECT 決算日 FROM M_企業 WHERE 企業CD=" & aglngKigyoCd
	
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
		case "GSR191"
			agstrKigyoResult = cfGetKigyoR(aglngKigyoCd, apstrKitenbi, 0, aglngKigyoCnt, agstrKigyoData, false)
		case "GSR192"
			agstrKigyoResult = cfGetKigyoE(aglngKigyoCd, apstrKitenbi, 0, aglngKigyoCnt, agstrKigyoData, false)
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
'*          　  : 2009/03/03 Ver 9.3.3 閉店店舗対応   by 北原
'*          　  : 2010/04/02 Ver 10.4.2 店舗取得共通関数使用 by Tanaka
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
	
	xSql = " SELECT 決算日,月度ﾌﾗｸﾞ FROM M_企業 WHERE 企業CD=" & aglngKigyoCd
	select case cfMkArraySearchData(xSql,xTemp,xTempData,false)
	case SQL_NG
	'エラー
		call asErrorHTML(99)
		call csOutputLogTxt(err.number, "afGet_TenpoM(list.asp):" & err.Description & "【SQL】" & xSql, "Error","gsr190")
		exit function
	end select

	call csGetGetudo(xToday,xTempData(0,0),xTempData(1,0),xGatsudo)	'月度取得
	call csGetGetudoDate(xGatsudo,xTempData(0,0),xTempData(1,0),apstrKitenbi,xTo)
	
	Dim agintResult
	'SQL文作成
	select case SESSION("PROCID")
	case "GSR190"
		agintResult = cfGetTenpo(aglngKigyoCd, apstrKitenbi, "", aglngTenpoCnt, agarrTenpoDataTbl, false)
	case "GSR191" 
		agintResult = cfGetTenpoR(aglngKigyoCd, apstrKitenbi, "", aglngTenpoCnt, agarrTenpoDataTbl, false)
	case "GSR192" 
		agintResult = cfGetTenpoE(aglngKigyoCd, apstrKitenbi, "", aglngTenpoCnt, agarrTenpoDataTbl, false)
	case "GSR193" 
		agintResult = cfGetTenpoSVR(aglngKigyoCd, apstrSvrUserId, apstrKitenbi, "", aglngTenpoCnt, agarrTenpoDataTbl, false)
	end select	
	select case agintResult
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGet_TenpoM(list.asp):" & err.Description, "Error","gsr190")
			Call asErrorHTML(1)
			Exit Function
		Case SQL_DATA_NONE,SQL_DATA_DEL
			Call asErrorHTML(99)
			Exit Function
	End Select

	select case SESSION("PROCID")
	case "GSR193" 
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



Function afGet_DaibunruiM()
'************************************************************************
'*  関数名      : Function afGet_DaibunruiM()
'*  版数        : 001
'*  機能概要    : 検索条件の大分類データ取得
'*  引数        : 無し
'*  戻り値      : True:成功、False:エラー発生
'*  備考        : 
'*  更新履歴    : 2001/04/16 Ver 001 版数を001とする  by 田中
'************************************************************************
Dim xSql
Dim xResult
	
	afGet_DaibunruiM = False
	
	select case SESSION("PROCID")
	case "GSR190"
	'SQL文
		xSql = "SELECT (CASE M_大分類.企業CD WHEN " & aglngKigyoCd & " THEN 0 ELSE M_大分類.企業CD END) AS 企業CD"
		xSql = xSql & ",大分類CD,大分類名称 FROM M_大分類"
		xSql = xSql & " LEFT JOIN M_店舗 ON M_店舗.企業CD=M_大分類.企業CD"
		xSql = xSql & " WHERE M_大分類.企業CD=" & aglngKigyoCd
		xSql = xSql & " GROUP BY M_大分類.企業CD,大分類CD,大分類名称"
		xSql = xSql & " ORDER BY 企業CD,大分類CD"
	case "GSR191"
		xSql = "SELECT M_大分類.企業CD"
		xSql = xSql & ",大分類CD,大分類名称 FROM M_大分類"
		xSql = xSql & " LEFT JOIN M_店舗 ON M_店舗.企業CD=M_大分類.企業CD"
		xSql = xSql & " WHERE M_店舗.FCｵｰﾅｰ企業CD=" & aglngKigyoCd
		xSql = xSql & " GROUP BY M_大分類.企業CD,大分類CD,大分類名称"
		xSql = xSql & " ORDER BY 企業CD,大分類CD"
	case "GSR192"
		xSql = "SELECT (CASE M_大分類.企業CD WHEN " & aglngKigyoCd & " THEN 0 ELSE M_大分類.企業CD END) AS 企業CD"
		xSql = xSql & ",大分類CD,大分類名称 FROM M_大分類"
		xSql = xSql & " LEFT JOIN M_店舗 ON M_店舗.企業CD=M_大分類.企業CD"
		xSql = xSql & " WHERE M_大分類.企業CD=" & aglngKigyoCd
		xSql = xSql & " OR M_店舗.FCｻﾞｰ企業CD=" & aglngKigyoCd
		xSql = xSql & " GROUP BY M_大分類.企業CD,大分類CD,大分類名称"
		xSql = xSql & " ORDER BY 企業CD,大分類CD"
	case "GSR193"
		xSql = "SELECT CASE WHEN M_店舗.企業CD = " & aglngKigyoCd
		xSql = xSql & " THEN 0"
		xSql = xSql & " ELSE M_店舗.企業CD"
		xSql = xSql & " END AS 企業CD"
		xSql = xSql & ",M_大分類.大分類CD"
		xSql = xSql & ",M_大分類.大分類名称"
		xSql = xSql & " FROM M_大分類"
		xSql = xSql & " INNER JOIN"
		xSql = xSql & " M_店舗 "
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
	xResult = cfMkArraySearchData(xSql,aglngDaibunruiCnt,agstrDaibunruiData,False)
	Select Case xResult
	Case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
	'検索データ総数設定
		'asHTMLComment(xSql)
		Call asErrorHTML(1)
		Exit Function
	Case SQL_NG
	'DBエラー時処理
	'検索データ総数設定
		'asHTMLComment(xSql)
		Call asErrorHTML(99)
		Exit Function
	End Select
	
	afGet_DaibunruiM = True
	
End Function

'FC区分の存在ﾁｪｯｸ
Function afFCCheck
Dim xSql
	afFCCheck = false

	select case  SESSION("PROCID")
	case"GSR190"
		xSql = ""
		xSql = xSql & " SELECT FC区分 FROM M_店舗"
		xSql = xSql & " WHERE M_店舗.企業CD=" & SESSION("Wk_ComCD")
		xSql = xSql & " AND  FC区分=1"
		
		objConn.CommandTimeout = SQL_TIMEOUT
		objRS.Open xSQL,objConn,3
	
		if objRS.EOF = true then
			agboolKingkuKbnFlg = false '金額表示無
		else
			agboolKingkuKbnFlg = true  '金額表示有
		end if

		objRS.Close
	case"GSR191"
		agboolKingkuKbnFlg = 0'金額表示無
	case"GSR192"
		xSql = ""
		xSql = xSql & " SELECT FC区分 FROM M_店舗"
		xSql = xSql & " WHERE (M_店舗.FCｻﾞｰ企業CD=" & SESSION("Wk_ComCD")
		xSql = xSql & " AND FC区分=1)"
		xSql = xSql & " OR (M_店舗.企業CD=" & SESSION("Wk_ComCD")
		xSql = xSql & " AND  FC区分=1)"

		objConn.CommandTimeout = SQL_TIMEOUT
		objRS.Open xSQL,objConn,3
	
		if objRS.EOF = true then
			agboolKingkuKbnFlg = false '金額表示無
		else
			agboolKingkuKbnFlg = true  '金額表示有
		end if

		objRS.Close
	case"GSR193"
		xSql = ""
		xSql = xSql & " SELECT FC区分 FROM M_店舗"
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
'*  更新履歴    : 2006/09/27 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql
Dim xResult
	
	afGet_ShiiresakiM = False
	
	'SQL文
	select case SESSION("PROCID")
	case "GSR190"
		xSql = "SELECT (CASE M_企業仕入先.企業CD WHEN " & aglngKigyoCd & " THEN 0 ELSE M_企業仕入先.企業CD END) AS 企業CD"
		xSql = xSql & ",CONVERT(varchar,仕入先CD) + '.' + 仕入先略称"
		xSql = xSql & ",仕入先略称"
		xSql = xSql & ",仕入先CD AS ForOrder"
		xSql = xSql & " FROM M_企業仕入先"
		xSql = xSql & " INNER JOIN M_店舗"
		xSql = xSql & " ON M_店舗.企業CD=M_企業仕入先.企業CD"
		xSql = xSql & " WHERE M_店舗.企業CD=" & aglngKigyoCd
		xSql = xSql & " GROUP BY M_企業仕入先.企業CD,仕入先CD,仕入先略称"
		xSql = xSql & " ORDER BY 企業CD,ForOrder"
	case "GSR191"
		xSql = "(SELECT 0 AS 企業CD,CONVERT(varchar,仕入先CD) + '.' + 仕入先略称,仕入先略称,仕入先CD AS ForOrder"
		xSql = xSql & " FROM M_企業仕入先"
		xSql = xSql & " INNER JOIN M_店舗"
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
		xSql = xSql & " FROM M_企業仕入先"
		xSql = xSql & " INNER JOIN M_店舗"
		xSql = xSql & " ON M_店舗.企業CD=M_企業仕入先.企業CD"
		xSql = xSql & " WHERE M_店舗.FCｵｰﾅｰ企業CD=" & aglngKigyoCd
		xSql = xSql & " GROUP BY M_企業仕入先.企業CD,仕入先CD,仕入先略称"
		xSql = xSql & ")"
		xSql = xSql & " ORDER BY 企業CD,ForOrder"
	case "GSR192"
		xSql = "(SELECT -99 AS 企業CD,CONVERT(varchar,仕入先CD) + '.' + 仕入先略称,仕入先略称,仕入先CD AS ForOrder"
		xSql = xSql & " FROM M_企業仕入先"
		xSql = xSql & " INNER JOIN M_店舗"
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
		xSql = xSql & " FROM M_企業仕入先"
		xSql = xSql & " INNER JOIN M_店舗"
		xSql = xSql & " ON M_店舗.企業CD=M_企業仕入先.企業CD"
		xSql = xSql & " WHERE M_店舗.企業CD=" & aglngKigyoCd
		xSql = xSql & " OR M_店舗.FCｻﾞｰ企業CD=" & aglngKigyoCd
		xSql = xSql & " GROUP BY M_企業仕入先.企業CD,仕入先CD,仕入先略称"
		xSql = xSql & ")"
		xSql = xSql & " ORDER BY 企業CD,ForOrder"
	case "GSR193"
		xSql = "SELECT 0 AS Dummy"	'配列の数をGSR190にそろえる為
		xSql = xSql & ",CONVERT(varchar,仕入先CD) + '.' + 仕入先略称"
		xSql = xSql & ",仕入先略称"
		xSql = xSql & ",仕入先CD AS ForOrder"
		xSql = xSql & " FROM M_企業仕入先"
		xSql = xSql & " INNER JOIN M_店舗"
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
		Call asErrorHTML(1)
		Exit Function
	Case SQL_NG
	'DBエラー時処理
	'検索データ総数設定
		'asHTMLComment(xSql)
		Call asErrorHTML(99)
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
	<table WIDTH="100%" HEIGHT="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" >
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
