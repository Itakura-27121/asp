<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp" -->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->
<!--#INCLUDE FILE="default_Common.asp"-->
<%
'************************************************************************
'*  ファイル名		: list.asp
'*  機能概要		: 検索条件入力画面を表示
'*  備考			:
'*  更新履歴		: 2003/09/18 Ver 001 版数を001とする  by 山村
'*					: 2009/03/05 Rev 9.3.5 閉店店舗非表示対応　by 大庭
'*					: 2010/03/26 Rev 10.3.26 FCｼﾞｰ機能追加、SVR対応、帳票SVF化　by 田中
'*					: Rev 12.5.21 【案件No.369】[商奉行] 特別ﾗﾍﾞﾙ置換マスタ対応 by 吉村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = PURCHASE_STYLESHEET %>">
</head>
<%
	'ｸｯｷｰ取得
	call csGetCookie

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
	
	Dim aglngKigyoCd			'引継企業CD
	Dim aglngTenpoCd			'引継店舗CD
	Dim agintKessan				'決算日
	Dim agintFlg				'フラグ
	Dim agintError				'エラー処理コード
	Dim agintBumonFlg			'部門存在ﾌﾗｸﾞ

	Dim aglngKigyoCnt			'企業検索結果データ
	Dim agstrKigyoData()		'企業検索データ総数
	Dim agstrKigyoResult
	
	Dim agarrTenpoDataTbl()		'店舗検索結果データ
	Dim aglngTenpoCnt			'店舗検索データ総数
	Dim agstrTenpoData
	
	Dim agstrShiiresakiData()	'検索結果(仕入先)データ
	Dim aglngShiiresakiCnt		'検索結果(仕入先)件数

	Dim agstrDaibunruiData()	'大分類検索結果データ
	Dim aglngDaibunruiCnt		'大分類検索データ総数

	Dim agstrResultFlg			'検索結果フラグ
	Dim agstrColSpanH			'Colspan
	Dim agstrColSpanT			'Colspan
	Dim agboolKingkuKbnFlg		'金額表示区分フラグ
	
	Dim apstrKitenbi
	Dim apstrSvrUserId			'SVRﾕｰｻﾞID(ﾛｸﾞｵﾝﾕｰｻﾞID)
	
	Dim apstrLblShiireDate		'仕入日ラベル
	
	'メイン
	call asMain

Sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub
	
	'ログイン情報から企業CDを変数に格納
	aglngKigyoCd = Session("wk_ComCD")
	
	'ログイン情報から店舗CDを変数に格納
	aglngTenpoCd = Session("wk_BrcCD")	
	
	apstrSvrUserId = Session("LogonId")

	'DB接続
	If Not(cfConnectDatabase) Then
		Call asErrorHTML()
		Exit Sub
	End If
	
	'M_企業より決算日を取得
	if afGet_Kessan() = false then
		agintError = 0
		Call asErrorHTML()
		Exit Sub
	End If
	
	'店舗区分設定
	agintFlg = SESSION("WK_COMTYPE")

	'基点日取得
	If Not(afGet_Hiduke()) Then
		Call cfCloseDatabase
		Exit Sub
	End If

	'M_企業を検索し、データを配列に格納
	If (SESSION("PROCID") = "GSR161" or SESSION("PROCID") = "GSR162") Then
		If Not(afGetKigyoM()) Then
			Call cfCloseDatabase
			Exit Sub
		End If
	End If

	'本部ユーザの場合→M_店舗を検索し、データを配列に格納
	If Not(afGet_TenpoM()) Then
		Call cfCloseDatabase
		Exit Sub
	End If
		
	'M_部門より部門データ有無チェック
	if afGet_Bumon() = false then
		agintError = 3
		Call asErrorHTML()
		Exit Sub
	End If
	
	'M_大分類を検索し、データを配列に格納
	If Not(afGet_DaibunruiM()) Then
		Call cfCloseDatabase
		Exit Sub
	End If
	
	'M_企業仕入先を検索し、データを配列に格納
	If Not(afGet_ShiiresakiM()) Then
		Call cfCloseDatabase
		Exit Sub
	End If
	
	'FC区分=1の存在ﾁｪｯｸ
	if afFCCheck=false then exit sub
	'第１・２コンボボックス作成
	If (SESSION("PROCID") = "GSR161" or SESSION("PROCID") = "GSR162") Then
		cgstrSecondValueNm	= "valTenpo"					'リストボックスVALUE JavaScript格納配列名
		cgstrSecondTextNm = "txtTenpo"						'リストボックスTEXT JavaScript格納配列名
		cgstrSecondCountNm	= "cntTenpo"					'リストカウント JavaScript格納配列名
		call csMoveArray(agstrKigyoData,cgintFirst)			'配列セット（第１コンボボックス用：企業）
		call csMoveArray(agarrTenpoDataTbl,cgintSecond)		'配列セット(第２コンボボックス：店舗)
		if Session("PROCID") = "GSR161" then
			call csMakeSecondArray(SQL_SUCCESS,aglngKigyoCnt,IDXZ_KigyoCd,IDXT_KigyoCd,IDXT_KigyoTenpoCd,IDXT_TenpoNm)	'配列セット
		else
			call csMakeSecondArray(SQL_SUCCESS,aglngKigyoCnt,IDXZ_KigyoCd2,IDXT_KigyoCd2,IDXT_KigyoTenpoCd,IDXT_TenpoNm)	'配列セット
		end if

		cgstrSecondValueNm	= "valBunrui"					'リストボックスVALUE JavaScript格納配列名
		cgstrSecondTextNm = "txtBunrui"						'リストボックスTEXT JavaScript格納配列名
		cgstrSecondCountNm	= "cntBunrui"					'リストカウント JavaScript格納配列名
		call csMoveArray(agstrKigyoData,cgintFirst)			'配列セット（第１コンボボックス用：企業）
		call csMoveArray(agstrDaibunruiData,cgintSecond)	'配列セット(第２コンボボックス：大分類)
		if Session("PROCID") = "GSR161" then
			call csMakeSecondArray(SQL_SUCCESS,aglngKigyoCnt,IDXZ_KigyoCd,IDXD_KigyoCd,IDXD_BunruiCd,IDXD_BunruiNm)	'配列セット
		else
			call csMakeSecondArray(SQL_SUCCESS,aglngKigyoCnt,IDXZ_KigyoCd2,IDXD_KigyoCd,IDXD_BunruiCd,IDXD_BunruiNm)	'配列セット
		end if
		cgstrSecondValueNm	= "valShiire"					'リストボックスVALUE JavaScript格納配列名
		cgstrSecondTextNm = "txtShiire"						'リストボックスTEXT JavaScript格納配列名
		cgstrSecondCountNm	= "cntShiire"					'リストカウント JavaScript格納配列名
		call csMoveArray(agstrKigyoData,cgintFirst)			'配列セット（第１コンボボックス用：企業）
		call csMoveArray(agstrShiiresakiData,cgintSecond)	'配列セット(第２コンボボックス：仕入先)
		if Session("PROCID") = "GSR161" then
			call csMakeSecondArray(SQL_SUCCESS,aglngKigyoCnt,IDXZ_KigyoCd,IDXS_KigyoCd,IDXS_ForOrder,IDXS_ShiireNm)	'配列セット
		else
			call csMakeSecondArray(SQL_SUCCESS,aglngKigyoCnt,IDXZ_KigyoCd2,IDXS_KigyoCd,IDXS_ForOrder,IDXS_ShiireNm)	'配列セット
		end if
		'JavaScript関数csChgSecondListValue生成
		Call csChgSecondListValue
		'agstrKigyoData(IDXZ_KigyoCd,1) = aglngKigyoCd
	End If
	
	'仕入日ラベル取得
	If Not afGetLblShiireDate() Then
		Call asErrorHTML
		Exit Sub
	End If
	
	'JavaScriptHTMLの作成
	Call asMakeJavaScriptHtml
	
	'HTMLの作成
	Call asMakeHTML()
	
	'DB接続解除
	Call cfCloseDatabase
	
end sub	

Sub asMakeJavaScriptHtml()
'************************************************************************
'*  関数名      : Function asGetLblShiireDate()
'*  機能概要    : JavaScriptHTMLの作成
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 12.6.4 asMainから分離 by 吉村
'************************************************************************
	
	call csSetCookie	'クッキー設定関数の呼び出し
%>
<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
	history.forward();

//曜日名表示
function afGetYoubiFrom()
{
	<% csGetDayname "document.frmSearch.ShiireFrom_Year", _
					"document.frmSearch.ShiireFrom_Month", _
					"document.frmSearch.ShiireFrom_Day","YoubiFrom" %>
	return true;
}

function afGetYoubiTo()
{
	<% csGetDayname "document.frmSearch.ShiireTo_Year", _
					"document.frmSearch.ShiireTo_Month", _
					"document.frmSearch.ShiireTo_Day","YoubiTo" %>
	return true;
}

function afGetCookie() {
	var apYusen;
	//明細単位
	apYusen = csGetCookie("DefaultMeisai");
	if(apYusen == "") {
		document.frmSearch.radMeisai[0].checked = true;
	} else {
		var apintMeisai = afGetRadioSelectedValue(frmSearch.radMeisai, apYusen);
		document.frmSearch.radMeisai[apintMeisai].checked = true;
	}	
		
	<%if (SESSION("PROCID") = "GSR161" or SESSION("PROCID") = "GSR162") then%>
		//集計区分
		apYusen = csGetCookie("DefaultShukeiKubn");	
		if(apYusen == "") {
			document.frmSearch.radShukeiKubn[0].checked = true;
		} else {
			document.frmSearch.radShukeiKubn[apYusen].checked = true;
		}
	<%end if%>
	
	<%	if agintFlg=3 or agintFlg=5 then %>
		<%if agboolKingkuKbnFlg <> 0 then%>
			<%if (SESSION("PROCID") <> "GSR161") then%>
			//金額表示区分
			apYusen = csGetCookie("DefaultKingakuKubn");	
			if(apYusen == "") {
				document.frmSearch.radKingakuHyojiKubn[0].checked = true;
			} else {
				document.frmSearch.radKingakuHyojiKubn[apYusen].checked = true;
			}
			<%end if%>
		<%end if%>
	<%end if%>
}
<%
	If (SESSION("PROCID") = "GSR161" or SESSION("PROCID") = "GSR162") Then
%>
// FCｼﾞｰ・ｻﾞｰ企業変更
function ajChgZeeKigyoCd(xIdxFcZee)
{
	var apIdx = 0;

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
	
	csChgSecondListValue(frmSearch.selShiireSakiNm,xIdxFcZee,"NOSELECT",false,true,valShiire,txtShiire,cntShiire);

	frmSearch.selShiireSakiNm[0].selected = true;//企業単位

<%	If agintBumonFlg = 1 Then %>
		apIdx = 4;
<%	End If %>
<%	If (SESSION("PROCID") = "GSR161" or SESSION("PROCID") = "GSR162") Then %>
		apIdx++;
<%	End If %>

	if (frmSearch.radMeisai[apIdx].checked==false) {
		if (xIdxFcZee == 0) {
			frmSearch.radShukeiKubn[0].disabled = false;//企業単位
			frmSearch.radShukeiKubn[1].disabled = false;//総合計
		} else {
			frmSearch.radShukeiKubn[0].disabled = false;//企業単位
			frmSearch.radShukeiKubn[0].checked = true;//企業単位
			frmSearch.radShukeiKubn[1].disabled = true;//総合計
		}
	}
	
}
<%End If%>

// 初期化処理
function afInitialize()
{
	afGetYoubiFrom();
	afGetYoubiTo();
	afGetCookie();

<%	If (SESSION("PROCID") = "GSR161" or SESSION("PROCID") = "GSR162") Then
		Response.Write vbTab & "ajChgZeeKigyoCd(0);"%>
		afClickKigyo();
<%	End If%>
	document.frmSearch.ShiireFrom_Year.focus();
}

//明細単位（企業）をｸﾘｯｸしたとき、集計区分を使用不可にする
function afClickKigyo()
{
	var apIdx = 4;
<% If (SESSION("PROCID") = "GSR161" or SESSION("PROCID") = "GSR162") Then %>
<%		If agintBumonFlg = 1 Then %>
			apIdx++;
<%		End If %>
	if(document.frmSearch.radMeisai[apIdx].checked==true){
		document.frmSearch.radShukeiKubn[0].disabled=true
		document.frmSearch.radShukeiKubn[1].disabled=true
	}else{
			document.frmSearch.radShukeiKubn[0].disabled=false
			if(frmSearch.selKigyo.value==0){
				document.frmSearch.radShukeiKubn[1].disabled=false
			}
	}
<% end if %>
}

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
	
	if (frmSearch.selDaibunruiList.value==""){
		alert("大分類を選択してください");
		return false;
	}
	if (frmSearch.selTenpoList.value==""){
		alert("店舗を選択してください");
		return false;
	}
	if (frmSearch.selShiireSakiNm.value==""){
		alert("仕入先を選択してください");
		return false;
	}
	
	//FC区分・FCｼﾞｰ企業有無の値を渡す
	parent.fraCommand.document.frmMenu.hidFCKubnFlg.value=frmSearch.hidFCKubnFlg.value;
	parent.fraCommand.document.frmMenu.hidFCZeeCnt.value=frmSearch.hidFCZeeCnt.value;
	
	//食材コード(半角チェック・食材コードチェック・大小チェック）
	<% csToHankaku "frmSearch.txtSyokuzaiCdF" %>
	<% csToHankaku "frmSearch.txtSyokuzaiCdT" %>
	if (frmSearch.txtSyokuzaiCdF.value != ""){
	    <% csChkSyokuzaiCd "frmSearch.txtSyokuzaiCdF","食材コード(From)" %>
	}
	if (frmSearch.txtSyokuzaiCdT.value != ""){
	    <% csChkSyokuzaiCd "frmSearch.txtSyokuzaiCdT","食材コード(To)" %>
	}
	//大小比較チェック(文字列が含まれる可能性があるのでcsNumcompareは使わない)
	if (frmSearch.txtSyokuzaiCdF.value !="" && frmSearch.txtSyokuzaiCdT.value !="") {
		if (frmSearch.txtSyokuzaiCdF.value > frmSearch.txtSyokuzaiCdT.value){
			alert("範囲指定が誤っています");
			frmSearch.txtSyokuzaiCdF.focus();
			return false;
		}
	}
	
	//食品名称（SQLチェック・桁数チェック）
	<% csChkSQL "frmSearch.txtSyokuzaiNm" %>
	<% csChkLength "frmSearch.txtSyokuzaiNm", 50 %>
	
	return true;
}

//ラジオボタンの選択値取得
function afGetRadioSelectedValue(radioButton, intDefault)
{
	var  intDefault;
	for (apIdx = 0; apIdx < radioButton.length; apIdx++) {
		
		if (radioButton[apIdx].value==intDefault) {
			return apIdx;
		}
	}
	return 0;
}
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
<%
	'店舗検索SUB WINDOW を OPEN するJavaScript
	call csOpenTenpoSubWinS_multiChk()
	
end sub


Sub asMakeHTML()
'************************************************************************
'*  関数名　　    : asMakeHTML() 
'*  版数　　　    : 001
'*  機能概要　    : HTMLの作成
'*  引数　　　    : 無し
'*  戻り値　　    : 無し
'*  備考　　　    : 
'*  更新履歴　    : 2003/09/19 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xIdx
%>

<%if agintFlg=3 and (SESSION("PROCID") = "GSR160" or SESSION("PROCID") = "GSR163") then%>
<body onload="afInitialize();" onunload="afjWinClose()">
<%elseif agintFlg=3 and (SESSION("PROCID") = "GSR161" or SESSION("PROCID") = "GSR162") then%>
<body onload="afInitialize();csChgSecondListValue(frmSearch.selTenpoList,frmSearch.selKigyo.selectedIndex,null,false,true,valTenpo,txtTenpo,cntTenpo);" onunload="afjWinClose()">
<%else%>
<body onload="document.frmSearch.ShiireFrom_Year.focus();afGetYoubiFrom();afGetYoubiTo();afGetCookie();">
<%end if%>
	<table>
	<tr><td align="center">
	<form action="crw.asp" method="post" name="frmSearch" target="fraMeisai" onsubmit="return false">
		<table width="630px" border="1" cellspacing="1" cellpadding="1" bordercolor="<% = PURCHASE_TABLE_BORDERCOLOR %>" bordercolordark="<% = PURCHASE_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = PURCHASE_TABLE_BORDERCOLORLIGHT %>">
			<%call asSet_Shiire%>			
			<%	if agintFlg<>4 then	%>
				<tr><td width="85px" bgcolor="<% = PURCHASE_TABLE_TITLE %>" nowrap>
				<font color="white">明細単位</font></td>
					<%if (SESSION("PROCID") = "GSR161" or SESSION("PROCID") = "GSR162") then%>
						<td colspan="4" nowrap width="545px" bgcolor="<% = PURCHASE_TABLE_FIELD %>" onclick="afClickKigyo()">
					<%else%>
						<td colspan="4" nowrap width="545px" bgcolor="<% = PURCHASE_TABLE_FIELD %>" onclick="afClickKigyo()">
					<%end if%>
					<label for="radMeisai_0">
						<input type="radio" name="radMeisai" id="radMeisai_0" value="0" checked>食材
					</label>
					<label for="radMeisai_1">
						<input type="radio" name="radMeisai" id="radMeisai_1" value="1">店舗
					</label>
					<%if agintBumonFlg = 1 then%>
					<label for="radMeisai_2">
						<input type="radio" name="radMeisai" id="radMeisai_2" value="2">部門
					</label>
					<%end if%>
					<label for="radMeisai_3">
						<input type="radio" name="radMeisai" id="radMeisai_3" value="3">仕入先
					</label>
					<label for="radMeisai_4">
						<input type="radio" name="radMeisai" id="radMeisai_4" value="4">自社仕入先
					</label>
					<%if (SESSION("PROCID") = "GSR161" or SESSION("PROCID") = "GSR162") then%>
					<label for="radMeisai_5">
						<input type="radio" name="radMeisai" id="radMeisai_5" value="5">企業
					</label>
					<%end if%>
					</td></tr>
			<%	else%>
						<tr><td width="85px" bgcolor="<% = PURCHASE_TABLE_TITLE %>" nowrap>
						<font color="white">明細単位</font></td>
						<td colspan="4" nowrap bgcolor="<% = PURCHASE_TABLE_FIELD %>">
						<label for="radMeisai_0">
							<input type="radio" name="radMeisai" id="radMeisai_0" value="0" checked>食材
						</label>
						<%if agintBumonFlg = 1 then%>
						<label for="radMeisai_2">
							<input type="radio" name="radMeisai" id="radMeisai_2" value="2">部門
						</label>
						<%end if%>
						<label for="radMeisai_3">
							<input type="radio" name="radMeisai" id="radMeisai_3" value="3">仕入先
						</label>
						<label for="radMeisai_4">
							<input type="radio" name="radMeisai" id="radMeisai_4" value="4">自社仕入先
						</label>
						<!--<LINK rel="stylesheet" type="text/css" href="../../../enquete_msui.css">--></td></tr>
			<%	end if%>
				
<%	if agintFlg<>4 then	%>
		<%if agboolKingkuKbnFlg <> 0 and (SESSION("PROCID") = "GSR162") then%>
		<tr>
			<td nowrap width="85px" bgcolor="<% = PURCHASE_TABLE_TITLE %>">
				<font color="white">集計区分</font></td>
			<td nowrap width="195px" bgcolor="<% = PURCHASE_TABLE_FIELD %>">
				<label for="radShukeiKubn_0">
					<input type="radio" name="radShukeiKubn" id="radShukeiKubn_0" value="0" checked>企業単位
				</label>
				<label for="radShukeiKubn_1">
					<input type="radio" name="radShukeiKubn" id="radShukeiKubn_1" value="1">総合計
				</label></TD>
			<td nowrap width="85px" bgcolor="<% = PURCHASE_TABLE_TITLE %>">
				<font color="white">金額表示区分</font></td>
			<td nowrap bgcolor="<% = PURCHASE_TABLE_FIELD %>" colspan="2">
				<label for="radKingakuHyojiKubn_0">
					<input type="radio" name="radKingakuHyojiKubn" id="radKingakuHyojiKubn_0" value="0" checked>本部仕入金額
				</label>
				<label for="radKingakuHyojiKubn_1">
					<input type="radio" name="radKingakuHyojiKubn" id="radKingakuHyojiKubn_1" value="1">店舗仕入金額
				</label>
			</td>
		</tr>
		<%elseif (SESSION("PROCID") = "GSR161" or SESSION("PROCID") = "GSR162") then%>
		<tr>
			<td nowrap width="85px" bgcolor="<% = PURCHASE_TABLE_TITLE %>">
				<font color="white">集計区分</font></td>
			<td colspan="4" nowrap  bgcolor="<% = PURCHASE_TABLE_FIELD %>">
				<label for="radShukeiKubn_0">
					<input type="radio" name="radShukeiKubn" id="radShukeiKubn_0" value="0" checked>企業単位
				</label>
				<label for="radShukeiKubn_1">
					<input type="radio" name="radShukeiKubn" id="radShukeiKubn_1" value="1">総合計
				</label></TD></tr>
		<%end if%>
		<%if agboolKingkuKbnFlg <> 0 and not((SESSION("PROCID") = "GSR161" or SESSION("PROCID") = "GSR162")) then%>
		<tr>
			<td nowrap width="85px" bgcolor="<% = PURCHASE_TABLE_TITLE %>">
				<font color="white">金額表示区分</font></td>
			<td colspan="4" nowrap bgcolor="<% = PURCHASE_TABLE_FIELD %>">
				<label for="radKingakuHyojiKubn_0">
					<input type="radio" name="radKingakuHyojiKubn" id="radKingakuHyojiKubn_0" value="0" checked>本部仕入金額
				</label>
				<label for="radKingakuHyojiKubn_1">
					<input type="radio" name="radKingakuHyojiKubn" id="radKingakuHyojiKubn_1" value="1">店舗仕入金額
				</label>
			</td></tr>
		<%end if%>			
<%
		if SESSION("PROCID") = "GSR161" then
		'FCジー本部起動の場合
%>
		<tr>
			<td nowrap width="85px" bgcolor="<% = PURCHASE_TABLE_TITLE %>">
				<font color="white">企業(R)</font></td>
			<td nowrap bgcolor="<% = PURCHASE_TABLE_FIELD %>" colspan="4">
				<select name="selKigyo" style="width:100%" onchange="ajChgZeeKigyoCd(this.selectedIndex);">
			<%
			call csMakeList(agstrKigyoData,0,1,null,false,aglngKigyoCnt)
			%>	
				</select></td></tr>
<%
		end if
		if SESSION("PROCID") = "GSR162" then
		'FCザー本部起動の場合
%>		<tr>
			<td nowrap width="85px" bgcolor="<% = PURCHASE_TABLE_TITLE %>">
				<font color="white">企業(E)</font></td>
			<td nowrap bgcolor="<% = PURCHASE_TABLE_FIELD %>" colspan="4">
				<select name="selKigyo" style="width:100%" onchange="ajChgZeeKigyoCd(this.selectedIndex);">
			<%
			call csMakeList(agstrKigyoData,0,1,null,false,aglngKigyoCnt)
			%>	
				</select></td></tr>
<%
		end if	%>
<%
	end if	%>
		<tr>
			<td nowrap width="85px" bgcolor="<% = PURCHASE_TABLE_TITLE %>">
				<font color="white">食材大分類名</font></td>
		<%	if agintFlg<>4 then	%>
			<td nowrap width="190px" bgcolor="<% = PURCHASE_TABLE_FIELD %>" colspan="<%=agstrColSpanT%>" >
		<%	else %>
			<td nowrap bgcolor="<% = PURCHASE_TABLE_FIELD %>" colspan="3">
		<%	end if	%>			
				<select size="3" id="DaibunruiCdList" name="selDaibunruiList" style="WIDTH:100%" align="left" multiple>
				<%
					call csMakeList(agstrDaibunruiData,1,2,"NOSELECT",true,aglngDaibunruiCnt)
				%>
				</select></TD>
		<% if agintFlg <> 4 then %>
			<td nowrap width="50px" bgcolor="<% = PURCHASE_TABLE_TITLE %>">
				<font color="white">店舗名</font></td>
			<td nowrap width="210px" bgcolor="<% = PURCHASE_TABLE_FIELD %>">
				<select size="3" id="selTenpoList" name="selTenpoList" style="WIDTH:100%" align="left" multiple>
				<%'通常起動時%>
				<option value="NOSELECT" selected>選択無し</option>
				<%For xIdx=0 To aglngTenpoCnt-1%>
				<option value="<% = agarrTenpoDataTbl(0,xIdx)%>"><% = agarrTenpoDataTbl(1,xIdx) %></option>
				<%Next%>
				</select></td>
				<td bgcolor="<% = PURCHASE_TABLE_FIELD %>">
	<%
		If SESSION("PROCID") = "GSR160" Then
%>				<input type="button" name="btnTenpo" value="店舗検索" onclick="afjWinClose();csOpenTenpoSubWinS_multiChk('frmSearch.selTenpoList',<%=aglngKigyoCd%>,'<%=apstrKitenbi%>',9,0);" style="WIDTH:65px">
	<%	Elseif SESSION("PROCID") = "GSR161" then
%>				<input type="button" name="btnTenpo" value="店舗検索" onclick="asOnClickSearchTenpo(<%=aglngKigyoCd%>,'<%=apstrKitenbi%>',1)" style="WIDTH:65px">
	<%	Elseif SESSION("PROCID") = "GSR162" then
%>				<input type="button" name="btnTenpo" value="店舗検索" onclick="asOnClickSearchTenpo(<%=aglngKigyoCd%>,'<%=apstrKitenbi%>',2)" style="WIDTH:65px">
	<%	Elseif SESSION("PROCID") = "GSR163" then
%>				<input type="button" name="btnTenpo" value="店舗検索" onclick="asOnClickSearchTenpo(<%=aglngKigyoCd%>,'<%=apstrKitenbi%>',3)" style="WIDTH:65px">
	<%	End If


%>				
				</td>
		<% else %>
				<input type="hidden" name="selTenpoList" value="<%=Session("WK_BrcCd")%>">
		<%end if%></tr>
		<tr>
			<td nowrap width="85px" bgcolor="<% = PURCHASE_TABLE_TITLE %>">
				<font color="white">仕入先名</font></td>
			<%if agintFlg<>4 then%>
			<td nowrap bgcolor="<% = PURCHASE_TABLE_FIELD %>" colspan="4">
			<%else%>
			<td nowrap bgcolor="<% = PURCHASE_TABLE_FIELD %>" colspan="3">
			<%end if%>
				<select size="3" id="idShiireSakiNm" name="selShiireSakiNm" style="WIDTH:100%" align="left" multiple>
				<%
					If (SESSION("PROCID") = "GSR160" or SESSION("PROCID") = "GSR163") Then
						Response.Write vbTab & vbTab & vbTab & vbTab & vbTab
						Response.Write "<option value=""NOSELECT"" selected>選択なし</option>" & vbCRLF
						If aglngShiiresakiCnt > 0 Then
							For xIdx=0 To UBound(agstrShiiresakiData,2)
								Response.Write vbTab & vbTab & vbTab & vbTab & vbTab
								Response.Write "<option value=""" & agstrShiiresakiData(IDXS_ForOrder,xIdx) & """>"
								Response.Write agstrShiiresakiData(IDXS_ShiireNm,xIdx)
								Response.Write "</option>"
								Response.Write vbCRLF
							Next
						End If
					End If
				%>
				</select></td></tr>				
		<tr>
			<td nowrap bgcolor="<% = PURCHASE_TABLE_TITLE %>">
				<font color="white">食材コード</font></td>
			<%if agintFlg<>4 then%>
			<td nowrap bgcolor="<% = PURCHASE_TABLE_FIELD %>" colspan="4">
			<%else%>
			<td nowrap bgcolor="<% = PURCHASE_TABLE_FIELD %>" colspan="3">
			<%end if%>
				<input type="text" name="txtSyokuzaiCdF" maxlength="13" style="WIDTH:120px;ime-mode: disabled;">～
				<input type="text" name="txtSyokuzaiCdT" maxlength="13" style="WIDTH:120px;ime-mode: disabled;"></td>
		<tr>
			<td nowrap bgcolor="<% = PURCHASE_TABLE_TITLE %>">
				<font color="white">食材名称</font></td>
			<%if agintFlg<>4 then%>
			<td nowrap bgcolor="<% = PURCHASE_TABLE_FIELD %>" colspan="2">
			<%else%>
			<td nowrap bgcolor="<% = PURCHASE_TABLE_FIELD %>" colspan="1">
			<%end if%>
				＊<input type="text" name="txtSyokuzaiNm" maxlength="50" style="100%;ime-mode: active;">＊</td>
			<td bgcolor="<% = PURCHASE_TABLE_FIELD %>" nowrap  align="center" colspan="2">
				<%if agintFlg=3 and (SESSION("PROCID") = "GSR160" or SESSION("PROCID") = "GSR163") then%>
					<input type="button" name="rsButton" value="入力リセット" onclick="afjWinClose();reset();afInitialize();"></td></TR>
				<%elseif agintFlg=3 and (SESSION("PROCID") = "GSR161" or SESSION("PROCID") = "GSR162") then%>
					<input type="button" name="rsButton" value="入力リセット" onclick="afjWinClose();reset();afInitialize();csChgSecondListValue(frmSearch.selTenpoList,frmSearch.selKigyo.selectedIndex,null,false,true,valTenpo,txtTenpo,cntTenpo);"></td></TR>
				<%else%>
					<input type="button" name="rsButton" value="入力リセット" onclick="afjWinClose();reset();afInitialize();"></td></TR>
				<%end if%>
		</table>
		<input type="hidden" name="hidFlg" value="<% = agintFlg %>">
		<input type="hidden" name="hidYoubiFrom">		<!--検索画面での仕入日（From）からvalueが設定-->
		<input type="hidden" name="hidYoubiTo">			<!--検索画面での仕入日（To）からvalueが設定-->
	</form>
    </td></tr></table>
</body>
</html>

<%
end sub
%>

<%
Sub asSet_Shiire()
'************************************************************************
'*  関数名　　    : Sub asSet_Shiire() 
'*  版数　　　    : 001
'*  機能概要　    : 検索条件部の仕入日データセット
'*  引数　　　    : 無し
'*  戻り値　　    : 無し
'*  備考　　　    : デフォルト値：仕入日To-1ヵ月+1日～システム日付+決算日
'*  更新履歴　    : 2003/09/19 Ver 001 版数を001とする  by 山村
'************************************************************************

	'******変数宣言******
	Dim aplngYear_First		'年始め
	Dim aplngYear_Last		'年終わり
	Dim aplngIdx			'ループカウンタ
	
	Dim apintYear_To		'仕入日Toの年	
	Dim apintMonth_To		'仕入日Toの月	
	Dim apintDay_To			'仕入日Toの日	
	
	Dim apstrDate_To		'仕入日To
	
	Dim apintYear_From		'仕入日Fromの年	
	Dim apintMonth_From		'仕入日Fromの月	
	Dim apintDay_From		'仕入日Fromの日	
	
	Dim xTempMonth
	
	
	'******仕入日From・Toのデータを算出******
	'年始め、終わりセット
	aplngYear_First = DatePart("yyyy",dateadd("yyyy",-2,now))
	aplngYear_Last = DatePart("yyyy",dateadd("yyyy",2,now))
	
	'仕入日Toの日を算出
	xTempMonth = left(Format(now,"yyyy/mm/dd"),8)
	if cint(agintKessan) = 99 then
		apstrDate_To	= xTempMonth & right(cfGetLastDate(left(now,10)),2)		'仕入日To
	else
		apstrDate_To = xTempMonth & right("00" + cstr(agintKessan),2)
	end if
	
	if apstrDate_To<Format(now,"yyyy/mm/dd") then
		apstrDate_To=format(dateadd("m",1,apstrDate_To),"yyyy/mm/dd")
	end if

	'再設定
	apintYear_To=DatePart("yyyy",apstrDate_To)				'当年
	apintMonth_To=DatePart("m",apstrDate_To)				'当月
	apintDay_To=DatePart("d",apstrDate_To)				'月度末日
	
	'仕入日Fromのデータを算出
	if cint(agintKessan) = 99 then
		apintYear_From = apintYear_To
		apintMonth_From = apintMonth_To
		apintDay_From = 1
	else
		apintYear_From = DatePart("yyyy",dateadd("d",1,dateadd("m",-1,cdate(apstrDate_To))))
		apintMonth_From = DatePart("m",dateadd("d",1,dateadd("m",-1,cdate(apstrDate_To))))
		apintDay_From = DatePart("d",dateadd("d",1,dateadd("m",-1,cdate(apstrDate_To))))
	end if
	
	
	'******HTML文作成******
%>	
	<tr>
	   <td nowrap width="85px" height="20px" bgcolor="<% = PURCHASE_TABLE_TITLE %>">
			<font color="white"><% = apstrLblShiireDate %></font>
	   </td>
	   
	   <%if agintFlg<>4 then%>
	   <td nowrap width="*" height="20px" bgcolor="<% = PURCHASE_TABLE_FIELD %>" colspan="4">
	   <%else%>
	   <td nowrap width="*" height="20px" bgcolor="<% = PURCHASE_TABLE_FIELD %>" colspan="3">
		<%end if%>
	   
	   <%'年Fromセット%>
			<select size="1" id="ShiireFrom_Year" name="ShiireFrom_Year" style="HEIGHT: 20px; WIDTH: 55px" onChange="afGetYoubiFrom();">
			<%
			for aplngIdx = aplngYear_First to  aplngYear_Last
				if aplngIdx = apintYear_From then		'算出した仕入日Fromの年%>
					<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option><%
				else
					%><option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
				end if			
			next 
			%>
			</select>年
			
	   <%'月Fromセット%>
			<select size="1" id="ShiireFrom_Month" name="ShiireFrom_Month" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubiFrom();">
			<%
			for aplngIdx = 1 to  12
				if aplngIdx = apintMonth_From then	'算出した仕入日Fromの月%>
					<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option><%
				else
					%><option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
				end if			
			next 
			%>
			</select>月
			
	   <%'日Fromセット%>
			<select size="1" id="ShiireFrom_Day" name="ShiireFrom_Day" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubiFrom();">
			<%
			for aplngIdx = 1 to  31
				if aplngIdx = apintDay_From then	'算出した仕入日Fromの日%>
					<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option><%
				else
					%><option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
				end if			
			next 
			%>
			</select>日
			<font id="YoubiFrom" name="YoubiFrom"></font>&nbsp;&nbsp;～　
	
	   <%'年Toセット%>
			<select size="1" id="ShiireTo_Year" name="ShiireTo_Year" style="HEIGHT: 20px; WIDTH: 55px" onChange="afGetYoubiTo();">
			<%
			for aplngIdx = aplngYear_First to  aplngYear_Last
				if aplngIdx = apintYear_To then		'算出した仕入日Toの年%>
					<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option><%
				else
					%><option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
				end if			
			next 
			%>
			</select>年
			
	   <%'月Toセット%>
			<select size="1" id="ShiireTo_Month" name="ShiireTo_Month" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubiTo();">
			<%
			for aplngIdx = 1 to  12
				if aplngIdx = apintMonth_To then		'算出した仕入日Toの月%>
					<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option><%
				else
					%><option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
				end if			
			next 
			%>
			</select>月
			
	   <%'日Toセット%>
			<select size="1" id="ShiireTo_Day" name="ShiireTo_Day" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubiTo();">
			<%
			for aplngIdx = 1 to  31
				if aplngIdx = apintDay_To then		'算出した仕入日Toの日%>
					<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option><%
				else
					%><option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
				end if			
			next 
			%>
			</select>日
			<font id="YoubiTo"></font>
			<input type="hidden" name="hidKikan">
			<input type="hidden" name="hidFCKubnFlg" value="<%=agboolKingkuKbnFlg%>">
			<%if (SESSION("PROCID") = "GSR160" or SESSION("PROCID") = "GSR163") then%>
				<input type="hidden" name="hidFCZeeCnt" value="0">
			<%else%>
				<input type="hidden" name="hidFCZeeCnt" value="1">
			<%end if%>
		</td>
	</tr>
	
	<%
end sub

function afGet_Kessan()
'************************************************************************
'*  関数名　　	 : function afGet_Kessan() 
'*  版数　　　	 : 001
'*  機能概要　	 : 決算日取得
'*  引数　　　	 : 無し
'*  戻り値　　	 : 無し
'*  備考　　　	 : 
'*  更新履歴		 : 2003/09/19 Ver 001 版数を001とする  by 山村
'************************************************************************

	afGet_Kessan = false
	
	'M_企業より決算日を取得
	'SQL文
	xStr="Select 決算日 from M_企業 where 企業CD=" & aglngKigyoCd & "" 
	Call asOutputDebugModeSqlLogTxt("afGet_Kessan(list.asp)", xStr)
	
	'検索データの取得
	agstrResultFlg = cfGetSearchData(xStr,agintKessan,false)
	
	if agstrResultFlg <> SQL_SUCCESS then
		call csOutputLogTxt(err.number, "afGet_Kessan(list.asp):" & err.Description & "【SQL】" & xStr, "Error","gsr160")
		agintError=0
		call asErrorHTML()
		exit function
	else
		if cint(agintKessan)=0 then
			agintError=0
			call asErrorHTML()
			exit function
		end if
	end if
	
	afGet_Kessan = true
	
end function

function afGet_Bumon()
'************************************************************************
'*  関数名　　	 : function afGet_Bumon() 
'*  版数　　　	 : 001
'*  機能概要　	 : 部門取得
'*  引数　　　	 : 無し
'*  戻り値　　	 : 無し
'*  備考　　　	 :
'*  更新履歴　    : 2003/09/19 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql 
Dim xTemp

	afGet_Bumon = false
	
	'M_部門を取得
	'SQL文	
	select case SESSION("PROCID")
	case "GSR160"
		xSql = "Select 企業CD from M_部門 where 企業CD=" & aglngKigyoCd 
	case "GSR161"
		xSql = "Select M_部門.企業CD from M_部門" 
		xSql = xSql & " INNER JOIN M_店舗" 	
		xSql = xSql & " on (M_部門.企業CD = M_店舗.企業CD" 	
		xSql = xSql & " and M_部門.店舗CD = M_店舗.店舗CD)" 	
		xSql = xSql & " WHERE M_店舗.FCｵｰﾅｰ企業CD=" & aglngKigyoCd
	case "GSR162"
		xSql = "Select M_部門.企業CD from M_部門" 
		xSql = xSql & " INNER JOIN M_店舗" 	
		xSql = xSql & " on (M_部門.企業CD = M_店舗.企業CD" 	
		xSql = xSql & " and M_部門.店舗CD = M_店舗.店舗CD)" 	
		xSql = xSql & " WHERE M_店舗.企業CD=" & aglngKigyoCd
		xSql = xSql & " OR    M_店舗.FCｻﾞｰ企業CD=" & aglngKigyoCd
	case "GSR163"
		xSql = "Select M_部門.企業CD from M_部門" 
		xSql = xSql & " INNER JOIN M_店舗" 	
		xSql = xSql & " on (M_部門.企業CD = M_店舗.企業CD" 	
		xSql = xSql & " and M_部門.店舗CD = M_店舗.店舗CD)" 	
		xSql = xSql & " WHERE RIGHT('0000000' + CONVERT(Varchar, M_店舗.企業CD), 8)"
		xSql = xSql & "       + RIGHT('000' + CONVERT(Varchar, M_店舗.店舗CD), 4) IN (" & agstrTenpoData & ")"
	end select
	Call asOutputDebugModeSqlLogTxt("afGet_Bumon(list.asp)", xSql)

	'検索データの取得
	agstrResultFlg = cfGetSearchData(xSql,xTemp,false)
			 
	select case agstrResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		agintBumonFlg=0
	case SQL_NG
	'Dbエラー時処理
		call csOutputLogTxt(err.number, "afGet_Bumon(list.asp):" & err.Description & "【SQL】" & xSql, "Error","gsr160")
		agintError=99
		call asErrorHTML()
		exit function
	case else
		agintBumonFlg=1
	end select	
	
	afGet_Bumon = true
	
end function

function afGetKigyoM()
'************************************************************************
'*  関数名　　	: afGetKigyoM() 
'*  版数　　　	: 001
'*  機能概要　	: 検索条件の企業データ取得
'*  引数　　　	: 無し
'*  戻り値　　	: True : 成功  False : 失敗
'*  備考　　　	: 
'*  更新履歴　  : 2010/03/26 Ver 001 版数を001とする by Tanaka
'************************************************************************
	Dim xSql 
	Dim aplngIndex
				
	afGetKigyoM = false	'戻値初期化
	
	'企業配列取得
	select case Session("PROCID")
		case "GSR161"
			agstrKigyoResult = cfGetKigyoR(aglngKigyoCd, apstrKitenbi, "", aglngKigyoCnt, agstrKigyoData, false)
		case "GSR162"
			agstrKigyoResult = cfGetKigyoE(aglngKigyoCd, apstrKitenbi, "", aglngKigyoCnt, agstrKigyoData, false)
	end select

	select case agstrKigyoResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML()
		exit function
	case SQL_NG
	'Dbエラー時処理
		call csOutputLogTxt(err.number, "afGetKigyoM(list.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
		agintError = SQL_NG
		call asErrorHTML()
		exit function
	case SQL_SUCCESS
	end select
		
	afGetKigyoM = true	'戻値セット
	
end function

Function afGet_Hiduke()
'************************************************************************
'*  関数名      : function afGet_Hiduke()
'*  版数        : 001
'*  機能概要    : 基点日取得
'*  引数        : 無し
'*  戻り値      : True:成功、False:エラー発生
'*  備考        : 
'*  更新履歴    : 2001/04/16 Ver 001 版数を001とする  by 田中
'************************************************************************
Dim xSql
	
	afGet_Hiduke = False

Dim xTo
Dim xToday
Dim xGatsudo
Dim xTemp
Dim xTempData()
	
	'本日月度の最終日取得(決算日より求める)
	xToday = format(cfSetdatetime(),"yyyy/mm/dd")			'日付取得
	
	xSql = " SELECT 決算日,月度ﾌﾗｸﾞ FROM M_企業 WHERE 企業CD=" & aglngKigyoCd
	Call asOutputDebugModeSqlLogTxt("afGet_Hiduke(list.asp)", xSql)
	
	select case cfMkArraySearchData(xSql,xTemp,xTempData,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGet_Hiduke(list.asp):" & err.Description & "【SQL】" & xSql, "Error","gsr160")
		call asErrorHTML()
		exit function
	end select

	call csGetGetudo(xToday,xTempData(0,0),xTempData(1,0),xGatsudo)	'月度取得
	call csGetGetudoDate(xGatsudo,xTempData(0,0),xTempData(1,0),apstrKitenbi,xTo)	
		
	afGet_Hiduke = True
	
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
'************************************************************************
Dim xSql
Dim xResult
Dim xIdx
Dim xIdx2
	
	afGet_TenpoM = False

	Dim agintResult
	'SQL文作成
	select case SESSION("PROCID")
	case "GSR160"
		agintResult = cfGetTenpo(aglngKigyoCd, apstrKitenbi, "", aglngTenpoCnt, agarrTenpoDataTbl, false)
	case "GSR161" 
		agintResult = cfGetTenpoR(aglngKigyoCd, apstrKitenbi, "", aglngTenpoCnt, agarrTenpoDataTbl, false)
	case "GSR162" 
		agintResult = cfGetTenpoE(aglngKigyoCd, apstrKitenbi, "", aglngTenpoCnt, agarrTenpoDataTbl, false)
	case "GSR163" 
		agintResult = cfGetTenpoSVR(aglngKigyoCd, apstrSvrUserId, apstrKitenbi, "", aglngTenpoCnt, agarrTenpoDataTbl, false)
	end select	
	select case agintResult
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGet_TenpoM(list.asp):" & err.Description, "Error","gsr160")
			agintError = SQL_NG
			call asErrorHTML()
			Exit Function
		Case SQL_DATA_NONE,SQL_DATA_DEL
			agintError = 1
			call asErrorHTML()
			Exit Function
	End Select
		
	select case SESSION("PROCID")
	case "GSR163" 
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
	case "GSR160"
		'SQL文
		xSql = "SELECT (CASE M_大分類.企業CD WHEN " & aglngKigyoCd & " THEN 0 ELSE M_大分類.企業CD END) AS 企業CD"
		xSql = xSql & ",大分類CD,大分類名称 FROM M_大分類"
		xSql = xSql & " LEFT JOIN M_店舗 ON M_店舗.企業CD=M_大分類.企業CD"
		xSql = xSql & " WHERE M_大分類.企業CD=" & aglngKigyoCd
		xSql = xSql & " GROUP BY M_大分類.企業CD,大分類CD,大分類名称"
		xSql = xSql & " ORDER BY 企業CD,大分類CD"
	case "GSR161"
		xSql = "SELECT M_大分類.企業CD"
		xSql = xSql & ",大分類CD,大分類名称 FROM M_大分類"
		xSql = xSql & " LEFT JOIN M_店舗 ON M_店舗.企業CD=M_大分類.企業CD"
		xSql = xSql & " WHERE M_店舗.FCｵｰﾅｰ企業CD=" & aglngKigyoCd
		xSql = xSql & " GROUP BY M_大分類.企業CD,大分類CD,大分類名称"
		xSql = xSql & " ORDER BY 企業CD,大分類CD"
	case "GSR162"
		xSql = "SELECT (CASE M_大分類.企業CD WHEN " & aglngKigyoCd & " THEN 0 ELSE M_大分類.企業CD END) AS 企業CD"
		xSql = xSql & ",大分類CD,大分類名称 FROM M_大分類"
		xSql = xSql & " LEFT JOIN M_店舗 ON M_店舗.企業CD=M_大分類.企業CD"
		xSql = xSql & " WHERE M_大分類.企業CD=" & aglngKigyoCd
		xSql = xSql & " OR M_店舗.FCｻﾞｰ企業CD=" & aglngKigyoCd
		xSql = xSql & " GROUP BY M_大分類.企業CD,大分類CD,大分類名称"
		xSql = xSql & " ORDER BY 企業CD,大分類CD"
	case "GSR163"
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
	Call asOutputDebugModeSqlLogTxt("afGet_DaibunruiM(list.asp)", xSql)
	
	'検索データの取得
	xResult = cfMkArraySearchData(xSql,aglngDaibunruiCnt,agstrDaibunruiData,False)
	Select Case xResult
	Case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
	'検索データ総数設定
		'call csOutputLogTxt(err.number, "afGet_DaibunruiM(list.asp):" & err.Description & "【SQL】" & xSql, "Error","gsr160")
		agintError = 1
		Call asErrorHTML()
		Exit Function
	Case SQL_NG
	'DBエラー時処理
	'検索データ総数設定
		'asHTMLComment(xSql)
		call csOutputLogTxt(err.number, "afGet_DaibunruiM(list.asp):" & err.Description & "【SQL】" & xSql, "Error","gsr160")
		Call asErrorHTML()
		Exit Function
	End Select
	
	afGet_DaibunruiM = True
	
End Function

'FC区分の存在ﾁｪｯｸ
Function afFCCheck
Dim xSql
	
	afFCCheck = false
	
	select case  SESSION("PROCID")
	case "GSR160"
		xSql = ""
		xSql = xSql & " SELECT FC区分 FROM M_店舗"
		xSql = xSql & " WHERE M_店舗.企業CD=" & SESSION("Wk_ComCD")
		xSql = xSql & " AND  FC区分=1"
		Call asOutputDebugModeSqlLogTxt("afFCCheck(list.asp)", xSql)
		
		objConn.CommandTimeout = SQL_TIMEOUT
		objRS.Open xSQL,objConn,3
		if objRS.EOF = true then
			agboolKingkuKbnFlg = 0'金額表示無
		else
			agboolKingkuKbnFlg = 1'金額表示有
		end if

		objRS.Close
	case "GSR161"
		agboolKingkuKbnFlg = 0'金額表示無
	case "GSR162" 
		xSql = ""
		xSql = xSql & " SELECT FC区分 FROM M_店舗"
		xSql = xSql & " WHERE (M_店舗.FCｻﾞｰ企業CD=" & SESSION("Wk_ComCD")
		xSql = xSql & " AND FC区分=1)"
		xSql = xSql & " OR (M_店舗.企業CD=" & SESSION("Wk_ComCD")
		xSql = xSql & " AND  FC区分=1)"
		Call asOutputDebugModeSqlLogTxt("afFCCheck(list.asp)", xSql)
		
		objConn.CommandTimeout = SQL_TIMEOUT
		objRS.Open xSQL,objConn,3
		
		if objRS.EOF = true then
			agboolKingkuKbnFlg = 0'金額表示無
		else
			agboolKingkuKbnFlg = 1'金額表示有
		end if

		objRS.Close
	case "GSR163"
		xSql = ""
		xSql = xSql & " SELECT FC区分 FROM M_店舗"
		xSql = xSql & " WHERE RIGHT('0000000' + CONVERT(Varchar, M_店舗.企業CD), 8)"
		xSql = xSql & "       + RIGHT('000' + CONVERT(Varchar, M_店舗.店舗CD), 4) IN (" & agstrTenpoData & ")"
		xSql = xSql & " AND  FC区分=1"
		Call asOutputDebugModeSqlLogTxt("afFCCheck(list.asp)", xSql)
		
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
	case "GSR160"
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
	case "GSR161"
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
	case "GSR162"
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
	case "GSR163"
		xSql = "SELECT 0 AS Dummy"	'配列の数をGSR160にそろえる為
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
	Call asOutputDebugModeSqlLogTxt("afGet_ShiiresakiM(list.asp)", xSql)
	
	'検索データの取得
	xResult = cfMkArraySearchData(xSql,aglngShiiresakiCnt,agstrShiiresakiData,False)
	Select Case xResult
	Case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
	'検索データ総数設定
		'call csOutputLogTxt(err.number, "afGet_DaibunruiM(list.asp):" & err.Description & "【SQL】" & xSql, "Error","gsr160")
		agintError = 1
		Call asErrorHTML()
		Exit Function
	Case SQL_NG
	'DBエラー時処理
	'検索データ総数設定
		call csOutputLogTxt(err.number, "afGet_ShiiresakiM(list.asp):" & err.Description & "【SQL】" & xSql, "Error","gsr160")
		'asHTMLComment(xSql)
		Call asErrorHTML()
		Exit Function
	End Select
	
	afGet_ShiiresakiM = True
	
End Function

Function afGetLblShiireDate()
'************************************************************************
'*  関数名      : Function asGetLblShiireDate()
'*  機能概要    : 仕入日ラベル取得
'*  引数        : 無し
'*  戻り値      : True:成功 False:失敗
'*  備考        : 
'*  更新履歴    : Rev 12.5.21 【案件No.369】[商奉行] 特別ﾗﾍﾞﾙ置換マスタ対応 by 吉村
'************************************************************************
	Dim xSql
	Dim xTemp
	Dim xResult
	
	afGetLblShiireDate = False
	
	'M_部門検索
	xSql = ""
	xSql = xSql & "SELECT 置換ﾗﾍﾞﾙ"
	xSql = xSql & "  FROM MNT_特別ﾗﾍﾞﾙ置換"
	xSql = xSql & " WHERE 企業区分=3"
	xSql = xSql & "   AND 企業CD=" & SESSION("WK_ComCD")
	xSql = xSql & "   AND 元ﾗﾍﾞﾙ='仕入日'"
	Call asOutputDebugModeSqlLogTxt("afGetLblShiireDate(list.asp)", xSql)
	
	'SQL実行
	Select Case cfGetSearchData(xSql, xTemp, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetLblShiireDate(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error", "gsr070")
			apintErrCd = 99
			Exit Function
		Case SQL_DATA_NONE
			apstrLblShiireDate = "仕入日"
		Case SQL_SUCCESS
			apstrLblShiireDate = xTemp
	End Select
	
	'正常終了
	afGetLblShiireDate = True
	
End Function

Sub asErrorHTML()
'************************************************************************
'*  関数名　　	: asErrorHTML() 
'*  版数　　　	: 001
'*  機能概要　	: DBエラー時のHTML文作成
'*  引数　　　	: 
'*  戻り値　　	: 無し
'*  備考　　　	:
'*  更新履歴		: 2003/09/19 Ver 001 版数を001とする  by 山村
'************************************************************************

	'HTML作成	
%>
	<script language="JavaScript">
	<!--
	function afDATA_NONE_HTML()
	{
		top.location.href = "error.asp?errorCd=<% = agintError %>";
	}
	//-->
	</script>
	<body onload="afDATA_NONE_HTML();">
	</body>
	</html>
<%	
end sub
%>
