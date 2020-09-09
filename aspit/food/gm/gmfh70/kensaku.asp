<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->

<%
'************************************************************************
'*  ファイル名　  : kensaku.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 検索画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2011/04/01 Ver 001 版数を001とする  by 樋野
'*                : Rev 20.8.12  No.156 イートアンド様ホールディングス化に伴う分社化対応（s-1067） by 松尾
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
<script src="../../common/javascript/jquery.js"></script>
<script src="../../common/javascript/calender.js"></script>
</head>

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();

<%
	Call csFuncChkSQL 
	Call csFuncChkSyokuzaiCd
%>

var subWin;
//ｳｲﾝﾄﾞｳを閉じる
function asWindowChk()
{
	if (subWin==null){
		return true;
	}
	if (subWin.closed){
		return true;
	}else{
		subWin.close();
	}
}
//曜日名表示
function afGetYoubi()
{
	<% csGetDayname "document.frmKensaku.Taisyo_Year", _
					"document.frmKensaku.Taisyo_Month", _
					"document.frmKensaku.Taisyo_Day","Youbi" %>
	return true;
}	
//対象日チェック
function afTaisyobiChk()
{	

	if (!afNengetuChk()){
		return false;
	}
	if (document.frmKensaku.Taisyo_Year.value == 0) {
		if (document.frmKensaku.Taisyo_Month.value == 0) {
			if (document.frmKensaku.Taisyo_Day.value == 0) {
				//日付指定無し
			} else {
				alert("日付の設定が誤っています");
				document.frmKensaku.Taisyo_Day.focus();
				return false;
			}
		} else {
			alert("日付の設定が誤っています");
			document.frmKensaku.Taisyo_Month.focus();
			return false;
		}
	} else {
		if (document.frmKensaku.Taisyo_Month.value != 0) {
			if (document.frmKensaku.Taisyo_Day.value != 0) {
				//日付妥当性チェック<%csChkDate "parent.fraKensaku.frmKensaku.Taisyo_Year","parent.fraKensaku.frmKensaku.Taisyo_Month","parent.fraKensaku.frmKensaku.Taisyo_Day"%>
				//日付妥当性チェックEND
			} else {
				alert("日付の設定が誤っています");
				document.frmKensaku.Taisyo_Day.focus();
				return false;
			}
		} else {
			alert("日付の設定が誤っています");
			document.frmKensaku.Taisyo_Month.focus();
			return false;
		}
	}
	return true;
}
//年月チェック(検索ボタン押下時)
function afNengetuChk()
{
	var xDate;
	var xMonth = document.frmKensaku.Taisyo_Month.value;
	var xDay = document.frmKensaku.Taisyo_Day.value;
		
	xDate = document.frmKensaku.Taisyo_Year.value ;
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
	if (frmKensaku.hidDate.value<xDate){
		alert("未来データの入力できません");
		return false;
	}
	return true;
}

//物流チェック
function afSyokuzaiChk()
{

	//食材コードチェック
	if (frmKensaku.txtShokuzaiCD_F.value != ""){
	    if (csFuncChkSyokuzaiCd(document.frmKensaku.txtShokuzaiCD_F,"食材コード(From)",true)==false){return false;}
	    
	}
	if (frmKensaku.txtShokuzaiCD_T.value != ""){
	    if (csFuncChkSyokuzaiCd(document.frmKensaku.txtShokuzaiCD_T,"食材コード(To)",true)==false){return false;}
	}	

	//CD検索SQLチェック
	if (csFuncChkSQL(document.frmKensaku.txtShokuzaiCD_F)==false){return false;}

	//CD検索SQLチェック
	if (csFuncChkSQL(document.frmKensaku.txtShokuzaiCD_T)==false){return false;}

	//--- 大小チェック
	if(document.frmKensaku.txtShokuzaiCD_F.value != "" & document.frmKensaku.txtShokuzaiCD_T.value != ""){
		<% csNumcompare "frmKensaku.txtShokuzaiCD_F","frmKensaku.txtShokuzaiCD_T" %>
	}

	//名称検索SQLチェック
	if (csFuncChkSQL(document.frmKensaku.txtShokuzaiNM)==false){return false;}
	
	return true;
	
}

//大分類取得
function asReloadDaibunrui(jDbunrui) {
	// 現在選択中の物流ｾﾝﾀｰCDを設定。大分類CDは強制的に選択なし
	frmDaibunrui.hidButuCd.value = frmKensaku.selButu[frmKensaku.selButu.selectedIndex].value;
	//入力値が無い場合は選択無し
	if (jDbunrui==''){
		frmDaibunrui.hidDaibunruiCd.value = 0;
	//支店CDが入力されていたら、入力値を与える
	}else{
		frmDaibunrui.hidDaibunrui.value = jDbunrui;
	}

	frmDaibunrui.submit();
}

// 表示件数の規定値取得処理
function afGetDefault()
{
	var apintKensu = csGetCookie("DefaultKensu");
	if (apintKensu=="") {
		apintKensu=15;
	}
	for (var apIdx = 0; apIdx < frmKensaku.selKensu.length; apIdx++) {
		if (frmKensaku.selKensu[apIdx].value == apintKensu) {
			frmKensaku.selKensu[apIdx].selected = true;
		} else {
			frmKensaku.selKensu[apIdx].selected = false;
		}
	}
	
	// 在庫管理
	document.frmKensaku.rdoZaikoKanri.value = csGetCookie("DefaultZaiko");
	document.frmKensaku.hidZaikoKanri.value = csGetCookie("DefaultZaiko");
	if(document.frmKensaku.rdoZaikoKanri.value == 0) {
		document.frmKensaku.rdoZaikoKanri(0).checked = true;
	}
	if(document.frmKensaku.rdoZaikoKanri.value == 1) {
		document.frmKensaku.rdoZaikoKanri(1).checked = true;
	}
	if(document.frmKensaku.rdoZaikoKanri.value == 2) {
		document.frmKensaku.rdoZaikoKanri(2).checked = true;
	}

	// 勧告数
	document.frmKensaku.rdoKankoku.value = csGetCookie("DefaultKankoku");
	document.frmKensaku.hidKankoku.value = csGetCookie("DefaultKankoku");
	if(document.frmKensaku.rdoKankoku.value == 0) {
		document.frmKensaku.rdoKankoku(0).checked = true;
	}
	if(document.frmKensaku.rdoKankoku.value == 1) {
		document.frmKensaku.rdoKankoku(1).checked = true;
	}
	if(document.frmKensaku.rdoKankoku.value == 2) {
		document.frmKensaku.rdoKankoku(2).checked = true;
	}

	// ﾒﾓ
	document.frmKensaku.rdoMemo.value = csGetCookie("DefaultMemo");
	document.frmKensaku.hidMemo.value = csGetCookie("DefaultMemo");
	if(document.frmKensaku.rdoMemo.value == 0) {
		document.frmKensaku.rdoMemo(0).checked = true;
	}
	if(document.frmKensaku.rdoMemo.value == 1) {
		document.frmKensaku.rdoMemo(1).checked = true;
	}
	if(document.frmKensaku.rdoMemo.value == 2) {
		document.frmKensaku.rdoMemo(2).checked = true;
	}

	// 入荷区分
	document.frmKensaku.rdoNyuka.value = csGetCookie("DefaultNyuka");
	document.frmKensaku.hidNyuka.value = csGetCookie("DefaultNyuka");
	if(document.frmKensaku.rdoNyuka.value == 0) {
		document.frmKensaku.rdoNyuka(0).checked = true;
	}
	if(document.frmKensaku.rdoNyuka.value == 1) {
		document.frmKensaku.rdoNyuka(1).checked = true;
	}
	if(document.frmKensaku.rdoNyuka.value == 2) {
		document.frmKensaku.rdoNyuka(2).checked = true;
	}
	
}

// 在庫
function asSetZaiko(apValueZ)
{
	document.frmKensaku.hidZaikoKanri.value = apValueZ;
}

// 勧告数
function asSetKankoku(apValueK)
{
	document.frmKensaku.hidKankoku.value = apValueK;
}

// メモ
function asSetMemo(apValueM)
{
	document.frmKensaku.hidMemo.value = apValueM;
}

// 入荷区分
function asSetNyuka(apValueM)
{
	document.frmKensaku.hidNyuka.value = apValueM;
}

// 規定値設定処理
function afSetDefault()
{
	var apintKensu = frmKensaku.selKensu[frmKensaku.selKensu.selectedIndex].value;
	csSetCookie("DefaultKensu",apintKensu);
	
	csSetCookie("DefaultZaiko", document.frmKensaku.hidZaikoKanri.value);
	csSetCookie("DefaultKankoku", document.frmKensaku.hidKankoku.value);
	csSetCookie("DefaultMemo", document.frmKensaku.hidMemo.value);
	csSetCookie("DefaultNyuka", document.frmKensaku.hidNyuka.value);
	
	return apintKensu;
}

//大分類リセット
function afResetDai()
{
	frmDaibunrui.hidButuCd.value = 0;
	frmDaibunrui.hidDaibunruiCd.value = 0;
	frmDaibunrui.submit();
}

//iframeのselectboxの可視・不可視の設定
function asIfraSelectDisplay(vStyle){
	document.ifradaibunrui.frmDbr.selDaibunrui.style.display = vStyle;
}

//Calender表示後の関数
function asCalenderAfterFunc(){
	afGetYoubi();
	asIfraSelectDisplay('inline');
}

//CalenderCloseButtonｸﾘｯｸ処理
function asLoadCalender(){
	$('.CalenderClose').click(function(){
		asIfraSelectDisplay('inline');
	});
}

//-->
</script>

<%
	Call csSetCookie
	Call csGetCookie

'物流センター利用企業CD
Const P_CON_BUTSURYU_KIGYO_CODE      = "92005000"
Const P_CON_BUTSURYU_SHIIRESAKI_CODE = "11101692"
'変数宣言
Dim agstrDaibunruiDataTbl()		'大分類名保存配列
Dim agintDaibunruiDataCnt		'大分類名保存配列・件数
Dim agstrTenpoDataTbl()			'店舗保存配列
Dim agintTenpoDataCnt			'店舗保存配列・件数
Dim agstrButuDataTbl()			'物流ｾﾝﾀｰ保存配列
Dim agintButuDataCnt			'物流ｾﾝﾀｰ保存配列・件数
Dim agstrSessionID				'セッションID
Dim agstrUserId					'ﾕｰｻﾞID
Dim aglngKigyoCd				'企業CD
'Dim aglngTenpoCd				'店舗CD
Dim agstrTenpoNm				'店舗名称
Dim agintKbn					'使用食材選択単位
Dim aglngButuCd					'物流ｾﾝﾀｰCD
Dim aglngDaibunruiCd			'大分類CD
Dim aglngLastDate				'最終更新日
Dim aglngSysDate				'システム日付


	'セッションチェック
	if cfSessionChk then 	
		'DB接続
		if (cfConnectDatabase()) then
			call asMain()
			'DB切断
			call cfCloseDatabase
		end if
	end if
%>

<%
Sub asMain
'************************************************************************
'*  関数名　　: sub asMain()
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2011/04/01 Ver 001 版数を001とする  by 樋野
'************************************************************************　　
	
	aglngKigyoCd    = Session("wk_ComCD")
'	aglngTenpoCd    = Session("wk_BrcCD")
	agstrUserId     = Session("LogonID")
	agstrSessionID	= session.SessionID

	'システム日付取得
	aglngSysDate = cfSetDatetime
			
	'検索条件の物流ｾﾝﾀｰデータ取得
	if Not (afGetButu()) then
		exit sub
	end if
	
	'検索条件の大分類データ取得
	if Not (afGetDaibunrui()) then
		exit sub
	end if

	'最終更新日取得
	if Not (afGetLastDate()) then
		exit sub
	end if
	
	'HTML作成
	call asMakeHTML

End Sub
%>

<%
function afGetButu()
'************************************************************************
'*  関数名　　: afGetButu() 
'*  版数　　　: 001
'*  機能概要　: 物流センターデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/04/01 Ver 001 版数を001とする  by 樋野
'*            : Rev 20.8.12  No.156 イートアンド様ホールディングス化に伴う分社化対応（s-1067） by 松尾
'************************************************************************
Dim xSql 

	afGetButu = false
	
	'物流センターマスタからデータ取得
	xSql = "SELECT "
	xSql = xSql & "M_物流ｾﾝﾀｰ営業所店舗関連.物流ｾﾝﾀｰCD,"
	xSql = xSql & "M_物流ｾﾝﾀｰ.物流ｾﾝﾀｰ名称,"
	xSql = xSql & "M_物流ｾﾝﾀｰ営業所店舗関連.仕入先CD,"	
	xSql = xSql & "RIGHT('000' + CONVERT(VARCHAR,M_物流ｾﾝﾀｰ営業所店舗関連.物流ｾﾝﾀｰCD),4)+RIGHT('0000000' + CONVERT(VARCHAR,M_物流ｾﾝﾀｰ営業所店舗関連.仕入先CD),8)  "	
	xSql = xSql & "FROM M_物流ｾﾝﾀｰ営業所店舗関連 "
	xSql = xSql & "LEFT JOIN M_物流ｾﾝﾀｰ "
	xSql = xSql & "       ON M_物流ｾﾝﾀｰ営業所店舗関連.仕入先CD   = M_物流ｾﾝﾀｰ.仕入先CD AND " 
	xSql = xSql & "          M_物流ｾﾝﾀｰ営業所店舗関連.物流ｾﾝﾀｰCD = M_物流ｾﾝﾀｰ.物流ｾﾝﾀｰCD " 
	select case Session("wk_ComType")
	case   "3"	'企業本部ﾛｸﾞｲﾝ  
        If Session("wk_ComCD") = P_CON_BUTSURYU_KIGYO_CODE Then
            xSql = xSql & " WHERE 企業CD IN (SELECT DISTINCT 新企業CD "
            xSql = xSql & "                    FROM MNT_物流ｾﾝﾀｰ利用企業CD切替 WITH(NOLOCK) "
            xSql = xSql & "                 ) "
        Else
            xSql = xSql & " WHERE 企業CD = " & Session("wk_ComCD") 
        End If
	case   "2"	'仕入先ﾛｸﾞｲﾝ
		if Session("wk_BrcCD") = "0" then	'営業所選択無
			xSql = xSql & " WHERE M_物流ｾﾝﾀｰ営業所店舗関連.仕入先CD = " & Session("wk_ComCD")
		else								'営業所選択有
			xSql = xSql & " WHERE M_物流ｾﾝﾀｰ営業所店舗関連.仕入先CD = " & Session("wk_ComCD")
			xSql = xSql & " AND   M_物流ｾﾝﾀｰ営業所店舗関連.営業所CD = " & Session("wk_BrcCD")
		end if
	end select
	xSql = xSql & " GROUP BY M_物流ｾﾝﾀｰ営業所店舗関連.物流ｾﾝﾀｰCD,"
	xSql = xSql & "          M_物流ｾﾝﾀｰ.物流ｾﾝﾀｰ名称,"
	xSql = xSql & "          M_物流ｾﾝﾀｰ営業所店舗関連.仕入先CD "
	xSql = xSql & " ORDER BY 仕入先CD,物流ｾﾝﾀｰCD "
	select case cfMkArraySearchData(xSql,agintButuDataCnt,agstrButuDataTbl,false)
	case SQL_NG
	'エラー
		Call csOutputLogtxt(err.number, Err.Description & "：" & xSql, "Error", "gmfh70")
		call asErrorHTML(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asErrorHTML(1)
		exit function
	end select

	
	afGetButu = true
	
End function
%>

<%
function afGetDaibunrui()
'************************************************************************
'*  関数名　　: function afGetDaibunrui() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の大分類データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/04/01 Ver 001 版数を001とする  by 樋野
'*            : Rev 20.8.12  No.156 イートアンド様ホールディングス化に伴う分社化対応（s-1067） by 松尾
'************************************************************************
Dim xSql

	afGetDaibunrui = false
	
	xSql = "SELECT "
	xSql = xSql & "企業CD, "
	xSql = xSql & "大分類CD,"
	xSql = xSql & "大分類名称 "
	xSql = xSql & " FROM M_大分類 "
	select case Session("wk_ComType")
	case   "3"	'企業本部ﾛｸﾞｲﾝ 	
		xSql = xSql & "WHERE M_大分類.企業CD = " & Session("wk_ComCD") 
	case   "2"	'仕入先ﾛｸﾞｲﾝ  	
		If Session("wk_ComCd") = P_CON_BUTSURYU_SHIIRESAKI_CODE Then
            'Ｅ＆仕入先の場合、物流センター利用企業以外の企業CDは見ない
		    xSql = xSql & " WHERE M_大分類.企業CD = " & P_CON_BUTSURYU_KIGYO_CODE
        Else
            xSql = xSql & " WHERE M_大分類.企業CD IN (SELECT DISTINCT 企業CD"
		    xSql = xSql & "                             FROM M_物流ｾﾝﾀｰ営業所店舗関連"
		    xSql = xSql & "                            WHERE 仕入先CD = " & Session("wk_ComCd")
            xSql = xSql & "                          )"
        End If	
	end select
	xSql = xSql & " ORDER BY M_大分類.企業CD,M_大分類.大分類CD "	 
	select case cfMkArraySearchData(xSql,agintDaibunruiDataCnt,agstrDaibunruiDataTbl,false)
	case SQL_NG
	'エラー
		Call csOutputLogtxt(err.number, Err.Description & "：" & xSql, "Error", "gmfh70")
		call asErrorHTML(99)
		exit function
	case SQL_SUCCESS		
	case SQL_DATA_NONE
	'検索データ無し
		call asErrorHTML(3)
		exit function
	end select

	afGetDaibunrui = true
	
End function
%>

<%
function afGetLastDate()
'************************************************************************
'*  関数名　　: function afGetLastDate() 
'*  版数　　　: 001
'*  機能概要　: 最終更新日取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/04/01 Ver 001 版数を001とする  by 樋野
'************************************************************************
Dim xSql
Dim agintLastDateDataCnt
Dim agintLastDateDataTbl()
Dim agintLastDateSv
Dim xIdx

	afGetLastDate = false
	
	xSql = "SELECT "
	xSql = xSql & "物流ｾﾝﾀｰCD, "
	xSql = xSql & "物流ｾﾝﾀｰ仕入先CD,"
	xSql = xSql & "仕入先CD,"
	xSql = xSql & "企業CD,"
	xSql = xSql & "企業食材CD,"
	xSql = xSql & "更新日付 "
	xSql = xSql & " FROM M_物流ｾﾝﾀｰ取扱商品 "
	select case Session("wk_ComType")
	case   "3"	'企業本部ﾛｸﾞｲﾝ 	
		xSql = xSql & "WHERE M_物流ｾﾝﾀｰ取扱商品.企業CD   = " & Session("wk_ComCD") 
	case   "2"	'仕入先ﾛｸﾞｲﾝ  	
		xSql = xSql & "WHERE M_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰ仕入先CD = " & Session("wk_ComCD") 
	end select
	select case cfMkArraySearchData(xSql,agintLastDateDataCnt,agintLastDateDataTbl,false)
	case SQL_NG
	'エラー
		Call csOutputLogtxt(err.number, Err.Description & "：" & xSql, "Error", "gmfh70")
		call asErrorHTML(99)
		exit function
	case SQL_SUCCESS
	case SQL_DATA_NONE
	'検索データ無し
		aglngLastDate = left(aglngSysDate,10)	
		afGetLastDate = true
		exit function
	end select
	
	agintLastDateSv = agintLastDateDataTbl(5,0)
	For xIdx = 0 To (agintLastDateDataCnt - 1)
		If agintLastDateSv < agintLastDateDataTbl(5,xIdx) then
			agintLastDateSv = agintLastDateDataTbl(5,xIdx)
		End If
	Next

	aglngLastDate = Left(agintLastDateSv,10)

	afGetLastDate = true
	
End function
%>

<%
Sub asMakeHTML()
'************************************************************************
'*  関数名　　: Sub asMakeHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/04/01 Ver 001 版数を001とする  by 樋野
'************************************************************************
Dim xIdx

'	call afInnerHTMLV()
'	call csOpenTenpoSubWin()


%>
<!--HTML本文開始-->
<body onUnload="asWindowChk();" onload="afGetYoubi();afGetDefault();">
<%'*****カレンダーページ*******************************************%>
<div id="divCalenderBack" align="center" style="z-index:2; position:absolute; top:0px; left:0px; margin:0px; padding:0px; width:100%;height:auto; display:none; filter:alpha(opacity=50); background-color:white;" onclick="csCloseCalender();asIfraSelectDisplay('inline');">&nbsp;
</div>
<div id="divCalender" height="100%" align="center" style="z-index:3;position:absolute; top:0px; background-color:white; width:350px; display:none;">
</div>

	<form action="meisai.asp" method="POST" name="frmKensaku" target="fraMeisai" onsubmit="return false">
	<table height="100%" width="100%" align="center">
		<tr><td>
		<!--検索条件-->
		<table WIDTH="350px" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>" align="center">
		<!--表示件数-->
		<tr>
			<td NOWRAP WIDTH="110px" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">表示件数</font>
			</td>
			<td NOWRAP WIDTH="240px" bgcolor="<% = MASTER_TABLE_FIELD %>" >
				<select name="selKensu" style="WIDTH:45px">
				<%For xIdx = 5 To 25 Step 5%>
					<%Response.Write vbTab & vbTab & vbTab & vbTab & "<option value=""" & xIdx & """>" & xIdx & "</option>" & vbCRLF%>
				<%Next%>
				</select>件</td>

			<td bgcolor="<% = MASTER_TABLE_FIELD %>" align="center" colspan="2">
				<input type="button" value="入力リセット" style="WIDTH:90px" name="resClear"  onclick="reset();afGetYoubi();afGetDefault();afResetDai();">	
			</td>
		</tr>
		<!--物流センター名-->
		<tr height="24px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="110px" nowrap>
				<font color="white" id="Meisyo">物流センター名</font>
			</td>
			<td bgcolor="<% = MASTER_TABLE_FIELD %>" height="10px" nowrap colspan="3">
				<select name="selButu" style="WIDTH: 320px" id="ButuCdList"	onchange="asReloadDaibunrui(0);">
					<%
						call csMakeList(agstrButuDataTbl,3,1,null,false,agintButuDataCnt) 
					%>
				</select>
			</td>
		</tr>
		<!--大分類名-->
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="110px" height="10px" nowrap>
				<font color="white">大分類名</font>
			</td>
			<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" height="10px" nowrap colspan="3">
				<iframe src="./iframe_daibunrui.asp?hidButuCd=<%=aglngButuCd%>&hidDaibunruiCd=<%=aglngDaibunruiCd%>" name="ifradaibunrui" height="20px" width="320px" scrolling="no" frameborder="0" align="top">
				</iframe>
			</td>
			<input type="hidden" name="hidDaibunruiCd" value=<%=aglngDaibunruiCd%>>
		</tr>
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="110px" height="10px" nowrap>
				<font color="white">最終更新日</font>
			</td>
			<td bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="3">
				<table width="100%" align="left" border="0" cellpadding="0" cellspacing="0">
					<tr valign="middle">
						<td width="210px" height="10px" nowrap>
						<%'年%>
							<select size="1" name="Taisyo_Year" id="idSelYear" style="HEIGHT: 15px; WIDTH: 55px" onclick="afGetYoubi();">
								<option value="0">　</option>
								<%for xIdx = ccur(left(format(aglngLastDate,"yyyy/mm/dd"),4)) to ccur(left(format(aglngLastDate,"yyyy/mm/dd"),4)) + 1%>	
									<%if  cstr(xIdx)= left(aglngLastDate,4) then%>
										<option value="<% = xIdx %>" selected>
											<%=xIdx%>
										</option>
									<%else%>
										<option value="<% = xIdx %>">
											<%=xIdx%>
										</option>
									<%end if%>
								<%next%>
							</select>年
						<%'月%>
							<select size="1" name="Taisyo_Month" id="idSelMonth" style="HEIGHT: 15px; WIDTH: 40px" onclick="afGetYoubi();">
								<option value="0">　</option>
								<%for xIdx = 1 to 12%>
									<%if cint(xIdx) = cint(mid(aglngLastDate,6,2)) then%>
										<option value="<%=Right(0 & xIdx,2)%>" selected>
											<%=xIdx%>
										</option>
									<%else%>
										<option value="<%=Right(0 & xIdx,2)%>">
											<%=xIdx%>
										</option>
									<%end if%>
								<%next%>
							</select>月
						<%'日%>
							<select size="1" name="Taisyo_Day" id="idSelDate" style="HEIGHT: 15px; WIDTH: 40px" onclick="afGetYoubi();">
								<option value="0">　</option>
								<%for xIdx = 1 to 31%>
									<%if cint(xIdx) = cint(right(aglngLastDate,2)) then%>
										<option value="<%=Right(0 & xIdx,2)%>" selected>
											<%=xIdx%>
										</option>
									<%else%>
										<option value="<%=Right(0 & xIdx,2)%>">
											<%=xIdx%>
										</option>
									<%end if%>
								<%next%>
							</select >日<font id="Youbi"></font>
						</td>
						<%'ｶﾚﾝﾀﾞｰ記述：開始%>
						<td valign="middle" width="80px"　align="left">
							<img src="../images/calender.gif" align="middle" class="point imgCalender" alt="カレンダーを表示します" WIDTH="15" HEIGHT="14" 
							 onclick="csSetCalender('idSelYear','idSelMonth','idSelDate','最終変更日','<%= aglngLastDate %>',asCalenderAfterFunc,'<%=Clng(Left(aglngLastDate,4))%>','<%=Clng(Left(aglngLastDate,4))+1%>');
									  asIfraSelectDisplay('none');asLoadCalender();">
						</td>
						<%'ｶﾚﾝﾀﾞｰ記述：終了%>
						<td width="*" align="right">
							<input type="button" value="指定なし" name="btnSearchblank" style="HEIGHT: 22px; WIDTH: 90px" onclick="document.frmKensaku.Taisyo_Year.value=0;
									 document.frmKensaku.Taisyo_Month.value=0;
									 document.frmKensaku.Taisyo_Day.value=0;afGetYoubi();">
						</td>
					</tr>
				</table>
			</td>
		</tr>
		<!--食材コード-->
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="110px" height="10px" nowrap>
				<font color="white">食材コード</font>
			</td>
			<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" height="10px" nowrap colspan="3">
				<input type="text" name="txtShokuzaiCD_F" style="ime-mode:disabled;HEIGHT: 20px; WIDTH: 100px;text-align:right" maxlength="13">
				～
				<input type="text" name="txtShokuzaiCD_T" style="ime-mode:disabled;HEIGHT: 20px; WIDTH: 100px;text-align:right" maxlength="13">
			</td>
		</tr>
		<!--食材名-->
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="110px" height="10px" nowrap>
				<font color="white">食材名</font>
			</td>
			<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" height="10px" nowrap colspan="3">
				＊<input type="text" name="txtShokuzaiNM" style="HEIGHT: 20px; WIDTH: 250px;" maxlength="50">＊
			</td>
		</tr>
		<!--表示条件-->
		<tr>
			<td rowspan="4" bgcolor="<% = MASTER_TABLE_TITLE %>" width="110px" height="10px" nowrap>
				<font color="white">表示条件</font>
			</td>
			<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" height="10px" nowrap colspan="3">
				<input type="radio" id="rdoZaikoKanri0" name="rdoZaikoKanri" value="0" onclick="asSetZaiko(0)" checked>
				<label for="rdoZaikoKanri0">全て</label>
				<input type="radio" id="rdoZaikoKanri1" name="rdoZaikoKanri" value="1" onclick="asSetZaiko(1)">
				<label for="rdoZaikoKanri1">在庫管理対象</label>
				<input type="radio" id="rdoZaikoKanri2" name="rdoZaikoKanri" value="2" onclick="asSetZaiko(2)">
				<label for="rdoZaikoKanri2">在庫管理対象外</label>
			</td>
		</tr>
		<tr>
			<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" height="10px" nowrap colspan="3">
				<input type="radio" id="rdoKankoku0" name="rdoKankoku" value="0" onclick="asSetKankoku(0)" checked>
				<label for="rdoKankoku0">全て</label>
				<input type="radio" id="rdoKankoku1" name="rdoKankoku" value="1" onclick="asSetKankoku(1)">
				<label for="rdoKankoku1">発注勧告数入力済み</label>
				<input type="radio" id="rdoKankoku2" name="rdoKankoku" value="2" onclick="asSetKankoku(2)">
				<label for="rdoKankoku2">発注勧告数未入力</label>
			</td>
		</tr>
		<tr>
			<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" height="10px" nowrap colspan="3">
				<input type="radio" id="rdoMemo0" name="rdoMemo" value="0" onclick="asSetMemo(0)" checked>
				<label for="rdoMemo0">全て</label>
				<input type="radio" id="rdoMemo1" name="rdoMemo" value="1" onclick="asSetMemo(1)">
				<label for="rdoMemo1">メモ入力済み</label>&nbsp;
				<input type="radio" id="rdoMemo2" name="rdoMemo" value="2" onclick="asSetMemo(2)">
				<label for="rdoMemo2">メモ未入力</label>
			</td>
		</tr>
		<tr>
			<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" height="10px" nowrap colspan="3">
				<input type="radio" id="rdoNyuka0" name="rdoNyuka" value="0" onclick="asSetNyuka(0)" checked>
				<label for="rdoNyuka0">全て</label>
				<input type="radio" id="rdoNyuka1" name="rdoNyuka" value="1" onclick="asSetNyuka(1)">
				<label for="rdoNyuka1">入荷対象食材</label>
				<input type="radio" id="rdoNyuka2" name="rdoNyuka" value="2" onclick="asSetNyuka(2)">
				<label for="rdoNyuka2">入荷対象外食材</label>
			</td>
		</tr>
		</table>
	</td>
	</tr>
	</table>
	
		<input type="hidden" name="hidKensakuHoukou" value="0">
		<input type="hidden" name="hidRcdNumber" value="0">
		<input type="hidden" name="hidPhase" value="0">
		
		<input type="hidden" name="hidDate" value="<%=cstr(YEAR(NOW)) & CSTR(MONTH(NOW)) & CSTR(DAY(NOW))%>">
		<input type="hidden" name="hidZaikoKanri">
		<input type="hidden" name="hidKankoku">
		<input type="hidden" name="hidMemo">
		<input type="hidden" name="hidNyuka">
	</form>
	<form action="copy.asp" method="POST" name="frmCopy" target="fraCopy" onsubmit="return false">
		<input type="hidden" name="hidJoken" value="<%=agintKbn%>">
	</form>
	<form name="frmDaibunrui" action="./iframe_daibunrui.asp" method="post" target="ifradaibunrui" onsubmit="return false;">
		<input type="hidden" name="hidButuCd">
		<input type="hidden" name="hidDaibunruiCd" value="<%=aglngDaibunruiCd%>">
	</form>

</body>
</html>
<%
End Sub
%>

<%
Sub asErrorHTML(pErrCd)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/04/01 Ver 001 版数を001とする  by 樋野
'************************************************************************
%>
<script Language="JavaScript">
<!--
function GotoError()
{
	top.location.href = "error.asp?errorCd=<% = pErrCd %>";
}
//-->
</script>
<body OnLoad="GotoError();"></body>
<%
End Sub
%>