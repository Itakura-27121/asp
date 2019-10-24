<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../../food/common/putlog.asp"-->

<%
'************************************************************************
'*  ファイル名      : kensaku.asp
'*  版数            : 003
'*  機能概要        : 検索画面を表示
'*  備考            :
'*  更新履歴        : 2001/01/17 Ver 001 版数を001とする  by 大谷
'*                  : 2001/04/17 Ver 002 METAﾀｸﾞの位置変更　by 林田
'*                  : 2001/11/16 Ver 002 仕入先起動対応＆検索条件変更  by 宮城
'*                  : 2003/12/15 Ver 003 食材コード・食材名検索機能追加  by toho大森
'*                  : 2006/10/26 Ver 6.10.26 検索条件に取扱終了食材表示追加 by T.Yoshimura
'*				　　: 2009/11/20 Rev9.11.20 閉店非表示対応 by 池松
'*					: Rev 11.6.28 インラインフレーム化 by oisi
'*					:             警告メッセージ、カレンダー等 by 神田
'*          		: Rev 13.5.7 未承認食材のオーダーブック登録対応(仕入先起動時)  by sato
'*  　　　　        : Rev 13.6.15 バグ修正(本部時onloadで仕入先ﾘﾛｰﾄﾞ削除) by tamura
'*					: Rev 13.7.17 バグ修正(店舗検索ポップから戻ってきた時の動作修正) by 原田
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
<script src="../../common/javascript/jquery.js"></script>
<script src="../../common/javascript/calender.js"></script>
<title>オーダブックマスタ</title>
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
	history.forward();
-->
</script>
</head>

<script Language="JavaScript">
<!--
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

// ==========================================
// 機能概要: 検索条件Cookie読込
// ==========================================
function afGetDefaultKensu()
{
var xValue;

	// 表示件数
	var apintKensu = csGetCookie("DefaultKensu");
	if (apintKensu=="") {
		apintKensu=10;
	}
	for (var apIdx = 0; apIdx < frmKensaku.selKensu.length; apIdx++) {
		if (frmKensaku.selKensu[apIdx].value == apintKensu) {
			frmKensaku.selKensu[apIdx].selected = true;
		} else {
			frmKensaku.selKensu[apIdx].selected = false;
		}
	}
	

	//取扱食材
	xValue = csGetCookie("DispExpire_orderbookM");
	if (xValue == "") {
		xValue = "0";
	}
	$("input[name=rdoDispExpire]").val([xValue]);
	
	
	if (<%=Session("wk_ComType")%> == "2"){
	//◆仕入先起動

		//検索条件
		xValue = csGetCookie("Jyoken_orderbookM");

		if (xValue == "") {
			xValue = "1";
		}
		
		$("input[name=rdoJyoken]").val([xValue]);
		
		if (xValue == "1") {
		//業態
			frmKensaku.rdoJyoken[0].click();
		}else{
		//店舗
			frmKensaku.rdoJyoken[1].click();
		}

		//企業未認証
		xValue = csGetCookie("Shonin_orderbookM");
		if (xValue == "") {
			xValue = "0";
		}
		$("input[name=rdoShonin]").val([xValue]);

	}else{
	//◆企業起動

		if (document.frmKensaku.hidTenpoKbn.value == "1") {
		//◇本部
		
			//検索条件
			xValue = csGetCookie("Jyoken_orderbookM");
			if (xValue == "") {
				xValue = "1";
			}
			$("input[name=rdoJyoken]").val([xValue]);
			if (xValue == "1") {
			//業態
				frmKensaku.rdoJyoken[0].click();
			}else{
			//店舗
				frmKensaku.rdoJyoken[1].click();
			}	
		}
	}

}

// ==========================================
// 機能概要: 検索条件のCookie保存
// ==========================================
function afSetDefaultKensu()
{
	// 表示件数
	var apintKensu = frmKensaku.selKensu[frmKensaku.selKensu.selectedIndex].value;
	csSetCookie("DefaultKensu",apintKensu);
	//取扱食材
	csSetCookie("DispExpire_orderbookM",$("input[name=rdoDispExpire]:checked").val());
	
	if (<%=Session("wk_ComType")%> == "2"){
	//◆仕入先起動

		//検索条件
		csSetCookie("Jyoken_orderbookM",$("input[name=rdoJyoken]:checked").val());

		//企業未認証
		csSetCookie("Shonin_orderbookM",$("input[name=rdoShonin]:checked").val());

	}else{
	//◆企業起動

		if (document.frmKensaku.hidTenpoKbn.value == "1") {
		//◇本部
			//検索条件
			csSetCookie("Jyoken_orderbookM",$("input[name=rdoJyoken]:checked").val());
		}
	}
	
	return true;
}

//曜日名表示
function afGetYoubi()
{
	
	<% csGetDayname "document.frmKensaku.Taisyo_Year", _
					"document.frmKensaku.Taisyo_Month", _
					"document.frmKensaku.Taisyo_Day","Youbi" %>
	return true;
}

//入力チェック
function afInputCheck(){

var jYear  = document.frmKensaku.Taisyo_Year.value;
var jMonth = document.frmKensaku.Taisyo_Month.value;
var jDay   = document.frmKensaku.Taisyo_Day.value;
var jTaishoubi = jYear + '/' + jMonth + '/' + jDay


	/* 発注分類のﾁｪｯｸ */
	if (parent.fraKensaku.ifraHacchubunrui.frmDbr.selHacchubunrui.value == '0'){
		alert("発注分類を選択してください")
		return false;
	}

	/* 日付妥当性ﾁｪｯｸ */
	if (jYear == '0' && jMonth == '0' && jDay == '0'){
		//ﾁｪｯｸ無し
	}else{
		//日付妥当性ﾁｪｯｸ
		<% csChkDate "document.frmKensaku.Taisyo_Year", _
					 "document.frmKensaku.Taisyo_Month", _
					 "document.frmKensaku.Taisyo_Day" %>
		//年が0のときはｴﾗｰ
		if (jYear == '0'){
			alert('日付の設定が誤っています');
			document.frmKensaku.Taisyo_Year.focus();
			return false;
		}
	}
	//システム日付以降はエラー
	if (jTaishoubi > document.frmKensaku.hidDate.value){
		alert("未来データの入力できません");
		document.frmKensaku.Taisyo_Year.focus();
		return false;
	}

	/* 食材CDﾁｪｯｸ */
	//全角→半角
	csFuncToHankaku(document.frmKensaku.txtShokuzaiCD_F);
	csFuncToHankaku(document.frmKensaku.txtShokuzaiCD_T);
	//英数値ﾁｪｯｸ
	if (csFuncChkSyokuzaiCd(document.frmKensaku.txtShokuzaiCD_F,'食材コード',true)==false){return false};
	if (csFuncChkSyokuzaiCd(document.frmKensaku.txtShokuzaiCD_T,'食材コード',true)==false){return false};
	//桁数ﾁｪｯｸ
	if (csFuncChkLength(document.frmKensaku.txtShokuzaiCD_F,13)==false){return false};
	if (csFuncChkLength(document.frmKensaku.txtShokuzaiCD_T,13)==false){return false};
	//大小ﾁｪｯｸ
	//if (csFuncNumcompare(document.frmKensaku.txtShokuzaiCD_F,document.frmKensaku.txtShokuzaiCD_T)==false){return false;};

	/* 食材名称ﾁｪｯｸ */
	//Byteﾁｪｯｸ
	if (csFuncChkLength(document.frmKensaku.txtShokuzaiNM,50)==false){return false};
	//SQLﾁｪｯｸ(不正文字が入力されてないか)
	if (csFuncChkSQL(document.frmKensaku.txtShokuzaiNM)==false){return false};


	return true;
}

//業態取得
function asReloadGyotai(jGyotai) {
	// 現在選択中の企業CDを設定。業態CDは強制的に選択なし
	if (<%=Session("wk_ComType")%>==2) {
		frmGyotai.selKigyoCd.value = frmKensaku.selKigyoList[frmKensaku.selKigyoList.selectedIndex].value;
	} else {
		frmGyotai.selKigyoCd.value = frmKensaku.selKigyoList.value;
	}
	//入力値が無い場合は選択無し
	if (jGyotai==''){
		frmGyotai.hidGyotaiCd.value = 0;
	}
	frmGyotai.submit();
}
//店舗取得
function asReloadTenpo(jTenpo) {
	// 現在選択中の企業CDを設定。店舗CDは強制的に選択なし
	if (<%=Session("wk_ComType")%>==2) {
		frmTenpo.selKigyoCd.value = frmKensaku.selKigyoList[frmKensaku.selKigyoList.selectedIndex].value;
	} else {
		frmTenpo.selKigyoCd.value = frmKensaku.selKigyoList.value;
	}
	//入力値が無い場合は選択無し
	if (jTenpo==''){
		frmTenpo.hidTenpoCd.value = 0;
	}
	frmTenpo.submit();
}
//発注分類取得
function asReloadHacchubunrui(jHacchu,jGyoTen) {
	// 現在選択中の企業CDを設定。発注分類CDは強制的に選択なし
	if (<%=Session("wk_ComType")%>==2) {
		frmHacchubunrui.selKigyoCd.value = frmKensaku.selKigyoList[frmKensaku.selKigyoList.selectedIndex].value;
	} else {
		frmHacchubunrui.selKigyoCd.value = frmKensaku.selKigyoList.value;
	}
	if (frmKensaku.rdoJyoken) {
		if (frmKensaku.rdoJyokenGyotai.checked==true) {
			frmHacchubunrui.hidGyotaiTenpoFlg.value = 1;
			frmHacchubunrui.selGyotaiCd.value = jGyoTen;
		} else {
			frmHacchubunrui.hidGyotaiTenpoFlg.value = 0;
			frmHacchubunrui.selTenpoCd.value = jGyoTen;
		}
	} else {
		frmHacchubunrui.selTenpoCd.value = <%=Session("wk_BrcCd")%>;
	}
	//入力値が無い場合は選択無し
	if (jHacchu==''){
		frmHacchubunrui.hidHacchuCd.value = 0;
	}
	frmHacchubunrui.submit();
}
//大分類取得
function asReloadDaibunrui(jDbunrui) {
	// 現在選択中の企業CDを設定。大分類CDは強制的に選択なし
	if (<%=Session("wk_ComType")%>==2) {
		frmDaibunrui.selKigyoCd.value = frmKensaku.selKigyoList[frmKensaku.selKigyoList.selectedIndex].value;
	} else {
		frmDaibunrui.selKigyoCd.value = frmKensaku.selKigyoList.value;
	}
	//入力値が無い場合は選択無し
	if (jDbunrui==''){
		frmDaibunrui.hidDaibunruiCd.value = 0;
	}
	frmDaibunrui.submit();
}
//仕入先取得
function asReloadShiire(jShiire,jTenpoCd) {
	if (<%=Session("wk_ComType")%>!=2) {
		// 現在選択中の企業CDを設定。
		frmShiire.selKigyoCd.value = frmKensaku.selKigyoList.value;
		
		//店舗CDの設定
		if (frmKensaku.rdoJyoken) {
			//本部ﾛｸﾞｲﾝ
			if (frmKensaku.rdoJyokenGyotai.checked==true) {
				//業態選択時
				frmShiire.hidGyotaiTenpoFlg.value = 1;
				frmShiire.selTenpoCd.value = '';
			} else {
				//店舗選択時
				frmShiire.hidGyotaiTenpoFlg.value = 0;
				frmShiire.selTenpoCd.value = jTenpoCd;
			}
		} else {
			//店舗ﾛｸﾞｲﾝ
			frmShiire.selTenpoCd.value = <%=Session("wk_BrcCd")%>;
		}
		
		//仕入先CDの設定
		frmShiire.hidShiire.value = jShiire;
		if (jShiire==''){
			//入力値が無い場合は選択無し
			frmShiire.hidShiire.value = 0;
		}
		frmShiire.submit();
	}
}
function asChangeKigyo() {
	if (frmKensaku.rdoJyokenGyotai.checked==true) {
		asReloadGyotai();
	} else {
		asReloadTenpo();
	}
	asReloadDaibunrui();
}

//店舗iframe選択時処理(店舗検索ポップから戻ってきた時)
function asChgIfraSelectTenpo(){
	
	document.frmKensaku.selTenpoCd.value = document.ifraTenpo.frmDbr.selTenpo.value;
	asReloadHacchubunrui(0,document.ifraTenpo.frmDbr.selTenpo.value);
	asReloadShiire(0,document.ifraTenpo.frmDbr.selTenpo.value);
}

//CalenderClose後処理関数
function asCalenderCallBackFunc(){

	//iframeのselectboxを可視に
	asIfraSelectDisplay('inline');
}

//各iframeのselectboxの可視・不可視の設定
//vStyle:'inline'(可視) or 'none'(不可視)
function asIfraSelectDisplay(vStyle){

	if (document.ifraTenpo){
		document.ifraTenpo.frmDbr.selTenpo.style.display = vStyle;
	}
	if (document.ifraGyotai){
		document.ifraGyotai.frmDbr.selGyotai.style.display = vStyle;
	}
	if (document.ifraHacchubunrui){
		document.ifraHacchubunrui.frmDbr.selHacchubunrui.style.display = vStyle;
	}
	if (document.ifraDaibunrui){
		document.ifraDaibunrui.frmDbr.selDaibunrui.style.display = vStyle;
	}
	if (document.ifraShiire){
		document.ifraShiire.frmDbr.selShiiresaki.style.display = vStyle;
	}
}

//iframeからのｴﾗｰ画面遷移
function iframeGotoError(vErrorCd){

	top.location.href = "error.asp?errorCd=" + vErrorCd;
}

<%
	Call csFuncChkSyokuzaiCd
	'Call csFuncNumcompare
	Call csFuncChkLength
	Call csFuncToHankaku
	Call csFuncChkSQL
%>

//-->
</script>

<%
	Call csSetCookie
	Call csGetCookie
	
'変数宣言
Dim aglngGyosyaCd						'所属業者CD
Dim aglngKigyoCd						'所属企業コード
Dim aglngTenpoCd						'所属店舗コード
Dim agstrTenpoNm						'所属店舗名
Dim agstrUserId							'ﾕｰｻﾞｰID
Dim agstrHacchuDataTbl()				'発注分類保存配列
Dim agintHacchuDataCnt					'発注分類保存配列・件数
Dim agstrGyotaiHacchuDataTbl()			'業態発注分類保存配列
Dim agintGyotaiHacchuDataCnt			'業態発注分類保存配列・件数
Dim agstrDaibunruiDataTbl()				'大分類名保存配列
Dim agintDaibunruiDataCnt				'大分類名保存配列・件数
Dim agstrShiireDataTbl()				'店舗仕入先保存配列
Dim agintShiireDataCnt					'店舗仕入先保存配列・件数
Dim agstrKigyoShiireDataTbl()			'企業仕入先保存配列
Dim agintKigyoShiireDataCnt				'企業仕入先保存配列・件数
Dim agstrTenpoDataTbl()					'店舗保存配列
Dim agintTenpoDataCnt					'店舗保存配列・件数
Dim agstrGyotaiDataTbl()				'業態保存配列
Dim agintGyotaiDataCnt					'業態保存配列・件数
Dim agstrKigyoDataTbl()					'企業保存配列
Dim agintKigyoDataCnt					'企業保存配列・件数
Dim agintError							'エラー処理コード
Dim apintI								'カウンタ
Dim agstrSql
Dim agintTenpoKbn						'店舗区分
Dim agblnResultFlg_S					'仕入先検索結果フラグ
Dim agblnResultFlg_H					'発注分類検索結果フラグ
Dim agblnResultFlg_GH					'業態発注分類検索結果フラグ
Dim agblnResultFlg_M					'店舗検索結果フラグ
Dim agblnResultFlg_GM					'業態検索結果フラグ
Dim agblnResultFlg_K					'発注分類検索結果フラグ
Dim agblnResultFlg_D					'大分類検索結果フラグ

Dim agstrSessionID						'セッションID
Dim agintKidouFlg						'起動元フラグ
Dim agstrTopTbl()						'第一階層用配列	2001/11/16	miyagi

Dim cgstrValueNm
Dim cgstrCountNm

Dim apintLoopCnt

'---- add-sta (Rev 9.11.20) by y.ikematsu ----
Dim agstrDateG_F						'対象期間月度FROM
'---- add-end (Rev 9.11.20) by y.ikematsu ----

	Call asMain()

	Call csOpenSiireSubWin()
	Call csOpenTenpoSubWin()
	Call csOpenKigyoSubWin()
	
	'データベース接続解除
	Call cfCloseDatabase


Sub asMain
'************************************************************************
'*  関数名      : Sub asMain()
'*  版数        : 001
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2000/12/01 Ver 001 版数を001とする  by 大谷
'*              : 2001/11/16 Ver 002 仕入先起動対応＆検索条件追加変更  by 宮城
'*				: 2009/11/20 Rev9.11.20 閉店非表示対応、検索条件Cookie保存 by 池松
'************************************************************************

	'セッションチェック
	if not cfSessionChk then exit sub
	'DB接続
	call cfConnectDatabase	
	
	'☆☆☆☆☆☆☆☆☆☆☆  共通部分 START ☆☆☆☆☆☆☆☆☆☆
	agintKidouFlg = 0			
	aglngKigyoCd = Session("wk_ComCD")
	aglngTenpoCd = Session("wk_BrcCD")
	agstrTenpoNm = Session("wk_BrcName")
	agstrUserId  = Session("LogonID")
	agstrSessionID	= session.SessionID
	
	'仕入先起動 or 企業起動		
	if  Session("wk_ComType") = 2 then
		agintKidouFlg = 1
	else
		'店舗マスタより店舗区分取得
		if Not (afGetTenpoKbn()) then
			call asErrorHTML
			exit sub
		end if
'---- add-sta (Rev 9.11.20) by y.ikematsu ----
		'検索条件の日付ﾃﾞｰﾀ取得(閉店対応)
		if (afGetHiduke=false) then
			call asErrorHTML
			exit sub
		end if
'---- add-end (Rev 9.11.20) by y.ikematsu ----
		'検索条件の発注データ取得
		'if Not (afGetHacchu()) then
		'	call asErrorHTML
		'	exit sub
		'end if
	end if
	
'▼Rev 11.6.28 DEL by oisi
	'検索条件の大分類データ取得
	'if Not (afGetDaibunrui()) then
	'	call asErrorHTML
	'	exit sub
	'end if
	
	'☆☆☆☆☆☆☆☆☆☆☆  共通部分 END  ☆☆☆☆☆☆☆☆☆☆☆☆
	
	if  Session("wk_ComType") = 2 then '★★★★★★★★★★★★★★★★★★★   仕入先起動↓ ★★★ 
		agintKidouFlg = 1			'仕入先起動
		
		'企業仕入先マスタより企業データ取得
		if Not (afGetKigyo()) then
			call asErrorHTML
			exit sub
		end if
		
'---- add-sta (Rev 9.11.20) by y.ikematsu ----
		'検索条件の日付ﾃﾞｰﾀ取得(閉店対応)
		if (afGetHiduke=false) then
			call asErrorHTML
			exit sub
		end if
'---- add-end (Rev 9.11.20) by y.ikematsu ----

'▼Rev 11.6.28 DEL by oisi
		'検索条件の発注データ取得
		'if Not (afGetHacchu()) then
		'	call asErrorHTML
		'	exit sub
		'end if
'▲Rev 11.6.28 DEL by oisi
		
		'検索条件の店舗データ取得
		'if Not (afGetTenpo()) then
		'	call asErrorHTML
		'	exit sub
		'end if
		
		'-----店舗第１階層
		'call csMoveArray(agstrKigyoDataTbl,cgintFirst)						'配列セット(企業)
		'-------------店舗第２階層
		'cgstrSecondValueNm	= "valTenpo"									'名称リストボックスVALUE JAVA格納配列名
		'cgstrSecondTextNm	= "txtTenpo"									'名称リストボックスTEXT JAVA格納配列名
		'cgstrSecondCountNm	= "cntTenpo"									'名称リスト店舗毎カウント JAVA格納配列名
		'call csMoveArray(agstrTenpoDataTbl,cgintSecond)						'配列セット(店舗)
		'call csMakeSecondArray(agblnResultFlg_M,agintKigyoDataCnt,0,0,1,2)	'Java配列セット
		'call csResetSel
		'----------------------店舗第３階層	
		'cgstrThirdValueNm	= "valTenpoHacchu"								'発注分類リストボックスVALUE JAVA格納配列名
		'cgstrThirdTextNm	= "txtTenpoHacchu"								'発注分類リストボックスTEXT JAVA格納配列名
		'cgstrThirdCountNm	= "cntTenpoHacchu"								'発注分類リスト店舗毎カウント JAVA格納配列名
		'call csMoveArray(agstrHacchuDataTbl,cgintThird)						'配列セット(店舗発注分類)
		'call csMakeThirdArray(agblnResultFlg_H,agintKigyoDataCnt,0,0,1,0,1,2,3)	'Java配列セット
		'call csResetSel
						
		'-----業態第１階層
		'call csMoveArray(agstrKigyoDataTbl,cgintFirst)						'配列セット(企業)
		'-------------業態第２階層
		'cgstrSecondValueNm	= "valGyotai"									'名称リストボックスVALUE JAVA格納配列名
		'cgstrSecondTextNm	= "txtGyotai"									'名称リストボックスTEXT JAVA格納配列名
		'cgstrSecondCountNm	= "cntGyotai"									'名称リスト店舗毎カウント JAVA格納配列名
		'call csMoveArray(agstrGyotaiDataTbl,cgintSecond)					'配列セット(業態)
		'call csMakeSecondArray(agblnResultFlg_GM,agintKigyoDataCnt,0,0,1,2)	'Java配列セット
		'call csResetSel
		'----------------------業態第３階層	
		'cgstrThirdValueNm	= "valGyotaiHacchu"								'発注分類リストボックスVALUE JAVA格納配列名
		'cgstrThirdTextNm	= "txtGyotaiHacchu"								'発注分類リストボックスTEXT JAVA格納配列名
		'cgstrThirdCountNm	= "cntGyotaiHacchu"								'発注分類リスト店舗毎カウント JAVA格納配列名
		'call csMoveArray(agstrGyotaiHacchuDataTbl,cgintThird)				'配列セット(業態発注分類)
		'call csMakeThirdArray(agblnResultFlg_GH,agintKigyoDataCnt,0,0,1,0,1,2,3)	'Java配列セット
		'call csResetSel
		
		
			'-----店舗第１階層
		'call csMoveArray(agstrKigyoDataTbl,cgintFirst)						'配列セット(大分類)
		'-------------店舗第２階層
		'cgstrSecondValueNm	= "valBunrui"									'大分類リストボックスVALUE JAVA格納配列名
		'cgstrSecondTextNm	= "txtBunrui"									'大分類リストボックスTEXT JAVA格納配列名
		'cgstrSecondCountNm	= "cntBunrui"									'大分類リスト店舗毎カウント JAVA格納配列名
		'call csMoveArray(agstrDaibunruiDataTbl,cgintSecond)						'配列セット(大分類)
		'call csMakeSecondArray(agblnResultFlg_D,agintDaibunruiDataCnt,0,0,1,2)	'Java配列セット
		'call csResetSel
		
		'関数呼出
		'call csChgSecondListValue()
		'call csChgThirdListValue()
'▲Rev 11.6.28 DEL by oisi

		'HTML文作成
		call asGyosyaMakeHTML()
	else	'★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★    企業起動↓  ★★★ 
		agintKidouFlg = 0			'企業起動
		
		
'---- add-sta (Rev 9.11.20) by y.ikematsu ----
		'検索条件の日付ﾃﾞｰﾀ取得(閉店対応)
		if (afGetHiduke=false) then
			call asErrorHTML
			exit sub
		end if
'---- add-end (Rev 9.11.20) by y.ikematsu ----
		
'▼Rev 11.6.28 DEL by oisi
		'検索条件の企業仕入先データ取得
		'if Not (afGetKigyouShiire()) then
		'	call asErrorHTML
		'	exit sub
		'end if
		'検索条件の仕入先データ取得
		'if Not (afGetShiire()) then
		'	call asErrorHTML
		'	exit sub
		'end if
		
		'本部起動時のみ３階層コンボ作成
		'if (agintTenpoKbn = "1") then
			'検索条件の店舗データ取得
			'if Not (afGetTenpo()) then
			'	call asErrorHTML
			'	exit sub
			'end if
			
			'REDIM PRESERVE agstrTopTbl(0,1)
			'agstrTopTbl(0,0) = 0	'業態選択時
			'agstrTopTbl(0,1) = 1	'店舗選択時
			
			'-----第１階層
			'call csMoveArray(agstrTopTbl,cgintFirst)							'配列セット(業態or店舗)
			'-------------第２階層
			'cgstrSecondValueNm	= "valMeisyo"									'名称リストボックスVALUE JAVA格納配列名
			'cgstrSecondTextNm	= "txtMeisyo"									'名称リストボックスTEXT JAVA格納配列名
			'cgstrSecondCountNm	= "cntMeisyo"									'名称リスト店舗毎カウント JAVA格納配列名
			'call csMoveArray(agstrTenpoDataTbl,cgintSecond)						'配列セット(名称)
			'call csMakeSecondArray(agblnResultFlg_M,2,0,0,1,2)					'Java配列セット
			'call csResetSel
			'----------------------第３階層	
			'cgstrThirdValueNm	= "valHacchu"									'発注分類リストボックスVALUE JAVA格納配列名
			'cgstrThirdTextNm	= "txtHacchu"									'発注分類リストボックスTEXT JAVA格納配列名
			'cgstrThirdCountNm	= "cntHacchu"									'発注分類リスト店舗毎カウント JAVA格納配列名
			'call csMoveArray(agstrHacchuDataTbl,cgintThird)						'配列セット(発注分類)
			'call csMakeThirdArray(agblnResultFlg_H,2,0,0,1,0,1,2,3)				'Java配列セット
			'call csResetSel
					
			'cgstrThirdValueNm	= "valShiiresaki"								'店舗仕入先リストボックスVALUE JAVA格納配列名
			'cgstrThirdTextNm	= "txtShiiresaki"								'店舗仕入先リストボックスTEXT JAVA格納配列名
			'cgstrThirdCountNm	= "cntShiiresaki"								'店舗仕入先リスト店舗毎カウント JAVA格納配列名		
			'call csMoveArray(agstrShiireDataTbl,cgintThird)						'配列セット(店舗仕入先)
			'call csMakeThirdArray(agblnResultFlg_S,2,0,0,1,0,1,2,3)				'Java配列セット
			'call csResetSel
				
			'関数呼出
			'call csChgSecondListValue()
			'call csChgThirdListValue()
						
		'end if
'▲Rev 11.6.28 DEL by oisi
		
		'HTML作成
		call asMakeHTML
	
	end if	''★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★   END  ★★★ 

End Sub


Function afGetTenpoKbn()
'************************************************************************
'*  関数名      : Function afGetTenpoKbn()
'*  版数        : 001
'*  機能概要    : 引継ぎ情報の店舗区分取得
'*  引数        : 無し
'*  戻り値      : True:成功、False:失敗
'*  備考        :
'*  更新履歴    : 2001/01/17 Ver 001 版数を001とする  by 大谷
'************************************************************************

	afGetTenpoKbn = false
	
	'店舗マスタからデータ取得
	agstrSql = "SELECT M_店舗.店舗区分 " _
			 & "FROM M_店舗 " _
			 & "WHERE M_店舗.企業CD = " & aglngKigyoCd & " " _
			 & "AND	  M_店舗.店舗CD = " & aglngTenpoCd & ""
			 
	select case cfGetSearchData(agstrSql,agintTenpoKbn,false)
	case SQL_NG
	'エラー
		agintError = 99
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 4
		exit function
	end select
	
	afGetTenpoKbn = true
	
End Function


Function afGetTenpo()
'************************************************************************
'*  関数名      : Function afGetTenpo()
'*  版数        : 001
'*  機能概要    : 検索条件の店舗データ&業態データ取得
'*  引数        : 無し
'*  戻り値      : True:成功、False:失敗
'*  備考        :
'*  更新履歴    : 2001/04/23 Ver 001 版数を001とする  by 大谷
'*              : 2001/11/17 Ver 002 仕入先起動時対応版,業態も一緒に取得  by 宮城
'*				: 2009/11/20 Rev 9.11.20 閉店非表示対応  by 池松
'************************************************************************
Dim apstrSql

	afGetTenpo= false
	if (agintKidouFlg = "1") then
		'仕入先---店舗用
	'---- upd-sta (Rev 9.11.20) by y.ikematsu ----
		'agstrSql = "SELECT M_店舗.企業CD,M_店舗.店舗CD,M_店舗.店舗名称 " & _			
		'		   "FROM M_企業仕入先 " & _
		'		   "inner JOIN  M_店舗 ON  M_企業仕入先.企業CD = M_店舗.企業CD " & _
		'		   "WHERE M_企業仕入先.仕入先CD = " & aglngKigyoCd
		
		agstrSql = "SELECT M_店舗.企業CD,M_店舗.店舗CD,M_店舗.店舗名称 " & _			
				   "FROM M_企業仕入先 " & _
				   "inner JOIN  M_店舗 ON  M_企業仕入先.企業CD = M_店舗.企業CD " & _
				   " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD " & _
				   " LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD " & _
				   "WHERE M_企業仕入先.仕入先CD = " & aglngKigyoCd & " " & _
				   " AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' " & _
				   " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) " & _
				   " ELSE '9999/99/99' END)>='" & agstrDateG_F & "' "
	'---- upd-end (Rev 9.11.20) by y.ikematsu ----
	
		'仕入先---業態用
		apstrSql = "SELECT M_業態.企業CD,M_業態.業態CD,M_業態.業態名称 " & _			
				   "FROM M_企業仕入先 " & _
				   "inner JOIN  M_業態 ON  M_企業仕入先.企業CD = M_業態.企業CD " & _
				   "WHERE M_企業仕入先.仕入先CD = " & aglngKigyoCd
		agblnResultFlg_GM = cfMkArraySearchData(apstrSql,agintGyotaiDataCnt,agstrGyotaiDataTbl,false)
		select case agblnResultFlg_GM
		case SQL_NG
		'エラー
			agintError = 99
			exit function
		case SQL_DATA_NONE
		'検索データ無し
			agintError = 5
			exit function
		case SQL_SUCCESS
		end select
	else
		'店舗マスタ＆業態マスタからデータ取得(企業側起動時)
	'---- upd-sta (Rev 9.11.20) by y.ikematsu ----
		'agstrSql = "SELECT 0 AS 条件,M_店舗.店舗CD as CD,M_店舗.店舗名称,0 " _
		'		 & "FROM M_店舗 " _
		'		 & "WHERE M_店舗.企業CD = " & aglngKigyoCd & " " _	
		'         & "UNION " _
		'		 & "SELECT 1 AS 条件,業態CD as CD,業態名称,0 " _
		'		 & "FROM M_業態 " _
		'		 & "WHERE 企業CD = " & aglngKigyoCd & " " _
		'		 & "ORDER BY 条件,CD"
				 
		agstrSql = "SELECT 0 AS 条件,M_店舗.店舗CD as CD,M_店舗.店舗名称,0 " _
				 & "FROM M_店舗 " _
				 & " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD " _
				 & " LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD " _
				 & "WHERE M_店舗.企業CD = " & aglngKigyoCd & " " _	
				 & " AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' " _
				 & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) " _
				 & " ELSE '9999/99/99' END)>='" & agstrDateG_F & "' " _
		         & "UNION " _
				 & "SELECT 1 AS 条件,業態CD as CD,業態名称,0 " _
				 & "FROM M_業態 " _
				 & "WHERE 企業CD = " & aglngKigyoCd & " " _
				 & "ORDER BY 条件,CD"
	'---- upd-end (Rev 9.11.20) by y.ikematsu ----
	end if

	agblnResultFlg_M = cfMkArraySearchData(agstrSql,agintTenpoDataCnt,agstrTenpoDataTbl,false)
	select case agblnResultFlg_M
	case SQL_NG
	'エラー
		agintError = 99
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 4
		exit function
	case SQL_SUCCESS

	end select
	
	afGetTenpo= true
	
End function
%>

<%
Function afGetHacchu()
'************************************************************************
'*  関数名      : Function afGetHacchu()
'*  版数        : 001
'*  機能概要    : 検索条件の店舗発注分類データ&業態発注分類データ取得
'*  引数        : 無し
'*  戻り値      : True:成功、False:失敗
'*  備考        :
'*  更新履歴    : 2001/01/17 Ver 001 版数を001とする  by 大谷
'*              : 2001/11/15 Ver 002 仕入先起動時対応版,業態発注分類データ取得  by 宮城
'*              : 2003/03/03 Ver 003 M_発注分類・M_業態発注分類をM_企業・M_店舗と紐付け  by 不老
'*              : 2004/11/12 Ver 004 M_ｵｰﾀﾞﾌﾞｯｸ・M_業態ｵｰﾀﾞﾌﾞｯｸと紐付け(最終更新日付取得)  by 元野
'*              : 2009/07/22 Rev 9.7.22 仕入先：店舗発注分類がないとエラーとなるバグ修正 by M.Iiduka
'************************************************************************
Dim apstrsql
Dim xFlg

	afGetHacchu = false
	
	xFlg = 0
	
	if (agintKidouFlg = "1") then
		'仕入先---店舗用
'*** 2004/11/17 Edt-s By:Motono
'			agstrSql = "SELECT  DISTINCT M_発注分類.企業CD,M_発注分類.店舗CD,発注分類CD,発注分類名称 " &  _ 
'					   "FROM M_企業仕入先 " & _
'					   "inner JOIN  M_発注分類 ON  M_企業仕入先.企業CD = M_発注分類.企業CD " & _
'					   "inner JOIN  M_企業 ON  M_発注分類.企業CD = M_企業.企業CD " & _
'					   "inner JOIN  M_店舗 ON  M_発注分類.企業CD = M_店舗.企業CD AND M_発注分類.店舗CD = M_店舗.店舗CD " & _
'					   "WHERE M_企業仕入先.仕入先CD = " & aglngKigyoCd 
			agstrSql = " SELECT DISTINCT M_発注分類.企業CD,M_発注分類.店舗CD,M_発注分類.発注分類CD," & _
					   " M_発注分類.発注分類名称,MAX(M_ｵｰﾀﾞﾌﾞｯｸ.更新日付) AS 最終更新日" & _
					   " FROM M_企業仕入先" & _
					   " INNER JOIN M_発注分類 ON M_企業仕入先.企業CD = M_発注分類.企業CD" & _
					   " INNER JOIN M_企業 ON M_発注分類.企業CD = M_企業.企業CD" & _
					   " INNER JOIN M_店舗 ON M_発注分類.企業CD = M_店舗.企業CD" & _
					   "  AND M_発注分類.店舗CD = M_店舗.店舗CD" & _
					   " LEFT JOIN M_ｵｰﾀﾞﾌﾞｯｸ ON M_発注分類.企業CD = M_ｵｰﾀﾞﾌﾞｯｸ.企業CD" & _
					   "  AND M_発注分類.店舗CD = M_ｵｰﾀﾞﾌﾞｯｸ.店舗CD" & _
					   "  AND M_発注分類.発注分類CD = M_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD" & _
					   " LEFT JOIN M_店舗詳細 ON M_発注分類.企業CD = M_店舗詳細.企業CD AND M_発注分類.店舗CD = M_店舗詳細.店舗CD " & _
					   " LEFT JOIN M_企業修正 ON M_発注分類.企業CD = M_企業修正.企業CD " & _
					   " WHERE M_企業仕入先.仕入先CD = " & aglngKigyoCd & _
					   " AND " & _
				       " (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' " & _
					   " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) " & _
					   " ELSE '9999/99/99' END)>='" & agstrDateG_F & "' " & _
					   " GROUP BY M_発注分類.企業CD,M_発注分類.店舗CD,M_発注分類.発注分類CD, M_発注分類.発注分類名称" & _
					   " ORDER BY M_発注分類.企業CD, M_発注分類.店舗CD,M_発注分類.発注分類CD"
'*** 2004/11/17 Edt-e By:Motono
		'仕入先---業態用
'*** 2004/11/17 Edt-s By:Motono
'			apstrsql = "SELECT  DISTINCT M_業態発注分類.企業CD,M_業態発注分類.業態CD,発注分類CD,発注分類名称 " &  _ 
'					   "FROM M_企業仕入先 " & _
'					   "inner JOIN M_業態発注分類 ON M_企業仕入先.企業CD = M_業態発注分類.企業CD " & _
'					   "inner JOIN M_企業 ON M_業態発注分類.企業CD = M_企業.企業CD " & _
'					   "inner JOIN M_業態 ON M_業態発注分類.企業CD = M_業態.企業CD AND M_業態発注分類.業態CD = M_業態.業態CD " & _
'					   "WHERE M_企業仕入先.仕入先CD = " & aglngKigyoCd 

			apstrsql = " SELECT DISTINCT M_業態発注分類.企業CD,M_業態発注分類.業態CD,M_業態発注分類.発注分類CD," & _
					   " M_業態発注分類.発注分類名称,MAX(M_業態ｵｰﾀﾞﾌﾞｯｸ.更新日付) AS 最終更新日" & _
					   " FROM M_企業仕入先" & _
					   " INNER JOIN M_業態発注分類 ON M_企業仕入先.企業CD = M_業態発注分類.企業CD" & _
					   " INNER JOIN M_企業 ON M_業態発注分類.企業CD = M_企業.企業CD" & _
					   " INNER JOIN M_業態 ON M_業態発注分類.企業CD = M_業態.企業CD" & _
					   "  AND M_業態発注分類.業態CD = M_業態.業態CD" & _
					   " LEFT JOIN M_業態ｵｰﾀﾞﾌﾞｯｸ ON M_業態発注分類.企業CD = M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD" & _
					   "  AND M_業態発注分類.業態CD = M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD" & _
					   "  AND M_業態発注分類.発注分類CD = M_業態ｵｰﾀﾞﾌﾞｯｸ.発注分類CD" & _
					   " WHERE M_企業仕入先.仕入先CD = " & aglngKigyoCd & _
					   " GROUP BY M_業態発注分類.企業CD,M_業態発注分類.業態CD,M_業態発注分類.発注分類CD,M_業態発注分類.発注分類名称" & _
					   " ORDER BY M_業態発注分類.企業CD,M_業態発注分類.業態CD,M_業態発注分類.発注分類CD"				   
'*** 2004/11/17 Edt-e By:Motono
		agblnResultFlg_GH = cfMkArraySearchData(apstrsql,agintGyotaiHacchuDataCnt,agstrGyotaiHacchuDataTbl,false)
		select case agblnResultFlg_GH
		case SQL_NG
		'エラー
			agintError = 99
			exit function
		case SQL_DATA_NONE
		'検索データ無し
			xFlg = 6
		case SQL_SUCCESS

		end select
	else
		if (agintTenpoKbn = "1") then
		'本部
'*** 2004/11/12 Edt-s By:Motono
''			agstrSql = "SELECT  DISTINCT 0 as 条件,M_発注分類.店舗CD,発注分類CD,発注分類名称 FROM M_発注分類 " &  _
''					   "inner JOIN  M_企業 ON  M_発注分類.企業CD = M_企業.企業CD " & _			 
''					   "inner JOIN  M_店舗 ON  M_発注分類.企業CD = M_店舗.企業CD AND M_発注分類.店舗CD = M_店舗.店舗CD " & _
''					   "WHERE M_発注分類.企業CD = " & aglngKigyoCd & " " & _
''					   "UNION " & _
''					   "SELECT   DISTINCT 1 as 条件,M_業態発注分類.業態CD,発注分類CD,発注分類名称 FROM M_業態発注分類 " &  _ 
''					   "inner JOIN  M_企業 ON  M_業態発注分類.企業CD = M_企業.企業CD " & _
''					   "inner JOIN  M_業態 ON  M_業態発注分類.企業CD = M_業態.企業CD AND M_業態発注分類.業態CD = M_業態.業態CD " & _
''					   "WHERE M_業態発注分類.企業CD = " & aglngKigyoCd 


		'---- upd-sta (Rev 9.11.20) by y.ikematsu ----
			'agstrSql = " SELECT DISTINCT 0 AS 条件,M_発注分類.店舗CD,M_発注分類.発注分類CD," & _
			'		   " M_発注分類.発注分類名称,MAX(M_ｵｰﾀﾞﾌﾞｯｸ.更新日付) as 最終更新日" & _
			'	       " FROM M_発注分類" & _
			'	       " INNER JOIN M_企業 ON M_発注分類.企業CD = M_企業.企業CD" & _
			'	       " INNER JOIN M_店舗 ON M_発注分類.企業CD = M_店舗.企業CD AND M_発注分類.店舗CD = M_店舗.店舗CD" & _
			'	       " LEFT  JOIN M_ｵｰﾀﾞﾌﾞｯｸ ON M_発注分類.企業CD = M_ｵｰﾀﾞﾌﾞｯｸ.企業CD AND M_発注分類.店舗CD = M_ｵｰﾀﾞﾌﾞｯｸ.店舗CD" & _ 
			'	       "  AND M_発注分類.発注分類CD = M_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD" & _
			'	       " WHERE M_発注分類.企業CD = " & aglngKigyoCd & _
			'	       " GROUP BY M_発注分類.店舗CD,M_発注分類.発注分類CD,M_発注分類.発注分類名称" & _
			'	       " UNION " & _
			'	       " SELECT DISTINCT 1 AS 条件,M_業態発注分類.業態CD,M_業態発注分類.発注分類CD," & _
			'	       " M_業態発注分類.発注分類名称,MAX(M_業態ｵｰﾀﾞﾌﾞｯｸ.更新日付) as 最終更新日" & _
			'	       " FROM M_業態発注分類" & _
			'	       " INNER JOIN M_企業 ON M_業態発注分類.企業CD = M_企業.企業CD" & _
			'	       " INNER JOIN M_業態 ON M_業態発注分類.企業CD = M_業態.企業CD AND M_業態発注分類.業態CD = M_業態.業態CD" & _
			'	       " LEFT  JOIN M_業態ｵｰﾀﾞﾌﾞｯｸ ON M_業態発注分類.企業CD = M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD AND M_業態発注分類.業態CD = M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD" & _
			'	       "  AND M_業態発注分類.発注分類CD = M_業態ｵｰﾀﾞﾌﾞｯｸ.発注分類CD" & _
			'	       " WHERE M_業態発注分類.企業CD = " & aglngKigyoCd & _
			'	       " GROUP BY M_業態発注分類.業態CD,M_業態発注分類.発注分類CD,M_業態発注分類.発注分類名称" & _
			'		   " ORDER BY 1,2"
			
			agstrSql = " SELECT DISTINCT 0 AS 条件,M_発注分類.店舗CD,M_発注分類.発注分類CD," & _
					   " M_発注分類.発注分類名称,MAX(M_ｵｰﾀﾞﾌﾞｯｸ.更新日付) as 最終更新日" & _
				       " FROM M_発注分類" & _
				       " INNER JOIN M_企業 ON M_発注分類.企業CD = M_企業.企業CD" & _
				       " INNER JOIN M_店舗 ON M_発注分類.企業CD = M_店舗.企業CD AND M_発注分類.店舗CD = M_店舗.店舗CD" & _
				       " LEFT  JOIN M_ｵｰﾀﾞﾌﾞｯｸ ON M_発注分類.企業CD = M_ｵｰﾀﾞﾌﾞｯｸ.企業CD AND M_発注分類.店舗CD = M_ｵｰﾀﾞﾌﾞｯｸ.店舗CD" & _ 
				       "  AND M_発注分類.発注分類CD = M_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD" & _
				       " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD " & _
					   " LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD " & _
				       " WHERE M_発注分類.企業CD = " & aglngKigyoCd & _
				       " AND " & _
				       " (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' " & _
					   " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) " & _
					   " ELSE '9999/99/99' END)>='" & agstrDateG_F & "' " & _
				       " GROUP BY M_発注分類.店舗CD,M_発注分類.発注分類CD,M_発注分類.発注分類名称" & _
				       " UNION " & _
				       " SELECT DISTINCT 1 AS 条件,M_業態発注分類.業態CD,M_業態発注分類.発注分類CD," & _
				       " M_業態発注分類.発注分類名称,MAX(M_業態ｵｰﾀﾞﾌﾞｯｸ.更新日付) as 最終更新日" & _
				       " FROM M_業態発注分類" & _
				       " INNER JOIN M_企業 ON M_業態発注分類.企業CD = M_企業.企業CD" & _
				       " INNER JOIN M_業態 ON M_業態発注分類.企業CD = M_業態.企業CD AND M_業態発注分類.業態CD = M_業態.業態CD" & _
				       " LEFT  JOIN M_業態ｵｰﾀﾞﾌﾞｯｸ ON M_業態発注分類.企業CD = M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD AND M_業態発注分類.業態CD = M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD" & _
				       "  AND M_業態発注分類.発注分類CD = M_業態ｵｰﾀﾞﾌﾞｯｸ.発注分類CD" & _
				       " WHERE M_業態発注分類.企業CD = " & aglngKigyoCd & _
				       " GROUP BY M_業態発注分類.業態CD,M_業態発注分類.発注分類CD,M_業態発注分類.発注分類名称" & _
					   " ORDER BY 1,2"	

		'---- upd-end (Rev 9.11.20) by y.ikematsu ----
		
'*** 2004/11/12 Edt-e By:Motono
		else
		'店舗
'*** 2004/11/16 Edt-s By:Motono
'			agstrSql = "SELECT  DISTINCT M_発注分類.店舗CD,発注分類CD,発注分類名称 FROM M_発注分類 " & _
'					   "inner JOIN  M_企業 ON  M_発注分類.企業CD = M_企業.企業CD " & _			
'					   "inner JOIN  M_店舗 ON  M_発注分類.企業CD = M_店舗.企業CD AND M_発注分類.店舗CD = M_店舗.店舗CD " & _
'					   "WHERE M_発注分類.企業CD = " & aglngKigyoCd & " and M_発注分類.店舗CD = " & aglngTenpoCd & " ORDER BY M_発注分類.店舗CD,発注分類CD"
			agstrSql = " SELECT DISTINCT M_発注分類.店舗CD,M_発注分類.発注分類CD," & _
					   " M_発注分類.発注分類名称,MAX(M_ｵｰﾀﾞﾌﾞｯｸ.更新日付) as 最終更新日" & _
					   " FROM M_発注分類" & _
					   " INNER JOIN M_企業 ON M_発注分類.企業CD = M_企業.企業CD" & _
					   " INNER JOIN M_店舗 ON M_発注分類.企業CD = M_店舗.企業CD" & _
					   "  AND M_発注分類.店舗CD = M_店舗.店舗CD" & _
					   " LEFT JOIN M_ｵｰﾀﾞﾌﾞｯｸ ON M_発注分類.企業CD = M_ｵｰﾀﾞﾌﾞｯｸ.企業CD" & _
					   "  AND M_発注分類.店舗CD = M_ｵｰﾀﾞﾌﾞｯｸ.店舗CD" & _
					   "  AND M_発注分類.発注分類CD = M_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD" & _
					   " WHERE M_発注分類.企業CD = " & aglngKigyoCd & _
					   "  AND M_発注分類.店舗CD = " & aglngTenpoCd & _
				       " GROUP BY M_発注分類.店舗CD,M_発注分類.発注分類CD,M_発注分類.発注分類名称" & _
					   " ORDER BY M_発注分類.店舗CD,M_発注分類.発注分類CD"
'*** 2004/11/16 Edt-e By:Motono
		end if
	end if

	agblnResultFlg_H = cfMkArraySearchData(agstrSql,agintHacchuDataCnt,agstrHacchuDataTbl,false)

	select case agblnResultFlg_H
	case SQL_NG
	'エラー
		agintError = 99
		exit function
	case SQL_DATA_NONE
	'検索データ無し
'		if (agintKidouFlg = "1") and agintError = 6 then
			if (agintKidouFlg = "1") then
				if CInt(xFlg) = 6 then
					agintError = 6
					exit function
				end if
			else
				agintError = 6
				exit function
			end if
			
'		end if
	case SQL_SUCCESS
		agintError = SQL_SUCCESS
	end select
	
	call csMakeKousinArray()
	
	afGetHacchu = true
	
End Function


Function csMakeKousinArray()
'************************************************************************
'*  関数名      : Function csMakeKousinArray()
'*  版数        : 001
'*  機能概要    : 
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 
'*              : 2009/07/22 Rev 9.7.22 仕入先：店舗発注分類がないとエラーとなるバグ修正 by M.Iiduka
'************************************************************************
dim xRow
	apintLoopCnt=agintHacchuDataCnt
%>
<script Language="JavaScript">
		var idx	;		//各繰り返し処理用添え字

		jAryDate = new Array;			//コード配列			
	
		<% '親マスタの件数分繰り返す %>
		<% if (agintKidouFlg = "1") then %>
			for (idx=0;idx <= <%= agintHacchuDataCnt + agintGyotaiHacchuDataCnt %>;idx++) {
				jAryDate[idx] = new Array	//件数配列
			}
		<% else %>
			for (idx=0;idx <= <%= agintHacchuDataCnt %>;idx++) {
				jAryDate[idx] = new Array	//件数配列
			}
		<% end if %>
		
	<%
		for xRow =0 to agintHacchuDataCnt -1	
			if (agintKidouFlg = "1") then 
				'仕入先起動--店舗 %>
					jAryDate[0][<%=xRow%>]="0<%=cfZeroFmt(clng(agstrHacchuDataTbl(0,xRow)),8) & cfZeroFmt(clng(agstrHacchuDataTbl(1,xRow)),4) & cfZeroFmt(clng(agstrHacchuDataTbl(2,xRow)),4) %>"
					jAryDate[1][<%=xRow%>]="<%=format(agstrHacchuDataTbl(4,xRow),"yyyymmdd") %>"
	<%		else if (agintTenpoKbn = "1") then
				'企業起動--本部 %>
					jAryDate[0][<%=xRow%>]="<%=agstrHacchuDataTbl(0,xRow) & cfZeroFmt(clng(aglngKigyoCd),8) & cfZeroFmt(clng(agstrHacchuDataTbl(1,xRow)),4) & cfZeroFmt(clng(agstrHacchuDataTbl(2,xRow)),4) %>;"
					jAryDate[1][<%=xRow%>]="<%=format(agstrHacchuDataTbl(4,xRow),"yyyymmdd") %>"
		<%		else 
					'企業起動--店舗 %>
						jAryDate[0][<%=xRow%>]="0<%=cfZeroFmt(clng(aglngKigyoCd),8) & cfZeroFmt(clng(agstrHacchuDataTbl(0,xRow)),4) & cfZeroFmt(clng(agstrHacchuDataTbl(1,xRow)),4) %>"
						jAryDate[1][<%=xRow%>]="<%=format(agstrHacchuDataTbl(3,xRow),"yyyymmdd") %>"
		<%		end if
			end if
		next
	%>
		<% '仕入先起動--業態 
		if (agintKidouFlg = "1") then 
			apintLoopCnt=apintLoopCnt + agintGyotaiHacchuDataCnt
			for xRow =0 to agintGyotaiHacchuDataCnt -1	
%>
					jAryDate[0][<%=xRow+agintHacchuDataCnt%>]="1<%=cfZeroFmt(clng(agstrGyotaiHacchuDataTbl(0,xRow)),8) & cfZeroFmt(clng(agstrGyotaiHacchuDataTbl(1,xRow)),4) & cfZeroFmt(clng(agstrGyotaiHacchuDataTbl(2,xRow)),4) %>"
					jAryDate[1][<%=xRow+agintHacchuDataCnt%>]="<%=format(agstrGyotaiHacchuDataTbl(4,xRow),"yyyymmdd") %>"
<%
			next
		end if
%>
function ajKousinDate(){
	var xIdx;
	var xStrNm;

	if (frmKensaku.hidKidou.value == 1){
			if (frmKensaku.rdoJyoken[1].checked){		<%'ラジオボタンの店舗が選択されているとき%>
				xStrNm="0";								<%'店舗のValue値をセット%>
			}else{
				xStrNm="1";								<%'業態のValue値をセット%>
			}
	}else{ 											
		<%'企業側起動、店舗%>
		if (frmKensaku.hidKidou.value == 0 && frmKensaku.hidTenpoKbn.value == 0){
			xStrNm="0";
		}else{ 											<%'企業側起動、本部%>
			if (frmKensaku.rdoJyoken[1].checked){		<%'ラジオボタンの店舗が選択されているとき%>
				xStrNm="0";								<%'店舗のValue値をセット%>
			}else{
				xStrNm="1";								<%'業態のValue値をセット%>
			}
		}	
	}

	for (xIdx=0;xIdx < <%=apintLoopCnt%>;xIdx++){

		<%'仕入先起動%>

/*	alert("企業：画面【"+frmKensaku.selKigyoList.value+"】=T【"+Number(jAryDate[0][xIdx].substr(0,8))+"】");
	alert("条件：画面【"+xStrNm+"】=T【"+Number(jAryDate[0][xIdx].substr(8,1))+"】");
	alert("店舗：画面【"+frmKensaku.selTenpoList.value+"】=T【"+Number(jAryDate[0][xIdx].substr(9,4))+"】");
	alert("分類：画面【"+frmKensaku.selHacchu.value+"】=T【"+Number(jAryDate[0][xIdx].substr(13,4))+"】");
*/
			if (frmKensaku.selTenpoList.value ==""||frmKensaku.selHacchu.value==""){
					frmKensaku.Taisyo_Year.value=""
					frmKensaku.Taisyo_Month.value=""
					frmKensaku.Taisyo_Day.value=""
					afGetYoubi();
					break;
			}
		
			if (Number(jAryDate[0][xIdx].substr(0,1))==xStrNm && 
				Number(jAryDate[0][xIdx].substr(1,8))==frmKensaku.selKigyoList.value &&
			    Number(jAryDate[0][xIdx].substr(9,4))==frmKensaku.selTenpoList.value && 
			    Number(jAryDate[0][xIdx].substr(13,4))==frmKensaku.selHacchu.value){
					frmKensaku.Taisyo_Year.value=jAryDate[1][xIdx].substr(0,4)
					frmKensaku.Taisyo_Month.value=Number(jAryDate[1][xIdx].substr(4,2))
					frmKensaku.Taisyo_Day.value=Number(jAryDate[1][xIdx].substr(6,2))
					afGetYoubi();
					break;
			}
	}
}

</script>
<%
End Function


Function afGetDaibunrui()
'************************************************************************
'*  関数名      : Function afGetDaibunrui()
'*  版数        : 001
'*  機能概要    : 検索条件の大分類データ取得(仕入先起動時対応)
'*  引数        : 無し
'*  戻り値      : True:成功、False:失敗
'*  備考        :
'*  更新履歴    : 2001/01/17 Ver 001 版数を001とする  by 大谷
'*              : 2001/11/15 Ver 002 仕入先起動時対応  by 宮城
'************************************************************************

	afGetDaibunrui = false
	
	if agintKidouFlg = 1 then	'仕入先起動時
		agstrSql = "SELECT M_大分類.企業CD,大分類CD,大分類名称 FROM M_企業仕入先 " & _
				   "inner JOIN M_大分類 ON  M_企業仕入先.企業CD = M_大分類.企業CD " & _
				   "WHERE M_企業仕入先.仕入先CD = " & aglngKigyoCd & " ORDER BY M_企業仕入先.企業CD "
	else						'企業起動時
		agstrSql = "SELECT 大分類CD,大分類名称 FROM M_大分類 WHERE 企業CD = " & aglngKigyoCd & " ORDER BY 大分類CD"
	end if
	
	agblnResultFlg_D = cfMkArraySearchData(agstrSql,agintDaibunruiDataCnt,agstrDaibunruiDataTbl,false)
	select case agblnResultFlg_D
	case SQL_NG
	'エラー
		agintError = 99
		exit function
	'case SQL_DATA_NONE
	'検索データ無しエラー
	'	agintError = 2
	'	exit function
	case SQL_SUCCESS
		
	end select

	afGetDaibunrui = true
End Function


Function afGetShiire()
'************************************************************************
'*  関数名      : Function afGetShiire()
'*  版数        : 001
'*  機能概要    : 検索条件の店舗仕入先データ取得(企業・店舗選択時使用)
'*  引数        : 無し
'*  戻り値      : True:成功、False:失敗
'*  備考        :
'*  更新履歴    : 2001/01/17 Ver 001 版数を001とする  by 大谷
'*              : 2001/04/02 Ver 002 仕入先名称⇒仕入先略称 by　山村
'************************************************************************
Dim xSql

	afGetShiire = false
	
	'配送部門マスタからデータ取得
	if (agintTenpoKbn = "1") then
	'本部
		xSql = "SELECT 0,M_店舗仕入先選択.店舗CD,CONVERT(varchar,M_店舗仕入先選択.仕入先CD), VM_企業仕入先.仕入先略称,優先順位 " 			
		xSql = xSql & " FROM M_店舗仕入先選択 INNER JOIN VM_企業仕入先 " 
		xSql = xSql & " ON (M_店舗仕入先選択.仕入先CD = VM_企業仕入先.仕入先CD) " 
		xSql = xSql & " AND (M_店舗仕入先選択.企業CD = VM_企業仕入先.企業CD) " 
		xSql = xSql & " INNER JOIN M_店舗 ON " 
		xSql = xSql & " (M_店舗仕入先選択.企業CD = M_店舗.企業CD) " 
		xSql = xSql & " AND (M_店舗仕入先選択.店舗CD = M_店舗.店舗CD) " 

	        xSql = xSql & " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD " 
	   	xSql = xSql & " LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD " 

		xSql = xSql & " WHERE M_店舗仕入先選択.企業CD = " & aglngKigyoCd
		xSql = xSql & " AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) " 
		xSql = xSql & " ELSE '9999/99/99' END)>='" & agstrDateG_F & "' "
 
		xSql = xSql & " UNION SELECT 0,M_店舗.店舗CD,'h' + convert(varchar,WK_配送.店舗CD),'(配送)'+WK_配送.店舗名称,99999"
		xSql = xSql & " FROM (SELECT * FROM M_店舗 WHERE 企業CD=" & aglngKigyoCd & ") M_店舗"
		xSql = xSql & " LEFT JOIN (SELECT * FROM M_店舗 WHERE 企業CD=" & aglngKigyoCd & " AND 店舗区分=2) WK_配送"
		xSql = xSql & " ON M_店舗.企業CD=WK_配送.企業CD"
		xSql = xSql & " INNER JOIN M_配送店舗設定"
		xSql = xSql & " ON M_配送店舗設定.企業CD=WK_配送.企業CD"
		xSql = xSql & " AND M_配送店舗設定.配送部門CD=WK_配送.店舗CD"
		xSql = xSql & " AND M_配送店舗設定.店舗CD=M_店舗.店舗CD"
		xSql = xSql & " WHERE M_店舗.店舗区分<>WK_配送.店舗区分"
		xSql = xSql & " ORDER BY 2, 5, 3 " 
					
	else
	'店舗
		xSql = "SELECT M_店舗仕入先選択.店舗CD, M_店舗仕入先選択.優先順位, CONVERT(varchar,M_店舗仕入先選択.仕入先CD), VM_企業仕入先.仕入先略称 " 
		xSql = xSql & " FROM M_店舗仕入先選択 INNER JOIN VM_企業仕入先 " 
		xSql = xSql & " ON (M_店舗仕入先選択.仕入先CD = VM_企業仕入先.仕入先CD) " 
		xSql = xSql & " AND (M_店舗仕入先選択.企業CD = VM_企業仕入先.企業CD) " 
		xSql = xSql & " WHERE M_店舗仕入先選択.企業CD = " & aglngKigyoCd 
		xSql = xSql & " AND M_店舗仕入先選択.店舗CD = " & aglngTenpoCd
		xSql = xSql & " UNION SELECT M_店舗.店舗CD,99999,'h' + convert(varchar,WK_配送.店舗CD),'(配送)'+WK_配送.店舗名称"
		xSql = xSql & " FROM (SELECT * FROM M_店舗 WHERE 企業CD=" & aglngKigyoCd & " AND 店舗CD=" & aglngTenpoCd & ") M_店舗"
		xSql = xSql & " LEFT JOIN (SELECT * FROM M_店舗 WHERE 企業CD=" & aglngKigyoCd & " AND 店舗区分=2) WK_配送"
		xSql = xSql & " ON M_店舗.企業CD=WK_配送.企業CD"
		xSql = xSql & " INNER JOIN M_配送店舗設定"
		xSql = xSql & " ON M_配送店舗設定.企業CD=WK_配送.企業CD"
		xSql = xSql & " AND M_配送店舗設定.配送部門CD=WK_配送.店舗CD"
		xSql = xSql & " AND M_配送店舗設定.店舗CD=M_店舗.店舗CD"
		xSql = xSql & " WHERE M_店舗.店舗区分<>WK_配送.店舗区分"
		xSql = xSql & " ORDER BY 1,2,3 " 
	end if

	agblnResultFlg_S = cfMkArraySearchData(xSql,agintShiireDataCnt,agstrShiireDataTbl,false)
	select case agblnResultFlg_S
	case SQL_NG
	'エラー
		agintError = 99
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 3
		exit function
	case SQL_SUCCESS

	end select
	
	afGetShiire = true
End Function


Function afGetKigyouShiire()
'************************************************************************
'*  関数名      : Function afGetKigyouShiire()
'*  版数        : 001
'*  機能概要    : 検索条件の企業仕入先データ取得()
'*  引数        : 無し
'*  戻り値      : True:成功、False:失敗
'*  備考        :
'*  更新履歴    : 2001/11/17 Ver 001 版数を001とする  by 宮城
'************************************************************************
Dim apblnResult
	afGetKigyouShiire = false
	

	agstrSql = "SELECT 仕入先CD,仕入先略称 " _
			 & "FROM M_企業仕入先 " _ 
			 & "WHERE 企業CD = " & aglngKigyoCd & " " _
			 & "ORDER BY 仕入先CD"
	
	agblnResultFlg_K = cfMkArraySearchData(agstrSql,agintKigyoShiireDataCnt,agstrKigyoShiireDataTbl,false)
	select case agblnResultFlg_K
	case SQL_NG
	'エラー
		agintError = 99
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 3
		exit function
	case SQL_SUCCESS

	end select
	
	afGetKigyouShiire = true
End Function


Function afGetKigyo()
'************************************************************************
'*  関数名      : Function afGetKigyo()
'*  版数        : 001
'*  機能概要    : 検索条件の企業データ取得(仕入先起動時)
'*  引数        : 無し
'*  戻り値      : True:成功、False:失敗
'*  備考        :
'*  更新履歴    : 2001/11/15 Ver 001 版数を001とする  by 宮城
'************************************************************************
Dim apblnResult

	afGetKigyo = false
	
	agstrSql = "SELECT M_企業.企業CD,M_企業.企業略称 FROM M_企業仕入先 INNER JOIN M_企業 ON M_企業仕入先.企業CD = M_企業.企業CD " & _
			   "WHERE M_企業仕入先.仕入先CD = " & aglngKigyoCd
	
	apblnResult = cfMkArraySearchData(agstrSql,agintKigyoDataCnt,agstrKigyoDataTbl,false)
	select case apblnResult
	case SQL_NG
	'エラー
		agintError = 99
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 7
		exit function
	case SQL_SUCCESS

	end select
	
	afGetKigyo = true
	
End function
%>
<%
Sub asGyosyaMakeHTML
'************************************************************************
'*  関数名      : Sub asGyosyaMakeHTML()
'*  版数        : 001
'*  機能概要    : 仕入先起動時HTML文作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2001/11/19 Ver 001 版数を001とする 仕入先起動時版  by 宮城
'*				: 2009/11/20 Rev9.11.20 閉店非表示対応、検索条件Cookie保存 by 池松
'*  　　　　    : Rev 11.6.28 ｲﾝﾗｲﾝﾌﾚｰﾑ化・検索ﾒｶﾞﾈ追加等 by 神田
'*  　　　　    : Rev 13.5.07 企業未承認を追加  by sato
'************************************************************************
Dim xIdx
Dim apintidx
%>
<!--HTML本文開始-->
<body onUnload="asWindowChk();"
 onload="afGetDefaultKensu();afGetYoubi();asReloadDaibunrui();">

<%'*****カレンダーページ*******************************************%>
<div id="divCalenderBack" align="center" style="z-index:2; position:absolute; top:0px; left:0px; margin:0px; padding:0px; width:100%;height:auto; display:none; filter:alpha(opacity=50); background-color:white;" onclick="csCloseCalender();">&nbsp;
</div>
<div id="divCalender" height="100%" align="center" style="display:none; width:350px; z-index:3;position:absolute; top:0px; background-color:white;">
</div>

	<form action="meisai.asp" method="POST" name="frmKensaku" target="fraMeisai" onsubmit="return false">
	
	<!--検索条件ヘッダ-->
	<table  height="100%" width="100%" align=center>
	<tr><td>

	<!--検索条件-->
	<table WIDTH="420px" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>" align=center>

	<!--表示件数-->
	<tr>
		<td NOWRAP WIDTH="75px" bgcolor="<% = MASTER_TABLE_TITLE %>" >
		<font color="white">表示件数</font>
		</td>
		<td NOWRAP WIDTH="220px" bgcolor="<% = MASTER_TABLE_FIELD %>" >
			<select name="selKensu" style="WIDTH:45px">
<%
	For xIdx = 5 To 25 Step 5
		Response.Write vbTab & vbTab & vbTab & vbTab & "<option value=""" & xIdx & """>" & xIdx & "</option>" & vbCRLF
	Next
%>			</select>件
		</td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" align=center>
			<input type="button" value="入力リセット" style="WIDTH: 90px" name="resClear" 
			 onclick="reset();asWindowChk();afGetDefaultKensu();afGetYoubi();asReloadDaibunrui();">
		</td>
	</tr>
	<!--企業名-->
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE_SEARCH %>" width="60px" height="10px" nowrap>
			<table width="100%" height="100%" border="0" cellspacing="0" cellpadding="0" style="cursor:pointer;"
			 onclick="asWindowChk();csOpenKigyoSubWin('frmKensaku.selDummyKigyoList');">
			<tr><td align="left" nowrap><font color="white">企業名</font></td>
				<td align="right"><img src="../images/megane.gif" width="17px" height="17px"></td>
			</tr>
			</table>
		</td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" height="10px" nowrap colspan="2">
			<select name="selKigyoList" style="width:100%;" onchange="asChangeKigyo();asWindowChk();">
			<%	for apintIdx = 0 to ubound(agstrKigyoDataTbl,2) %>
				<option value=<% = agstrKigyoDataTbl(0,apintIdx) %>><%=agstrKigyoDataTbl(1,apintIdx)%></option>
			<%	next %>
			</select>
			<%' ﾀﾞﾐｰ用企業ｾﾚｸﾄﾎﾞｯｸｽ %>
			<select name="selDummyKigyoList" style="WIDTH:0px"
			 onfocus="document.frmKensaku.selKigyoList.value = this.value;
			          asChangeKigyo();">
			<%	for apintIdx = 0 to ubound(agstrKigyoDataTbl,2) %>
				<option value=<% = agstrKigyoDataTbl(0,apintIdx) %>><%=agstrKigyoDataTbl(1,apintIdx)%></option>
			<%	next %>
			</select>
		</td>
	</tr>
	<!--店舗・業態ラジオボタン-->
	<tr>
		<td WIDTH="60px" bgcolor="<% = MASTER_TABLE_TITLE %>" rowspan="1" nowrap>
			<font color="white">検索条件</font>
		</td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
			<input type="radio" value="1" name="rdoJyoken" id="rdoJyokenGyotai" 
				onclick="asWindowChk();afInnerHTML(1,frmKensaku.selKigyoList.selectedIndex);
						 asReloadGyotai();" checked>
				<label for="rdoJyokenGyotai">業態</label>
			<input type="radio" value="0" name="rdoJyoken"  id="rdoJyokenTenpo"  
				onclick="asWindowChk();afInnerHTML(0,frmKensaku.selKigyoList.selectedIndex);
						 asReloadTenpo();">
				<label for="rdoJyokenTenpo">店舗</label>
		</td>
	</tr>
	<!--名称-->
	<tr height="24px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" nowrap id="idTitleTd">
			<div id="idTitleMeisyo" width="100%" height="100%"></div>
		</td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
			<div id="idMeisyo" width="100%"></div>
		</td>
	</tr>
	<!--発注分類-->
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" nowrap>
			<font color="white">発注分類</font>
		</td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" nowrap colspan=2>
			<iframe src="./iframe_hacchubunrui.asp" name="ifraHacchubunrui" style="height:20px;width:100%;" scrolling="no" frameborder="0" align="top">
			</iframe>
		</td>
	</tr>
	<!--大分類名-->
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" nowrap>
			<font color="white">大分類名</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" height="20px" colspan=2>
			<iframe src="./iframe_daibunrui.asp" name="ifraDaibunrui" style="height:20px;width:100%;" scrolling="no" frameborder="0" align="top">
			</iframe>
		</td>
	</tr>
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="80px" height="10px" nowrap>
			<font color="white">最終更新日</font>
		</td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" width="230px" height="10px" nowrap>
		<select size='1' name='Taisyo_Year' id="idTaisyo_Year" style='HEIGHT: 15px; WIDTH: 55px' onclick='afGetYoubi();'>
			<option value='0'>　</option>
		<%for apintidx = cint(year(now)) - URIAGE_YEARRANGE to year(now)%>	
			<%if apintidx = year(now) then%>
			<option value='<% = apintIdx %>' selected><%=apintIdx%></option>
			<%else%>
			<option value='<% = apintIdx %>'><%=apintIdx%></option>
			<%end if%>
		<%next%>
		</select>年
		<select size='1' name='Taisyo_Month' id="idTaisyo_Month" style='HEIGHT: 15px; WIDTH: 40px' onclick='afGetYoubi();'>
			<option value='0'>　</option>
		<%for apintIdx = 1 to 12%>
			<%if apintidx = Month(now) then%>
			<option value='<% = cfZeroFmt(apintIdx,2) %>' selected><%=apintIdx%></option>
			<%else%>
			<option value='<% = cfZeroFmt(apintIdx,2) %>'><%=apintIdx%></option>
			<%end if%>
		<%next%>
		</select>月
		<select size='1' name='Taisyo_Day' id="idTaisyo_Day" style='HEIGHT: 15px; WIDTH: 40px' onclick='afGetYoubi();'>
			<option value='0'>　</option>
		<%for apintIdx = 1 to 31%>
			<%if apintidx = Day(now) then%>
			<option value='<% = cfZeroFmt(apintIdx,2) %>' selected><%=apintIdx%></option>
			<%else%>
			<option value='<% = cfZeroFmt(apintIdx,2) %>'><%=apintIdx%></option>
			<%end if%>
		<%next%>
		</select>日<font id='Youbi'></font>

		<img src="../images/calender.gif" valign="middle" class="point" width="15px" height="16px" alt="カレンダーを表示します"
		 onclick="csSetCalender('idTaisyo_Year','idTaisyo_Month','idTaisyo_Day','最終更新日',null,afGetYoubi,'<%=Cint(year(now)) - URIAGE_YEARRANGE%>','<%=year(now)%>');
		          csSetCloseCalender(asCalenderCallBackFunc);
		          asIfraSelectDisplay('none');">

		</td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" align=center>
			<INPUT type="button" value="指定なし" name=btnSearchblank style="HEIGHT: 22px; WIDTH: 90px" 
				onclick="document.frmKensaku.Taisyo_Year.value=0;
						 document.frmKensaku.Taisyo_Month.value=0;
						 document.frmKensaku.Taisyo_Day.value=0;
						 afGetYoubi();">
		</td>
	</tr>
	<!--取扱食材-->
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" height="10px" nowrap>
			<font color="white">取扱食材</font>
		</td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" height="10px" nowrap colspan="2">
			<input type="radio" value="0" name="rdoDispExpire" id="rdoDispExpire0" checked><label for="rdoDispExpire0">取扱中</label>
			<input type="radio" value="1" name="rdoDispExpire" id="rdoDispExpire1"><label for="rdoDispExpire1">全て</label>
			<input type="radio" value="2" name="rdoDispExpire" id="rdoDispExpire2"><label for="rdoDispExpire2">取扱終了</label>
		</td>
	</tr>
	<!--食材コード-->
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" height="10px" nowrap>
			<font color="white">食材コード</font>
		</td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" height="10px" nowrap colspan=2>
			<INPUT type="text" name="txtShokuzaiCD_F" style="ime-mode:disabled;HEIGHT: 18px; WIDTH: 100px;text-align:right" maxlength=13>
			～
			<INPUT type="text" name="txtShokuzaiCD_T" style="ime-mode:disabled;HEIGHT: 18px; WIDTH: 100px;text-align:right" maxlength=13>
		</td>
	</tr>
	<!--食材名-->
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" height="10px" nowrap>
			<font color="white">食材名</font>
		</td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" height="10px" nowrap colspan=2>
			＊
			<INPUT type="text" name="txtShokuzaiNM" style="HEIGHT: 18px; WIDTH: 250px;" maxlength=50>
			＊
		</td>
	</tr>
	<!--企業未承認ラジオボタン-->
	<tr>
		<td WIDTH="80px" bgcolor="<% = MASTER_TABLE_TITLE %>" nowrap>
			<font color="white">企業未承認</font>
		</td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
			<input type="radio" value="0" name="rdoShonin" id="rdoShonin0" checked><label for="rdoShonin0">含まない</label>
			<input type="radio" value="1" name="rdoShonin" id="rdoShonin1"><label for="rdoShonin1">含む</label>
		</td>
	</tr>
	</table>	
	
	</td>
	</tr>
	</table>	
		<input type="hidden" name="hidKigyoCd" value=<% = aglngKigyoCd %>>
		<input type="hidden" name="hidUserId"  value=<% = agstrUserId %>>
		<input type="hidden" name="hidPhase" value=3>
		<input type="hidden" name="hidKensakuHoukou" value=0>
		<input type="hidden" name="hidRcdNumber" value=0>
		<input type="hidden" name="hidUpFlg" value=0>
		<input type="hidden" name="hidBtnMode" value="">
		<input type="hidden" name="hidSessionID" value="<%=agstrSessionID%>">
		<input type="hidden" name="hidBtnAllFlg">
		<input type="hidden" name="hidFirstFlg" value="0">
		<input type="hidden" name="hidKidou" value="<%=agintKidouFlg%>">
		<input type="hidden" name="hidDate" value="<%= Format(Now,"yyyy/mm/dd") %>">
		
		<input type="hidden" name="selGyotaiCd">
		<input type="hidden" name="selTenpoCd">
		<input type="hidden" name="selHacchu">
		<input type="hidden" name="selKoshinDate">
		<input type="hidden" name="selDaibunrui">
	</form>
	<form name="frmGyotai" action="./iframe_gyotai.asp" method="post" target="ifraGyotai" onsubmit="return false;">
		<input type="hidden" name="selKigyoCd">
		<input type="hidden" name="hidGyotaiCd" value="0">
	</form>
	<form name="frmTenpo" action="./iframe_tenpo.asp" method="post" target="ifraTenpo" onsubmit="return false;">
		<input type="hidden" name="selKigyoCd">
		<input type="hidden" name="hifDateG_F" value="<%=agstrDateG_F%>">
		<input type="hidden" name="hidTenpoCd" value="0">
	</form>
	<form name="frmHacchubunrui" action="./iframe_hacchubunrui.asp" method="post" target="ifraHacchubunrui" onsubmit="return false;">
		<input type="hidden" name="selKigyoCd">
		<input type="hidden" name="selGyotaiCd">
		<input type="hidden" name="selTenpoCd">
		<input type="hidden" name="hifDateG_F" value="<%=agstrDateG_F%>">
		<input type="hidden" name="hidGyotaiTenpoFlg" value="1">
		<input type="hidden" name="hidHacchuCd" value="0">
	</form>
	<form name="frmDaibunrui" action="./iframe_daibunrui.asp" method="post" target="ifraDaibunrui" onsubmit="return false;">
		<input type="hidden" name="selKigyoCd">
		<input type="hidden" name="hidDaibunruiCd" value="0">
	</form>
</body>
</html>
<%
call afInnerHTMLS()

End Sub


Sub asMakeHTML()
'************************************************************************
'*  関数名      : Sub asMakeHTML()
'*  版数        : 001
'*  機能概要    : 企業側起動時HTML文作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2001/01/17 Ver 001 版数を001とする  by 大谷
'*              : 2001/11/15 Ver 002 業態・店舗選択ボタン追加  by 宮城
'*				: 2009/11/20 Rev9.11.20 閉店非表示対応、検索条件Cookie保存 by 池松
'*  　　　　    : Rev 11.6.28 ｲﾝﾗｲﾝﾌﾚｰﾑ化・検索ﾒｶﾞﾈ追加等 by 神田
'*  　　　　    : Rev 13.6.15 バグ修正(本部時onloadで仕入先ﾘﾛｰﾄﾞ削除 業態/店舗のｲﾝﾗｲﾝﾌﾚｰﾑにてﾘﾛｰﾄﾞ処理があるため) by tamura
'************************************************************************
Dim xIdx
Dim apintidx
Dim xOnLoad

	'body onload関数の設定
	xOnLoad = ""
	If agintTenpoKbn = "1" Then '【本部】
	'	xOnLoad = xOnLoad & "afInnerHTML(1);"
	'	xOnLoad = xOnLoad & "asReloadGyotai();"
		xOnLoad = xOnLoad & "asReloadDaibunrui();"
	'	xOnLoad = xOnLoad & "asReloadShiire();"

	Else '【店舗】
		xOnLoad = xOnLoad & "asReloadHacchubunrui(0," & aglngTenpoCd & ");"
		xOnLoad = xOnLoad & "asReloadDaibunrui();"
		xOnLoad = xOnLoad & "asReloadShiire(0," & aglngTenpoCd & ");"
	End If
%>
<!--HTML本文開始-->
<body onUnload="asWindowChk();" onload="afGetDefaultKensu();afGetYoubi();<%= xOnLoad %>">

<%'*****カレンダーページ*******************************************%>
<div id="divCalenderBack" align="center" style="z-index:2; position:absolute; top:0px; left:0px; margin:0px; padding:0px; width:100%;height:auto; display:none; filter:alpha(opacity=50); background-color:white;" onclick="csCloseCalender();">&nbsp;
</div>
<div id="divCalender" height="100%" align="center" style="display:none; width:350px; z-index:3;position:absolute; top:0px; background-color:white;">
</div>

	<form action="meisai.asp" method="POST" name="frmKensaku" target="fraMeisai" onsubmit="return false">
	
	<!--検索条件ヘッダ-->
	<table  height="100%" width="100%" align=center>
	<tr><td>

	<!--検索条件-->
	<table WIDTH="420px" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>" align=center>

	<!--表示件数-->
	<tr>
		<td NOWRAP WIDTH="60px" bgcolor="<% = MASTER_TABLE_TITLE %>" >
		<font color="white">表示件数</font>
		</td>
		<td NOWRAP WIDTH="220px" bgcolor="<% = MASTER_TABLE_FIELD %>" >
			<select name="selKensu" style="WIDTH:45px">
<%
	For xIdx = 5 To 25 Step 5
		Response.Write vbTab & vbTab & vbTab & vbTab & "<option value=""" & xIdx & """>" & xIdx & "</option>" & vbCRLF
	Next
%>			</select>件
		</td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" align=center>
			<input type="button" value="入力リセット" style="WIDTH: 90px" name="resClear"
			 onclick="reset();asWindowChk();afGetDefaultKensu();afGetYoubi();<%= xOnLoad %>">
		</td>
	</tr>
	<% if (agintTenpoKbn = "1") then '【本部】%>
	<tr>
		<td WIDTH="60px" bgcolor="<% = MASTER_TABLE_TITLE %>" rowspan="1" nowrap>
			<font color="white">検索条件</font>
		</td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
			<input type="radio" value="1" name="rdoJyoken" id="rdoJyokenGyotai" checked
				onclick="asWindowChk();afInnerHTML(1);asReloadGyotai();">
				<label for="rdoJyokenGyotai">業態</label>
			<input type="radio" value="0" name="rdoJyoken" id="rdoJyokenTenpo"
				onclick="asWindowChk();afInnerHTML(0);asReloadTenpo();">
				<label for="rdoJyokenTenpo">店舗</label>
		</td>
	</tr>
	<% end if %>
	
	<!--名称-->
	<tr height="24px">
	<% if (agintTenpoKbn = "1") then '【本部】%>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" nowrap id="idTitleTd">
			<div id="idTitleMeisyo" width="100%" height="100%"></div>
		</td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
			<div id="idMeisyo"></div>
		</td>
	<% else '【店舗】%>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" nowrap id="idTitleTd">
			<font color="white">店舗名</font>
		</td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
			&nbsp;<% = agstrTenpoNm %>
			<INPUT type="hidden" name="selTenpoList" value=<% = aglngTenpoCd %>>
			<INPUT TYPE="hidden" name="rdojyoken" value="0">
		</td>
	<% end if %>
	</tr>

	<!--発注分類-->
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" nowrap>
			<font color="white">発注分類</font>
		</td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" nowrap colspan=2>
			<iframe src="./iframe_hacchubunrui.asp" name="ifraHacchubunrui" style="height:20px;width:100%;" scrolling="no" frameborder="0" align="top">
			</iframe>
		</td>
	</tr>

	<!--大分類名-->
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" height="10px" nowrap>
			<font color="white">大分類名</font>
		</td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" height="10px" nowrap colspan=2>
			<iframe src="./iframe_daibunrui.asp" name="ifraDaibunrui" style="height:20px;width:100%;" scrolling="no" frameborder="0" align="top">
			</iframe>
		</td>
	</tr>
	
	<!--仕入先名-->
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE_SEARCH %>" width="60px" height="10px" nowrap>
		<% if (agintTenpoKbn = "1") then '【本部】%>
			<div id="idShiireKensaku"></div>
		<% else '【店舗】%>
			<table width="100%" height="100%" border="0" cellspacing="0" cellpadding="0" style="cursor:pointer;"
			 onclick="csOpenSiireSubWin('ifraShiire.frmDbr.selDummyShiiresaki',<%=aglngTenpoCd%>);">
			<tr><td align="left" nowrap><font color="white">仕入先名</font></td>
				<td align="right"><img src="../images/megane.gif" width="17px" height="17px"></td>
			</tr>
			</table>
		<% end if %>
		</td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" height="10px"  colspan="2">
			<iframe src="./iframe_shiire.asp" name="ifraShiire" style="height:20px;width:100%;" scrolling="no" frameborder="0" align="top">
			</iframe>
		</td>
	</tr>
	<!--最終更新日-->
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="80px" height="10px" nowrap>
			<font color="white">最終更新日</font>
		</td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" width="230px" height="10px" nowrap>
		<select size='1' name='Taisyo_Year' id="idTaisyo_Year" style='HEIGHT: 15px; WIDTH: 55px' onclick='afGetYoubi();'>
			<option value='0'>　</option>
		<%for apintidx = cint(year(now)) - URIAGE_YEARRANGE to year(now)%>	
			<%if apintidx = year(now) then%>
			<option value='<%= apintIdx %>' selected><%=apintIdx%></option>
			<%else%>
			<option value='<%= apintIdx %>'><%=apintIdx%></option>
			<%end if%>
		<%next%>
		</select>年
		<select size='1' name='Taisyo_Month' id="idTaisyo_Month" style='HEIGHT: 15px; WIDTH: 40px' onclick='afGetYoubi();'>
			<option value='0'>　</option>
		<%for apintIdx = 1 to 12%>
			<%if apintidx = Month(now) then%>
			<option value='<% = cfZeroFmt(apintIdx,2) %>' selected><%=apintIdx%></option>
			<%else%>
			<option value='<% = cfZeroFmt(apintIdx,2) %>'><%=apintIdx%></option>
			<%end if%>
		<%next%>
		</select>月
		<select size='1' name='Taisyo_Day' id="idTaisyo_Day" style='HEIGHT: 15px; WIDTH: 40px' onclick='afGetYoubi();'>
			<option value='0'>　</option>
		<%for apintIdx = 1 to 31%>
			<%if apintidx = Day(now) then%>
			<option value='<% = cfZeroFmt(apintIdx,2) %>' selected><%=apintIdx%></option>
			<%else%>
			<option value='<% = cfZeroFmt(apintIdx,2) %>'><%=apintIdx%></option>
			<%end if%>
		<%next%>
		</select>日<font id='Youbi'></font>

		<img src="../images/calender.gif" valign="middle" class="point" width="15px" height="16px" alt="カレンダーを表示します"
		 onclick="csSetCalender('idTaisyo_Year','idTaisyo_Month','idTaisyo_Day','最終更新日',null,afGetYoubi,'<%=Cint(year(now)) - URIAGE_YEARRANGE%>','<%=year(now)%>');
		          csSetCloseCalender(asCalenderCallBackFunc);
		          asIfraSelectDisplay('none');">

		</td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" align=center>
			<INPUT type="button" value="指定なし" name=btnSearchblank style="HEIGHT: 22px; WIDTH: 90px" 
				onclick="document.frmKensaku.Taisyo_Year.value=0;
						 document.frmKensaku.Taisyo_Month.value=0;
						 document.frmKensaku.Taisyo_Day.value=0;
						 afGetYoubi();">
		</td>
	</tr>
	<!--取扱食材-->
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" height="10px" nowrap>
			<font color="white">取扱食材</font>
		</td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" height="10px" nowrap colspan="2">
			<input type="radio" value="0" name="rdoDispExpire" id="rdoDispExpire0" checked><label for="rdoDispExpire0">取扱中</label>
			<input type="radio" value="1" name="rdoDispExpire" id="rdoDispExpire1"><label for="rdoDispExpire1">全て</label>
			<input type="radio" value="2" name="rdoDispExpire" id="rdoDispExpire2"><label for="rdoDispExpire2">取扱終了</label>
		</td>
	</tr>
	<!--食材コード-->
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" height="10px" nowrap>
			<font color="white">食材コード</font>
		</td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" height="10px" nowrap colspan=2>
			<INPUT type="text" name="txtShokuzaiCD_F" style="ime-mode:disabled;HEIGHT: 18px; WIDTH: 100px;text-align:right" maxlength=13>
			～
			<INPUT type="text" name="txtShokuzaiCD_T" style="ime-mode:disabled;HEIGHT: 18px; WIDTH: 100px;text-align:right" maxlength=13>
		</td>
	</tr>
	<!--食材名-->
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" height="10px" nowrap>
			<font color="white">食材名</font>
		</td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" height="10px" nowrap colspan=2>
			＊
			<INPUT type="text" name="txtShokuzaiNM" style="HEIGHT: 18px; WIDTH: 250px;" maxlength=50>
			＊
		</td>
	</tr>
	</table>	
	</td>
	</tr>
	</table>	
		<INPUT type="hidden" name="hidKigyoCd" value=<% = aglngKigyoCd %>>
		<INPUT type="hidden" name="selKigyoList" value=<% = aglngKigyoCd %>>
		<INPUT type="hidden" name="hidUserId"  value=<% = agstrUserId %>>
		<INPUT type="hidden" name="hidPhase" value=3>
		<INPUT type="hidden" name="hidKensakuHoukou" value=0>
		<INPUT type="hidden" name="hidRcdNumber" value=0>
		<INPUT type="hidden" name="hidUpFlg" value=0>
		<INPUT type="hidden" name="hidBtnMode" value="">
		<INPUT type="hidden" name="hidTenpoKbn" value="<%=agintTenpoKbn%>">
		<INPUT type="hidden" name="hidSessionID" value="<%=agstrSessionID%>">
		<INPUT type="hidden" name="hidBtnAllFlg">
		<INPUT type="hidden" name="hidFirstFlg" value="0">
		<INPUT type="hidden" name="hidKidou" value="<%=agintKidouFlg%>">
		<input type="hidden" name="hidDate" value="<%= Format(Now,"yyyy/mm/dd") %>">
	
		<input type="hidden" name="selGyotaiCd">
		<input type="hidden" name="selTenpoCd" value="<% = aglngTenpoCd %>">
		<input type="hidden" name="selHacchu">
		<input type="hidden" name="selKoshinDate">
		<input type="hidden" name="selDaibunrui">
		<input type="hidden" name="selShiire">
	</form>
	<form name="frmGyotai" action="./iframe_gyotai.asp" method="post" target="ifraGyotai" onsubmit="return false;">
		<input type="hidden" name="selKigyoCd">
		<input type="hidden" name="hidGyotaiCd" value="0">
	</form>
	<form name="frmTenpo" action="./iframe_tenpo.asp" method="post" target="ifraTenpo" onsubmit="return false;">
		<input type="hidden" name="selKigyoCd">
		<input type="hidden" name="hifDateG_F" value="<%=agstrDateG_F%>">
		<input type="hidden" name="hidTenpoCd" value="0">
	</form>
	<form name="frmHacchubunrui" action="./iframe_hacchubunrui.asp" method="post" target="ifraHacchubunrui" onsubmit="return false;">
		<input type="hidden" name="selKigyoCd">
		<input type="hidden" name="selGyotaiCd">
		<input type="hidden" name="selTenpoCd">
		<input type="hidden" name="hidTenpoKbn" value="<%=agintTenpoKbn%>">
		<input type="hidden" name="hifDateG_F" value="<%=agstrDateG_F%>">
		<input type="hidden" name="hidGyotaiTenpoFlg" value="1">
		<input type="hidden" name="hidHacchuCd" value="0">
	</form>
	<form name="frmDaibunrui" action="./iframe_daibunrui.asp" method="post" target="ifraDaibunrui" onsubmit="return false;">
		<input type="hidden" name="selKigyoCd">
		<input type="hidden" name="hidDaibunruiCd" value="0">
	</form>
	<form name="frmShiire" action="./iframe_shiire.asp" method="post" target="ifraShiire" onsubmit="return false;">
		<input type="hidden" name="selKigyoCd">
		<input type="hidden" name="selTenpoCd">
		<input type="hidden" name="hidGyotaiTenpoFlg" value="1">
		<input type="hidden" name="hidTenpoKbn" value="<%=agintTenpoKbn%>">
		<input type="hidden" name="hidShiire" value="0">
	</form>
</body>
</html>
<%
call afInnerHTMLV()

End Sub


Function afInnerHTMLS()
'************************************************************************
'*  関数名      : Function afInnerHTMLS()
'*  版数        : 001
'*  機能概要    : 仕入先起動時innerHTML文作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2001/11/19 Ver 001 版数を001とする  by 宮城
'*       		: 2009/11/20 Rev 9.11.20 閉店非表示対応  by 池松
'*  　　　　    : Rev 11.6.28 ｲﾝﾗｲﾝﾌﾚｰﾑ化・検索ﾒｶﾞﾈ追加等 by 神田
'************************************************************************
Dim apintIdx
%>
<script Language="JavaScript">
<!--

function afInnerHTML(xFlg,xSelect)
{
	var apstrHTML = "";
	var apIndex = xSelect
	
	//xFlg=0 店舗
	//xFlg=1 業態

	if(xFlg==0){

		//店舗ﾀｲﾄﾙ、店舗検索
		apstrHTML = ""
		apstrHTML = apstrHTML + "<table width='100%' height='100%' border='0' cellspacing='0' cellpadding='0' style='cursor:pointer;'"
		apstrHTML = apstrHTML + " onclick=asWindowChk();csOpenTenpoOnlySubWinS('ifraTenpo.frmDbr.selTenpo',frmKensaku.selKigyoList.value,'<%=agstrDateG_F%>','asChgIfraSelectTenpo()','');>"
		apstrHTML = apstrHTML + "<tr><td align='left' nowrap><font color=white>店舗名</font></td>"
		apstrHTML = apstrHTML + "	 <td align='right'><img src='../images/megane.gif' width='17px' height='17px'></td>"
		apstrHTML = apstrHTML + "</tr>"
		apstrHTML = apstrHTML + "</table>"
		idTitleMeisyo.innerHTML = apstrHTML;
		idTitleTd.bgColor = "<%= MASTER_TABLE_TITLE_SEARCH %>"

		//店舗ｾﾚｸﾄﾎﾞｯｸｽ
		apstrHTML = ""
		apstrHTML = apstrHTML + "<td nowrap bgcolor='<% = MASTER_TABLE_FIELD %>' height='20px' colspan=2>";
		apstrHTML =	apstrHTML + "<iframe src='./iframe_tenpo.asp' name='ifraTenpo' style='height:20px;width:100%;' scrolling='no' frameborder='0' align='top'>";
		apstrHTML =	apstrHTML + "</iframe></td>";
		idMeisyo.innerHTML = apstrHTML;

	} else {
		//業態ﾀｲﾄﾙ
		apstrHTML = "<font color=white>業態名</font>"
		idTitleMeisyo.innerHTML = apstrHTML;
		idTitleTd.bgColor = "<% = MASTER_TABLE_TITLE %>"

		//業態ｾﾚｸﾄﾎﾞｯｸｽ
		apstrHTML = ""
		apstrHTML = apstrHTML + "<td nowrap bgcolor='<% = MASTER_TABLE_FIELD %>' height='20px' colspan='2'>";
		apstrHTML =	apstrHTML + "<iframe src='./iframe_gyotai.asp' name='ifraGyotai' style='height:20px;width:100%;' scrolling='no' frameborder='0' align='top'>";
		apstrHTML =	apstrHTML + "</iframe></td>";
		idMeisyo.innerHTML = apstrHTML;
	}
}
-->
</script>
<%
End Function

Function afInnerHTMLV()
'************************************************************************
'*  関数名      : Function afInnerHTMLV()
'*  版数        : 001
'*  機能概要    : 企業側起動時innerHTML文作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2001/11/17 Ver 001 版数を001とする  by 宮城
'*  更新履歴    : Rev 11.6.28 ｲﾝﾗｲﾝﾌﾚｰﾑ化・検索ﾒｶﾞﾈ追加等 by 神田
'************************************************************************
Dim apintIdx
%>
<script Language="JavaScript">
<!--
function afInnerHTML(xFlg)
{
	var apstrHTML = "";
	//xFlg=0 店舗
	//xFlg=1 業態
	
	if(xFlg==0){

		//店舗ﾀｲﾄﾙ、店舗検索
		apstrHTML = ""
		apstrHTML = apstrHTML + "<table width='100%' height='100%' border='0' cellspacing='0' cellpadding='0' style='cursor:pointer;'"
		apstrHTML = apstrHTML + " onclick=asWindowChk();csOpenTenpoOnlySubWinS('ifraTenpo.frmDbr.selTenpo','<%=aglngKigyoCd%>','<%=agstrDateG_F%>','asChgIfraSelectTenpo()','');>"
		apstrHTML = apstrHTML + "<tr><td align='left' nowrap><font color=white>店舗名</font></td>"
		apstrHTML = apstrHTML + "	 <td align='right'><img src='../images/megane.gif' width='17px' height='17px'></td>"
		apstrHTML = apstrHTML + "</tr>"
		apstrHTML = apstrHTML + "</table>"
		idTitleMeisyo.innerHTML = apstrHTML;
		idTitleTd.bgColor = "<%= MASTER_TABLE_TITLE_SEARCH %>"

		//店舗ｾﾚｸﾄﾎﾞｯｸｽ
		apstrHTML = ""
		apstrHTML = apstrHTML + "<td nowrap bgcolor='<% = MASTER_TABLE_FIELD %>' height='20px' colspan=2>";
		apstrHTML =	apstrHTML + "<iframe src='./iframe_tenpo.asp' name='ifraTenpo' style='height:20px;width:100%;' scrolling='no' frameborder='0' align='top'>";
		apstrHTML =	apstrHTML + "</iframe></td>";
		idMeisyo.innerHTML = apstrHTML;

		//仕入先ﾀｲﾄﾙ、仕入先検索
		apstrHTML = ""
		apstrHTML = apstrHTML + "<table width='100%' height='100%' border='0' cellspacing='0' cellpadding='0' style='cursor:pointer;'"
		apstrHTML = apstrHTML + " onclick=asWindowChk();csOpenSiireSubWin('ifraShiire.frmDbr.selShiiresaki',document.ifraTenpo.frmDbr.selTenpo.value);>"
		apstrHTML = apstrHTML + "<tr><td align='left' nowrap><font color='white'>仕入先名</font></td>"
		apstrHTML = apstrHTML + "	 <td align='right'><img src='../images/megane.gif' width='17px' height='17px'></td>"
		apstrHTML = apstrHTML + "</tr>"
		apstrHTML = apstrHTML + "</table>"
		idShiireKensaku.innerHTML = apstrHTML;

	} else {
		//業態ﾀｲﾄﾙ
		apstrHTML = "<font color=white>業態名</font>"
		idTitleMeisyo.innerHTML = apstrHTML;
		idTitleTd.bgColor = "<% = MASTER_TABLE_TITLE %>"

		//業態ｾﾚｸﾄﾎﾞｯｸｽ
		apstrHTML = ""
		apstrHTML = apstrHTML + "<td nowrap bgcolor='<% = MASTER_TABLE_FIELD %>' height='20px' colspan='2'>";
		apstrHTML =	apstrHTML + "<iframe src='./iframe_gyotai.asp' name='ifraGyotai' style='height:20px;width:100%;' scrolling='no' frameborder='0' align='top'>";
		apstrHTML =	apstrHTML + "</iframe></td>";
		idMeisyo.innerHTML = apstrHTML;

		//仕入先ﾀｲﾄﾙ・ｾﾚｸﾄﾎﾞｯｸｽ
		apstrHTML = ""
		apstrHTML = apstrHTML + "<table width='100%' height='100%' border='0' cellspacing='0' cellpadding='0' style='cursor:pointer;'"
		apstrHTML = apstrHTML + " onclick=asWindowChk();csOpenSiireSubWin('ifraShiire.frmDbr.selDummyShiiresaki','');>"
		apstrHTML = apstrHTML + "<tr><td align='left' nowrap><font color='white'>仕入先名</font></td>"
		apstrHTML = apstrHTML + "	 <td align='right'><img src='../images/megane.gif' width='17px' height='17px'></td>"
		apstrHTML = apstrHTML + "</tr>"
		apstrHTML = apstrHTML + "</table>"
		idShiireKensaku.innerHTML = apstrHTML;
	}
}
-->
</script>
<%
End Function


Sub asErrorHTML()
'************************************************************************
'*  関数名      : Sub asErrorHTML()
'*  版数        : 001
'*  機能概要    : エラーHTML文作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2001/01/17 Ver 001 版数を001とする  by 大谷
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "error.asp?errorCd=<% = agintError %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
End Sub
%>


<%
function afGetHiduke()
'************************************************************************
'*  関数名　　: function afGetHiduke() 
'*  版数　　　: 001
'*  機能概要　: 決算日取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/11/20 Rev.9.11.20 新規作成 by 池松
'************************************************************************
	Dim apstrSql				'SQL文字列
	Dim apintKensu				'件数
	Dim apstrData()				'決算ﾃﾞｰﾀ
	Dim xintGetudoFlg
	Dim xstrKessanM
	Dim xstrKessanD
	Dim xstrGetudo
	Dim xstrSysDate
	Dim xstrDateG_T
	
	Dim xlngKigyoCd
	
	if Session("wk_ComType") = 2 then
		'仕入先起動時、抽出条件は選択した企業CD
		if Request("selKigyoList") = "" then
			'初回起動時、対象企業リストの一番上を選択。
			xlngKigyoCd = agstrKigyoDataTbl(0,0)
		else
			xlngKigyoCd = Request("selKigyoList")
		end if
	else
		'企業起動時、抽出条件はログイン企業CD
		xlngKigyoCd = aglngKigyoCd
	end if
	
	
	'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
	xstrSysDate=left(cfSetDatetime(),10)
	'決算月・決算日を抽出
	apstrSql = " SELECT 決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ FROM M_企業" & _
			   " WHERE 企業CD=" & xlngKigyoCd

	Select Case cfMkArraySearchData(apstrSql,apintKensu,apstrData,false)
	case SQL_NG
	'ｴﾗｰ
		agintError = SQL_NG
		call csOutputLogTxt(err.number, "afGetHiduke(kensaku.asp):" & err.Description & "【SQL】" & apstrSql, "Error","gmf260")
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		agintError = 1
		exit function
	case SQL_SUCCESS
	end select

	'月度ﾌﾗｸﾞ
	xintGetudoFlg = apstrData(3,0)
	
	'月・日の累計期間を算出するときに比較する
	xstrKessanM = right("00" & clng(apstrData(0,0)),2)
	xstrKessanD = right("00" & clng(apstrData(1,0)),2)
	
	'月度を検索
	call csGetGetudo(format(xstrSysDate,"yyyy/mm/dd"),xstrKessanD,xintGetudoFlg,xstrGetudo)
	call csGetGetudoDate(xstrGetudo,xstrKessanD,xintGetudoFlg,agstrDateG_F,xstrDateG_T)

	afGetHiduke = true

End function
%>