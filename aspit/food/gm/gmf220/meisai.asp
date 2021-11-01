<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 明細画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/03/12 Ver 001 版数を001とする  by 林田
'*              : Rev 21.10.29 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3-4のみ by 吉村
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************	

	Const DATA_UPD=1
	Const DATA_DEL=2
	Const DATA_INS_INS=3
	Const DATA_INS_UPD=4

	Dim agstrSql					'Sql文字列
	Dim agintIndx 					'カウンタ
	Dim agintFlg 					'登録・変更・削除フラグ
	Dim agstrTblData()				'検索結果データ
	Dim agstrSyokuzaiData()			'検索結果データ→食材マスタ(データ存在時の名称格納用)
	Dim agstrDaiBunruiData()		'検索結果データ→大分類マスタ
	Dim agstrTyuBunruiData()		'検索結果データ→中分類マスタ
	Dim agstrHaisouBumonData()		'検索結果データ→配送部門マスタ
	Dim agstrTaniData()				'検索結果データ→単位マスタ
	Dim agstrTanabanData()			'検索結果データ→棚番マスタ
	Dim agstrSiiresakiData()		'検索結果データ→企業仕入先マスタ
	Dim agstrGyosyaData()			'検索結果データ→業者食材マスタ
	Dim agstrHanseihinData()		'半製品区分
	Dim agstrSiireData()			'仕入区分
	Dim agstrKeihiData()			'経費区分
	Dim agblnResultFlg				'検索結果
	Dim agintSyokuzaiCd				'選択食材コード
	Dim aglngKigyoCd				'対象企業コード
	Dim agintPhase					'フェーズ
	Dim agstrMsg					'メッセージ変数
	Dim agstrKyuTblData()			'旧データ格納用
	Dim agstrSinTblData()			'新データ格納用
	Dim aglngKyuSiireCd 			'旧仕入先コード
	Dim aglngKyuSyokuzaiCd			'旧業者食材コード
	Dim aglngSinSiireCd 			'新仕入先コード
	Dim aglngSinSyokuzaiCd			'新業者食材コード
	Dim aglngTotalData				'大分類総件数
	Dim agstrZeiKbnTbl(1,2)			'消費税区分名称

	Dim agstrSinKaishi				'新仕入先開始日
	Dim	agstrSinKaishiY				'新仕入先開始日Y
	Dim agstrSinKaishiM				'新仕入先開始日M
	Dim	agstrSinKaishiD				'新仕入開始日D
	Dim agstrSyokuzaiNM				'食材名称
	Dim agstrSyokuzaiKana			'食材名称カナ
	Dim aglngDaibunruiCd			'大分類コード
	Dim aglngTyubunruiCd			'中分類コード
	Dim aglngHaisobumonCd			'配送部門コード
	Dim aglngTanniCd				'単位コード
	Dim aglngBairitu				'調理倍率
	Dim aglngHaiki					'廃棄率
	Dim agintSiireKBN				'仕入区分
	Dim agintKeihiKBN				'経費区分
	Dim aglngTanabanCd				'棚番コード
	Dim agstrGGyosyaNM				'業者企業食材名称現状
	Dim	agstrHGyosyaNM				'業者企業食材名称変更後

	Dim	agstrProgID					'プログラムID
	Dim agstrYuzaID					'ユーザーID

	Dim aglngKHHBaika				'本部売価企業
	Dim aglngGHHBaika				'本部売価業者
	Dim aglngKHHSinBaika			'本部新売価企業
	Dim aglngGHHSinBaika			'本部新売価業者
	Dim aglngKHTBaika				'店舗売価企業
	Dim aglngGHTBaika				'店舗売価業者
	Dim aglngKHTSinBaika			'店舗新売価企業
	Dim aglngGHTSinBaika			'店舗新売価業者
	Dim aglngKHHZBaika				'前回本部売価
	Dim aglngGHHZBaika				'前回本部売価業者
	Dim aglngKHHZSinBaika			'前回本部新売価企業
	Dim aglngGHHZSinBaika			'前回本部新売価業者
	Dim aglngKHTZBaika				'店舗前売価企業
	Dim aglngGHTZBaika				'店舗前売価業者
	Dim aglngKHTZSinBaika			'前回店舗新売価企業
	Dim aglngGHTZSinBaika			'前回店舗新売価業者
	Dim aglngHIrisu					'変更後入数
	Dim agintSyokutiKbn
	Dim agintNewSyokutiKbn
	Dim agintKOSoubahinKbn
	Dim agintKNSoubahinKbn
	Dim agintGOSoubahinKbn
	Dim agintGNSoubahinKbn
	
	Dim aglngID						'食材ID(GMF420から渡ってきたときのみ)

	Dim aglngKyuID		 			'旧食材ID
	Dim aglngSinID		 			'新食材ID

	Dim aglngZaiko		 			'在庫単位
	Dim aglngHattyu		 			'発注単位
	Dim aglngHonbuIrisu	 			'本部入数
	Dim aglngHurikae	 			'振替単価

	Dim agstrGKaishi				'新単価開始日現状
	Dim agstrGKaishiY				'新単価開始日現状Y
	Dim agstrGKaishiM				'新単価開始日現状M
	Dim agstrGKaishiD				'新単価開始日現状D
	Dim agstrHKaishi				'新単価開始日変更後
	Dim agstrHKaishiY				'新単価開始日変更後Y
	Dim agstrHKaishiM				'新単価開始日変更後M
	Dim agstrHKaishiD				'新単価開始日変更後D

	Dim aglngKGHBaika				'本部売価企業現状
	Dim aglngKGHSinBaika			'本部新売価企業現状
	Dim aglngKGTBaika				'店舗売価企業現状
	Dim aglngKGTSinBaika			'店舗新売価企業現状

	Dim aglngKGTani					'単価単位(現状)
	Dim aglngKGIrisu				'発注入数(現状)
	Dim aglngKGHTani				'発注単位(現状)
	Dim aglngKGZeiKbn				'消費税区分(現状)
	Dim aglngKHTani					'単価単位(変更後)
	Dim aglngKHIrisu				'発注入数(変更後)
	Dim aglngKHHTani				'発注単位(変更後)
	Dim aglngKHZeiKbn				'消費税区分(変更後)
	
	Const COL_K_SINTANKAKAISI = 0
	Const COL_G_SINTANKAKAISI = 1
	Const COL_K_HTANKA = 2
	Const COL_G_HTANKA = 3
	Const COL_K_NHTANKA = 4
	Const COL_G_NHTANKA = 5
	Const COL_K_TTANKA = 6
	Const COL_G_TTANKA = 7
	Const COL_K_NTTANKA = 8
	Const COL_G_NTTANKA = 9
	Const COL_K_ZSINTANKAKAISI = 10
	Const COL_G_ZSINTANKAKAISI = 11
	Const COL_K_ZHTANKA = 12
	Const COL_G_ZHTANKA = 13
	Const COL_K_ZNHTANKA = 14
	Const COL_G_ZNHTANKA = 15
	Const COL_K_ZTTANKA = 16
	Const COL_G_ZTTANKA = 17
	Const COL_K_ZNTTANKA = 18
	Const COL_G_ZNTTANKA = 19
	Const COL_K_TANKATANI = 20
	Const COL_K_HATTYUTANI = 21
	Const COL_K_HATTYUIRISU = 22
	Const COL_K_ZEIKBN = 23
	Const COL_G_SYOKUZAICD = 24
	Const COL_G_SYOKUZAINM = 25
	Const COL_G_RYAKUSYO = 26
	Const COL_SYOKUTI = 27
	Const COL_G_SOUBAKBN = 28
	Const COL_K_SOUBA = 29
	Const COL_G_TANKATANI = 30
	Const COL_G_HATTYUTANI = 31
	Const COL_G_HATTYUIRISU = 32
	Const COL_G_ZEIKBN = 33
	Const COL_G_KSYOKUZAINM = 34
	Const COL_G_KSYOKUZAIKANANM = 35
	Const COL_G_DAIBUNRUINM = 36
	Const COL_G_CHUBUNRUINM = 37
	Const COL_G_DAIBUNRUICD = 38
	Const COL_G_CHUBUNRUICD = 39
	Const COL_LAST = 39

%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るﾎﾞﾀﾝの無効化
history.forward(); 

<%

	call csFuncIsBlank
	call csFuncToHankaku
	call csFuncChkLength
	call csFuncChkSQL
	call csFuncChkZenkaku
	call csFuncIsNumeric2
	call asFuncDateChk

%>

/*********検索実行後のコマンド画面の変更処理(検索データ有り)*************/
function CommandRedrawOK(aplngKigyo,aplngGyotai,aplngHyojiKensu,apstrProgID,apstrTankaFlg)
{
	if (apstrProgID=='GMF430'){
		parent.fraCommand.location.href="../gmf430/command.asp?hidCommandPhase=2&hdnKigyoCD=" + aplngKigyo + 
																	 "&hdnSyokuzaiCD=" + aplngGyotai + 
																	 "&selHyoujiList=" + aplngHyojiKensu + 
																	 "&hdnTankaFlg=" + apstrTankaFlg;
	}else if (apstrProgID=='GMF480'){
		parent.fraCommand.location.href="../gmf480/command_input.asp?hidProcFlg=0&hidKigyoCd=" + aplngKigyo + 
																	 "&hidSyokuzaiCd=" + aplngGyotai;
	}else {
		parent.fraCommand.location.href="command.asp?hidCommandPhase=1&hdnKigyoCD=" + aplngKigyo + 
																	 "&hdnSyokuzaiCD=" + aplngGyotai + 
																	 "&selHyoujiList=" + aplngHyojiKensu;
	}
}

/*********検索実行後のコマンド画面の変更処理(検索データ無し)*************/
function CommandRedrawNone(aplngHyojiKensu,apstrProgID,apstrTankaFlg)
{
	if (apstrProgID=='GMF220'){
		parent.fraCommand.location.href="command.asp?hidCommandPhase=2&selHyoujiList=" + aplngHyojiKensu;
	}else if (apstrProgID=='GMF480'){
		parent.fraCommand.location.href="../gmf480/command_input.asp?hidProcFlg=0&hidCommandPhase=1";
	}else{
		parent.fraCommand.location.href="../gmf430/command.asp?hidCommandPhase=1&selHyoujiList=" + aplngHyojiKensu + "&hdnTankaFlg=" + apstrTankaFlg;
	}
}

function afSubmit(apstrAsp) {
/**********************************************************'
'*  関数名　　: fsubmit()
'*  更新履歴　: 2000/10/17
'**********************************************************/
		document.frmKakunin.action = apstrAsp;
		document.frmKakunin.submit();
}

function afDataSet(apintTuikaFlg)
/************************************************************************
'*  関数名　　: afDataSet
'*  版数　　　: 001
'*  機能概要　: 次画面データセット
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/14 Ver 001 版数を001とする  by 林田
'************************************************************************/
{

var apstrYear;
var apstrMonth;
var apstrDay;
var apintDaibunrui    = document.frmKakunin.selDaibunrui.selectedIndex;
var apintTyubunrui    = document.frmKakunin.selTyubunrui.selectedIndex;
var apintHaisoBumon   = document.frmKakunin.selHaisoBumon.selectedIndex;
var apintTani         = document.frmKakunin.selTani.selectedIndex;
var apintTanaban      = document.frmKakunin.selTanaban.selectedIndex;

var apintZaiko;
var apintHattyu;

	document.frmKakunin.hdnDaibunruiNM.value  =
		document.frmKakunin.elements['selDaibunrui'][apintDaibunrui].text;
	document.frmKakunin.hdnTyubunruiNM.value  =
		document.frmKakunin.elements['selTyubunrui'][apintTyubunrui].text;
	document.frmKakunin.hdnHaisoBumonNM.value = 
		document.frmKakunin.elements['selHaisoBumon'][apintHaisoBumon].text;
	document.frmKakunin.hdnTanniNM.value      = 
		document.frmKakunin.elements['selTani'][apintTani].text;
	document.frmKakunin.hdnTanabanNM.value    = 
		document.frmKakunin.elements['selTanaban'][apintTanaban].text;
	
	//配送部門が選択されているときのみ次画面に表示する
	if (document.frmKakunin.selHaisoBumon.value!='0'){

		apintZaiko    = document.frmKakunin.selZaiko.selectedIndex;
		apintHattyu   = document.frmKakunin.selHattyu.selectedIndex;

		document.frmKakunin.hdnZaikoNM.value    = 
			document.frmKakunin.elements['selZaiko'][apintZaiko].text;
		document.frmKakunin.hdnHattyuNM.value    = 
			document.frmKakunin.elements['selHattyu'][apintHattyu].text;
	}

	if (apintTuikaFlg=='4'){
		document.frmKakunin.hdnKHTanka.value = frmKakunin.selKHTanka[document.frmKakunin.selKHTanka.selectedIndex].text;
		document.frmKakunin.hdnKHHattyu.value = frmKakunin.selKHHattyu[document.frmKakunin.selKHHattyu.selectedIndex].text;
		document.frmKakunin.hdnKHSyohizei.value = frmKakunin.selKHSyohizei[document.frmKakunin.selKHSyohizei.selectedIndex].text;
		document.frmKakunin.hdnKGTanka.value = idRoopKGSpace[0].innerText;
		document.frmKakunin.hdnKGHattyu.value = idRoopKGSpace[1].innerText;
		document.frmKakunin.hdnKGSyohizei.value = idRoopKGSpace[2].innerText;
	}else{

		document.frmKakunin.hdnKGTanka.value = frmKakunin.selKGTanka[document.frmKakunin.selKGTanka.selectedIndex].text;
		document.frmKakunin.hdnKGHattyu.value = frmKakunin.selKGHattyu[document.frmKakunin.selKGHattyu.selectedIndex].text;
		document.frmKakunin.hdnKGSyohizei.value = frmKakunin.selKGSyohizei[document.frmKakunin.selKGSyohizei.selectedIndex].text;
		if (apintTuikaFlg!='3'){
			if (document.frmKakunin.selSinSiiresaki.selectedIndex!='0'){
				document.frmKakunin.hdnKHTanka.value = frmKakunin.selKHTanka[document.frmKakunin.selKHTanka.selectedIndex].text;
				document.frmKakunin.hdnKHHattyu.value = frmKakunin.selKHHattyu[document.frmKakunin.selKHHattyu.selectedIndex].text;
				document.frmKakunin.hdnKHSyohizei.value = frmKakunin.selKHSyohizei[document.frmKakunin.selKHSyohizei.selectedIndex].text;
			}
			else{
				document.frmKakunin.hdnKHTanka.value = '　'
				document.frmKakunin.hdnKHHattyu.value = '　'
				document.frmKakunin.hdnKHSyohizei.value = '　'
				document.frmKakunin.txtKHIrisu.value = '0.00'
				document.frmKakunin.selKHTanka.value = 0
				document.frmKakunin.selKHHattyu.value = 0
				document.frmKakunin.selKHSyohizei.value = 0}}
		else{
			document.frmKakunin.hdnKHTanka.value = '　'
			document.frmKakunin.hdnKHHattyu.value = '　'
			document.frmKakunin.hdnKHSyohizei.value = '　'
			document.frmKakunin.txtKHIrisu.value = '0.00'
			document.frmKakunin.selKHTanka.value = 0
			document.frmKakunin.selKHHattyu.value = 0
			document.frmKakunin.selKHSyohizei.value = 0
		}}

	return true;
}

//文字チェック
function afChkStrBlk(apCtlNm,agstrMsg,aglngKeta,apblnBlk,apblnNum,apblnZen)
{
	if (apblnNum==true){csFuncToHankaku(apCtlNm);};						//全角⇒半角
	csFuncChkSQL(apCtlNm);												//シングルクォーテーション削除
	if (apblnBlk==null || apblnBlk==true){
		if (csFuncIsBlank(apCtlNm,agstrMsg)==false){return false};}		//ブランクチェック
	if (csFuncChkLength(apCtlNm,aglngKeta)==false){return false};		//桁数チェック
	if (apblnZen==true){
		if (csFuncChkZenkaku(apCtlNm)==false){return false};			//全角チェック
		}
}

//数値チェック
function afChkNumber(apCtlNm,aglngKeta,apNumSeisu,apNumSyosu)
{
	if (apCtlNm.value.charAt(0)=="-") {
		alert("正しい数値を入力してください");

		//ロックされていない場合のみセットフォーカス
		if(apCtlNm.disabled == false){
			apCtlNm.focus();
		}
		return false;
	}

	//カンマが入っている場合は取り除く
	while(apCtlNm.value.search("[,]")!=-1){
		apCtlNm.value=apCtlNm.value.replace(",", "").replace(",", "");
	}

	csFuncToHankaku(apCtlNm);											//全角⇒半角
	if (csFuncIsNumeric2(apCtlNm,apNumSeisu,apNumSyosu)==false){return false};					//数値チェック
	if (csFuncChkLength(apCtlNm,aglngKeta)==false){return false};		//桁数チェック

}


function afChkKakunin(apintIndex)
/************************************************************************
'*  関数名　　: afChkKakunin
'*  版数　　　: 002
'*  機能概要　: データチェック
'*  引数　　　: apintIndex(IN):1→登録,2→変更
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/14 Ver 001 版数を001とする  by 林田
'*　　　　　　: 2001/03/29 Ver 002 
'*					調理倍率が選択なし以外のときは調理倍率が
'*					0のとき警告メッセージを出力する	by 林田
'************************************************************************/
{
	var apstrYear;
	var apstrMonth;
	var apstrDay;
	var aplngTani;
	var apblnFlg;

	//食材名称チェック
	if (afChkStrBlk(frmKakunin.txtSyokuzaiNM,'企業食材名称',50)==false){return false};					//食材名称チェック
	//食材ｶﾅ名称チェック
	if (afChkStrBlk(frmKakunin.txtSyokuzaiKanaNM,'企業食材ｶﾅ名称',30,null,true,true)==false){return false};				//食材ｶﾅ略称チェック
	//調理倍率チェック
	if (afChkNumber(frmKakunin.txtBairitu,10,6,3)==false){
		return false;
	}	
	//廃棄率チェック
	if (afChkNumber(frmKakunin.txtHaiki,4,2,1)==false){
		return false;
	}	

	//配送部門が選択されているときのみチェックする
	if (document.frmKakunin.selHaisoBumon.value!='0'){
		//本部入数チェック
		if (afChkNumber(frmKakunin.txtIrisu,10,6,3)==false){
			return false;
		}	
		//振替単価チェック
		if (afChkNumber(frmKakunin.txtHurikae,11,8,2)==false){
			return false;
		}	
	}

	
	//業者食材が表示されていないとエラー
	if ((document.frmKakunin.hdnGGyosyaCD.value!="　")&&(document.frmKakunin.hdnGGyosyaCD.value!="")&&(document.frmKakunin.hdnGGyosyaCD.value!=0)){
	}else{
		alert("業者食材コードを選択してください");
		document.frmKakunin.selKyuSiiresaki.focus();
		return false;
	}	

	//GMF420の新規登録以外からきたときで、登録モード以外チェックする
	apblnFlg=false;
	if (apintIndex=='4'){
		apblnFlg=true;
	}else{
		if (apintIndex!='3'){
			if (document.frmKakunin.selSinSiiresaki.selectedIndex!='0'){
				apblnFlg=true;
			}
		}
	}
	
	//新仕入先開始日
	if (apintIndex!='3'){
		if (asFuncDateChk(document.frmKakunin.selSinSiireKaishiY,
							document.frmKakunin.selSinSiireKaishiM,
							document.frmKakunin.selSinSiireKaishiD,
							document.frmKakunin.hdnSinSiireYMD,'1',apintIndex)==false){
			return false;
		}
	}
		
	//GMF420の新規登録以外からきて、更新モード以外チェックする
	//新単価開始日現状
	if (apintIndex!='4'){
		if (asFuncDateChk(document.frmKakunin.selGSinTankaKaishiY,
							document.frmKakunin.selGSinTankaKaishiM,
							document.frmKakunin.selGSinTankaKaishiD,
							document.frmKakunin.hdnGKSinTanka,'2',apintIndex)==false){
			return false;
		}
		//本部売価チェック
		if (afChkNumber(frmKakunin.txtGHonbuBaika,11,8,2)==false){return false;}	
		//本部新売価チェック
		if (afChkNumber(frmKakunin.txtGHonbuSinBaika,11,8,2)==false){return false;}	
		//店舗売価チェック
		if (afChkNumber(frmKakunin.txtGTenpoBaika,11,8,2)==false){return false;}	
		//店舗新売価チェック
		if (afChkNumber(frmKakunin.txtGTenpoSinBaika,11,8,2)==false){return false;}	

		if (afChkSoubahin(frmKakunin.txtGHonbuBaika,frmKakunin.hdnGSyokuti,frmKakunin.hdnKOSoubahin)==false){return false};
		if (afChkSoubahin2(frmKakunin.txtGTenpoBaika,frmKakunin.hdnGSyokuti)==false){return false};
		if (frmKakunin.hdnGKSinTanka.value != "9999/99/99"){
			if (afChkSoubahin(frmKakunin.txtGHonbuSinBaika,frmKakunin.hdnGSyokuti,frmKakunin.hdnKOSoubahin)==false){return false};
			if (afChkSoubahin2(frmKakunin.txtGTenpoSinBaika,frmKakunin.hdnGSyokuti)==false){return false};
			}
		else{
			frmKakunin.txtGHonbuSinBaika.value="0.00";
			frmKakunin.txtGTenpoSinBaika.value="0.00";}
		if (afChkNumber(frmKakunin.txtKGIrisu,10,6,3)==false){return false;}	
		if (frmKakunin.txtKGIrisu.value<=0){
			alert("発注入数は0以上の数値を入れてください")	
			frmKakunin.txtKGIrisu.focus();
			return false;}
				
		//値セット
		document.frmKakunin.hdnKGHBaika.value = frmKakunin.txtGHonbuBaika.value;
		document.frmKakunin.hdnKGHSinBaika.value = frmKakunin.txtGHonbuSinBaika.value;
		document.frmKakunin.hdnKGTBaika.value = frmKakunin.txtGTenpoBaika.value;
		document.frmKakunin.hdnKGTSinBaika.value = frmKakunin.txtGTenpoSinBaika.value;

	}	
	
	//GMF420の新規登録以外からきたときで、登録モード以外チェックする
	//新単価開始日変更後
	if (apblnFlg==true){
		if (asFuncDateChk(document.frmKakunin.selHSinTankaKaishiY,
							document.frmKakunin.selHSinTankaKaishiM,
							document.frmKakunin.selHSinTankaKaishiD,
							document.frmKakunin.hdnHKSinTanka,'3',apintIndex)==false){
			return false;
		}
		//本部売価チェック
		if (afChkNumber(frmKakunin.txtHHonbuBaika,11,8,2)==false){return false;}	
		//本部新売価チェック
		if (afChkNumber(frmKakunin.txtHHonbuSinBaika,11,8,2)==false){return false;}	
		//店舗売価チェック
		if (afChkNumber(frmKakunin.txtHTenpoBaika,11,8,2)==false){return false;}	
		//店舗新売価チェック
		if (afChkNumber(frmKakunin.txtHTenpoSinBaika,11,8,2)==false){return false;}	

		if (afChkSoubahin(frmKakunin.txtHHonbuBaika,frmKakunin.hdnHSyokuti,frmKakunin.hdnKNSoubahin)==false){return false};
		if (afChkSoubahin2(frmKakunin.txtHTenpoBaika,frmKakunin.hdnHSyokuti)==false){return false};
		if (frmKakunin.hdnHKSinTanka.value != "9999/99/99"){
			if (afChkSoubahin(frmKakunin.txtHHonbuSinBaika,frmKakunin.hdnHSyokuti,frmKakunin.hdnKNSoubahin)==false){return false};
			if (afChkSoubahin2(frmKakunin.txtHTenpoSinBaika,frmKakunin.hdnHSyokuti)==false){return false};
			}
		else{
			frmKakunin.txtHHonbuSinBaika.value="0.00";
			frmKakunin.txtHTenpoSinBaika.value="0.00";}

		//値セット
		document.frmKakunin.hdnKHHBaika.value = frmKakunin.txtHHonbuBaika.value;
		document.frmKakunin.hdnKHHSinBaika.value = frmKakunin.txtHHonbuSinBaika.value;
		document.frmKakunin.hdnKHTBaika.value = frmKakunin.txtHTenpoBaika.value;
		document.frmKakunin.hdnKHTSinBaika.value = frmKakunin.txtHTenpoSinBaika.value;
		
		if (afChkNumber(frmKakunin.txtKHIrisu,10,6,3)==false){return false;}
		if (frmKakunin.txtKHIrisu.value<=0){
			alert("発注入数は0以上の数値を入れてください")	
			frmKakunin.txtKHIrisu.focus();
			return false;}
	}else{
		//値セット
		document.frmKakunin.hdnKHHBaika.value = '0.00';
		document.frmKakunin.hdnKHHSinBaika.value ='0.00';
		document.frmKakunin.hdnKHTBaika.value = '0.00';
		document.frmKakunin.hdnKHTSinBaika.value = '0.00';

	}

	//調理単位が選択なし以外のときで調理倍率が0のとき警告メッセージ
	if (document.frmKakunin.txtBairitu.value==""){
				
		document.frmKakunin.txtBairitu.value="0.000";
	}

	if (document.frmKakunin.selTani.value!="0"&&eval(document.frmKakunin.txtBairitu.value)==0){
		if (confirm("調理倍率が入力されていませんがよろしいですか？")==false){
			document.frmKakunin.txtBairitu.focus();
			return false;
		}	
	}

	return true;
}
function afChkSoubahin(xCtl,xCtl2,xCtl3)
{
	if (xCtl2.value==1){
		if (xCtl.value!=0){
			alert("諸口は単価=0を設定してください")
			xCtl.focus();
			return false;}}
	else{
		if (xCtl.value==0 && xCtl3.value!=2){
			alert("単価を設定してください")
			xCtl.focus();
			return false;}}		
	return true;
}

function afChkSoubahin2(xCtl,xCtl2)
{		
	if (xCtl2.value==1){
		if (xCtl.value!=0){
			alert("諸口は店舗単価=0を設定してください")
			xCtl.focus();
			return false;}}
	else{
	if (xCtl.value==0){
		alert("店舗単価を設定してください")
		xCtl.focus();
		return false;}}
	return true;
}

function afSyokuzaiSet(aplngSiiresaki,aplngCode,aplngNM,
					   apstrKKaishiD,apstrGKaishiD,
					   apstrKKHonbuB,apstrGKHonbuB,apstrKSHonbuB,apstrGSHonbuB,
					   apstrKKTenpoB,apstrGKTenpoB,apstrKSTenpoB,apstrGSTenpoB,
					   apstrZKKaishiD,apstrZGKaishiD,
					   apstrZKKHonbuB,apstrZGKHonbuB,apstrZKSHonbuB,apstrZGSHonbuB,
					   apstrZKKTenpoB,apstrZGKTenpoB,apstrZKSTenpoB,apstrZGSTenpoB,
					   apstrTanka,apstrHattyu,apstrIrisu,apstrSyohizei,apstrShiiresaki,
					   aplngID,apintFlg,apintTuikaFlg,apstrSyokuti,apstrSoubahin,apstrGSoubahin,
					   apstrKTanka,apstrKHattyu,apstrKIrisu,apstrKSyohizei,
					   apstrKSyokuzaiNm,apstrKSyokuzaiKanaNm,
					   apstrDaibunruiNm,aplngDaibunruiCd,
					   apstrChubunruiNm,aplngChubunruiCd)
//******************************************************************************************************
//*　関数名　　:afSyokuzaiSet
//*  版数　　　: 001
//*  機能概要　: 食材データセット
//*  引数　　　: aplngSiiresaki(IN)仕入先コード aplngCode(IN)食材コード
//*　　　　　　: aplngNM(IN)食材名称
//*　　　　　　: apstrKKaishiD(IN)新単価開始日現状企業　　apstrGKaishiD(IN)新単価開始日現状業者
//*　　　　　　: apstrKKHonbuB(IN)本部売価現状企業　　　　apstrGKHonbuB(IN)本部売価現状業者
//*　　　　　　: apstrKSHonbuB(IN)本部新売価現状企業　　　apstrGSHonbuB(IN)本部新売価現状業者
//*　　　　　　: apstrKKTenpoB(IN)店舗売価現状企業　　　　apstrGKTenpoB(IN)店舗売価現状業者
//*　　　　　　: apstrKSTenpoB(IN)店舗新売価現状企業　　　apstrGSTenpoB(IN)店舗新売価現状業者
//*　　　　　　: apstrZKKaishiD(IN)前回新単価開始日企業 　apstrZGKaishiD(IN)前回新単価開始日業者
//*　　　　　　: apstrZKKHonbuB(IN)前回本部売価現状企業 　apstrZGKHonbuB(IN)前回本部売価現状業者
//*　　　　　　: apstrZKSHonbuB(IN)前回本部新売価現状企業 apstrZGSHonbuB(IN)前回本部新売価現状業者
//*　　　　　　: apstrZKKTenpoB(IN)前回店舗売価現状企業　 apstrZGKTenpoB(IN)前回店舗売価現状業者
//*　　　　　　: apstrZKSTenpoB(IN)前回店舗新売価現状企業 apstrZGSTenpoB(IN)前回店舗新売価現状業者
//*　　　　　　: apstrTanka(IN)単価
//*　　　　　　: apstrHattyu(IN)発注
//*　　　　　　: apstrIrisu(IN)入り数
//*　　　　　　: apstrSyohizei(IN)消費税
//*　　　　　　: apstrShiiresaki(IN)仕入先名称
//*　　　　　　: aplngID(IN)食材ID
//*　　　　　　: apintFlg(IN)旧か新かのフラグ
//*　　　　　　: apintTuikaFlg(IN)企業食材更新モード
//*　　　　　　: apstrSyokuti(IN)諸口
//*　　　　　　: apstrSoubahin(IN)相場品
//*　戻り値　　: 無し
//*　備考　　　:
//*　更新履歴　: 2001/03/14 Ver 001 版数を001とする  by 林田
//******************************************************************************************************
{
	var apstrYear;
	var apstrMonth;
	var apstrDay;
	var apstrHTML_Baika;
	var apcurBaika;
	var apstrText_Name_1;
	var apstrText_Name_2;

	//抽出した値をセット
	if (apintFlg=='1'){

		if (apintTuikaFlg!='4'){
			idRoopKGSpace[0].innerHTML = "<select name='selKGTanka' style='width:100%'>" + agstrHTML_Tani + "</select>"
			idRoopKGSpace[1].innerHTML = "<select name='selKGHattyu' style='width:100%'>" + agstrHTML_Tani + "</select>"
			idRoopKGSpace[2].innerHTML = "<select name='selKGSyohizei' style='width:100%'><option value='0'>外税</option><option value='1'>内税</option><option value='2'>非課税</option></select>"
			idRoopKGZero.innerHTML = "<input type='text' style='text-align:right;' name='txtKGIrisu' style='width:100%' value='1.000' maxlength='11'>"
		}
			
		//旧
		document.frmKakunin.hdnKyuSiire.value  = aplngSiiresaki;
		document.frmKakunin.hdnGSiiresekiNM.value = apstrShiiresaki;
		document.frmKakunin.hdnGGyosyaCD.value = aplngCode;
		document.frmKakunin.hdnGGyosyaNM.value = aplngNM;

		document.frmKakunin.hdnGKSinTanka.value = apstrKKaishiD;
		document.frmKakunin.hdnGSinTanka.value = apstrGKaishiD;
		document.frmKakunin.hdnKGHBaika.value = asSpaceChg(apstrKKHonbuB,'1');
		document.frmKakunin.hdnGGHBaika.value = asSpaceChg(apstrGKHonbuB,'1');
		document.frmKakunin.hdnKGHSinBaika.value = asSpaceChg(apstrKSHonbuB,'1');
		document.frmKakunin.hdnGGHSinBaika.value = asSpaceChg(apstrGSHonbuB,'1');
		document.frmKakunin.hdnKGTBaika.value = asSpaceChg(apstrKKTenpoB,'1');
		document.frmKakunin.hdnGGTBaika.value = asSpaceChg(apstrGKTenpoB,'1');
		document.frmKakunin.hdnKGTSinBaika.value = asSpaceChg(apstrKSTenpoB,'1');
		document.frmKakunin.hdnGGTSinBaika.value = asSpaceChg(apstrGSTenpoB,'1');
		document.frmKakunin.hdnKGZSinTankaYMD.value = apstrZKKaishiD;
		document.frmKakunin.hdnGGZSinTankaYMD.value = apstrZGKaishiD;
		document.frmKakunin.hdnKGHZBaika.value = asSpaceChg(apstrZKKHonbuB,'1');
		document.frmKakunin.hdnGGHZBaika.value = asSpaceChg(apstrZGKHonbuB,'1');
		document.frmKakunin.hdnKGHZSinBaika.value = asSpaceChg(apstrZKSHonbuB,'1');
		document.frmKakunin.hdnGGHZSinBaika.value = asSpaceChg(apstrZGSHonbuB,'1');
		document.frmKakunin.hdnKGTZBaika.value = asSpaceChg(apstrZKKTenpoB,'1');
		document.frmKakunin.hdnGGTZBaika.value = asSpaceChg(apstrZGKTenpoB,'1');
		document.frmKakunin.hdnKGTZSinBaika.value = asSpaceChg(apstrZKSTenpoB,'1');
		document.frmKakunin.hdnGGTZSinBaika.value = asSpaceChg(apstrZGSTenpoB,'1');
		document.frmKakunin.hdnGTanka.value = apstrTanka;
		document.frmKakunin.hdnGHattyu.value = apstrHattyu;
		document.frmKakunin.hdnGIrisu.value = apstrIrisu;
		document.frmKakunin.hdnGSyohizei.value = apstrSyohizei;
		document.frmKakunin.hdnGSyokuti.value = apstrSyokuti;
		document.frmKakunin.hdnKOSoubahin.value = apstrSoubahin;
		document.frmKakunin.hdnGSoubahin.value = apstrGSoubahin;

		document.frmKakunin.hdnKGTanka.value = apstrKTanka;
		document.frmKakunin.hdnKGHattyu.value = apstrKHattyu;
		document.frmKakunin.hdnKGSyohizei.value = apstrKSyohizei;
		document.frmKakunin.selKGTanka.value = apstrKTanka;
		document.frmKakunin.selKGHattyu.value = apstrKHattyu;
		document.frmKakunin.txtKGIrisu.value = apstrKIrisu;
		document.frmKakunin.selKGSyohizei.value = apstrKSyohizei;

		idgKigyosyokuzaiNm.innerText = apstrKSyokuzaiNm;
		idgKigyosyokuzaikanaNm.innerText = apstrKSyokuzaiKanaNm;
		idgDaibunrui.innerText = apstrDaibunruiNm;
		idgChubunrui.innerText = apstrChubunruiNm;
		
		document.frmKakunin.hdnKigyoSyokuzaiNm.value = apstrKSyokuzaiNm;
		document.frmKakunin.hdnKigyoSyokuzaiKanaNm.value = apstrKSyokuzaiKanaNm;
		document.frmKakunin.hdnGDaibunruiNm.value = apstrDaibunruiNm;
		document.frmKakunin.hdnGDaibunruiCd.value = aplngDaibunruiCd;
		document.frmKakunin.hdnGChubunruiNm.value = apstrChubunruiNm;
		document.frmKakunin.hdnGChubunruiCd.value = aplngChubunruiCd;

		document.frmKakunin.hdnKyuID.value = aplngID;
		if (apstrSyokuti==1){
			idOSyokuti.innerText = '諸口'
			idGOSoubahin.innerText="　";
			idKOSoubahin.innerHTML="&nbsp;<INPUT type='hidden' name='hdnKOSoubahin' value='2'>";}
		else{
			idOSyokuti.innerText = '　'
			switch (Number(apstrGSoubahin)){
			case 1:
				idGOSoubahin.innerText="相場品(通常)";
				break;
			case 2:
				idGOSoubahin.innerText="相場品";
				break;
			default:
				idGOSoubahin.innerText="　";}
			if (apintTuikaFlg=='4'){
				idKOSoubahin.innerHTML="&nbsp;<INPUT type='hidden' name='hdnKOSoubahin' value='" + apstrSoubahin +"'>";}
			else{
							 
				switch (apstrSoubahin){
				case "0":
					idKOSoubahin.innerHTML="<select size='1' name ='hdnKOSoubahin' style='width:100%'><option value='0' selected><option value='1' >相場品(通常)</option><option value='2' >相場品</option></select>";
					break;
				case "1":
					idKOSoubahin.innerHTML="<select size='1' name ='hdnKOSoubahin' style='width:100%'><option value='0' ><option value='1' selected>相場品(通常)</option><option value='2' >相場品</option></select>";
					break;
				case "2":
					idKOSoubahin.innerHTML="<select size='1' name ='hdnKOSoubahin' style='width:100%'><option value='0' ><option value='1' >相場品(通常)</option><option value='2' selected>相場品</option></select>";
					break;
				default:
					idKOSoubahin.innerHTML="&nbsp;<INPUT type='hidden' name='hdnKOSoubahin' value=''>";
				}}
		}

		
		idGKigyoSyokuzai.innerText =aplngNM;
		
		//新単価開始日企業
		if ((apintTuikaFlg=='1')||(apintTuikaFlg=='3')){
			afEditHTML_Taisyobi_HTML(apstrKKaishiD.substr(0,4),'GSinTankaKaishiYid','selGSinTankaKaishiY',
			apstrKKaishiD.substr(5,2),'GSinTankaKaishiMid','selGSinTankaKaishiM',
			apstrKKaishiD.substr(8,2),'GSinTankaKaishiDid','selGSinTankaKaishiD','2',apintTuikaFlg);
		}else{
			if (apstrKKaishiD=='9999/99/99'){
				idRoopGSpace[0].innerText ="　";
			}else{
				idRoopGSpace[0].innerText =apstrKKaishiD;
			}
		}

		//新単価開始日業者
		if ((apstrGKaishiD=='9999/99/99')||(apstrGKaishiD=='')){
			idRoopGSpace[1].innerText ="　";
		}else{
			idRoopGSpace[1].innerText =apstrGKaishiD;
		}

		//前回新単価開始日企業
		if ((apstrZKKaishiD=='9999/99/99')||(apstrZKKaishiD=='')){
			idRoopGSpace[2].innerText ="　";
		}else{
			idRoopGSpace[2].innerText =apstrZKKaishiD;
		}

		//前回新単価開始日業者
		if ((apstrZGKaishiD=='9999/99/99')||(apstrZGKaishiD=='')){
			idRoopGSpace[3].innerText = "　";
		}else{
			idRoopGSpace[3].innerText = apstrZGKaishiD;
		}

		idRoopGSpace[4].innerText = apstrTanka;
		idRoopGSpace[5].innerText = apstrHattyu;
		idRoopGSpace[6].innerText = apstrSyohizei;


	}else{
	
		if (apintTuikaFlg=='4'){
			idRoopKHSpace[0].innerHTML = "<select name='selKHTanka' style='width:100%'>" + agstrHTML_Tani + "</select>"
			idRoopKHSpace[1].innerHTML = "<select name='selKHHattyu' style='width:100%'>" + agstrHTML_Tani + "</select>"
			idRoopKHSpace[2].innerHTML = "<select name='selKHSyohizei' style='width:100%'><option value='0'>外税</option><option value='1'>内税</option><option value='2'>非課税</option></select>"
			idRoopKHZero.innerHTML = "<input type='text' style='text-align:right;' name='txtKHIrisu' style='width:100%' value='1.000' maxlength='11'>"
		}else{
			if (apintTuikaFlg!='3'){
				if (document.frmKakunin.selSinSiiresaki.selectedIndex!='0'){
					idRoopKHSpace[0].innerHTML = "<select name='selKHTanka' style='width:100%'>" + agstrHTML_Tani + "</select>"
					idRoopKHSpace[1].innerHTML = "<select name='selKHHattyu' style='width:100%'>" + agstrHTML_Tani + "</select>"
					idRoopKHSpace[2].innerHTML = "<select name='selKHSyohizei' style='width:100%'><option value='0'>外税</option><option value='1'>内税</option><option value='2'>非課税</option></select>"
					idRoopKHZero.innerHTML = "<input type='text' style='text-align:right;' name='txtKHIrisu' style='width:100%' value='1.000' maxlength='11'>"
				}
				else{
					idRoopKHSpace[0].innerHTML = "<input type='hidden' name='selKHTanka' value='0'>"
					idRoopKHSpace[1].innerHTML = "<input type='hidden' name='selKHHattyu' value='0'>"
					idRoopKHSpace[2].innerHTML = "<input type='hidden' name='selKHSyohizei' value='0'>"
					idRoopKHZero.innerHTML = "<input type='hidden' name='txtKHIrisu' value='0'>0.000"}
			}else{
				idRoopKHSpace[0].innerHTML = "<input type='hidden' name='selKHTanka' value='0'>"
				idRoopKHSpace[1].innerHTML = "<input type='hidden' name='selKHHattyu' value='0'>"
				idRoopKHSpace[2].innerHTML = "<input type='hidden' name='selKHSyohizei' value='0'>"
				idRoopKHZero.innerHTML = "<input type='hidden' name='txtKHIrisu' value='0'>0.000"}
			}
		//新
		
		document.frmKakunin.hdnSinSiire.value = aplngSiiresaki;
		document.frmKakunin.hdnHSiiresekiNM.value = apstrShiiresaki;
		document.frmKakunin.hdnHGyosyaCD.value = aplngCode;
		document.frmKakunin.hdnHGyosyaNM.value = aplngNM;

		document.frmKakunin.hdnHKSinTanka.value = apstrKKaishiD;
		document.frmKakunin.hdnHSinTanka.value = apstrGKaishiD;
		document.frmKakunin.hdnKHHBaika.value = asSpaceChg(apstrKKHonbuB,'2',apintFlg,apintTuikaFlg);
		document.frmKakunin.hdnGHHBaika.value = asSpaceChg(apstrGKHonbuB,'2',apintFlg,apintTuikaFlg);
		document.frmKakunin.hdnKHHSinBaika.value = asSpaceChg(apstrKSHonbuB,'2',apintFlg,apintTuikaFlg);
		document.frmKakunin.hdnGHHSinBaika.value = asSpaceChg(apstrGSHonbuB,'2',apintFlg,apintTuikaFlg);
		document.frmKakunin.hdnKHTBaika.value = asSpaceChg(apstrKKTenpoB,'2',apintFlg,apintTuikaFlg);
		document.frmKakunin.hdnGHTBaika.value = asSpaceChg(apstrGKTenpoB,'2',apintFlg,apintTuikaFlg);
		document.frmKakunin.hdnKHTSinBaika.value = asSpaceChg(apstrKSTenpoB,'2',apintFlg,apintTuikaFlg);
		document.frmKakunin.hdnGHTSinBaika.value = asSpaceChg(apstrGSTenpoB,'2',apintFlg,apintTuikaFlg);
		document.frmKakunin.hdnKHZSinTankaYMD.value = apstrZKKaishiD;
		document.frmKakunin.hdnGHZSinTankaYMD.value = apstrZGKaishiD;
		document.frmKakunin.hdnKHHZBaika.value = asSpaceChg(apstrZKKHonbuB,'2',apintFlg,apintTuikaFlg);
		document.frmKakunin.hdnGHHZBaika.value = asSpaceChg(apstrZGKHonbuB,'2',apintFlg,apintTuikaFlg);
		document.frmKakunin.hdnKHHZSinBaika.value = asSpaceChg(apstrZKSHonbuB,'2',apintFlg,apintTuikaFlg);
		document.frmKakunin.hdnGHHZSinBaika.value = asSpaceChg(apstrZGSHonbuB,'2',apintFlg,apintTuikaFlg);
		document.frmKakunin.hdnKHTZBaika.value = asSpaceChg(apstrZKKTenpoB,'2',apintFlg,apintTuikaFlg);
		document.frmKakunin.hdnGHTZBaika.value = asSpaceChg(apstrZGKTenpoB,'2',apintFlg,apintTuikaFlg);
		document.frmKakunin.hdnKHTZSinBaika.value = asSpaceChg(apstrZKSTenpoB,'2',apintFlg,apintTuikaFlg);
		document.frmKakunin.hdnGHTZSinBaika.value = asSpaceChg(apstrZGSTenpoB,'2',apintFlg,apintTuikaFlg);
		document.frmKakunin.hdnHTanka.value = apstrTanka;
		document.frmKakunin.hdnHHattyu.value = apstrHattyu;
		document.frmKakunin.hdnHIrisu.value = asSpaceChg(apstrIrisu,'2',apintFlg,apintTuikaFlg);
		document.frmKakunin.hdnHSyohizei.value = apstrSyohizei;
		document.frmKakunin.hdnHSyokuti.value = apstrSyokuti;
		document.frmKakunin.hdnKNSoubahin.value = apstrSoubahin;
		document.frmKakunin.hdnHSoubahin.value = apstrGSoubahin;

		document.frmKakunin.hdnKHTanka.value = apstrKTanka;
		document.frmKakunin.hdnKHHattyu.value = apstrKHattyu;
		document.frmKakunin.hdnKHSyohizei.value = apstrKSyohizei;
		
		document.frmKakunin.selKHTanka.value = apstrKTanka;
		document.frmKakunin.selKHHattyu.value = apstrKHattyu;
		document.frmKakunin.txtKHIrisu.value = apstrKIrisu;
		document.frmKakunin.selKHSyohizei.value = apstrKSyohizei;

		idgNewKigyosyokuzaiNm.innerText = apstrKSyokuzaiNm;
		idgNewKigyosyokuzaikanaNm.innerText = apstrKSyokuzaiKanaNm;
		idgNewDaibunrui.innerText = apstrDaibunruiNm;
		idgNewChubunrui.innerText = apstrChubunruiNm;
		
		document.frmKakunin.hdnNewKigyoSyokuzaiNm.value = apstrKSyokuzaiNm;
		document.frmKakunin.hdnNewKigyoSyokuzaiKanaNm.value = apstrKSyokuzaiKanaNm;
		document.frmKakunin.hdnNewGDaibunruiNm.value = apstrDaibunruiNm;
		document.frmKakunin.hdnNewGDaibunruiCd.value = aplngDaibunruiCd;
		document.frmKakunin.hdnNewGChubunruiNm.value = apstrChubunruiNm;
		document.frmKakunin.hdnNewGChubunruiCd.value = aplngChubunruiCd;

		
		if (apstrSyokuti==1){
			idNSyokuti.innerText = '諸口'
			idGNSoubahin.innerText="　";
			idKNSoubahin.innerHTML="&nbsp;<INPUT type='hidden' name='hdnKNSoubahin' value='2'>";
			}
		else{
			idNSyokuti.innerText = '　'
			switch (Number(apstrGSoubahin)){
			case 1:
				idGNSoubahin.innerText="相場品(通常)";
				break;
			case 2:
				idGNSoubahin.innerText="相場品";
				break;
			default:
				idGNSoubahin.innerText="　";};
			switch (apstrSoubahin){
			case "0":
				idKNSoubahin.innerHTML="<select size='1' name ='hdnKNSoubahin' style='width:100%'><option value='0' selected><option value='1' >相場品(通常)</option><option value='2' >相場品</option></select>";
				break;
			case "1":
				idKNSoubahin.innerHTML="<select size='1' name ='hdnKNSoubahin' style='width:100%'><option value='0' ><option value='1' selected>相場品(通常)</option><option value='2' >相場品</option></select>";
				break;
			case "2":
				idKNSoubahin.innerHTML="<select size='1' name ='hdnKNSoubahin' style='width:100%'><option value='0' ><option value='1' >相場品(通常)</option><option value='2' selected>相場品</option></select>";
				break;
			default:
				idKNSoubahin.innerHTML="&nbsp;<INPUT type='hidden' name='hdnKNSoubahin' value=''>";
			}
		}

		document.frmKakunin.hdnSinID.value = aplngID;

		idHKigyoSyokuzai.innerText = aplngNM;

		//新単価開始日企業
		afEditHTML_Taisyobi_HTML(apstrKKaishiD.substr(0,4),'HSinTankaKaishiYid','selHSinTankaKaishiY',
		apstrKKaishiD.substr(5,2),'HSinTankaKaishiMid','selHSinTankaKaishiM',
		apstrKKaishiD.substr(8,2),'HSinTankaKaishiDid','selHSinTankaKaishiD','3',apintTuikaFlg);

		//新単価開始日業者
		if ((apstrGKaishiD=='9999/99/99')||(apstrGKaishiD=='')){
			idRoopHSpace[1].innerText ="　";
		}else{
			idRoopHSpace[1].innerText =apstrGKaishiD;
		}

		//前回新単価開始日企業
		if ((apstrZKKaishiD=='9999/99/99')||(apstrZKKaishiD=='')){
			idRoopHSpace[2].innerText ="　";
		}else{
			idRoopHSpace[2].innerText =apstrZKKaishiD;
		}

		//前回新単価開始日業者
		if ((apstrZGKaishiD=='9999/99/99')||(apstrZGKaishiD=='')){
			idRoopHSpace[3].innerText = "　";
		}else{
			idRoopHSpace[3].innerText = apstrZGKaishiD;
		}

		idRoopHSpace[4].innerText = apstrTanka;
		idRoopHSpace[5].innerText = apstrHattyu;
		idRoopHSpace[6].innerText = apstrSyohizei;

	}	

	//売価表示
	for (var i = 0;i<17;i++){
		//本部売価企業
		if (i==0){
			apstrText_Name_1="txtGHonbuBaika";
			apstrText_Name_2="txtHHonbuBaika";
			apcurBaika=asSpaceChg(apstrKKHonbuB,'2',apintFlg,apintTuikaFlg);
		}
		//本部売価業者
		if (i==1){
			apcurBaika=asSpaceChg(apstrGKHonbuB,'2',apintFlg,apintTuikaFlg);
		}
		//本部新売価企業
		if (i==2){
			apstrText_Name_1="txtGHonbuSinBaika";
			apstrText_Name_2="txtHHonbuSinBaika";
			apcurBaika=asSpaceChg(apstrKSHonbuB,'2',apintFlg,apintTuikaFlg);
		}
		//本部新売価業者
		if (i==3){
			apcurBaika=asSpaceChg(apstrGSHonbuB,'2',apintFlg,apintTuikaFlg);
		}
		//店舗売価企業
		if (i==4){
			apstrText_Name_1="txtGTenpoBaika";
			apstrText_Name_2="txtHTenpoBaika";
			apcurBaika=asSpaceChg(apstrKKTenpoB,'2',apintFlg,apintTuikaFlg);
		}
		//店舗売価業者
		if (i==5){
			apcurBaika=asSpaceChg(apstrGKTenpoB,'2',apintFlg,apintTuikaFlg);
		}
		//店舗新売価企業
		if (i==6){
			apstrText_Name_1="txtGTenpoSinBaika";
			apstrText_Name_2="txtHTenpoSinBaika";
			apcurBaika=asSpaceChg(apstrKSTenpoB,'2',apintFlg,apintTuikaFlg);
		}
		//店舗新売価業者
		if (i==7){
			apcurBaika=asSpaceChg(apstrGSTenpoB,'2',apintFlg,apintTuikaFlg);
		}
		//前回本部売価企業
		if (i==8){
			apcurBaika=asSpaceChg(apstrZKKHonbuB,'2',apintFlg,apintTuikaFlg);
		}
		//前回本部売価業者
		if (i==9){
			apcurBaika=asSpaceChg(apstrZGKHonbuB,'2',apintFlg,apintTuikaFlg);
		}
		//前回本部新売価企業
		if (i==10){
			apcurBaika=asSpaceChg(apstrZKSHonbuB,'2',apintFlg,apintTuikaFlg);
		}
		//前回本部新売価業者
		if (i==11){
			apcurBaika=asSpaceChg(apstrZGSHonbuB,'2',apintFlg,apintTuikaFlg);
		}
		//前回店舗売価企業
		if (i==12){
			apcurBaika=asSpaceChg(apstrZKKTenpoB,'2',apintFlg,apintTuikaFlg);
		}
		//前回店舗売価業者
		if (i==13){
			apcurBaika=asSpaceChg(apstrZGKTenpoB,'2',apintFlg,apintTuikaFlg);
		}
		//前回店舗新売価企業
		if (i==14){
			apcurBaika=asSpaceChg(apstrZKSTenpoB,'2',apintFlg,apintTuikaFlg);
		}
		//前回店舗新売価業者
		if (i==15){
			apcurBaika=asSpaceChg(apstrZGSTenpoB,'2',apintFlg,apintTuikaFlg);
		}
		//入数
		if (i==16){
			apcurBaika=asSpaceChg(apstrIrisu,'2',apintFlg,apintTuikaFlg);
		}

		if (apintFlg=='1'){
		//現状のとき
			if ((apintTuikaFlg!='4')&&(i==0||i==2||i==4||i==6)){
			//入力可能
				apstrHTML_Baika="<td align='right' height='26px' bgcolor='<% = MASTER_TABLE_FIELD %>' id='idRoopGZero'>";
				apstrHTML_Baika=apstrHTML_Baika+ "<input type='text' name='" + apstrText_Name_1 + "' size='15' style='text-align:right'  maxlength='11' value=" + apcurBaika + ">";
				apstrHTML_Baika=apstrHTML_Baika+ "</td>";
			}else{
			//入力不可
				apstrHTML_Baika="<td align='right' height='26px' bgcolor='<% = MASTER_TABLE_FIELD %>' id='idRoopGZero'>" + apcurBaika;
				apstrHTML_Baika=apstrHTML_Baika+ "</td>";
			}
		}else{
		//変更後のとき
			if (i==0||i==2||i==4||i==6){
				if (apintTuikaFlg=='4'){
				//入力可能
					apstrHTML_Baika="<td align='right' height='26px' bgcolor='<% = MASTER_TABLE_FIELD %>' id='idRoopHZero'>";
					apstrHTML_Baika=apstrHTML_Baika+ "<input type='text' name='" + apstrText_Name_2 + "' size='15' style='text-align:right'  maxlength='11' value=" + apcurBaika + ">";
					apstrHTML_Baika=apstrHTML_Baika+ "</td>";
				}else{
					if (apintTuikaFlg!='3'){
					//入力不可
						if (document.frmKakunin.selSinSiiresaki.selectedIndex=='0'){
							apstrHTML_Baika="<td align='right' height='26px' bgcolor='<% = MASTER_TABLE_FIELD %>' id='idRoopHZero'>" + apcurBaika;
							apstrHTML_Baika=apstrHTML_Baika+ "</td>";
						}else{
						//入力可能
							apstrHTML_Baika="<td align='right' height='26px' bgcolor='<% = MASTER_TABLE_FIELD %>' id='idRoopHZero'>";
							apstrHTML_Baika=apstrHTML_Baika+ "<input type='text' name='" + apstrText_Name_2 + "' size='15' style='text-align:right'  maxlength='11' value=" + apcurBaika + ">";
							apstrHTML_Baika=apstrHTML_Baika+ "</td>";
						}
					}else{
					//入力不可
						apstrHTML_Baika="<td align='right' height='26px' bgcolor='<% = MASTER_TABLE_FIELD %>' id='idRoopHZero'>" + apcurBaika;
						apstrHTML_Baika=apstrHTML_Baika+ "</td>";
					}
				}
			}else{
			//入力不可
				apstrHTML_Baika="<td align='right' height='26px' bgcolor='<% = MASTER_TABLE_FIELD %>' id='idRoopHZero'>" + apcurBaika;
				apstrHTML_Baika=apstrHTML_Baika+ "</td>";
			}
		}

		if (apintFlg=='1'){
		//現状のとき
			idRoopGZero[i].innerHTML = apstrHTML_Baika;
		}else{
		//変更後のとき
			idRoopHZero[i].innerHTML = apstrHTML_Baika;
		}

	}
	return true;
}

function asSpaceChg(apstrMoji,apintMode,apintFlg,apintTuikaFlg)
/************************************************************************
'*  関数名　　: asSpaceChg
'*  版数　　　: 001
'*  機能概要　: ゼロクリア・スペースクリアの変換
'*  引数　　　: apstrMoji(IN,OUT):変換される文字列
'*  　　　　　: apintMode(IN):変換モード
'*  　　　　　: apintFlg(IN):現状・変更後モード
'*  　　　　　: apintTuikaFlg(IN):更新モード
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/05/18 Ver 001 版数を001とする  by 林田
'************************************************************************/
{

	if (apintMode=='1'){
		if (apstrMoji=='　'){
			apstrMoji='0.00';
		}
	}else{
		if ((apintFlg==2)&&(apintTuikaFlg==3)){
			if ((apstrMoji=='0.00')||(apstrMoji=='0.000')){
				apstrMoji='　';
			}
		}
	}
	
	return (apstrMoji);
}

var TankaWin;

//ウインドウを開く・データセット
function asOpenWin(apintFlg,aplngKigyoCd,aplngSyokuzaiCd)
{
	var apstrUrl;
	 
	if (apintFlg==1){
		apstrUrl="../gmf230/default.asp";
	}else{
		apstrUrl="../gmf240/default.asp";
	}
 
    TankaWin = window.open(apstrUrl + "?hidKigyoCd=" + aplngKigyoCd + "&hidSyokuzaiCd=" + aplngSyokuzaiCd
    ,"TankaWin"
    ,"toolbar=no,menubar=no,scrollbar=no,status=no,location=no,resizable=yes");
}

//ウインドウを閉じる
function asWindowChk()
{
	if (TankaWin==null){
		return true;
	}
	if (TankaWin.closed){
		return true;
	}else{
		TankaWin.close();
	}
}

var subWin;

function asOpenGyoSyokuSubWin(apintSiireCd,apbolNew,apstrProc,apintProcID,apstrSyokuzai)
{
	var url;
	var option;
		
	url = 'subwin/syokuzai_serch.asp?cgintSiireCd=' 
	+ apintSiireCd + 
	'&cgbolNew=' + apbolNew + 
	'&apintProcID=' + apintProcID + 
	'&cgstrProc=' + apstrProc + 
	'&txtFrom=' + apstrSyokuzai;
		
	option = 'width=520,height=550,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=yes'

	subWin = window.open(url,'subWindow',option)
}

function asCloseSubwin()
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

//情報
function afChangeInfo(apintValue)
{
	if (apintValue == "0"){
	//配送部門選択なし		
		selInfo.innerHTML = '';
	}else{
	//配送部門選択
		selInfo.innerHTML = agstrHTML_Haiso;
	}
}

function afEditHTML_Taisyobi_HTML(aplngYear,aplngYearID,aplngYearNM,
					    aplngMonth,aplngMonthID,aplngMonthNM,
						aplngDay,aplngDayID,aplngDayNM,apintMode,apintFlg){
/**************************************************************************************
'*  関数名　　: afEditHTML_Taisyobi_HTML
'*  版数　　　: 001
'*  機能概要　: 日付HTMLセット
'*  引数　　　: aplngYear(IN):年   aplngYearID(IN):年ID   aplngYearNM(IN):年名称	
'*  　　　　　: aplngMonth(IN):月  aplngMonthID(IN):月ID  aplngMonthNM(IN):月名称
'*  　　　　　: aplngDay(IN):日    aplngDayID(IN):日ID    aplngDayNM(IN):日名称
'*  　　　　　: apintMode(IN):セレクトボックス名称
'*  　　　　　: apintFlg (IN):更新モード
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/05/18 Ver 001 版数を001とする  by 林田
'**************************************************************************************/
var agstrHTML_Taisyobi;
var apstrDate=aplngYear + "/" + aplngMonth + "/" + aplngDay;
var apintChkFlg='0';

	//頭に0がついている場合は取り除く
	if (aplngMonth.charAt(0)=='0'){
		aplngMonth = aplngMonth.slice(1,99)
	}
	if (aplngDay.charAt(0)=='0'){
		aplngDay = aplngDay.slice(1,99)
	}

	//'9999/99/99'対応
	if (aplngYear=='9999'){
		aplngYear='0';
	}
	if (aplngMonth=='99'){
		aplngMonth='0';
	}
	if (aplngDay=='99'){
		aplngDay='0';
	}

	//SELECTにするか、表示のみにするか判断する
	if ((apintFlg==3)&&(apintMode!=2)){
		apintChkFlg='1';
	}else{
		if ((apintFlg==4)&&(apintMode==2)){
			apintChkFlg='1';
		}else{
			if ((apintFlg==1)&&(apintMode==3)){
				if (document.frmKakunin.selSinSiiresaki.selectedIndex=='0'){
					apintChkFlg='1';
				}
			}
		}
		
	}

	if (apintChkFlg!='1'){
			agstrHTML_Taisyobi="<select size='1' id='" + aplngYearID + "' name='" + aplngYearNM + "' style='HEIGHT: 20px; WIDTH: 55px'>";
			agstrHTML_Taisyobi=agstrHTML_Taisyobi+"<option value='0'></option>";
			agstrHTML_Taisyobi=agstrHTML_Taisyobi+"<% For agintIndx = Clng(Year(Date())) - 5 to Clng(Year(Date())) + 5 %>";
			agstrHTML_Taisyobi=agstrHTML_Taisyobi+"<option value='<%=agintIndx%>'><%=agintIndx%></option>";
			agstrHTML_Taisyobi=agstrHTML_Taisyobi+"<% Next %>";
			agstrHTML_Taisyobi=agstrHTML_Taisyobi+"</select>年";
			agstrHTML_Taisyobi=agstrHTML_Taisyobi+"<select size='1' id='" + aplngMonthID + "' name='" + aplngMonthNM + "' style='HEIGHT: 20px; WIDTH: 55px'>";
			agstrHTML_Taisyobi=agstrHTML_Taisyobi+"<% For agintIndx = 0 to 12 %>";
			agstrHTML_Taisyobi=agstrHTML_Taisyobi+"<% If agintIndx=0 Then %>";
			agstrHTML_Taisyobi=agstrHTML_Taisyobi+"<option value='0'>";
			agstrHTML_Taisyobi=agstrHTML_Taisyobi+"<% Else %>";
			agstrHTML_Taisyobi=agstrHTML_Taisyobi+"<option value='<%=agintIndx%>'><%=agintIndx%>";
			agstrHTML_Taisyobi=agstrHTML_Taisyobi+"<% End If %>";
			agstrHTML_Taisyobi=agstrHTML_Taisyobi+"</option>";
			agstrHTML_Taisyobi=agstrHTML_Taisyobi+"<% Next %>";
			agstrHTML_Taisyobi=agstrHTML_Taisyobi+"</select>月";
			agstrHTML_Taisyobi=agstrHTML_Taisyobi+"<select size='1' id='" + aplngDayID + "' name='" + aplngDayNM + "' style='HEIGHT: 20px; WIDTH: 55px'>";
			agstrHTML_Taisyobi=agstrHTML_Taisyobi+"<% For agintIndx = 0 to 31 %>";
			agstrHTML_Taisyobi=agstrHTML_Taisyobi+"<% If agintIndx=0 Then %>";
			agstrHTML_Taisyobi=agstrHTML_Taisyobi+"<option value='0'>";
			agstrHTML_Taisyobi=agstrHTML_Taisyobi+"<% Else %>";
			agstrHTML_Taisyobi=agstrHTML_Taisyobi+"<option value='<%=agintIndx%>'><%=agintIndx%>";
			agstrHTML_Taisyobi=agstrHTML_Taisyobi+"<% End If %>";
			agstrHTML_Taisyobi=agstrHTML_Taisyobi+"</option>";
			agstrHTML_Taisyobi=agstrHTML_Taisyobi+"<% Next %>";
			agstrHTML_Taisyobi=agstrHTML_Taisyobi+"</select>日";
	}else{
		if ((apstrDate=='9999/99/99')||(apstrDate=='//')){
			agstrHTML_Taisyobi="　";
		}else{
			agstrHTML_Taisyobi=apstrDate;
		}
	}
	
	if(apintMode==1){
		//新仕入先開始日
		idSiire.innerHTML=agstrHTML_Taisyobi;
		if (apintChkFlg!='1'){
			document.frmKakunin.selSinSiireKaishiY.value=eval(aplngYear);
			document.frmKakunin.selSinSiireKaishiM.value=eval(aplngMonth);
			document.frmKakunin.selSinSiireKaishiD.value=eval(aplngDay);
		}
	}else{
		if (apintMode==2){
			//新単価開始日現状
			idRoopGSpace[0].innerHTML=agstrHTML_Taisyobi;
			if (apintChkFlg!='1'){
				document.frmKakunin.selGSinTankaKaishiY.value=eval(aplngYear);
				document.frmKakunin.selGSinTankaKaishiM.value=eval(aplngMonth);
				document.frmKakunin.selGSinTankaKaishiD.value=eval(aplngDay);
			}
		}else{
			//新単価開始日変更後
			idRoopHSpace[0].innerHTML=agstrHTML_Taisyobi;
			if (apintChkFlg!='1'){
				document.frmKakunin.selHSinTankaKaishiY.value=eval(aplngYear);
				document.frmKakunin.selHSinTankaKaishiM.value=eval(aplngMonth);
				document.frmKakunin.selHSinTankaKaishiD.value=eval(aplngDay);
			}
		}
	}
	
}

-->
</script>

<%

	'メイン
	call asMain
	
sub asMain()
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	'セッション・リクエストデータゲット
	call asDataGet
	
	'フォーマット関数読み込み
	call cfFormatNumber

	'サブウインドゥ表示関数呼び出し
	Call csOpenGyoSyokuSubWin()
	
	'ファイルデータゲット
	if afFileDataGet = false then exit sub

	'ヘッダー表示
	select Case agintPhase
	Case "1"
	'明細作成(食材選択後)
'		if afHensu_DataGet(2,Request("hdnSyokuzaiSentakuFLG")) = false then exit sub
'		call asEditHTML
	Case "2"
	'データ削除終了
		call asKoushinHTML(DATA_DEL,true)
	Case "3"
	'データ更新終了
		call asKoushinHTML(DATA_UPD,true)
	Case "4"
	'データ登録終了
		call asKoushinHTML(DATA_INS_INS,true)
	Case "5"
	'明細作成(確認画面から戻ったとき)
		if afHensu_DataGet(3,0) = false then exit sub
		call asEditHTML
	Case Else
	'明細作成
		if afHensu_DataGet(1,0) = false then exit sub
		call asEditHTML
	End select

End sub
%>

<%
Sub asDataGet()
'************************************************************************
'*  関数名　　: asDataGet
'*  版数　　　: 001
'*  機能概要　: セッション・リクエストデータセット
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/02 Ver 001 版数を001とする  by 林田
'************************************************************************
	
	'食材コード
	agintSyokuzaiCd = Request("hdnSyokuzaiCd")
	'企業コード
	aglngKigyoCd = Session("wk_ComCD")
	
	aglngKyuSiireCd    = Request("hdnKyuSiire")
	aglngSinSiireCd    = Request("hdnSinSiire")
	aglngKyuSyokuzaiCd = Request("hdnGGyosyaCD")
	aglngSinSyokuzaiCd = Request("hdnHGyosyaCD")

	agintSyokutiKbn = Request("hdnGSyokuti")
	agintNewSyokutiKbn = Request("hdnHSyokuti")
	agintKOSoubahinKbn = Request("hdnKOSoubahin")
	agintKNSoubahinKbn = Request("hdnKNSoubahin")
	agintGOSoubahinKbn = Request("hdnGSoubahin")
	agintGNSoubahinKbn = Request("hdnHSoubahin")

	aglngKGTani = Request("selKGTanka")
	aglngKGIrisu = Request("txtKGIrisu")
	aglngKGHTani = Request("selKGHattyu")
	aglngKGZeiKbn = Request("selKGSyohizei")
	aglngKHTani = Request("selKHTanka")
	aglngKHIrisu = Request("txtKHIrisu")
	aglngKHHTani = Request("selKHHattyu")
	aglngKHZeiKbn = Request("selKHSyohizei")
	
	'食材ID
	aglngID			   = trim(Request("hdnID"))

	aglngKyuID         = trim(Request("hdnKyuID"))
	aglngSinID         = trim(Request("hdnSinID"))

	'プログラムID
	'agstrProgID        = SESSION("PROCID")
	agstrProgID        = trim(Request("hdnprogID"))
	'ユーザーID
	agstrYuzaID        = Session("LogonID")

	agintPhase = Request("hidPhase")
	'フェイズ設定
	if agintPhase = "" then
		agintPhase = "6"
	end if

	if Request("hidKousin") = "" then
		'モードを更新に設定
		agintFlg = DATA_UPD
	else
		agintFlg = Request("hidKousin")
	end if

End Sub
%>

<%
Function afFileDataGet()
'************************************************************************
'*  関数名　　: asFileDataGet
'*  版数　　　: 002
'*  機能概要　: データゲット
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/02 Ver 001 版数を001とする  by 林田
'*  更新履歴　: 2001/03/29 Ver 002 
'*			    配送部門・棚番・調理単位に「選択なし」を追加　by 林田
'*  更新履歴　: 2001/04/03 Ver 003 
'*			    企業反映日付チェックを追加　by 林田
'************************************************************************
	Dim aplngReccnt
	Dim apintTemp

	afFileDataGet = false
	
	'*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*
	' 業者食材マスタチェック
	' 業者企業食材一覧からこちらの画面を表示して
	' 企業反映日付がNULL以外の場合は、
	' 「すでに登録されています」のメッセージを出力する
	'*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*

	if (Request("hdnSiiresakiCD") <> "") or (isnull(Request("hdnSiiresakiCD")) = true) then
		agstrSql = " SELECT" & _
				   " 企業反映日付" & _
				   " FROM M_業者企業食材" & _
				   " WHERE 企業CD=" & aglngKigyoCd & _
				   " AND 業者CD=" & Request("hdnSiiresakiCD") & _
				   " AND 業者食材CD='" & Request("hdnGyosyaSyokuzaiCD") & "'"

		agblnResultFlg = cfGetSearchData(agstrSql,apintTemp,true)

		Select Case agblnResultFlg
		case SQL_DATA_NONE,SQL_DATA_DEL
		'データ無し処理
		case SQL_NG
		'エラー
			call asErrorHTML_DATA(SQL_NG)
			exit function
		case SQL_SUCCESS
		'データがすでに更新されている場合
		'業者食材一覧からきたときは、すでに登録されていたらエラーとする
			if not((isnull(apintTemp)=true) or (apintTemp="")) then
				if (agstrProgID = "GMF430") then
					call asKoushinHTML(400,false)
					exit function
				end if
			end if	
		end select	
	end if

	'*-*-*-*-*-*-*-*-*-*-*-*
	' 食材マスタチェック
	'*-*-*-*-*-*-*-*-*-*-*-*

	agstrSql = " SELECT" & _
			   " 企業CD" & _
			   ",企業食材名称" & _
			   ",企業食材ｶﾅ名称" & _
			   " FROM M_企業食材" & _
			   " WHERE 企業CD=" & aglngKigyoCd & _
			   " AND 企業食材CD='" & agintSyokuzaiCd & "'"

	agblnResultFlg = cfMkArraySearchData(agstrSql,aplngReccnt,agstrSyokuzaiData,True)

	Select Case agblnResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
	'業者食材一覧からきたときで、登録モードのとき
		if agstrProgID = "GMF430" then
			agintFlg = DATA_INS_INS
		
			'確認画面から戻ってきたときと区別する
			if Request("hdnSiiresakiCD") = "" then
				aglngKyuSiireCd    = Request("hdnKyuSiire")
				aglngKyuID         = Request("hdnKyuID")
			else
				aglngKyuSiireCd    = Request("hdnSiiresakiCD")
				aglngKyuID         = Request("hdnID")
			end if
			
			if Request("hdnGyosyaSyokuzaiCD") = "" then
				aglngKyuSyokuzaiCd = Request("hdnGGyosyaCD")
			else
				aglngKyuSyokuzaiCd = Request("hdnGyosyaSyokuzaiCD")
			end if

		else	
			if (agintPhase = "3") or (agstrProgID = "GMF220") or (agstrProgID = "GMF480") then
				call asKoushinHTML(100,false)
				exit function
			end if
		end if
		
	case SQL_NG
	'エラー
		call asErrorHTML_DATA(SQL_NG)
		exit function
	case else	
	'業者食材一覧からきたときで、修正モードのとき
		if agstrProgID = "GMF430" then
			agintFlg = DATA_INS_UPD

			'確認画面から戻ってきたときと区別する
			if Request("hdnSiiresakiCD") = "" then
				aglngSinSiireCd    = Request("hdnSinSiire")
				aglngSinID         = Request("hdnSinID")
			else
				aglngSinSiireCd    = Request("hdnSiiresakiCD")
				aglngSinID         = Request("hdnID")
			end if
			
			if Request("hdnGyosyaSyokuzaiCD") = "" then
				aglngSinSyokuzaiCd = Request("hdnHGyosyaCD")
			else
				aglngSinSyokuzaiCd = Request("hdnGyosyaSyokuzaiCD")
			end if

		end if
	end select	

	'確認画面から戻ってきたときにはこれ以降の処理をしない
	if cint(agintPhase) <= 4 then 
		afFileDataGet = true
		exit function
	end if

	'*-*-*-*-*-*-*-*-*-*-*-*
	' 大分類マスタチェック
	'*-*-*-*-*-*-*-*-*-*-*-*

	agstrSql = " SELECT" & _
			   " 大分類CD" & _
			   ",大分類名称" & _
			   " FROM M_大分類" & _
			   " WHERE 企業CD=" & aglngKigyoCd & _
			   " ORDER BY 大分類CD"


	agblnResultFlg = cfMkArraySearchData(agstrSql,aglngTotalData,agstrDaiBunruiData,True)

	Select Case agblnResultFlg
'	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		
'		agstrMsg = "大分類"
'		call asErrorHTML_DATA(SQL_DATA_NONE)
'		exit function
	case SQL_NG
	'エラー
		call asErrorHTML_DATA(SQL_NG)
		exit function
	case else
		'*-*-*-*-*-*-*-*-*-*-*-*
		' 中分類マスタチェック
		'*-*-*-*-*-*-*-*-*-*-*-*

		agstrSql = " SELECT" & _
				   " 大分類CD" & _
				   ",中分類CD" & _
				   ",中分類名称" & _
				   " FROM M_中分類" & _
				   " WHERE 企業CD=" & aglngKigyoCd & _
				   " ORDER BY 大分類CD,中分類CD"

		agblnResultFlg = cfMkArraySearchData(agstrSql,aplngReccnt,agstrTyuBunruiData,True)

		Select Case agblnResultFlg
'		case SQL_DATA_NONE,SQL_DATA_DEL
		'データ無し処理
'			agstrMsg = "中分類"
'			call asErrorHTML_DATA(SQL_DATA_NONE)
'			exit function
		case SQL_NG
		'エラー
			call asErrorHTML_DATA(SQL_NG)
			exit function
		end select	

		'親子コンボ用の配列を作成する
		cgstrSecondValueNm	= "valTyubunrui"								'中分類リストボックスVALUE JAVA格納配列名
		cgstrSecondTextNm = "txtTyubunrui"									'中分類リストボックスTEXT JAVA格納配列名
		cgstrSecondCountNm	= "cntTyubunrui"								'中分類リスト組織上位毎カウント JAVA格納配列名
		call csMoveArray(agstrDaiBunruiData,cgintFirst)						'配列セット(大分類)
		call csMoveArray(agstrTyuBunruiData,cgintSecond)					'配列セット(中分類)
		call csMakeSecondArray(agblnResultFlg,aglngTotalData,0,0,1,2)		'Java配列セット
		'コンボ関数呼び出し
		Call csChgSecondListValue

	end select	


	'*-*-*-*-*-*-*-*-*-*-*-*
	' 配送部門マスタチェック
	'*-*-*-*-*-*-*-*-*-*-*-*

	agstrSql = " SELECT" & _
			   " 店舗CD" & _
			   ",店舗名称" & _
			   " FROM M_店舗" & _
			   " WHERE ((企業CD=" & aglngKigyoCd & ") AND " & _
			   " (店舗区分=2))" & _
			   " ORDER BY 企業CD,店舗CD"
			   
	agblnResultFlg = cfMkArraySearchData(agstrSql,aplngReccnt,agstrHaisouBumonData,True)

	Select Case agblnResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
'		agstrMsg = "配送部門"
'		call asErrorHTML_DATA(SQL_DATA_NONE)
'		exit function

'*********	選択なしを追加	-S-	2001/03/29	HAYASHIDA
		Redim agstrHaisouBumonData(1,0)
		agstrHaisouBumonData(0,0)="0"
		agstrHaisouBumonData(1,0)="選択なし"
'*********	選択なしを追加	-E-	2001/03/29	HAYASHIDA

	case SQL_NG
	'エラー
		call asErrorHTML_DATA(SQL_NG)
		exit function
	end select	

	'*-*-*-*-*-*-*-*-*-*-*-*
	' 単位マスタチェック
	'*-*-*-*-*-*-*-*-*-*-*-*

	agstrSql = " SELECT" & _
			   " 単位CD" & _
			   ",単位名称" & _
			   " FROM M_単位" & _
			   " ORDER BY 単位CD"

	agblnResultFlg = cfMkArraySearchData(agstrSql,aplngReccnt,agstrTaniData,True)

	Select Case agblnResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
'		agstrMsg = "単位"
'		call asErrorHTML_DATA(SQL_DATA_NONE)
'		exit function

'*********	選択なしを追加	-S-	2001/03/29	HAYASHIDA
		Redim agstrTaniData(1,0)
		agstrTaniData(0,0)="0"
		agstrTaniData(1,0)="選択なし"
'*********	選択なしを追加	-E-	2001/03/29	HAYASHIDA

	case SQL_NG
	'エラー
		call asErrorHTML_DATA(SQL_NG)
		exit function
	end select	

	'*-*-*-*-*-*-*-*-*-*-*-*
	' 棚番マスタチェック
	'*-*-*-*-*-*-*-*-*-*-*-*

	agstrSql = " SELECT" & _
			   " 棚番CD" & _
			   ",棚番名称" & _
			   " FROM M_棚番" & _
			   " WHERE 企業CD=" & aglngKigyoCd & _
			   " ORDER BY 企業CD,棚番CD"

	agblnResultFlg = cfMkArraySearchData(agstrSql,aplngReccnt,agstrTanabanData,True)

	Select Case agblnResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
'		agstrMsg = "棚番"
'		call asErrorHTML_DATA(SQL_DATA_NONE)
'		exit function

'*********	選択なしを追加	-S-	2001/03/29	HAYASHIDA
		Redim agstrTanabanData(1,0)
		agstrTanabanData(0,0)="0"
		agstrTanabanData(1,0)="選択なし"
'*********	選択なしを追加	-E-	2001/03/29	HAYASHIDA
		
	case SQL_NG
	'エラー
		call asErrorHTML_DATA(SQL_NG)
		exit function
	end select	

	'*-*-*-*-*-*-*-*-*-*-*-*
	' 仕入先マスタチェック
	'*-*-*-*-*-*-*-*-*-*-*-*

	agstrSql = " SELECT" & _
			   " 仕入先CD" & _
			   ",仕入先略称" & _
			   " FROM VM_企業仕入先" & _
			   " WHERE 企業CD=" & aglngKigyoCd & _
			   " ORDER BY 企業CD,仕入先CD"

	agblnResultFlg = cfMkArraySearchData(agstrSql,aplngReccnt,agstrSiiresakiData,True)

	Select Case agblnResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		agstrMsg = "企業仕入先"
		call asErrorHTML_DATA(SQL_DATA_NONE)
		exit function
	case SQL_NG
	'エラー
		call asErrorHTML_DATA(SQL_NG)
		exit function
	end select	

	'*-*-*-*-*-*-*-*-*-*-*-*
	' 業者食材マスタチェック
	'*-*-*-*-*-*-*-*-*-*-*-*

	agstrSql = " SELECT" & _
			   " 業者食材CD" & _
			   ",業者食材名称" & _
			   " FROM M_業者企業食材" & _
			   " WHERE 企業CD=" & aglngKigyoCd & _
			   " ORDER BY 企業CD,業者食材CD"

	agblnResultFlg = cfMkArraySearchData(agstrSql,aplngReccnt,agstrGyosyaData,True)

	Select Case agblnResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		agstrMsg = "業者食材"
		call asErrorHTML_DATA(SQL_DATA_NONE)
		exit function
	case SQL_NG
	'エラー
		call asErrorHTML_DATA(SQL_NG)
		exit function
	end select	
	
	'*-*-*-*-*-*-*-*-*-*-*-*-*-
	' 半製品区分を配列にセット
	'*-*-*-*-*-*-*-*-*-*-*-*-*-
		
		Redim agstrHanseihinData(1,1)
	
		agstrHanseihinData(0,0)="0"
		agstrHanseihinData(0,1)="1"
		agstrHanseihinData(1,0)="食材"
		agstrHanseihinData(1,1)="半製品"
	
	'*-*-*-*-*-*-*-*-*-*-*-*-*-
	' 仕入区分を配列にセット
	'*-*-*-*-*-*-*-*-*-*-*-*-*-
		
		Redim agstrSiireData(1,1)
	
		agstrSiireData(0,0)="0"
		agstrSiireData(0,1)="1"
		agstrSiireData(1,0)="仕入"
		agstrSiireData(1,1)="本部出庫"
	
	'*-*-*-*-*-*-*-*-*-*-*-*-*-
	' 経費区分を配列にセット
	'*-*-*-*-*-*-*-*-*-*-*-*-*-

		Redim agstrKeihiData(1,1)

		agstrKeihiData(0,0)="0"
		agstrKeihiData(0,1)="1"
		agstrKeihiData(1,0)="仕入"
		agstrKeihiData(1,1)="消耗品"

	afFileDataGet = true

End Function
%>

<%
Function afGetSyokuzaiData()
'************************************************************************
'*  関数名　　: afGetSyokuzaiData
'*  版数　　　: 001
'*  機能概要　: 企業食材マスタゲット
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/02 Ver 001 版数を001とする  by 林田
'************************************************************************
	Dim aplngReccnt
	Dim apintCnt

	afGetSyokuzaiData = false

	apintCnt=0

	'***************************
	'	上半分を取り出す
	'***************************

	agstrSql = " SELECT" & _
			   " M_業者企業食材.企業食材CD" & _
			   ",CASE" & _ 
			   "	WHEN M_企業食材.企業食材名称 Is Null THEN" & _
			   "		 M_業者企業食材.企業食材名称" & _
			   "	ELSE M_企業食材.企業食材名称" & _
			   " END" & _
			   ",CASE" & _ 
			   "	WHEN M_企業食材.企業食材ｶﾅ名称 Is Null THEN" & _
			   "		 M_業者企業食材.企業食材ｶﾅ名称" & _
			   "	ELSE M_企業食材.企業食材ｶﾅ名称" & _
			   " END" & _
			   ",M_企業食材.半製品区分" & _
			   ",CASE WHEN M_企業食材.新仕入先開始日 > '" & Format(now,"yyyy/mm/dd") & "'" & _
			   "	THEN M_業者企業食材_1.規格 ELSE M_業者企業食材_2.規格 END " & _
			   ",CASE WHEN M_企業食材.新仕入先開始日 > '" & Format(now,"yyyy/mm/dd") & "'"  & _
			   "	THEN M_業者企業食材_1.規格ｶﾅ名称 ELSE M_業者企業食材_2.規格ｶﾅ名称 END " & _
			   ",CASE WHEN M_企業食材.新仕入先開始日 > '" & Format(now,"yyyy/mm/dd") & "'"  & _
			   "	THEN M_業者企業食材_1.取扱開始日 ELSE M_業者企業食材_2.取扱開始日 END " & _
			   ",CASE WHEN M_企業食材.新仕入先開始日 > '" & Format(now,"yyyy/mm/dd") & "'"  & _
			   "	THEN M_業者企業食材_1.取扱終了日 ELSE M_業者企業食材_2.取扱終了日 END " & _
			   ",CASE WHEN M_企業食材.大分類CD IS NULL THEN M_業者企業食材.大分類CD ELSE M_企業食材.大分類CD END" & _
			   ",CASE WHEN M_企業食材.中分類CD IS NULL THEN M_業者企業食材.中分類CD ELSE M_企業食材.中分類CD END" & _
			   ",M_企業食材.配送部門CD" & _
			   ",M_企業食材.調理単位CD" & _
			   ",M_企業食材.調理倍率" & _
			   ",M_企業食材.廃棄率" & _
			   ",M_企業食材.仕入区分" & _
			   ",M_企業食材.経費区分" & _
			   ",M_企業食材.棚番CD"
			   
	agstrSql = agstrSql & ",M_業者企業食材_1.業者CD" & _
						  ",M_業者企業食材_2.業者CD" & _
						  ",M_業者企業食材_1.業者食材CD" & _
						  ",M_業者企業食材_2.業者食材CD" & _
						  ",CASE" & _ 
						  "	 WHEN M_企業食材.新食材ID=0 THEN" & _
						  "		 M_業者企業食材.取扱開始日" & _
						  "	 ELSE M_企業食材.新仕入先開始日" & _
						  " END" & _
						  ",M_企業食材.旧食材ID" & _
						  ",M_企業食材.新食材ID"

	agstrSql = agstrSql & ",M_企業食材.本部在庫単位" & _
						  ",M_企業食材.本部発注単位" & _
						  ",M_企業食材.本部入数" & _
						  ",M_企業食材.振替単価" 

	agstrSql = agstrSql & _
			   " FROM ((M_業者企業食材 LEFT JOIN M_企業食材 ON" & _
			   " (M_業者企業食材.企業CD = M_企業食材.企業CD) AND" & _
			   " (M_業者企業食材.企業食材CD = M_企業食材.企業食材CD))" & _
			   " LEFT JOIN M_業者企業食材 AS M_業者企業食材_1 ON" & _
			   " M_企業食材.旧食材ID = M_業者企業食材_1.食材ID)" & _
			   " LEFT JOIN M_業者企業食材 AS M_業者企業食材_2 ON" & _
			   " M_企業食材.新食材ID = M_業者企業食材_2.食材ID" & _
			   " WHERE ((M_業者企業食材.企業CD=" & aglngKigyoCd & ") AND" & _
			   " (M_業者企業食材.企業食材CD='" & agintSyokuzaiCd & "')"

	if (agstrProgID = "GMF220") or (agstrProgID = "GMF480") then
		agstrSql = agstrSql & _
				   " AND (M_企業食材.企業食材CD='" & agintSyokuzaiCd & "'))"
	else
		agstrSql = agstrSql & _
				   " AND (M_業者企業食材.食材ID=" & aglngID & "))"
	end if
	agblnResultFlg = cfMkArraySearchData(agstrSql,aplngReccnt,agstrTblData,True)

	Select Case agblnResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		agstrMsg = "業者食材"
		call asErrorHTML_DATA(SQL_DATA_NONE)
		exit function
	case SQL_NG
	'エラー
		call asErrorHTML_DATA(SQL_NG)
		exit function
	case else
		apintCnt=1
	end select	

	'企業食材マスタデータが存在する場合、名称を格納し直す
	if (agintFlg <> DATA_INS_INS) AND (agintFlg <> DATA_INS_UPD) then
		agstrTblData(1,0) = agstrSyokuzaiData(1,0)
		agstrTblData(2,0) = agstrSyokuzaiData(2,0)
	end if

	'仕入先コード・業者食材コードを抽出
	if aglngKyuSyokuzaiCd = "" then
		if isnull(agstrTblData(17,0)) = true then
			aglngKyuSiireCd = 0
			aglngKyuID = 0
		else
			aglngKyuSiireCd = agstrTblData(17,0)
			aglngKyuID      = agstrTblData(22,0)
		end if
		if isnull(agstrTblData(19,0)) = true then
			aglngKyuSyokuzaiCd = 0
		else
			aglngKyuSyokuzaiCd = agstrTblData(19,0)
		end if
	end if

	if aglngSinSyokuzaiCd = "" then
		if aglngSinSiireCd = "" then
			if isnull(agstrTblData(18,0)) = true then
				aglngSinSiireCd = 0
				aglngSinID      = 0
			else
				aglngSinSiireCd = agstrTblData(18,0)
				aglngSinID      = agstrTblData(23,0)
			end if
			if isnull(agstrTblData(20,0)) = false then
				aglngSinSyokuzaiCd = agstrTblData(20,0)
			end if
		end if
	end if

	'***************************
	'	下半分を取り出す
	'***************************
	
	for agintIndx = 0 to 1
		
		if (agstrProgID = "GMF220") or (agstrProgID = "GMF480") then
		
			agstrSql = " SELECT" & _
					   " M_業者企業食材.新単価開始日" & _
					   ",M_業者企業食材.業者新単価開始日" & _
					   ",M_業者企業食材.本部旧売価" & _
					   ",M_業者企業食材.業者本部旧売価" & _
					   ",M_業者企業食材.本部新売価" & _
					   ",M_業者企業食材.業者本部新売価" & _
					   ",M_業者企業食材.店舗旧売価" & _
					   ",M_業者企業食材.業者店舗旧売価" & _
					   ",M_業者企業食材.店舗新売価" & _
					   ",M_業者企業食材.業者店舗新売価" & _
					   ",M_業者企業食材.前回新単価開始日" & _
					   ",M_業者企業食材.業者前回新単価開始日" & _
					   ",M_業者企業食材.前回本部旧売価" & _
					   ",M_業者企業食材.業者前回本部旧売価" & _
					   ",M_業者企業食材.前回本部新売価" & _
					   ",M_業者企業食材.業者前回本部新売価" & _
					   ",M_業者企業食材.前回店舗旧売価" & _
					   ",M_業者企業食材.業者前回店舗旧売価" & _
					   ",M_業者企業食材.前回店舗新売価" & _
					   ",M_業者企業食材.業者前回店舗新売価" & _
					   ",M_業者企業食材.単価単位" & _
					   ",M_業者企業食材.発注単位" & _
					   ",M_業者企業食材.発注入数" & _
					   ",M_業者企業食材.消費税区分" & _
					   ",M_業者企業食材.業者食材CD" & _
					   ",M_業者企業食材.業者食材名称" & _
					   ",VM_企業仕入先.仕入先略称" & _
					   ",M_業者企業食材.諸口区分" & _ 
					   ",M_業者企業食材.業者相場品区分" & _  
					   ",M_業者企業食材.相場品区分" & _  
					   ",M_業者企業食材.業者単価単位" & _  
					   ",M_業者企業食材.業者発注単位" & _  
					   ",M_業者企業食材.業者発注入数" & _  
					   ",M_業者企業食材.業者消費税区分" & _    
					   ",M_業者企業食材.企業食材名称" & _    
					   ",M_業者企業食材.企業食材ｶﾅ名称" & _   
					   ",M_大分類.大分類名称" & _    
					   ",M_中分類.中分類名称" & _ 
					   ",M_業者企業食材.大分類CD" & _    
					   ",M_業者企業食材.中分類CD"   

		else							   
					
			'業者食材更新一覧から画面が表示され、
			'すでに企業食材マスタが存在していて、
			'現状表示のとき
			if (agstrProgID = "GMF430") AND (agintFlg = DATA_INS_UPD) AND (agintIndx = 0) then
			
				agstrSql = " SELECT" & _
						   " M_業者企業食材.新単価開始日" & _
						   ",M_業者企業食材.業者新単価開始日" & _
						   ",M_業者企業食材.本部旧売価" & _
						   ",M_業者企業食材.業者本部旧売価" & _
						   ",M_業者企業食材.本部新売価" & _
						   ",M_業者企業食材.業者本部新売価" & _
						   ",M_業者企業食材.店舗旧売価" & _
						   ",M_業者企業食材.業者店舗旧売価" & _
						   ",M_業者企業食材.店舗新売価" & _
						   ",M_業者企業食材.業者店舗新売価" & _
						   ",M_業者企業食材.前回新単価開始日" & _
						   ",M_業者企業食材.業者前回新単価開始日" & _
						   ",M_業者企業食材.前回本部旧売価" & _
						   ",M_業者企業食材.業者前回本部旧売価" & _
						   ",M_業者企業食材.前回本部新売価" & _
						   ",M_業者企業食材.業者前回本部新売価" & _
						   ",M_業者企業食材.前回店舗旧売価" & _
						   ",M_業者企業食材.業者前回店舗旧売価" & _
						   ",M_業者企業食材.前回店舗新売価" & _
						   ",M_業者企業食材.業者前回店舗新売価" & _
						   ",M_業者企業食材.単価単位" & _
						   ",M_業者企業食材.発注単位" & _
						   ",M_業者企業食材.発注入数" & _
						   ",M_業者企業食材.消費税区分" & _
						   ",M_業者企業食材.業者食材CD" & _
						   ",M_業者企業食材.業者食材名称" & _ 
						   ",VM_企業仕入先.仕入先略称" & _
						   ",M_業者企業食材.諸口区分" & _ 
						   ",M_業者企業食材.業者相場品区分" & _
						   ",M_業者企業食材.相場品区分" & _  
						   ",M_業者企業食材.業者単価単位" & _  
						   ",M_業者企業食材.業者発注単位" & _  
						   ",M_業者企業食材.業者発注入数" & _  
						   ",M_業者企業食材.業者消費税区分" & _    
						   ",M_業者企業食材.企業食材名称" & _    
						   ",M_業者企業食材.企業食材ｶﾅ名称" & _    
						   ",M_大分類.大分類名称" & _    
					       ",M_中分類.中分類名称" & _ 
					       ",M_業者企業食材.大分類CD" & _    
					       ",M_業者企業食材.中分類CD"   
			
			else

				agstrSql = " SELECT" & _
						   " M_業者企業食材.業者新単価開始日" & _
						   ",M_業者企業食材.業者新単価開始日" & _
						   ",M_業者企業食材.業者本部旧売価" & _
						   ",M_業者企業食材.業者本部旧売価" & _
						   ",M_業者企業食材.業者本部新売価" & _
						   ",M_業者企業食材.業者本部新売価" & _
						   ",M_業者企業食材.業者店舗旧売価" & _
						   ",M_業者企業食材.業者店舗旧売価" & _
						   ",M_業者企業食材.業者店舗新売価" & _
						   ",M_業者企業食材.業者店舗新売価" & _
						   ",M_業者企業食材.業者前回新単価開始日" & _
						   ",M_業者企業食材.業者前回新単価開始日" & _
						   ",M_業者企業食材.業者前回本部旧売価" & _
						   ",M_業者企業食材.業者前回本部旧売価" & _
						   ",M_業者企業食材.業者前回本部新売価" & _
						   ",M_業者企業食材.業者前回本部新売価" & _
						   ",M_業者企業食材.業者前回店舗旧売価" & _
						   ",M_業者企業食材.業者前回店舗旧売価" & _
						   ",M_業者企業食材.業者前回店舗新売価" & _
						   ",M_業者企業食材.業者前回店舗新売価" & _
						   ",M_業者企業食材.業者単価単位" & _
						   ",M_業者企業食材.業者発注単位" & _
						   ",M_業者企業食材.業者発注入数" & _
						   ",M_業者企業食材.業者消費税区分" & _
						   ",M_業者企業食材.業者食材CD" & _
						   ",M_業者企業食材.業者食材名称" & _ 
						   ",VM_企業仕入先.仕入先略称" & _
						   ",M_業者企業食材.諸口区分" & _ 
						   ",M_業者企業食材.業者相場品区分" & _
						   ",M_業者企業食材.相場品区分" & _  
						   ",M_業者企業食材.業者単価単位" & _  
						   ",M_業者企業食材.業者発注単位" & _  
						   ",M_業者企業食材.業者発注入数" & _  
						   ",M_業者企業食材.業者消費税区分" & _    
						   ",M_業者企業食材.企業食材名称" & _    
						   ",M_業者企業食材.企業食材ｶﾅ名称" & _    
						   ",M_大分類.大分類名称" & _    
					       ",M_中分類.中分類名称" & _ 
					       ",M_業者企業食材.大分類CD" & _    
					       ",M_業者企業食材.中分類CD"   

			end if

		end if

		agstrSql = agstrSql & _
				   " FROM M_業者企業食材 INNER JOIN VM_企業仕入先 ON" & _
				   " (M_業者企業食材.業者CD = VM_企業仕入先.仕入先CD) AND" & _
				   " (M_業者企業食材.企業CD = VM_企業仕入先.企業CD)" & _
				   " LEFT JOIN M_大分類 ON " & _
				   " M_業者企業食材.企業CD = M_大分類.企業CD " & _
				   " AND M_業者企業食材.大分類CD = M_大分類.大分類CD " & _
				   " LEFT JOIN M_中分類 ON " & _
				   " M_業者企業食材.企業CD = M_中分類.企業CD " & _
				   " AND M_業者企業食材.大分類CD = M_中分類.大分類CD " & _
				   " AND M_業者企業食材.中分類CD = M_中分類.中分類CD " 

		if cint(agintIndx) = 0 then
			agstrSql = agstrSql & _
					   " WHERE M_業者企業食材.食材ID=" & aglngKyuID

			agblnResultFlg = cfMkArraySearchData(agstrSql,aplngReccnt,agstrKyuTblData,True)

		else
			agstrSql = agstrSql & _
					   " WHERE M_業者企業食材.食材ID=" & aglngSinID

			agblnResultFlg = cfMkArraySearchData(agstrSql,aplngReccnt,agstrSinTblData,True)

		end if		   

		Select Case agblnResultFlg
		case SQL_DATA_NONE,SQL_DATA_DEL
		'データ無し処理
			if agintIndx = 0 then	
				Redim agstrKyuTblData(COL_LAST,0)
			else	
				Redim agstrSinTblData(COL_LAST,0)
			end if	
		case SQL_NG
		'エラー
			call asErrorHTML_DATA(SQL_NG)
			exit function
		end select	

	next

	'******************************************************
	'	単価単位コード・発注単位コード・消費税区分を抽出する
	'******************************************************

	if afGetMeisyo(agstrKyuTblData(COL_G_TANKATANI,0),agstrKyuTblData(COL_G_TANKATANI,0))=false then exit function
	if afGetMeisyo(agstrSinTblData(COL_G_TANKATANI,0),agstrSinTblData(COL_G_TANKATANI,0))=false then exit function
	if afGetMeisyo(agstrKyuTblData(COL_G_HATTYUTANI,0),agstrKyuTblData(COL_G_HATTYUTANI,0))=false then exit function
	if afGetMeisyo(agstrSinTblData(COL_G_HATTYUTANI,0),agstrSinTblData(COL_G_HATTYUTANI,0))=false then exit function

	agstrZeiKbnTbl(0,0) = "0"
	agstrZeiKbnTbl(1,0) = "外税"
	agstrZeiKbnTbl(0,1) = "1"
	agstrZeiKbnTbl(1,1) = "内税"
	agstrZeiKbnTbl(0,2) = "2"
	agstrZeiKbnTbl(1,2) = "非課税"
	
	
	Select Case agstrKyuTblData(COL_G_ZEIKBN,0)
	Case "0"
		agstrKyuTblData(COL_G_ZEIKBN,0) = "外税"
	Case "1"
		agstrKyuTblData(COL_G_ZEIKBN,0) = "内税"
	Case "2"
		agstrKyuTblData(COL_G_ZEIKBN,0) = "非課税"
	End Select

	Select Case agstrSinTblData(COL_G_ZEIKBN,0)
	Case "0"
		agstrSinTblData(COL_G_ZEIKBN,0) = "外税"
	Case "1"
		agstrSinTblData(COL_G_ZEIKBN,0) = "内税"
	Case "2"
		agstrSinTblData(COL_G_ZEIKBN,0) = "非課税"
	End Select
	
	
	if 	agintKOSoubahinKbn <>"" then
		agstrKyuTblData(COL_SYOKUTI,0) = agintSyokutiKbn
		agstrSinTblData(COL_SYOKUTI,0) = agintNewSyokutiKbn
		agstrKyuTblData(COL_K_SOUBA,0) = agintKOSoubahinKbn
		agstrSinTblData(COL_K_SOUBA,0) = agintKNSoubahinKbn
		agstrKyuTblData(COL_G_SOUBAKBN,0) = agintGOSoubahinKbn
		agstrSinTblData(COL_G_SOUBAKBN,0) = agintGNSoubahinKbn

		agstrKyuTblData(COL_K_TANKATANI,0) = aglngKGTani
		agstrSinTblData(COL_K_TANKATANI,0) = aglngKHTani
		agstrKyuTblData(COL_K_HATTYUTANI,0) = aglngKGHTani
		agstrSinTblData(COL_K_HATTYUTANI,0) = aglngKHHTani
		agstrKyuTblData(COL_K_HATTYUIRISU,0) = aglngKGIrisu
		agstrSinTblData(COL_K_HATTYUIRISU,0) = aglngKHIrisu
		agstrKyuTblData(COL_K_ZEIKBN,0) = aglngKGZeiKbn
		agstrSinTblData(COL_K_ZEIKBN,0) = aglngKHZeiKbn
	end if

	afGetSyokuzaiData = true

End function
%>

<%
Function afGetMeisyo(aplngTanni,apstrKekka)
'************************************************************************
'*  関数名　　: afGetMeisyo
'*  版数　　　: 001
'*  機能概要　: 単価単位コード・発注単位コード・消費税区分を抽出する
'*  引数　　　: aplngTanni(IN,OUT):単位コード
'*  戻り値　　: aplngTanni→単位名称
'*  備考　　　:
'*  更新履歴　: 2001/03/02 Ver 001 版数を001とする  by 林田
'************************************************************************

	afGetMeisyo = false
	
		if (aplngTanni = "") or isnull(aplngTanni)=true then
			apstrKekka = null
			afGetMeisyo = true
			exit function
		end if

		agstrSql = " SELECT 単位名称" & _
				   " FROM M_単位" & _
				   " WHERE 単位CD=" & aplngTanni
	
		if cfGetSearchData(agstrSql,apstrKekka,true) <> SQL_SUCCESS then 
			apstrKekka = null
			exit function
		end if
	
	afGetMeisyo = true

End function
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: asEditHTML
'*  版数　　　: 001
'*  機能概要　: 明細表示時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/02 Ver 001 版数を001とする  by 林田
'************************************************************************
	Dim apstrEnable
	Dim xTemp
	
	'ASPITで入ったとき以外は削除ボタンを押せないようにする
	if cstr(Session("ComType"))=CON_ASPIT then
		apstrEnable=""
	else
		apstrEnable="disabled"
	end if

	call asHaisouHTML 

	'HTML作成
	'親子コンボボックス作成
	'配送部門情報セット
	'新仕入先開始日セット
	'旧・新食材情報セット
%>
	<body onload="CommandRedrawOK('<%=aglngKigyoCd%>','<%=agintSyokuzaiCd%>','<%=Request("selHyoujiList")%>','<%=agstrProgID%>','<%=Request("hdnTankaFlg")%>');
				  csChgSecondListValue(frmKakunin.selTyubunrui,frmKakunin.selDaibunrui.selectedIndex,<%=aglngTyubunruiCd%>,true,true,valTyubunrui,txtTyubunrui,cntTyubunrui);
				  afChangeInfo(document.frmKakunin.selHaisoBumon.value);
				  afEditHTML_Taisyobi_HTML('<%=agstrSinKaishiY%>','SinKaishiYID','selSinSiireKaishiY',
				  '<%=agstrSinKaishiM%>','SinKaishiMID','selSinSiireKaishiM',
				  '<%=agstrSinKaishiD%>','SinKaishiDID','selSinSiireKaishiD','1',<%=agintFlg%>);
				  afSyokuzaiSet('<%=aglngKyuSiireCd%>',
								'<%=aglngKyuSyokuzaiCd%>',
								'<%=cfSetSpace(agstrKyuTblData(COL_G_SYOKUZAINM,0))%>',
								'<%=cfSetSpace(agstrGKaishi)%>',
								'<%=cfSetSpace(agstrKyuTblData(COL_G_SINTANKAKAISI,0))%>',
								'<%=aglngKGHBaika%>',
								'<%=FormatNumber(cfSetZero(agstrKyuTblData(COL_G_HTANKA,0)),2,-1)%>',
								'<%=aglngKGHSinBaika%>',
								'<%=FormatNumber(cfSetZero(agstrKyuTblData(COL_G_NHTANKA,0)),2,-1)%>',
								'<%=aglngKGTBaika%>',
								'<%=FormatNumber(cfSetZero(agstrKyuTblData(COL_G_TTANKA,0)),2,-1)%>',
								'<%=aglngKGTSinBaika%>',
								'<%=FormatNumber(cfSetZero(agstrKyuTblData(COL_G_NTTANKA,0)),2,-1)%>',
								'<%=cfSetSpace(agstrKyuTblData(COL_K_ZSINTANKAKAISI,0))%>',
								'<%=cfSetSpace(agstrKyuTblData(COL_G_ZSINTANKAKAISI,0))%>',
								'<%=FormatNumber(cfSetZero(agstrKyuTblData(COL_K_ZHTANKA,0)),2,-1)%>',
								'<%=FormatNumber(cfSetZero(agstrKyuTblData(COL_G_ZHTANKA,0)),2,-1)%>',
								'<%=FormatNumber(cfSetZero(agstrKyuTblData(COL_K_ZNHTANKA,0)),2,-1)%>',
								'<%=FormatNumber(cfSetZero(agstrKyuTblData(COL_G_ZNHTANKA,0)),2,-1)%>',
								'<%=FormatNumber(cfSetZero(agstrKyuTblData(COL_K_ZTTANKA,0)),2,-1)%>',
								'<%=FormatNumber(cfSetZero(agstrKyuTblData(COL_G_ZTTANKA,0)),2,-1)%>',
								'<%=FormatNumber(cfSetZero(agstrKyuTblData(COL_K_ZNTTANKA,0)),2,-1)%>',
								'<%=FormatNumber(cfSetZero(agstrKyuTblData(COL_G_ZNTTANKA,0)),2,-1)%>',
								'<%=cfSetSpace(agstrKyuTblData(COL_G_TANKATANI,0))%>',
								'<%=cfSetSpace(agstrKyuTblData(COL_G_HATTYUTANI,0))%>',
								'<%=FormatNumber(cfSetZero(agstrKyuTblData(COL_G_HATTYUIRISU,0)),3,-1)%>',
								'<%=cfSetSpace(agstrKyuTblData(COL_G_ZEIKBN,0))%>',
								'<%=cfSetSpace(agstrKyuTblData(COL_G_RYAKUSYO,0))%>','<%=aglngKyuID%>',1,<%=agintFlg%>,
								'<%=cfSetSpace(agstrKyuTblData(COL_SYOKUTI,0))%>',
								'<%=cfSetSpace(agstrKyuTblData(COL_K_SOUBA,0))%>',
								'<%=cfSetSpace(agstrKyuTblData(COL_G_SOUBAKBN,0))%>',
								'<%=cfSetSpace(agstrKyuTblData(COL_K_TANKATANI,0))%>',
								'<%=cfSetSpace(agstrKyuTblData(COL_K_HATTYUTANI,0))%>',
								'<%=cfSetSpace(agstrKyuTblData(COL_K_HATTYUIRISU,0))%>',
								'<%=cfSetSpace(agstrKyuTblData(COL_K_ZEIKBN,0))%>',
								'<%=cfSetSpace(agstrKyuTblData(COL_G_KSYOKUZAINM,0))%>',
								'<%=cfSetSpace(agstrKyuTblData(COL_G_KSYOKUZAIKANANM,0))%>',
								'<%=cfSetSpace(agstrKyuTblData(COL_G_DAIBUNRUINM,0))%>',
								'<%=cfSetSpace(agstrKyuTblData(COL_G_DAIBUNRUICD,0))%>',
								'<%=cfSetSpace(agstrKyuTblData(COL_G_CHUBUNRUINM,0))%>',
								'<%=cfSetSpace(agstrKyuTblData(COL_G_CHUBUNRUICD,0))%>'
								);
				  afSyokuzaiSet('<%=aglngSinSiireCd%>',
								'<%=aglngSinSyokuzaiCd%>',
								'<%=cfSetSpace(agstrSinTblData(COL_G_SYOKUZAINM,0))%>',
								'<%=cfSetSpace(agstrHKaishi)%>',
								'<%=cfSetSpace(agstrSinTblData(COL_G_SINTANKAKAISI,0))%>',
								'<%=aglngKHHBaika%>',
								'<%=FormatNumber(cfSetZero(agstrSinTblData(COL_G_HTANKA,0)),2,-1)%>',
								'<%=aglngKHHSinBaika%>',
								'<%=FormatNumber(cfSetZero(agstrSinTblData(COL_G_NHTANKA,0)),2,-1)%>',
								'<%=aglngKHTBaika%>',
								'<%=FormatNumber(cfSetZero(agstrSinTblData(COL_G_TTANKA,0)),2,-1)%>',
								'<%=aglngKHTSinBaika%>',
								'<%=FormatNumber(cfSetZero(agstrSinTblData(COL_G_NTTANKA,0)),2,-1)%>',
								'<%=cfSetSpace(agstrSinTblData(COL_K_ZSINTANKAKAISI,0))%>',
								'<%=cfSetSpace(agstrSinTblData(COL_G_ZSINTANKAKAISI,0))%>',
								'<%=FormatNumber(cfSetZero(agstrSinTblData(COL_K_ZHTANKA,0)),2,-1)%>',
								'<%=FormatNumber(cfSetZero(agstrSinTblData(COL_G_ZHTANKA,0)),2,-1)%>',
								'<%=FormatNumber(cfSetZero(agstrSinTblData(COL_K_ZNHTANKA,0)),2,-1)%>',
								'<%=FormatNumber(cfSetZero(agstrSinTblData(COL_G_ZNHTANKA,0)),2,-1)%>',
								'<%=FormatNumber(cfSetZero(agstrSinTblData(COL_K_ZTTANKA,0)),2,-1)%>',
								'<%=FormatNumber(cfSetZero(agstrSinTblData(COL_G_ZTTANKA,0)),2,-1)%>',
								'<%=FormatNumber(cfSetZero(agstrSinTblData(COL_K_ZNTTANKA,0)),2,-1)%>',
								'<%=FormatNumber(cfSetZero(agstrSinTblData(COL_G_ZNTTANKA,0)),2,-1)%>',
								'<%=cfSetSpace(agstrSinTblData(COL_G_TANKATANI,0))%>',
								'<%=cfSetSpace(agstrSinTblData(COL_G_HATTYUTANI,0))%>',
								'<%=FormatNumber(cfSetZero(agstrSinTblData(COL_G_HATTYUIRISU,0)),3,-1)%>',
								'<%=cfSetSpace(agstrSinTblData(COL_G_ZEIKBN,0))%>',
								'<%=cfSetSpace(agstrSinTblData(COL_G_RYAKUSYO,0))%>','<%=aglngSinID%>',2,<%=agintFlg%>,
								'<%=cfSetSpace(agstrSinTblData(COL_SYOKUTI,0))%>',
								'<%=cfSetSpace(agstrSinTblData(COL_K_SOUBA,0))%>',
								'<%=cfSetSpace(agstrSinTblData(COL_G_SOUBAKBN,0))%>',
								'<%=cfSetSpace(agstrSinTblData(COL_K_TANKATANI,0))%>',
								'<%=cfSetSpace(agstrSinTblData(COL_K_HATTYUTANI,0))%>',
								'<%=cfSetSpace(agstrSinTblData(COL_K_HATTYUIRISU,0))%>',
								'<%=cfSetSpace(agstrSinTblData(COL_K_ZEIKBN,0))%>',
								'<%=cfSetSpace(agstrSinTblData(COL_G_KSYOKUZAINM,0))%>',
								'<%=cfSetSpace(agstrSinTblData(COL_G_KSYOKUZAIKANANM,0))%>',
								'<%=cfSetSpace(agstrSinTblData(COL_G_DAIBUNRUINM,0))%>',
								'<%=cfSetSpace(agstrSinTblData(COL_G_DAIBUNRUICD,0))%>',
								'<%=cfSetSpace(agstrSinTblData(COL_G_CHUBUNRUINM,0))%>',
								'<%=cfSetSpace(agstrSinTblData(COL_G_CHUBUNRUICD,0))%>'
								);"
		  onUnload="asCloseSubwin();asWindowChk();">
	<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
	  <center>
	  	  <p align="center">
	　<table align=center border=0 cellPadding=0 cellSpacing=2 width="340px">
	  
<%	'更新・削除モード 
	if (agintFlg <> DATA_INS_INS) then
%>
			<td align="center">
				<input type="button" value="更新" name="btnKoushin" 
					   style="HEIGHT: 25px; WIDTH: 110px" 
					   onclick="frmKakunin.hidPhase.value=3;
						 if (afChkKakunin(<%=agintFlg%>)){
							if (afDataSet(<%=agintFlg%>)){
								afSubmit('kakunin.asp');}}" id="btnKoushin">
			</td>

			<td align="center">
				<input type="button" value="入力リセット" 
					   style="HEIGHT: 25px; WIDTH: 110px" 
					   id="reset1" name="reset1" 
					   onclick="reset();afSyokuzaiSet('<%=aglngKyuSiireCd%>',
											  '<%=aglngKyuSyokuzaiCd%>',
											  '<%=cfSetSpace(agstrKyuTblData(COL_G_SYOKUZAINM,0))%>',
											  '<%=cfSetSpace(agstrGKaishi)%>',
											  '<%=cfSetSpace(agstrKyuTblData(COL_G_SINTANKAKAISI,0))%>',
											  '<%=aglngKGHBaika%>',
											  '<%=FormatNumber(cfSetZero(agstrKyuTblData(COL_G_HTANKA,0)),2,-1)%>',
											  '<%=aglngKGHSinBaika%>',
											  '<%=FormatNumber(cfSetZero(agstrKyuTblData(COL_G_NHTANKA,0)),2,-1)%>',
											  '<%=aglngKGTBaika%>',
											  '<%=FormatNumber(cfSetZero(agstrKyuTblData(COL_G_TTANKA,0)),2,-1)%>',
											  '<%=aglngKGTSinBaika%>',
											  '<%=FormatNumber(cfSetZero(agstrKyuTblData(COL_G_NTTANKA,0)),2,-1)%>',
											  '<%=cfSetSpace(agstrKyuTblData(COL_K_ZSINTANKAKAISI,0))%>',
											  '<%=cfSetSpace(agstrKyuTblData(COL_G_ZSINTANKAKAISI,0))%>',
											  '<%=FormatNumber(cfSetZero(agstrKyuTblData(COL_K_ZHTANKA,0)),2,-1)%>',
											  '<%=FormatNumber(cfSetZero(agstrKyuTblData(COL_G_ZHTANKA,0)),2,-1)%>',
											  '<%=FormatNumber(cfSetZero(agstrKyuTblData(COL_K_ZNHTANKA,0)),2,-1)%>',
											  '<%=FormatNumber(cfSetZero(agstrKyuTblData(COL_G_ZNHTANKA,0)),2,-1)%>',
											  '<%=FormatNumber(cfSetZero(agstrKyuTblData(COL_K_ZTTANKA,0)),2,-1)%>',
											  '<%=FormatNumber(cfSetZero(agstrKyuTblData(COL_G_ZTTANKA,0)),2,-1)%>',
											  '<%=FormatNumber(cfSetZero(agstrKyuTblData(COL_K_ZNTTANKA,0)),2,-1)%>',
											  '<%=FormatNumber(cfSetZero(agstrKyuTblData(COL_G_ZNTTANKA,0)),2,-1)%>',
											  '<%=cfSetSpace(agstrKyuTblData(COL_G_TANKATANI,0))%>',
											  '<%=cfSetSpace(agstrKyuTblData(COL_G_HATTYUTANI,0))%>',
											  '<%=FormatNumber(cfSetZero(agstrKyuTblData(COL_G_HATTYUIRISU,0)),3,-1)%>',
											  '<%=cfSetSpace(agstrKyuTblData(COL_G_ZEIKBN,0))%>',
											  '<%=cfSetSpace(agstrKyuTblData(COL_G_RYAKUSYO,0))%>','<%=aglngKyuID%>',1,<%=agintFlg%>,
											  '<%=cfSetSpace(agstrKyuTblData(COL_SYOKUTI,0))%>',
											  '<%=cfSetSpace(agstrKyuTblData(COL_K_SOUBA,0))%>',
											  '<%=cfSetSpace(agstrKyuTblData(COL_G_SOUBAKBN,0))%>',
											  '<%=cfSetSpace(agstrKyuTblData(COL_K_TANKATANI,0))%>',
											  '<%=cfSetSpace(agstrKyuTblData(COL_K_HATTYUTANI,0))%>',
											  '<%=cfSetSpace(agstrKyuTblData(COL_K_HATTYUIRISU,0))%>',
											  '<%=cfSetSpace(agstrKyuTblData(COL_K_ZEIKBN,0))%>',
											  '<%=cfSetSpace(agstrKyuTblData(COL_G_KSYOKUZAINM,0))%>',
											  '<%=cfSetSpace(agstrKyuTblData(COL_G_KSYOKUZAIKANANM,0))%>',
											  '<%=cfSetSpace(agstrKyuTblData(COL_G_DAIBUNRUINM,0))%>',
											  '<%=cfSetSpace(agstrKyuTblData(COL_G_DAIBUNRUICD,0))%>',
											  '<%=cfSetSpace(agstrKyuTblData(COL_G_CHUBUNRUINM,0))%>',
											  '<%=cfSetSpace(agstrKyuTblData(COL_G_CHUBUNRUICD,0))%>'
											  );
								afSyokuzaiSet('<%=aglngSinSiireCd%>',
											  '<%=aglngSinSyokuzaiCd%>',
											  '<%=cfSetSpace(agstrSinTblData(COL_G_SYOKUZAINM,0))%>',
											  '<%=cfSetSpace(agstrHKaishi)%>',
											  '<%=cfSetSpace(agstrSinTblData(COL_G_SINTANKAKAISI,0))%>',
											  '<%=aglngKHHBaika%>',
											  '<%=FormatNumber(cfSetZero(agstrSinTblData(COL_G_HTANKA,0)),2,-1)%>',
											  '<%=aglngKHHSinBaika%>',
											  '<%=FormatNumber(cfSetZero(agstrSinTblData(COL_G_NHTANKA,0)),2,-1)%>',
											  '<%=aglngKHTBaika%>',
											  '<%=FormatNumber(cfSetZero(agstrSinTblData(COL_G_TTANKA,0)),2,-1)%>',
											  '<%=aglngKHTSinBaika%>',
											  '<%=FormatNumber(cfSetZero(agstrSinTblData(COL_G_NTTANKA,0)),2,-1)%>',
											  '<%=cfSetSpace(agstrSinTblData(COL_K_ZSINTANKAKAISI,0))%>',
											  '<%=cfSetSpace(agstrSinTblData(COL_G_ZSINTANKAKAISI,0))%>',
											  '<%=FormatNumber(cfSetZero(agstrSinTblData(COL_K_ZHTANKA,0)),2,-1)%>',
											  '<%=FormatNumber(cfSetZero(agstrSinTblData(COL_G_ZHTANKA,0)),2,-1)%>',
											  '<%=FormatNumber(cfSetZero(agstrSinTblData(COL_K_ZNHTANKA,0)),2,-1)%>',
											  '<%=FormatNumber(cfSetZero(agstrSinTblData(COL_G_ZNHTANKA,0)),2,-1)%>',
											  '<%=FormatNumber(cfSetZero(agstrSinTblData(COL_K_ZTTANKA,0)),2,-1)%>',
											  '<%=FormatNumber(cfSetZero(agstrSinTblData(COL_G_ZTTANKA,0)),2,-1)%>',
											  '<%=FormatNumber(cfSetZero(agstrSinTblData(COL_K_ZNTTANKA,0)),2,-1)%>',
											  '<%=FormatNumber(cfSetZero(agstrSinTblData(COL_G_ZNTTANKA,0)),2,-1)%>',
											  '<%=cfSetSpace(agstrSinTblData(COL_G_TANKATANI,0))%>',
											  '<%=cfSetSpace(agstrSinTblData(COL_G_HATTYUTANI,0))%>',
											  '<%=FormatNumber(cfSetZero(agstrSinTblData(COL_G_HATTYUIRISU,0)),3,-1)%>',
											  '<%=cfSetSpace(agstrSinTblData(COL_G_ZEIKBN,0))%>',
											  '<%=cfSetSpace(agstrSinTblData(COL_G_RYAKUSYO,0))%>','<%=aglngSinID%>',2,<%=agintFlg%>,
											  '<%=cfSetSpace(agstrSinTblData(COL_SYOKUTI,0))%>',
											  '<%=cfSetSpace(agstrSinTblData(COL_K_SOUBA,0))%>',
											  '<%=cfSetSpace(agstrSinTblData(COL_G_SOUBAKBN,0))%>',
											  '<%=cfSetSpace(agstrSinTblData(COL_K_TANKATANI,0))%>',
											  '<%=cfSetSpace(agstrSinTblData(COL_K_HATTYUTANI,0))%>',
											  '<%=cfSetSpace(agstrSinTblData(COL_K_HATTYUIRISU,0))%>',
											  '<%=cfSetSpace(agstrSinTblData(COL_K_ZEIKBN,0))%>',
											  '<%=cfSetSpace(agstrSinTblData(COL_G_KSYOKUZAINM,0))%>',
											  '<%=cfSetSpace(agstrSinTblData(COL_G_KSYOKUZAIKANANM,0))%>',
											  '<%=cfSetSpace(agstrSinTblData(COL_G_DAIBUNRUINM,0))%>',
											  '<%=cfSetSpace(agstrSinTblData(COL_G_DAIBUNRUICD,0))%>',
											  '<%=cfSetSpace(agstrSinTblData(COL_G_CHUBUNRUINM,0))%>',
											  '<%=cfSetSpace(agstrSinTblData(COL_G_CHUBUNRUICD,0))%>'
											  );
							    csChgSecondListValue(frmKakunin.selTyubunrui,frmKakunin.selDaibunrui.selectedIndex,null,true,true,valTyubunrui,txtTyubunrui,cntTyubunrui);
							    afChangeInfo(<%=aglngHaisobumonCd%>);
								afEditHTML_Taisyobi_HTML('<%=agstrSinKaishiY%>','SinKaishiYID','selSinSiireKaishiY',
								'<%=agstrSinKaishiM%>','SinKaishiMID','selSinSiireKaishiM',
								'<%=agstrSinKaishiD%>','SinKaishiDID','selSinSiireKaishiD','1',<%=agintFlg%>);">
			</td>

<%
		if (agintFlg <> DATA_INS_UPD) then
%>		
			<td align="center">
				<input type="button" value="削除" 
					   style="HEIGHT: 25px; WIDTH: 110px" 
					   onclick="frmKakunin.hidPhase.value=2;
						        if (afDataSet(<%=agintFlg%>)){afSubmit('kakunin.asp');}" 
					   id="button2" name="btnDelete" <%=apstrEnable%>>
			</td>
<%
		end if

	'登録モード 
	else %>

			<td align="center">
				<input type="button" value="登録" name="btnKoushin" 
					   style="HEIGHT: 25px; WIDTH: 110px" 
					   onclick="frmKakunin.hidPhase.value=4;
						 if (afChkKakunin(<%=agintFlg%>)){
							if (afDataSet(<%=agintFlg%>)){
								afSubmit('kakunin.asp');}}" id="btnKoushin">
			</td>

			<td align="center">
				<input type="button" value="入力リセット" 
					   style="HEIGHT: 25px; WIDTH: 110px" 
					   id="reset1" name="reset1" 
					   onclick="reset();
								afSyokuzaiSet('<%=aglngKyuSiireCd%>',
											  '<%=aglngKyuSyokuzaiCd%>',
											  '<%=cfSetSpace(agstrKyuTblData(COL_G_SYOKUZAINM,0))%>',
											  '<%=cfSetSpace(agstrGKaishi)%>',
											  '<%=cfSetSpace(agstrKyuTblData(COL_G_SINTANKAKAISI,0))%>',
											  '<%=aglngKGHBaika%>',
											  '<%=FormatNumber(cfSetZero(agstrKyuTblData(COL_G_HTANKA,0)),2,-1)%>',
											  '<%=aglngKGHSinBaika%>',
											  '<%=FormatNumber(cfSetZero(agstrKyuTblData(COL_G_NHTANKA,0)),2,-1)%>',
											  '<%=aglngKGTBaika%>',
											  '<%=FormatNumber(cfSetZero(agstrKyuTblData(COL_G_TTANKA,0)),2,-1)%>',
											  '<%=aglngKGTSinBaika%>',
											  '<%=FormatNumber(cfSetZero(agstrKyuTblData(COL_G_NTTANKA,0)),2,-1)%>',
											  '<%=cfSetSpace(agstrKyuTblData(COL_K_ZSINTANKAKAISI,0))%>',
											  '<%=cfSetSpace(agstrKyuTblData(COL_G_ZSINTANKAKAISI,0))%>',
											  '<%=FormatNumber(cfSetZero(agstrKyuTblData(COL_K_ZHTANKA,0)),2,-1)%>',
											  '<%=FormatNumber(cfSetZero(agstrKyuTblData(COL_G_ZHTANKA,0)),2,-1)%>',
											  '<%=FormatNumber(cfSetZero(agstrKyuTblData(COL_K_ZNHTANKA,0)),2,-1)%>',
											  '<%=FormatNumber(cfSetZero(agstrKyuTblData(COL_G_ZNHTANKA,0)),2,-1)%>',
											  '<%=FormatNumber(cfSetZero(agstrKyuTblData(COL_K_ZTTANKA,0)),2,-1)%>',
											  '<%=FormatNumber(cfSetZero(agstrKyuTblData(COL_G_ZTTANKA,0)),2,-1)%>',
											  '<%=FormatNumber(cfSetZero(agstrKyuTblData(COL_K_ZNTTANKA,0)),2,-1)%>',
											  '<%=FormatNumber(cfSetZero(agstrKyuTblData(COL_G_ZNTTANKA,0)),2,-1)%>',
											  '<%=cfSetSpace(agstrKyuTblData(COL_G_TANKATANI,0))%>',
											  '<%=cfSetSpace(agstrKyuTblData(COL_G_HATTYUTANI,0))%>',
											  '<%=FormatNumber(cfSetZero(agstrKyuTblData(COL_G_HATTYUIRISU,0)),3,-1)%>',
											  '<%=cfSetSpace(agstrKyuTblData(COL_G_ZEIKBN,0))%>',
											  '<%=cfSetSpace(agstrKyuTblData(COL_G_RYAKUSYO,0))%>','<%=aglngKyuID%>',1,<%=agintFlg%>,
											  '<%=cfSetSpace(agstrKyuTblData(COL_SYOKUTI,0))%>',
											  '<%=cfSetSpace(agstrKyuTblData(COL_K_SOUBA,0))%>',
											  '<%=cfSetSpace(agstrKyuTblData(COL_G_SOUBAKBN,0))%>',
											  '<%=cfSetSpace(agstrKyuTblData(COL_K_TANKATANI,0))%>',
											  '<%=cfSetSpace(agstrKyuTblData(COL_K_HATTYUTANI,0))%>',
											  '<%=cfSetSpace(agstrKyuTblData(COL_K_HATTYUIRISU,0))%>',
											  '<%=cfSetSpace(agstrKyuTblData(COL_K_ZEIKBN,0))%>',
											  '<%=cfSetSpace(agstrKyuTblData(COL_G_KSYOKUZAINM,0))%>',
											  '<%=cfSetSpace(agstrKyuTblData(COL_G_KSYOKUZAIKANANM,0))%>',
											  '<%=cfSetSpace(agstrKyuTblData(COL_G_DAIBUNRUINM,0))%>',
											  '<%=cfSetSpace(agstrKyuTblData(COL_G_DAIBUNRUICD,0))%>',
											  '<%=cfSetSpace(agstrKyuTblData(COL_G_CHUBUNRUINM,0))%>',
											  '<%=cfSetSpace(agstrKyuTblData(COL_G_CHUBUNRUICD,0))%>'
											  );
								afSyokuzaiSet('<%=aglngSinSiireCd%>',
											  '<%=aglngSinSyokuzaiCd%>',
											  '<%=cfSetSpace(agstrSinTblData(COL_G_SYOKUZAINM,0))%>',
											  '<%=cfSetSpace(agstrHKaishi)%>',
											  '<%=cfSetSpace(agstrSinTblData(COL_G_SINTANKAKAISI,0))%>',
											  '<%=aglngKHHBaika%>',
											  '<%=FormatNumber(cfSetZero(agstrSinTblData(COL_G_HTANKA,0)),2,-1)%>',
											  '<%=aglngKHHSinBaika%>',
											  '<%=FormatNumber(cfSetZero(agstrSinTblData(COL_G_NHTANKA,0)),2,-1)%>',
											  '<%=aglngKHTBaika%>',
											  '<%=FormatNumber(cfSetZero(agstrSinTblData(COL_G_TTANKA,0)),2,-1)%>',
											  '<%=aglngKHTSinBaika%>',
											  '<%=FormatNumber(cfSetZero(agstrSinTblData(COL_G_NTTANKA,0)),2,-1)%>',
											  '<%=cfSetSpace(agstrSinTblData(COL_K_ZSINTANKAKAISI,0))%>',
											  '<%=cfSetSpace(agstrSinTblData(COL_G_ZSINTANKAKAISI,0))%>',
											  '<%=FormatNumber(cfSetZero(agstrSinTblData(COL_K_ZHTANKA,0)),2,-1)%>',
											  '<%=FormatNumber(cfSetZero(agstrSinTblData(COL_G_ZHTANKA,0)),2,-1)%>',
											  '<%=FormatNumber(cfSetZero(agstrSinTblData(COL_K_ZNHTANKA,0)),2,-1)%>',
											  '<%=FormatNumber(cfSetZero(agstrSinTblData(COL_G_ZNHTANKA,0)),2,-1)%>',
											  '<%=FormatNumber(cfSetZero(agstrSinTblData(COL_K_ZTTANKA,0)),2,-1)%>',
											  '<%=FormatNumber(cfSetZero(agstrSinTblData(COL_G_ZTTANKA,0)),2,-1)%>',
											  '<%=FormatNumber(cfSetZero(agstrSinTblData(COL_K_ZNTTANKA,0)),2,-1)%>',
											  '<%=FormatNumber(cfSetZero(agstrSinTblData(COL_G_ZNTTANKA,0)),2,-1)%>',
											  '<%=cfSetSpace(agstrSinTblData(COL_G_TANKATANI,0))%>',
											  '<%=cfSetSpace(agstrSinTblData(COL_G_HATTYUTANI,0))%>',
											  '<%=FormatNumber(cfSetZero(agstrSinTblData(COL_G_HATTYUIRISU,0)),3,-1)%>',
											  '<%=cfSetSpace(agstrSinTblData(COL_G_ZEIKBN,0))%>',
											  '<%=cfSetSpace(agstrSinTblData(COL_G_RYAKUSYO,0))%>','<%=aglngSinID%>',2,<%=agintFlg%>,
											  '<%=cfSetSpace(agstrSinTblData(COL_SYOKUTI,0))%>',
											  '<%=cfSetSpace(agstrSinTblData(COL_K_SOUBA,0))%>',
											  '<%=cfSetSpace(agstrSinTblData(COL_G_SOUBAKBN,0))%>',
											  '<%=cfSetSpace(agstrSinTblData(COL_K_TANKATANI,0))%>',
											  '<%=cfSetSpace(agstrSinTblData(COL_K_HATTYUTANI,0))%>',
											  '<%=cfSetSpace(agstrSinTblData(COL_K_HATTYUIRISU,0))%>',
											  '<%=cfSetSpace(agstrSinTblData(COL_K_ZEIKBN,0))%>',
											  '<%=cfSetSpace(agstrSinTblData(COL_G_KSYOKUZAINM,0))%>',
											  '<%=cfSetSpace(agstrSinTblData(COL_G_KSYOKUZAIKANANM,0))%>',
											  '<%=cfSetSpace(agstrSinTblData(COL_G_DAIBUNRUINM,0))%>',
											  '<%=cfSetSpace(agstrSinTblData(COL_G_DAIBUNRUICD,0))%>',
											  '<%=cfSetSpace(agstrSinTblData(COL_G_CHUBUNRUINM,0))%>',
											  '<%=cfSetSpace(agstrSinTblData(COL_G_CHUBUNRUICD,0))%>'
											  );
							    csChgSecondListValue(frmKakunin.selTyubunrui,frmKakunin.selDaibunrui.selectedIndex,null,true,true,valTyubunrui,txtTyubunrui,cntTyubunrui);
							    afChangeInfo(<%=aglngHaisobumonCd%>);
								afEditHTML_Taisyobi_HTML('<%=agstrSinKaishiY%>','SinKaishiYID','selSinSiireKaishiY',
								'<%=agstrSinKaishiM%>','SinKaishiMID','selSinSiireKaishiM',
								'<%=agstrSinKaishiD%>','SinKaishiDID','selSinSiireKaishiD','1',<%=agintFlg%>);">
			</td>

<% end if %>

	　</table>
	  </p>                
	  <table border="1" width="500px" height="26px" cellspacing="1" align=center
		bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
		bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> 
		bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
	  
		<!--企業食材コード-->
	    <tr>
	      <td width="22%" align="left" height="26px" bgcolor=<% = MASTER_TABLE_TITLE %>>
			<font color="white">企業食材コード</font>
		  </td>
	      <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" align="left">
			<%=agstrTblData(0,0)%>
		  </td>
	    </tr>
	  
	  
		<!--企業食材名称-->
	    <tr>
	      <td align="left" height="26px" bgcolor=<% = MASTER_TABLE_TITLE %>>
			<font color="white">企業食材名称</font>
		  </td>
	      <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" align="left">
			<input type="text" name="txtSyokuzaiNM"  style="text-align:left; HEIGHT: 22px; WIDTH: 333px"
				maxlength ="50" value="<%=cfSetSpace(agstrSyokuzaiNM)%>">
			<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">   
		  </td>
	    </tr>
	  
		<!--企業食材カナ名称-->
	    <tr>
	      <td align="left" height="26px" bgcolor=<% = MASTER_TABLE_TITLE %>>
			<font color="white">企業食材カナ名称</font>
		  </td>
	      <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" align="left">
			<input type="text" name="txtSyokuzaiKanaNM"  style="text-align:left; HEIGHT: 22px; WIDTH: 333px"
				maxlength ="50" value="<%=cfSetSpace(agstrSyokuzaiKana)%>">
			<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">   
		  </td>
	    </tr>
	  
		<!--半製品区分-->
	    <tr>
	      <td align="left" height="26px" bgcolor=<% = MASTER_TABLE_TITLE %>>
			<font color="white">半製品区分</font>
		  </td>
	      <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">食材
		  </td>
	    </tr>
	  
		<!--規格-->
	    <tr>
	      <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">規格</font>
		  </td>
	      <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" align="left">
			<%=cfSetSpace(agstrTblData(4,0))%>
		  </td>
		  </td>
	    </tr>
	  
		<!--規格カナ名称-->
	    <tr>
	      <td align="left" height="26px" bgcolor=<% = MASTER_TABLE_TITLE %>>
			<font color="white">規格カナ名称</font>
		  </td>
	      <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" align="left">
			<%=cfSetSpace(agstrTblData(5,0))%>
		  </td>
		  </td>
	    </tr>
	  
		<!--取扱開始日-->
	    <tr>
	      <td align="left" height="26px" bgcolor=<% = MASTER_TABLE_TITLE %>>
			<font color="white">取扱開始日</font>
		  </td>
	      <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" align="left">
			<%=cfSetSpaceDate(agstrTblData(6,0))%>
		  </td>
	    </tr>
	  
		<!--取扱終了日-->
	    <tr>
	      <td align="left" height="26px" bgcolor=<% = MASTER_TABLE_TITLE %>>
			<font color="white">取扱終了日</font>
		  </td>
	      <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" align="left">
			<%=cfSetSpaceDate(agstrTblData(7,0))%>
		  </td>
	    </tr>
	  
		<!--大分類-->
	    <tr>
	      <td align="left" height="26px" bgcolor=<% = MASTER_TABLE_TITLE %>>
			<font color="white">大分類</font>
		  </td>
		  <td noWrap HEIGHT="26px" bgcolor=<% = MASTER_TABLE_FIELD %>>
		  <select size="1" id="Daibunruiid" name="selDaibunrui" 
			style='HEIGHT: 22px; WIDTH: 160px' onchange="csChgSecondListValue(frmKakunin.selTyubunrui,this.selectedIndex,null,true,true,valTyubunrui,txtTyubunrui,cntTyubunrui);">
<%
			'大分類セット
'			call asEditHTML_Meisai_Select(agstrDaiBunruiData,"Daibunruiid","selDaibunrui",aglngDaibunruiCd,"csChgSecondListValue(frmKakunin.selTyubunrui,this.selectedIndex,null,true,true,valTyubunrui,txtTyubunrui,cntTyubunrui);")
			call csMakeList(agstrDaiBunruiData,0,1,aglngDaibunruiCd,true,aglngTotalData)
%>
		</tr>
	  
		<!--中分類-->
	    <tr>
	      <td align="left" height="26px" bgcolor=<% = MASTER_TABLE_TITLE %>>
			<font color="white">中分類</font>
		  </td>
		  <td noWrap HEIGHT="26px" bgcolor=<% = MASTER_TABLE_FIELD %>>
			<select size="1" id="Tyubunruiid" name="selTyubunrui" 
				style="HEIGHT: 22px; WIDTH: 160px"> 
			</select>	    
	    </tr>
	  
		<!--配送部門-->
	    <tr>
	      <td align="left" height="26px" bgcolor=<% = MASTER_TABLE_TITLE %>>
			<font color="white">配送部門</font>
		  </td>
		  <td noWrap HEIGHT="26px" bgcolor=<% = MASTER_TABLE_FIELD %>>
<%
			'配送部門セット
			call asEditHTML_Meisai_Select(agstrHaisouBumonData,"HaisoBumonid","selHaisoBumon",aglngHaisobumonCd,"afChangeInfo(document.frmKakunin.selHaisoBumon.value);")
%>
	    </tr>
	  
		<!--単位名称-->
	    <tr>
	      <td align="left" height="26px" bgcolor=<% = MASTER_TABLE_TITLE %>>
			<font color="white">調理単位</font>
		  </td>
		  <td noWrap HEIGHT="26px" bgcolor=<% = MASTER_TABLE_FIELD %>>
<%
			'単位セット
			call asEditHTML_Meisai_Select(agstrTaniData,"Taniid","selTani",aglngTanniCd,"")
%>
	    </tr>
	  
		<!--調理倍率-->
	    <tr>
	      <td align="left" height="26px" bgcolor=<% = MASTER_TABLE_TITLE %>>
			<font color="white">調理倍率</font>
		  </td>
	      <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input type="text" name="txtBairitu" size="12"  style="text-align:right" maxlength="11"
				value="<%=aglngBairitu%>">
		  </td>
	    </tr>
	  
		<!--廃棄率-->
	    <tr>
	      <td align="left" height="26px" bgcolor=<% = MASTER_TABLE_TITLE %>>
			<font color="white">廃棄率</font>
		  </td>
	      <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input type="text" name="txtHaiki" size="4"  style="text-align:right" maxlength="4"
				value="<%=aglngHaiki%>">
		  </td>
	    </tr>
	  
		<!--仕入区分-->
	    <tr>
	      <td align="left" height="26px" bgcolor=<% = MASTER_TABLE_TITLE %>>
			<font color="white">仕入区分</font>
		  </td>
	      <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
<%
			'仕入区分セット
			call asEditHTML_Meisai_Select(agstrSiireData,"SiireKBNid","selSiireKBN",agintSiireKBN,"")
%>
	    </tr>
	  
		<!--経費区分-->
	    <tr>
	      <td align="left" height="26px" bgcolor=<% = MASTER_TABLE_TITLE %>>
			<font color="white">経費区分</font>
		  </td>
	      <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
<%
			'経費区分セット
			call asEditHTML_Meisai_Select(agstrKeihiData,"KeihiKBNid","selKeihiKBN",agintKeihiKBN,"")
%>
	    </tr>
		<!--棚番-->
	    <tr>
	      <td align="left" height="26px" bgcolor=<% = MASTER_TABLE_TITLE %>>
			<font color="white">棚番</font>
		  </td>
		  <td noWrap HEIGHT="26px" bgcolor=<% = MASTER_TABLE_FIELD %>>
<%
			'棚番セット
			call asEditHTML_Meisai_Select(agstrTanabanData,"Tanabanid","selTanaban",aglngTanabanCd,"")
%>
	    </tr>
	  </table>
	  <P>
	  
	<div id="selInfo">
	</div>

	  <table border="1" width="500px" height="1" cellspacing="1" align=center>
	    <tr>
	      <td width="20%" height="26px" bgcolor=<% = MASTER_TABLE_TITLE %>>　</td>
	      <td width="39%" bgcolor="<% = MASTER_TABLE_TITLE %>" align="center" height="26px" colspan="2">
			<font color="white">現状</font>
		  </td>
	      <td bgcolor="<% = MASTER_TABLE_TITLE %>" align="center" height="26px" colspan="2">
			<font color="white">変更後</font>
		  </td>
	    </tr>
<%	
			call asMeisyoSet
%>
	  <center>
	    <tr>
	      <td width="20%" height="26px" bgcolor=<% = MASTER_TABLE_TITLE %>>　</td>
	      <td width="17%" bgcolor="<% = MASTER_TABLE_TITLE %>" align="center" height="26px">
			<font color="white">企業</font>
		  </td>
	      <td width="17%" bgcolor="<% = MASTER_TABLE_TITLE %>" align="center" height="26px">
			<font color="white">業者</font>
		  </td>
	      <td width="17%" bgcolor="<% = MASTER_TABLE_TITLE %>" align="center" height="26px">
			<font color="white">企業</font>
		  </td>
	      <td width="17%" bgcolor="<% = MASTER_TABLE_TITLE %>" align="center" height="26px">
			<font color="white">業者</font>
		  </td>
	    </tr>


<%
		'新単価開始日～店舗新売価までを作成
		call asMeisaiHTML
%>
	  
		<!--前回新単価開始日-->
	    <tr>
	      <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">前回新単価開始日</font>
		  </td>
	      <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>"
			align="left">
				<font id="idRoopGSpace"><%=cfSetSpaceDate(agstrKyuTblData(COL_K_ZSINTANKAKAISI,0))%></font>
		  </td>
	      <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<font id="idRoopGSpace"><%=cfSetSpaceDate(agstrKyuTblData(COL_G_ZSINTANKAKAISI,0))%></font>
		  </td>
	      <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<font id="idRoopHSpace"><%=cfSetSpaceDate(agstrSinTblData(COL_K_ZSINTANKAKAISI,0))%></font>
		  </td>
	      <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<font id="idRoopHSpace"><%=cfSetSpaceDate(agstrSinTblData(COL_G_ZSINTANKAKAISI,0))%></font>
		  </td>
	    </tr>
	  
		<!--前回本部売価-->
	    <tr>
	      <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">前回本部売価</font>
		  </td>
	      <td height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>"
			align="right">
			<font id="idRoopGZero"><%=Formatnumber(cfSetZero(agstrKyuTblData(COL_K_ZHTANKA,0)),2,-1,0,-1)%></font>
		  </td>
	      <td height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>"
			align="right">
			<font id="idRoopGZero"><%=Formatnumber(cfSetZero(agstrKyuTblData(COL_G_ZHTANKA,0)),2,-1,0,-1)%></font>
		  </td>
	      <td height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>"
			align="right">
			<font id="idRoopHZero"><%=aglngKHHZBaika%></font>
		  </td>
	      <td height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>"
			align="right">
			<font id="idRoopHZero"><%=aglngGHHZBaika%></font>
		  </td>
	    </tr>
	  
		<!--前回本部新売価-->
	    <tr>
	      <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">前回本部新売価</font>
		  </td>
	      <td align="right" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<font id="idRoopGZero"><%=Formatnumber(cfSetZero(agstrKyuTblData(COL_K_ZNHTANKA,0)),2,-1,0,-1)%></font>
		  </td>
	      <td align="right" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<font id="idRoopGZero"><%=Formatnumber(cfSetZero(agstrKyuTblData(COL_G_ZNHTANKA,0)),2,-1,0,-1)%></font>
		  </td>
	      <td align="right" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<font id="idRoopHZero"><%=aglngKHHZSinBaika%></font>
		  </td>
	      <td align="right" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<font id="idRoopHZero"><%=aglngGHHZSinBaika%></font>
		  </td>
	    </tr>
	  
		<!--前回店舗売価-->
	    <tr>
	      <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">前回店舗売価</font>
		  </td>
	      <td align="right" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<font id="idRoopGZero"><%=Formatnumber(cfSetZero(agstrKyuTblData(COL_K_ZTTANKA,0)),2,-1,0,-1)%></font>
		  </td>
	      <td align="right" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<font id="idRoopGZero"><%=Formatnumber(cfSetZero(agstrKyuTblData(COL_G_ZTTANKA,0)),2,-1,0,-1)%></font>
		  </td>
	      <td align="right" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<font id="idRoopHZero"><%=aglngKHTZBaika%></font>
		  </td>
	      <td align="right" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<font id="idRoopHZero"><%=aglngGHTZBaika%></font>
		  </td>
	    </tr>
	  
		<!--前回店舗新売価-->
	    <tr>
	      <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">前回店舗新売価</font>
		  </td>
	      <td align="right" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<font id="idRoopGZero"><%=Formatnumber(cfSetZero(agstrKyuTblData(COL_K_ZNTTANKA,0)),2,-1,0,-1)%></font>
		  </td>
	      <td align="right" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<font id="idRoopGZero"><%=Formatnumber(cfSetZero(agstrKyuTblData(COL_G_ZNTTANKA,0)),2,-1,0,-1)%></font>
		  </td>
	      <td align="right" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<font id="idRoopHZero"><%=aglngKHTZSinBaika%></font>
		  </td>
	      <td align="right" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<font id="idRoopHZero"><%=aglngGHTZSinBaika%></font>
		  </td>
	    </tr>
	  
		<!--単価単位コード-->
	    <tr>
	      <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">単価単位</font>
		  </td>
	      <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
<%		if agintFlg=4 then	%>
			<font id="idRoopKGSpace">
				<input type ="hidden" name="selKGTanka" value="<%=agstrKyuTblData(COL_K_TANKATANI,0)%>">
		<% call afGetMeisyo(agstrKyuTblData(COL_K_TANKATANI,0),agstrKyuTblData(COL_K_TANKATANI,0))%>
				<%=agstrKyuTblData(COL_K_TANKATANI,0)%></font>
<%		else	%>
			<font id="idRoopKGSpace"><select name="selKGTanka" style="width:100%">
<%			call csMakeList(agstrTaniData,0,1,agstrKyuTblData(COL_K_TANKATANI,0),false,1)	%>
			</select></font>
<%		end if	%>
		  </td>
	      <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<font id="idRoopGSpace"><%=cfSetSpace(agstrKyuTblData(COL_G_TANKATANI,0))%></font>
		  </td>
	      <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<font id="idRoopKHSpace"><%=cfSetSpace(agstrSinTblData(COL_K_TANKATANI,0))%></font>
		  </td>
	      <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<font id="idRoopHSpace"><%=cfSetSpace(agstrSinTblData(COL_G_TANKATANI,0))%></font>
		  </td>
	    </tr>
	  
		<!--発注単位コード-->
	    <tr>
	      <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">発注単位</font>
		  </td>
	      <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
<%		if agintFlg=4 then	%>
			<font id="idRoopKGSpace">
				<input type ="hidden" name="selKGHattyu" value="<%=agstrKyuTblData(COL_K_HATTYUTANI,0)%>">
		<% call afGetMeisyo(agstrKyuTblData(COL_K_HATTYUTANI,0),agstrKyuTblData(COL_K_HATTYUTANI,0))%>
				<%=agstrKyuTblData(COL_K_HATTYUTANI,0)%></font>
<%		else	%>
			<font id="idRoopKGSpace"><select name="selKGHattyu" style="width:100%">
<%			call csMakeList(agstrTaniData,0,1,agstrKyuTblData(COL_K_HATTYUTANI,0),false,1)	%>
			</select></font>
<%		end if	%>
		  </td>
	      <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<font id="idRoopGSpace"><%=cfSetSpace(agstrKyuTblData(COL_G_HATTYUTANI,0))%></font>
		  </td>
	      <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<font id="idRoopKHSpace"><%=cfSetSpace(agstrSinTblData(COL_K_HATTYUTANI,0))%></font>
		  </td>
	      <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<font id="idRoopHSpace"><%=cfSetSpace(agstrSinTblData(COL_G_HATTYUTANI,0))%></font>
		  </td>
	    </tr>
	  
		<!--発注入数-->
	    <tr>
	      <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">発注入数</font>
		  </td>
	      <td align="right" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
<%		if agintFlg=4 then	%>
			<font id="idRoopKGZero">
				<input type ="hidden" name="txtKGIrisu" value="<%=agstrKyuTblData(COL_K_HATTYUIRISU,0)%>"><%=Formatnumber(cfSetZero(agstrKyuTblData(COL_K_HATTYUIRISU,0)),3,-1,0,-1)%></font>
<%		else	%>
			<font id="idRoopKGZero">
				<input type="text" style="width:100%" name="txtKGIrisu" style="text-align:right;" maxlength='11'
				value="<%=Formatnumber(cfSetZero(agstrKyuTblData(COL_K_HATTYUIRISU,0)),3,-1,0,-1)%>"></font>
<%		end if	%>
		  </td>
	      <td align="right" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<font id="idRoopGZero"><%=Formatnumber(cfSetZero(agstrKyuTblData(COL_G_HATTYUIRISU,0)),3,-1,0,-1)%></font>
		  </td>
	      <td align="right" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<font id="idRoopKHZero"><%=aglngHIrisu%></font>
		  </td>
	      <td align="right" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" >
			<font id="idRoopHZero"><%=aglngHIrisu%></font>
		  </td>
	    </tr>
	  
		<!--消費税区分-->
	    <tr>
	      <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">消費税区分</font>
		  </td>
	      <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
<%		if agintFlg=4 then	%>
			<font id="idRoopKGSpace">
				<input type ="hidden" name="selKGSyohizei" value="<%=agstrKyuTblData(COL_K_ZEIKBN,0)%>"><%=agstrZeiKbnTbl(1,agstrKyuTblData(COL_K_ZEIKBN,0))%></font>
<%		else	%>
			<font id="idRoopKGSpace"><select name="selKGSyohizei" style="width:100%">
<%			call csMakeList(agstrZeiKbnTbl,0,1,agstrKyuTblData(COL_K_ZEIKBN,0),false,1)	%>
			</select></font>
<%		end if	%>
		  </td>
	      <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<font id="idRoopGSpace"><%=cfSetSpace(agstrKyuTblData(COL_G_ZEIKBN,0))%></font>
		  </td>
	      <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<font id="idRoopKHSpace"><%=cfSetSpace(agstrSinTblData(COL_K_ZEIKBN,0))%></font>
		  </td>
	      <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<font id="idRoopHSpace"><%=cfSetSpace(agstrSinTblData(COL_G_ZEIKBN,0))%></font>
		  </td>
	    </tr>
		<!--諸口区分-->
	    <tr>
	      <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">諸口区分</font>
		  </td>
	      <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan=2>
<%	if cstr(agintSyokutiKbn)="1" then	
		xTemp = "諸口"
	else
		xTemp=""
	end if	%>
			<font id="idOSyokuti"><%=cfSetSpace(xTemp)%></font>
		  </td>
	      <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan=2>
<%	if cstr(agintNewSyokutiKbn)="1" then	
		xTemp = "諸口"
	else
		xTemp=""
	end if	%>
			<font id="idNSyokuti"><%=cfSetSpace(xTemp)%></font>
		  </td>
	    </tr>
		<!--相場品区分-->
	    <tr>
	      <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">相場品区分</font>
		  </td>
	      <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" id="idKOSoubahin">
			<INPUT type="hidden" name="hdnKOSoubahin" value="<%=agintKOSoubahinKbn%>">
		  </td>
	      <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<font id="idGOSoubahin"><%=cfSetSpace(agintGOSoubahinKbn)%></font>
		  </td>
	      <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" id="idKNSoubahin">
			<INPUT type="hidden" name="hdnKNSoubahin" value="<%=agintKNSoubahinKbn%>">
		  </td>
	      <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<font id="idGNSoubahin"><%=agintGNSoubahinKbn%></font>
		  </td>
	    </tr>
	    	    
	  </table>
	  <p align="center">
	　<table align=center border=0 cellPadding=0 cellSpacing=2 width="340px">
	  
<%	'更新・削除モード 
	if (agintFlg <> DATA_INS_INS) then
%>
			<td align="center">
				<input type="button" value="更新" name="btnKoushin" 
					   style="HEIGHT: 25px; WIDTH: 110px" 
					   onclick="frmKakunin.hidPhase.value=3;
						 if (afChkKakunin(<%=agintFlg%>)){
							if (afDataSet(<%=agintFlg%>)){
								afSubmit('kakunin.asp');}}" id="btnKoushin">
			</td>

			<td align="center">
				<input type="button" value="入力リセット" 
					   style="HEIGHT: 25px; WIDTH: 110px" 
					   id="reset1" name="reset1" 
					   onclick="reset();afSyokuzaiSet('<%=aglngKyuSiireCd%>',
											  '<%=aglngKyuSyokuzaiCd%>',
											  '<%=cfSetSpace(agstrKyuTblData(COL_G_SYOKUZAINM,0))%>',
											  '<%=cfSetSpace(agstrGKaishi)%>',
											  '<%=cfSetSpace(agstrKyuTblData(COL_G_SINTANKAKAISI,0))%>',
											  '<%=aglngKGHBaika%>',
											  '<%=FormatNumber(cfSetZero(agstrKyuTblData(COL_G_HTANKA,0)),2,-1)%>',
											  '<%=aglngKGHSinBaika%>',
											  '<%=FormatNumber(cfSetZero(agstrKyuTblData(COL_G_NHTANKA,0)),2,-1)%>',
											  '<%=aglngKGTBaika%>',
											  '<%=FormatNumber(cfSetZero(agstrKyuTblData(COL_G_TTANKA,0)),2,-1)%>',
											  '<%=aglngKGTSinBaika%>',
											  '<%=FormatNumber(cfSetZero(agstrKyuTblData(COL_G_NTTANKA,0)),2,-1)%>',
											  '<%=cfSetSpace(agstrKyuTblData(COL_K_ZSINTANKAKAISI,0))%>',
											  '<%=cfSetSpace(agstrKyuTblData(COL_G_ZSINTANKAKAISI,0))%>',
											  '<%=FormatNumber(cfSetZero(agstrKyuTblData(COL_K_ZHTANKA,0)),2,-1)%>',
											  '<%=FormatNumber(cfSetZero(agstrKyuTblData(COL_G_ZHTANKA,0)),2,-1)%>',
											  '<%=FormatNumber(cfSetZero(agstrKyuTblData(COL_K_ZNHTANKA,0)),2,-1)%>',
											  '<%=FormatNumber(cfSetZero(agstrKyuTblData(COL_G_ZNHTANKA,0)),2,-1)%>',
											  '<%=FormatNumber(cfSetZero(agstrKyuTblData(COL_K_ZTTANKA,0)),2,-1)%>',
											  '<%=FormatNumber(cfSetZero(agstrKyuTblData(COL_G_ZTTANKA,0)),2,-1)%>',
											  '<%=FormatNumber(cfSetZero(agstrKyuTblData(COL_K_ZNTTANKA,0)),2,-1)%>',
											  '<%=FormatNumber(cfSetZero(agstrKyuTblData(COL_G_ZNTTANKA,0)),2,-1)%>',
											  '<%=cfSetSpace(agstrKyuTblData(COL_G_TANKATANI,0))%>',
											  '<%=cfSetSpace(agstrKyuTblData(COL_G_HATTYUTANI,0))%>',
											  '<%=FormatNumber(cfSetZero(agstrKyuTblData(COL_G_HATTYUIRISU,0)),3,-1)%>',
											  '<%=cfSetSpace(agstrKyuTblData(COL_G_ZEIKBN,0))%>',
											  '<%=cfSetSpace(agstrKyuTblData(COL_G_RYAKUSYO,0))%>','<%=aglngKyuID%>',1,<%=agintFlg%>,
											  '<%=cfSetSpace(agstrKyuTblData(COL_SYOKUTI,0))%>',
											  '<%=cfSetSpace(agstrKyuTblData(COL_K_SOUBA,0))%>',
											  '<%=cfSetSpace(agstrKyuTblData(COL_G_SOUBAKBN,0))%>',
											  '<%=cfSetSpace(agstrKyuTblData(COL_K_TANKATANI,0))%>',
											  '<%=cfSetSpace(agstrKyuTblData(COL_K_HATTYUTANI,0))%>',
											  '<%=cfSetSpace(agstrKyuTblData(COL_K_HATTYUIRISU,0))%>',
											  '<%=cfSetSpace(agstrKyuTblData(COL_K_ZEIKBN,0))%>',
											  '<%=cfSetSpace(agstrKyuTblData(COL_G_KSYOKUZAINM,0))%>',
											  '<%=cfSetSpace(agstrKyuTblData(COL_G_KSYOKUZAIKANANM,0))%>',
											  '<%=cfSetSpace(agstrKyuTblData(COL_G_DAIBUNRUINM,0))%>',
											  '<%=cfSetSpace(agstrKyuTblData(COL_G_DAIBUNRUICD,0))%>',
											  '<%=cfSetSpace(agstrKyuTblData(COL_G_CHUBUNRUINM,0))%>',
											  '<%=cfSetSpace(agstrKyuTblData(COL_G_CHUBUNRUICD,0))%>'
											  );
								afSyokuzaiSet('<%=aglngSinSiireCd%>',
											  '<%=aglngSinSyokuzaiCd%>',
											  '<%=cfSetSpace(agstrSinTblData(COL_G_SYOKUZAINM,0))%>',
											  '<%=cfSetSpace(agstrHKaishi)%>',
											  '<%=cfSetSpace(agstrSinTblData(COL_G_SINTANKAKAISI,0))%>',
											  '<%=aglngKHHBaika%>',
											  '<%=FormatNumber(cfSetZero(agstrSinTblData(COL_G_HTANKA,0)),2,-1)%>',
											  '<%=aglngKHHSinBaika%>',
											  '<%=FormatNumber(cfSetZero(agstrSinTblData(COL_G_NHTANKA,0)),2,-1)%>',
											  '<%=aglngKHTBaika%>',
											  '<%=FormatNumber(cfSetZero(agstrSinTblData(COL_G_TTANKA,0)),2,-1)%>',
											  '<%=aglngKHTSinBaika%>',
											  '<%=FormatNumber(cfSetZero(agstrSinTblData(COL_G_NTTANKA,0)),2,-1)%>',
											  '<%=cfSetSpace(agstrSinTblData(COL_K_ZSINTANKAKAISI,0))%>',
											  '<%=cfSetSpace(agstrSinTblData(COL_G_ZSINTANKAKAISI,0))%>',
											  '<%=FormatNumber(cfSetZero(agstrSinTblData(COL_K_ZHTANKA,0)),2,-1)%>',
											  '<%=FormatNumber(cfSetZero(agstrSinTblData(COL_G_ZHTANKA,0)),2,-1)%>',
											  '<%=FormatNumber(cfSetZero(agstrSinTblData(COL_K_ZNHTANKA,0)),2,-1)%>',
											  '<%=FormatNumber(cfSetZero(agstrSinTblData(COL_G_ZNHTANKA,0)),2,-1)%>',
											  '<%=FormatNumber(cfSetZero(agstrSinTblData(COL_K_ZTTANKA,0)),2,-1)%>',
											  '<%=FormatNumber(cfSetZero(agstrSinTblData(COL_G_ZTTANKA,0)),2,-1)%>',
											  '<%=FormatNumber(cfSetZero(agstrSinTblData(COL_K_ZNTTANKA,0)),2,-1)%>',
											  '<%=FormatNumber(cfSetZero(agstrSinTblData(COL_G_ZNTTANKA,0)),2,-1)%>',
											  '<%=cfSetSpace(agstrSinTblData(COL_G_TANKATANI,0))%>',
											  '<%=cfSetSpace(agstrSinTblData(COL_G_HATTYUTANI,0))%>',
											  '<%=FormatNumber(cfSetZero(agstrSinTblData(COL_G_HATTYUIRISU,0)),3,-1)%>',
											  '<%=cfSetSpace(agstrSinTblData(COL_G_ZEIKBN,0))%>',
											  '<%=cfSetSpace(agstrSinTblData(COL_G_RYAKUSYO,0))%>','<%=aglngSinID%>',2,<%=agintFlg%>,
											  '<%=cfSetSpace(agstrSinTblData(COL_SYOKUTI,0))%>',
											  '<%=cfSetSpace(agstrSinTblData(COL_K_SOUBA,0))%>',
											  '<%=cfSetSpace(agstrSinTblData(COL_G_SOUBAKBN,0))%>',
											  '<%=cfSetSpace(agstrSinTblData(COL_K_TANKATANI,0))%>',
											  '<%=cfSetSpace(agstrSinTblData(COL_K_HATTYUTANI,0))%>',
											  '<%=cfSetSpace(agstrSinTblData(COL_K_HATTYUIRISU,0))%>',
											  '<%=cfSetSpace(agstrSinTblData(COL_K_ZEIKBN,0))%>',
											  '<%=cfSetSpace(agstrSinTblData(COL_G_KSYOKUZAINM,0))%>',
											  '<%=cfSetSpace(agstrSinTblData(COL_G_KSYOKUZAIKANANM,0))%>',
											  '<%=cfSetSpace(agstrSinTblData(COL_G_DAIBUNRUINM,0))%>',
											  '<%=cfSetSpace(agstrSinTblData(COL_G_DAIBUNRUICD,0))%>',
											  '<%=cfSetSpace(agstrSinTblData(COL_G_CHUBUNRUINM,0))%>',
											  '<%=cfSetSpace(agstrSinTblData(COL_G_CHUBUNRUICD,0))%>'
											  );
							    csChgSecondListValue(frmKakunin.selTyubunrui,frmKakunin.selDaibunrui.selectedIndex,null,true,true,valTyubunrui,txtTyubunrui,cntTyubunrui);
							    afChangeInfo(<%=aglngHaisobumonCd%>);
								afEditHTML_Taisyobi_HTML('<%=agstrSinKaishiY%>','SinKaishiYID','selSinSiireKaishiY',
								'<%=agstrSinKaishiM%>','SinKaishiMID','selSinSiireKaishiM',
								'<%=agstrSinKaishiD%>','SinKaishiDID','selSinSiireKaishiD','1',<%=agintFlg%>);">
			</td>

<%
		if (agintFlg <> DATA_INS_UPD) then
%>		
			<td align="center">
				<input type="button" value="削除" 
					   style="HEIGHT: 25px; WIDTH: 110px" 
					   onclick="frmKakunin.hidPhase.value=2;
						        if (afDataSet(<%=agintFlg%>)){afSubmit('kakunin.asp');}" 
					   id="button2" name="btnDelete" <%=apstrEnable%>>
			</td>
<%
		end if

	'登録モード 
	else %>

			<td align="center">
				<input type="button" value="登録" name="btnKoushin" 
					   style="HEIGHT: 25px; WIDTH: 110px" 
					   onclick="frmKakunin.hidPhase.value=4;
						 if (afChkKakunin(<%=agintFlg%>)){
							if (afDataSet(<%=agintFlg%>)){
								afSubmit('kakunin.asp');}}" id="btnKoushin">
			</td>

			<td align="center">
				<input type="button" value="入力リセット" 
					   style="HEIGHT: 25px; WIDTH: 110px" 
					   id="reset1" name="reset1" 
					   onclick="reset();
								afSyokuzaiSet('<%=aglngKyuSiireCd%>',
											  '<%=aglngKyuSyokuzaiCd%>',
											  '<%=cfSetSpace(agstrKyuTblData(COL_G_SYOKUZAINM,0))%>',
											  '<%=cfSetSpace(agstrGKaishi)%>',
											  '<%=cfSetSpace(agstrKyuTblData(COL_G_SINTANKAKAISI,0))%>',
											  '<%=aglngKGHBaika%>',
											  '<%=FormatNumber(cfSetZero(agstrKyuTblData(COL_G_HTANKA,0)),2,-1)%>',
											  '<%=aglngKGHSinBaika%>',
											  '<%=FormatNumber(cfSetZero(agstrKyuTblData(COL_G_NHTANKA,0)),2,-1)%>',
											  '<%=aglngKGTBaika%>',
											  '<%=FormatNumber(cfSetZero(agstrKyuTblData(COL_G_TTANKA,0)),2,-1)%>',
											  '<%=aglngKGTSinBaika%>',
											  '<%=FormatNumber(cfSetZero(agstrKyuTblData(COL_G_NTTANKA,0)),2,-1)%>',
											  '<%=cfSetSpace(agstrKyuTblData(COL_K_ZSINTANKAKAISI,0))%>',
											  '<%=cfSetSpace(agstrKyuTblData(COL_G_ZSINTANKAKAISI,0))%>',
											  '<%=FormatNumber(cfSetZero(agstrKyuTblData(COL_K_ZHTANKA,0)),2,-1)%>',
											  '<%=FormatNumber(cfSetZero(agstrKyuTblData(COL_G_ZHTANKA,0)),2,-1)%>',
											  '<%=FormatNumber(cfSetZero(agstrKyuTblData(COL_K_ZNHTANKA,0)),2,-1)%>',
											  '<%=FormatNumber(cfSetZero(agstrKyuTblData(COL_G_ZNHTANKA,0)),2,-1)%>',
											  '<%=FormatNumber(cfSetZero(agstrKyuTblData(COL_K_ZTTANKA,0)),2,-1)%>',
											  '<%=FormatNumber(cfSetZero(agstrKyuTblData(COL_G_ZTTANKA,0)),2,-1)%>',
											  '<%=FormatNumber(cfSetZero(agstrKyuTblData(COL_K_ZNTTANKA,0)),2,-1)%>',
											  '<%=FormatNumber(cfSetZero(agstrKyuTblData(COL_G_ZNTTANKA,0)),2,-1)%>',
											  '<%=cfSetSpace(agstrKyuTblData(COL_G_TANKATANI,0))%>',
											  '<%=cfSetSpace(agstrKyuTblData(COL_G_HATTYUTANI,0))%>',
											  '<%=FormatNumber(cfSetZero(agstrKyuTblData(COL_G_HATTYUIRISU,0)),3,-1)%>',
											  '<%=cfSetSpace(agstrKyuTblData(COL_G_ZEIKBN,0))%>',
											  '<%=cfSetSpace(agstrKyuTblData(COL_G_RYAKUSYO,0))%>','<%=aglngKyuID%>',1,<%=agintFlg%>,
											  '<%=cfSetSpace(agstrKyuTblData(COL_SYOKUTI,0))%>',
											  '<%=cfSetSpace(agstrKyuTblData(COL_K_SOUBA,0))%>',
											  '<%=cfSetSpace(agstrKyuTblData(COL_G_SOUBAKBN,0))%>',
											  '<%=cfSetSpace(agstrKyuTblData(COL_K_TANKATANI,0))%>',
											  '<%=cfSetSpace(agstrKyuTblData(COL_K_HATTYUTANI,0))%>',
											  '<%=cfSetSpace(agstrKyuTblData(COL_K_HATTYUIRISU,0))%>',
											  '<%=cfSetSpace(agstrKyuTblData(COL_K_ZEIKBN,0))%>',
											  '<%=cfSetSpace(agstrKyuTblData(COL_G_KSYOKUZAINM,0))%>',
											  '<%=cfSetSpace(agstrKyuTblData(COL_G_KSYOKUZAIKANANM,0))%>',
											  '<%=cfSetSpace(agstrKyuTblData(COL_G_DAIBUNRUINM,0))%>',
											  '<%=cfSetSpace(agstrKyuTblData(COL_G_DAIBUNRUICD,0))%>',
											  '<%=cfSetSpace(agstrKyuTblData(COL_G_CHUBUNRUINM,0))%>',
											  '<%=cfSetSpace(agstrKyuTblData(COL_G_CHUBUNRUICD,0))%>'
											  );
								afSyokuzaiSet('<%=aglngSinSiireCd%>',
											  '<%=aglngSinSyokuzaiCd%>',
											  '<%=cfSetSpace(agstrSinTblData(COL_G_SYOKUZAINM,0))%>',
											  '<%=cfSetSpace(agstrHKaishi)%>',
											  '<%=cfSetSpace(agstrSinTblData(COL_G_SINTANKAKAISI,0))%>',
											  '<%=aglngKHHBaika%>',
											  '<%=FormatNumber(cfSetZero(agstrSinTblData(COL_G_HTANKA,0)),2,-1)%>',
											  '<%=aglngKHHSinBaika%>',
											  '<%=FormatNumber(cfSetZero(agstrSinTblData(COL_G_NHTANKA,0)),2,-1)%>',
											  '<%=aglngKHTBaika%>',
											  '<%=FormatNumber(cfSetZero(agstrSinTblData(COL_G_TTANKA,0)),2,-1)%>',
											  '<%=aglngKHTSinBaika%>',
											  '<%=FormatNumber(cfSetZero(agstrSinTblData(COL_G_NTTANKA,0)),2,-1)%>',
											  '<%=cfSetSpace(agstrSinTblData(COL_K_ZSINTANKAKAISI,0))%>',
											  '<%=cfSetSpace(agstrSinTblData(COL_G_ZSINTANKAKAISI,0))%>',
											  '<%=FormatNumber(cfSetZero(agstrSinTblData(COL_K_ZHTANKA,0)),2,-1)%>',
											  '<%=FormatNumber(cfSetZero(agstrSinTblData(COL_G_ZHTANKA,0)),2,-1)%>',
											  '<%=FormatNumber(cfSetZero(agstrSinTblData(COL_K_ZNHTANKA,0)),2,-1)%>',
											  '<%=FormatNumber(cfSetZero(agstrSinTblData(COL_G_ZNHTANKA,0)),2,-1)%>',
											  '<%=FormatNumber(cfSetZero(agstrSinTblData(COL_K_ZTTANKA,0)),2,-1)%>',
											  '<%=FormatNumber(cfSetZero(agstrSinTblData(COL_G_ZTTANKA,0)),2,-1)%>',
											  '<%=FormatNumber(cfSetZero(agstrSinTblData(COL_K_ZNTTANKA,0)),2,-1)%>',
											  '<%=FormatNumber(cfSetZero(agstrSinTblData(COL_G_ZNTTANKA,0)),2,-1)%>',
											  '<%=cfSetSpace(agstrSinTblData(COL_G_TANKATANI,0))%>',
											  '<%=cfSetSpace(agstrSinTblData(COL_G_HATTYUTANI,0))%>',
											  '<%=FormatNumber(cfSetZero(agstrSinTblData(COL_G_HATTYUIRISU,0)),3,-1)%>',
											  '<%=cfSetSpace(agstrSinTblData(COL_G_ZEIKBN,0))%>',
											  '<%=cfSetSpace(agstrSinTblData(COL_G_RYAKUSYO,0))%>','<%=aglngSinID%>',2,<%=agintFlg%>,
											  '<%=cfSetSpace(agstrSinTblData(COL_SYOKUTI,0))%>',
											  '<%=cfSetSpace(agstrSinTblData(COL_K_SOUBA,0))%>',
											  '<%=cfSetSpace(agstrSinTblData(COL_G_SOUBAKBN,0))%>',
											  '<%=cfSetSpace(agstrSinTblData(COL_K_TANKATANI,0))%>',
											  '<%=cfSetSpace(agstrSinTblData(COL_K_HATTYUTANI,0))%>',
											  '<%=cfSetSpace(agstrSinTblData(COL_K_HATTYUIRISU,0))%>',
											  '<%=cfSetSpace(agstrSinTblData(COL_K_ZEIKBN,0))%>',
											  '<%=cfSetSpace(agstrSinTblData(COL_G_KSYOKUZAINM,0))%>',
											  '<%=cfSetSpace(agstrSinTblData(COL_G_KSYOKUZAIKANANM,0))%>',
											  '<%=cfSetSpace(agstrSinTblData(COL_G_DAIBUNRUINM,0))%>',
											  '<%=cfSetSpace(agstrSinTblData(COL_G_DAIBUNRUICD,0))%>',
											  '<%=cfSetSpace(agstrSinTblData(COL_G_CHUBUNRUINM,0))%>',
											  '<%=cfSetSpace(agstrSinTblData(COL_G_CHUBUNRUICD,0))%>'
											  );
							    csChgSecondListValue(frmKakunin.selTyubunrui,frmKakunin.selDaibunrui.selectedIndex,null,true,true,valTyubunrui,txtTyubunrui,cntTyubunrui);
							    afChangeInfo(<%=aglngHaisobumonCd%>);
								afEditHTML_Taisyobi_HTML('<%=agstrSinKaishiY%>','SinKaishiYID','selSinSiireKaishiY',
								'<%=agstrSinKaishiM%>','SinKaishiMID','selSinSiireKaishiM',
								'<%=agstrSinKaishiD%>','SinKaishiDID','selSinSiireKaishiD','1',<%=agintFlg%>);">
			</td>

<% end if %>

	　</table>
	  </p>                
  
	  <INPUT type="hidden" name="hdnSyokuzaiSentakuFLG">
	  <INPUT type="hidden" name="hidPhase">
	  <INPUT type="hidden" name="hdnSyokuzaiCd" value="<%=agstrTblData(0,0)%>">
	  <INPUT type="hidden" name="hdnSyokuzaiNM">
	  <INPUT type="hidden" name="hdnSyokuzaiKana">
	  <INPUT type="hidden" name="hdnKikaku" value="<%=cfSetSpace(agstrTblData(4,0))%>">
	  <INPUT type="hidden" name="hdnKikakuKana" value="<%=cfSetSpace(agstrTblData(5,0))%>">
	  <INPUT type="hidden" name="hdnKaishiYMD" value="<%=cfSetSpace(agstrTblData(6,0))%>">
	  <INPUT type="hidden" name="hdnSyuryoYMD" value="<%=cfSetSpace(agstrTblData(7,0))%>">

	  <INPUT type="hidden" name="hdnDaibunruiNM">
	  <INPUT type="hidden" name="hdnTyubunruiNM">
	  <INPUT type="hidden" name="hdnHaisoBumonNM">
	  <INPUT type="hidden" name="hdnTanniNM">
	  <INPUT type="hidden" name="hdnTanabanNM">
	  <INPUT type="hidden" name="hdnKyuSiire" value="<%=aglngKyuSiireCd%>">
	  <INPUT type="hidden" name="hdnSinSiire" value="<%=aglngSinSiireCd%>">
	  <INPUT type="hidden" name="hdnGSiiresekiNM" value="<%=cfSetSpace(agstrKyuTblData(COL_G_RYAKUSYO,0))%>">
	  <INPUT type="hidden" name="hdnHSiiresekiNM" value="<%=cfSetSpace(agstrSinTblData(COL_G_RYAKUSYO,0))%>">
	  <INPUT type="hidden" name="hdnGGyosyaCD" value="<%=aglngKyuSyokuzaiCd%>">
	  <INPUT type="hidden" name="hdnHGyosyaCD" value="<%=aglngSinSyokuzaiCd%>">
	  <INPUT type="hidden" name="hdnGGyosyaNM" value="<%=cfSetSpace(agstrKyuTblData(COL_G_SYOKUZAINM,0))%>">
	  <INPUT type="hidden" name="hdnHGyosyaNM" value="<%=cfSetSpace(agstrSinTblData(COL_G_SYOKUZAINM,0))%>">
	  <INPUT type="hidden" name="hdnSinSiireYMD" value="<%=agstrSinKaishi%>">
	  <!--	新単価開始日	-->
	  <INPUT type="hidden" name="hdnGKSinTanka" value="<%=cfSetSpace(agstrKyuTblData(COL_K_SINTANKAKAISI,0))%>">
	  <INPUT type="hidden" name="hdnGSinTanka"  value="<%=cfSetSpace(agstrKyuTblData(COL_G_SINTANKAKAISI,0))%>">
	  <INPUT type="hidden" name="hdnHKSinTanka" value="<%=cfSetSpace(agstrSinTblData(COL_K_SINTANKAKAISI,0))%>">
	  <INPUT type="hidden" name="hdnHSinTanka"  value="<%=cfSetSpace(agstrSinTblData(COL_G_SINTANKAKAISI,0))%>">

	  <!--	本部売価		-->
	  <INPUT type="hidden" name="hdnKGHBaika" value="<%=FormatNumber(cfSetZero(agstrKyuTblData(COL_K_HTANKA,0)),2,-1)%>">
	  <INPUT type="hidden" name="hdnGGHBaika" value="<%=FormatNumber(cfSetZero(agstrKyuTblData(COL_G_HTANKA,0)),2,-1)%>">
	  <INPUT type="hidden" name="hdnKHHBaika" value="<%=aglngKHHBaika%>">
	  <INPUT type="hidden" name="hdnGHHBaika" value="<%=aglngGHHBaika%>">
	  <!--	本部新売価		-->
	  <INPUT type="hidden" name="hdnKGHSinBaika" value="<%=FormatNumber(cfSetZero(agstrKyuTblData(COL_K_NHTANKA,0)),2,-1)%>">
	  <INPUT type="hidden" name="hdnGGHSinBaika" value="<%=FormatNumber(cfSetZero(agstrKyuTblData(COL_G_NHTANKA,0)),2,-1)%>">
	  <INPUT type="hidden" name="hdnKHHSinBaika" value="<%=aglngKHHSinBaika%>">
	  <INPUT type="hidden" name="hdnGHHSinBaika" value="<%=aglngGHHSinBaika%>">
	  <!--	店舗売価		-->
	  <INPUT type="hidden" name="hdnKGTBaika" value="<%=FormatNumber(cfSetZero(agstrKyuTblData(COL_K_TTANKA,0)),2,-1)%>">
	  <INPUT type="hidden" name="hdnGGTBaika" value="<%=FormatNumber(cfSetZero(agstrKyuTblData(COL_G_TTANKA,0)),2,-1)%>">
	  <INPUT type="hidden" name="hdnKHTBaika" value="<%=aglngKHTBaika%>">
	  <INPUT type="hidden" name="hdnGHTBaika" value="<%=aglngGHTBaika%>">
	  <!--	店舗新売価		-->
	  <INPUT type="hidden" name="hdnKGTSinBaika" value="<%=FormatNumber(cfSetZero(agstrKyuTblData(COL_K_NTTANKA,0)),2,-1)%>">
	  <INPUT type="hidden" name="hdnGGTSinBaika" value="<%=FormatNumber(cfSetZero(agstrKyuTblData(COL_G_NTTANKA,0)),2,-1)%>">
	  <INPUT type="hidden" name="hdnKHTSinBaika" value="<%=aglngKHTSinBaika%>">
	  <INPUT type="hidden" name="hdnGHTSinBaika" value="<%=aglngGHTSinBaika%>">
	  <!--	前回新単価開始日		-->
	  <INPUT type="hidden" name="hdnKGZSinTankaYMD" value="<%=cfSetSpace(agstrKyuTblData(COL_K_ZSINTANKAKAISI,0))%>">
	  <INPUT type="hidden" name="hdnGGZSinTankaYMD" value="<%=cfSetSpace(agstrKyuTblData(COL_G_ZSINTANKAKAISI,0))%>">
	  <INPUT type="hidden" name="hdnKHZSinTankaYMD" value="<%=cfSetSpace(agstrSinTblData(COL_K_ZSINTANKAKAISI,0))%>">
	  <INPUT type="hidden" name="hdnGHZSinTankaYMD" value="<%=cfSetSpace(agstrSinTblData(COL_G_ZSINTANKAKAISI,0))%>">
	  <!--	前回本部売価		-->
	  <INPUT type="hidden" name="hdnKGHZBaika" value="<%=FormatNumber(cfSetZero(agstrKyuTblData(COL_K_ZHTANKA,0)),2,-1)%>">
	  <INPUT type="hidden" name="hdnGGHZBaika" value="<%=FormatNumber(cfSetZero(agstrKyuTblData(COL_G_ZHTANKA,0)),2,-1)%>">
	  <INPUT type="hidden" name="hdnKHHZBaika" value="<%=aglngKHHZBaika%>">
	  <INPUT type="hidden" name="hdnGHHZBaika" value="<%=aglngGHHZBaika%>">
	  <!--	前回本部新売価		-->
	  <INPUT type="hidden" name="hdnKGHZSinBaika" value="<%=FormatNumber(cfSetZero(agstrKyuTblData(COL_K_ZNHTANKA,0)),2,-1)%>">
	  <INPUT type="hidden" name="hdnGGHZSinBaika" value="<%=FormatNumber(cfSetZero(agstrKyuTblData(COL_G_ZNHTANKA,0)),2,-1)%>">
	  <INPUT type="hidden" name="hdnKHHZSinBaika" value="<%=aglngKHHZSinBaika%>">
	  <INPUT type="hidden" name="hdnGHHZSinBaika" value="<%=aglngGHHZSinBaika%>">
	  <!--	前回店舗売価		-->
	  <INPUT type="hidden" name="hdnKGTZBaika" value="<%=FormatNumber(cfSetZero(agstrKyuTblData(COL_K_ZTTANKA,0)),2,-1)%>">
	  <INPUT type="hidden" name="hdnGGTZBaika" value="<%=FormatNumber(cfSetZero(agstrKyuTblData(COL_G_ZTTANKA,0)),2,-1)%>">
	  <INPUT type="hidden" name="hdnKHTZBaika" value="<%=aglngKHTZBaika%>">
	  <INPUT type="hidden" name="hdnGHTZBaika" value="<%=aglngGHTZBaika%>">
	  <!--	前回店舗新売価		-->
	  <INPUT type="hidden" name="hdnKGTZSinBaika" value="<%=FormatNumber(cfSetZero(agstrKyuTblData(COL_K_ZNTTANKA,0)),2,-1)%>">
	  <INPUT type="hidden" name="hdnGGTZSinBaika" value="<%=FormatNumber(cfSetZero(agstrKyuTblData(COL_G_ZNTTANKA,0)),2,-1)%>">
	  <INPUT type="hidden" name="hdnKHTZSinBaika" value="<%=aglngKHTZSinBaika%>">
	  <INPUT type="hidden" name="hdnGHTZSinBaika" value="<%=aglngGHTZSinBaika%>">
	  <!--	単価単位コード		-->
	  <INPUT type="hidden" name="hdnGTanka" value="<%=cfSetSpace(agstrKyuTblData(COL_G_TANKATANI,0))%>">
	  <INPUT type="hidden" name="hdnHTanka" value="<%=cfSetSpace(agstrSinTblData(COL_G_TANKATANI,0))%>">
	  <INPUT type="hidden" name="hdnKGTanka" value="　">
	  <INPUT type="hidden" name="hdnKHTanka" value="　">
	  <!--	発注単位コード		-->
	  <INPUT type="hidden" name="hdnGHattyu" value="<%=cfSetSpace(agstrKyuTblData(COL_G_HATTYUTANI,0))%>">
	  <INPUT type="hidden" name="hdnHHattyu" value="<%=cfSetSpace(agstrSinTblData(COL_G_HATTYUTANI,0))%>">
	  <INPUT type="hidden" name="hdnKGHattyu" value="　">
	  <INPUT type="hidden" name="hdnKHHattyu" value="　">
	  <!--	発注入数		-->
	  <INPUT type="hidden" name="hdnGIrisu" value="<%=FormatNumber(cfSetZero(agstrKyuTblData(COL_G_HATTYUIRISU,0)),3,-1)%>">
	  <INPUT type="hidden" name="hdnHIrisu" value="<%=aglngHIrisu%>">
	  <!--	消費税		-->
	  <INPUT type="hidden" name="hdnGSyohizei" value="<%=cfSetSpace(agstrKyuTblData(COL_G_ZEIKBN,0))%>">
	  <INPUT type="hidden" name="hdnHSyohizei" value="<%=cfSetSpace(agstrSinTblData(COL_G_ZEIKBN,0))%>">
	  <INPUT type="hidden" name="hdnKGSyohizei" value="　">
	  <INPUT type="hidden" name="hdnKHSyohizei" value="　">
	  <!--	諸口		-->
	  <INPUT type="hidden" name="hdnGSyokuti" value="<%=cfSetSpace(agstrKyuTblData(COL_SYOKUTI,0))%>">
	  <INPUT type="hidden" name="hdnHSyokuti" value="<%=cfSetSpace(agstrSinTblData(COL_SYOKUTI,0))%>">
	  <INPUT type="hidden" name="hdnGSoubahin" value="<%=cfSetSpace(agstrKyuTblData(COL_G_SOUBAKBN,0))%>">
	  <INPUT type="hidden" name="hdnHSoubahin" value="<%=cfSetSpace(agstrSinTblData(COL_G_SOUBAKBN,0))%>">

	  <INPUT type="hidden" name="selHyoujiList" value="<%=Request("selHyoujiList")%>">
	  <INPUT type="hidden" name="hidKousin" value="<%=agintFlg%>">

	  <!--食材ID-->
	  <INPUT type="hidden" name="hdnID" value="<%=aglngID%>">

	  <INPUT type="hidden" name="hdnKyuID" value="<%=aglngKyuID%>">
	  <INPUT type="hidden" name="hdnSinID" value="<%=aglngSinID%>">

	  <!--在庫単位-->
	  <INPUT type="hidden" name="hdnZaikoNM">
	  <input type="hidden" name="hdnZaiko" value="<%=aglngZaiko%>">
	  <!--発注単位-->
	  <INPUT type="hidden" name="hdnHattyuNM">
	  <input type="hidden" name="hdnHattyu" value="<%=aglngHattyu%>">

	  <input type="hidden" name="hdnHonbuIrisu" value="<%=aglngHonbuIrisu%>">
	  <input type="hidden" name="hdnHurikae" value="<%=aglngHurikae%>">

	  <input type="hidden" name="hdnprogID" value=<%=agstrProgID%>>
	  <input type="hidden" name="hdnTankaFlg" value="<%=Request("hdnTankaFlg")%>">
		
	  <!--企業食材名称-->
	  <input type="hidden" name="hdnKigyoSyokuzaiNm" value="<%=cfSetSpace(agstrKyuTblData(COL_G_KSYOKUZAINM,0))%>">
	  <input type="hidden" name="hdnNewKigyoSyokuzaiNm" value="<%=cfSetSpace(agstrSinTblData(COL_G_KSYOKUZAINM,0))%>">
	  <input type="hidden" name="hdnKigyoSyokuzaiKanaNm" value="<%=cfSetSpace(agstrKyuTblData(COL_G_KSYOKUZAIKANANM,0))%>">
	  <input type="hidden" name="hdnNewKigyoSyokuzaiKanaNm" value="<%=cfSetSpace(agstrSinTblData(COL_G_KSYOKUZAIKANANM,0))%>">
	  <input type="hidden" name="hdnGDaibunruiNm" value="<%=cfSetSpace(agstrKyuTblData(COL_G_DAIBUNRUINM,0))%>">
	  <input type="hidden" name="hdnGDaibunruiCd" value="<%=cfSetZero(agstrKyuTblData(COL_G_DAIBUNRUICD,0))%>">
	  <input type="hidden" name="hdnGChubunruiNm" value="<%=cfSetSpace(agstrKyuTblData(COL_G_CHUBUNRUINM,0))%>">
	  <input type="hidden" name="hdnGChubunruiCd" value="<%=cfSetZero(agstrKyuTblData(COL_G_CHUBUNRUICD,0))%>">
	  <input type="hidden" name="hdnNewGDaibunruiNm" value="<%=cfSetSpace(agstrSinTblData(COL_G_DAIBUNRUINM,0))%>">
	  <input type="hidden" name="hdnNewGDaibunruiCd" value="<%=cfSetZero(agstrSinTblData(COL_G_DAIBUNRUICD,0))%>">
	  <input type="hidden" name="hdnNewGChubunruiNm" value="<%=cfSetSpace(agstrSinTblData(COL_G_CHUBUNRUINM,0))%>">
	  <input type="hidden" name="hdnNewGChubunruiCd" value="<%=cfSetZero(agstrSinTblData(COL_G_CHUBUNRUICD,0))%>">

	</form>
	</body>
</html>

<%
End sub
%>

<%
Sub asKoushinHTML(apintFLG,apboolFlg)
'************************************************************************
'*  関数名　　: asKoushinHTML() 
'*  版数　　　: 001
'*  機能概要　: データ削除時のHTML文作成
'*  引数　　　: apintFLG(IN):0→DEL,1→UPD
'*			  : apboolFlg(IN):True→更新処理を行う,False→行わない
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/02 Ver 001 版数を001とする  by 林田
'************************************************************************
	Dim aplngReturn

	if apboolFlg = true then
		aplngReturn =  afKoushinData(apintFLG)
	else	
		aplngReturn =  apintFLG	
	end if
			
	Select Case aplngReturn
	'正常終了
	Case 0
		agstrMsg = "更新が終了しました"
	'データがすでに削除されている時の処理
	Case 100
	%>
		<body onload="CommandRedrawNone(<%=Request("selHyoujiList")%>,'<%=agstrProgID%>','<%=Request("hdnTankaFlg")%>');" onUnload="asWindowChk();">

		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%"><tr align="center">
		<td NOWRAP align="center">
		<center><font color="red"><strong>企業食材コード「<% = agintSyokuzaiCd %>」は、他のユーザにより<br>
		データが削除されています</strong></font></center>
		</td></tr></table>
		</body>
		</html>
	<%	
	'削除終了
	Case 200
		agstrMsg = "削除が終了しました"
	'登録終了
	Case 300
		agstrMsg = "登録が終了しました"
	'データがすでに削除されている時の処理
	Case 400
	%>
		<body onload="CommandRedrawNone(<%=Request("selHyoujiList")%>,'<%=agstrProgID%>','<%=Request("hdnTankaFlg")%>');" onUnload="asWindowChk();">

		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%"><tr align="center">
		<td NOWRAP align="center">
		<center><font color="red"><strong>企業食材コード「<% = agintSyokuzaiCd %>」は登録済みです</strong></font></center>
		</td></tr></table>
		</body>
		</html>
	<%	
	Case Else
		agstrMsg = "更新に失敗しました"
	End Select	
	
	
	'HTML作成
	if aplngReturn <> 100 then
		'画面の再表示
		if (agstrProgID = "GMF480") then%>	
			<body onload="CommandRedrawNone(<%=Request("selHyoujiList")%>,'<%=agstrProgID%>','<%=Request("hdnTankaFlg")%>');parent.opener.asListSubmit();" onUnload="asWindowChk();">
	<%	else%>
			<body onload="CommandRedrawNone(<%=Request("selHyoujiList")%>,'<%=agstrProgID%>','<%=Request("hdnTankaFlg")%>');" onUnload="asWindowChk();">
	<%  end if%>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%"><tr align="center">
		<td NOWRAP align="center">
		<center><font color="red"><strong><%=agstrMsg%></strong></font></center>
		</td></tr></table>
		</body>
		</html>
<%
	end if
End sub
%>


<%
Sub asEditHTML_Meisai_Select(apstrHairetu,apstrId,apstrName,aplngTblData,apstrChange)
'************************************************************************
'*　関数名　　: asEditHTML_Meisai_Select
'*　版数　　　: 001
'*　機能概要　: Selectのマスタ表示HTML文作成
'*　引数　　　: apstrHairetu(IN):マスタの入っている配列
'*　　　　　　: apstrId(IN):SelectのID
'*　　　　　　: apstrName(IN):SelectのName
'*　　　　　　: aplngTblIdx(IN):抽出されたコード	
'*　　　　　　: apstrChange(IN):大分類マスタの場合は親子コンボボックスにする	
'*　戻り値　　: 無し
'*　備考　　　:
'*　更新履歴　: 2001/03/02 Ver 001 版数を001とする  by 林田
'*　　　　　　: 2001/04/19 Ver 002 旧仕入先には選択なしはつけない  by 林田
'************************************************************************
	Dim apstrDaibunrui
	
	'検索結果データ表示
	%>
		<select size='1' id='<%=apstrId%>' name='<%=apstrName%>' 
			style='HEIGHT: 22px; WIDTH: 160px' onchange="<%=apstrChange%>">
	<%
	if (apstrName="selTanaban") or (apstrName="selTani") or _
		(apstrName="selHaisoBumon") or (apstrName="selDaibunrui") or _
		(apstrName="selSinSiiresaki") then
		%>
		<option value='0'>選択なし</option>
		<%
		'棚番・単位・配送部門にデータがなかったら処理を抜ける
		if apstrHairetu(1,0)="選択なし" then exit sub
	end if

	for agintIndx=0 to ubound(apstrHairetu,2)
		if clng(aplngTblData) = clng(apstrHairetu(0,agintIndx)) then
			%>
			<option value='<% = apstrHairetu(0,agintIndx) %>' selected><% = apstrHairetu(1,agintIndx) %></option>
			<%
		else
			%>
			<option value='<% = apstrHairetu(0,agintIndx) %>'><% = apstrHairetu(1,agintIndx) %></option>
			<%
		end if
	next
	%>
		</select>
	</td>
	<%
end Sub
%>

<%
Private Sub asMeisyoSet()
'************************************************************************
'*  関数名　　: asMeisyoSet() 
'*  版数　　　: 001
'*  機能概要　: 更新モードによって表示を変える
'*  引数　　　: 
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/04/03 Ver 001 版数を001とする  by 林田
'************************************************************************

	Select Case cint(agintFlg)
	'食材マスタ更新モード(GMF220)からはいってきたもの
	Case DATA_UPD
%>
		<!--仕入先-->
	    <tr>
	      <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">仕入先</font>
		  </td>
		  <td align="left" height="26" colspan="2" bgcolor="<% = MASTER_TABLE_FIELD %>">
<%
			'旧仕入先セット
			call asEditHTML_Meisai_Select(agstrSiiresakiData,"KyuSiiresakiid","selKyuSiiresaki",aglngKyuSiireCd, _
					"afSyokuzaiSet('0','0','','','','0.00','0.00','0.00','0.00','0.00','0.00','0.00','0.00','','','0.00','0.00','0.00','0.00','0.00','0.00','0.00','0.00','','','0.000','','','0',1,'1','','','','','0.000','','','','','','0','','0');")
%>
          <td align="left" height="26" colspan="2" bgcolor="<% = MASTER_TABLE_FIELD %>">
<%
			'新仕入先セット
			call asEditHTML_Meisai_Select(agstrSiiresakiData,"SinSiiresakiid","selSinSiiresaki",aglngSinSiireCd, _
					"afSyokuzaiSet('0','0','','','','0.00','0.00','0.00','0.00','0.00','0.00','0.00','0.00','','','0.00','0.00','0.00','0.00','0.00','0.00','0.00','0.00','','','0.000','','','0',2,'1','','','','','0.000','','','','','','0','','0');")
%>
	    </tr>
	  
		<!--業者食材-->
	    <tr>
	      <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">業者食材</font>
		  </td>
		  <td align="left" height="26px" colspan="2" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<font id="idGKigyoSyokuzai" style="WIDTH:120px"><%=cfSetSpace(agstrGGyosyaNM)%></font>
	        <input type="button" value="食材選択" name="B3"  style="WIDTH:60px"
				onclick="asOpenGyoSyokuSubWin(frmKakunin.selKyuSiiresaki.value,false, 
								'parent.opener.afSyokuzaiSet(parent.opener.frmKakunin.selKyuSiiresaki.value,apstrSyoCd,apstrSyoNm,' + 
															'apstrKKaishiD,apstrGKaishiD,' + 
															'apstrKKHonbuB,apstrGKHonbuB,apstrKSHonbuB,apstrGSHonbuB,' + 
															'apstrKKTenpoB,apstrGKTenpoB,apstrKSTenpoB,apstrGSTenpoB,' + 
															'apstrZKKaishiD,apstrZGKaishiD,' + 
															'apstrZKKHonbuB,apstrZGKHonbuB,apstrZKSHonbuB,apstrZGSHonbuB,' + 
															'apstrZKKTenpoB,apstrZGKTenpoB,apstrZKSTenpoB,apstrZGSTenpoB,' + 
															'apstrTanka,apstrHattyu,apstrIrisu,apstrSyohizei,apstrShiiresaki,' +
															'aplngID,1,<%=agintFlg%>,apstrSyokuti,apstrSoubahin,apstrGSoubahin,' +
															'apstrKTanka,apstrKHattyu,apstrKIrisu,apstrKSyohizei,' +
															'apstrKSyokuzaiNm,apstrKSyokuzaiKanaNm,apstrDaibunruiNm,aplngDaibunruiCd,' +
															'apstrChubunruiNm,aplngChubunruiCd);','<%=agstrProgID%>','<%=agstrTblData(0,0)%>');">
		  </td>

          <td align="left" height="26px" colspan="2" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<font id="idHKigyoSyokuzai" style="WIDTH:120px"><%=cfSetSpace(agstrHGyosyaNM)%></font>
	        <input type="button" value="食材選択" name="B3"  style="WIDTH:60px"
				onclick="if (document.frmKakunin.selSinSiiresaki.selectedIndex!='0'){
							asOpenGyoSyokuSubWin(frmKakunin.selSinSiiresaki.value,false,
								'parent.opener.afSyokuzaiSet(parent.opener.frmKakunin.selSinSiiresaki.value,apstrSyoCd,apstrSyoNm,' + 
															'apstrKKaishiD,apstrGKaishiD,' + 
															'apstrKKHonbuB,apstrGKHonbuB,apstrKSHonbuB,apstrGSHonbuB,' + 
															'apstrKKTenpoB,apstrGKTenpoB,apstrKSTenpoB,apstrGSTenpoB,' + 
															'apstrZKKaishiD,apstrZGKaishiD,' + 
															'apstrZKKHonbuB,apstrZGKHonbuB,apstrZKSHonbuB,apstrZGSHonbuB,' + 
															'apstrZKKTenpoB,apstrZGKTenpoB,apstrZKSTenpoB,apstrZGSTenpoB,' + 
															'apstrTanka,apstrHattyu,apstrIrisu,apstrSyohizei,apstrShiiresaki,' +
															'aplngID,2,<%=agintFlg%>,apstrSyokuti,apstrSoubahin,apstrGSoubahin,' +
															'apstrKTanka,apstrKHattyu,apstrKIrisu,apstrKSyohizei,'+
															'apstrKSyokuzaiNm,apstrKSyokuzaiKanaNm,apstrDaibunruiNm,aplngDaibunruiCd,' +
															'apstrChubunruiNm,aplngChubunruiCd);','<%=agstrProgID%>','<%=agstrTblData(0,0)%>');
						 }else{alert('仕入先を選択してください');
								document.frmKakunin.selSinSiiresaki.focus();
								return false;
						 }">

		  </td>					
	    </tr>
	    <tr>
	      <td width="20%" height="26px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">企業食材名称</font></td>
	      <td width="17%" bgcolor="<% = MASTER_TABLE_FIELD %>" align="left" height="26px" colspan="2">
			<font id="idgKigyosyokuzaiNm"><%=cfSetSpace(agstrKyuTblData(COL_G_KSYOKUZAINM,0))%></font>
		  </td>
	      <td width="17%" bgcolor="<% = MASTER_TABLE_FIELD %>" align="left" height="26px" colspan="2">
			<font id="idgNewKigyosyokuzaiNm"><%=cfSetSpace(agstrSinTblData(COL_G_KSYOKUZAINM,0))%></font>
		  </td>
		</tr>
	    <tr>
	      <td width="20%" height="26px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">企業食材ｶﾅ名称</font></td>
	      <td width="17%" bgcolor="<% = MASTER_TABLE_FIELD %>" align="left" height="26px" colspan="2">
			<font id="idgKigyosyokuzaikanaNm"><%=cfSetSpace(agstrKyuTblData(COL_G_KSYOKUZAIKANANM,0))%></font>
		  </td>
	      <td width="17%" bgcolor="<% = MASTER_TABLE_FIELD %>" align="left" height="26px" colspan="2">
			<font id="idgNewKigyosyokuzaikanaNm"><%=cfSetSpace(agstrSinTblData(COL_G_KSYOKUZAIKANANM,0))%></font>
		  </td>
		</tr>
	    <tr>
	      <td width="20%" height="26px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">大分類</font></td>
	      <td width="17%" bgcolor="<% = MASTER_TABLE_FIELD %>" align="left" height="26px" colspan="2">
			<font id="idgDaibunrui"><%=cfSetSpace(agstrKyuTblData(COL_G_DAIBUNRUINM,0))%></font>
		  </td>
	      <td width="17%" bgcolor="<% = MASTER_TABLE_FIELD %>" align="left" height="26px" colspan="2">
			<font id="idgNewDaibunrui"><%=cfSetSpace(agstrSinTblData(COL_G_DAIBUNRUINM,0))%></font>
		  </td>
		</tr>
	    <tr>
	      <td width="20%" height="26px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">中分類</font></td>
	      <td width="17%" bgcolor="<% = MASTER_TABLE_FIELD %>" align="left" height="26px" colspan="2">
			<font id="idgChubunrui"><%=cfSetSpace(agstrKyuTblData(COL_G_CHUBUNRUINM,0))%></font>
		  </td>
	      <td width="17%" bgcolor="<% = MASTER_TABLE_FIELD %>" align="left" height="26px" colspan="2">
			<font id="idgNewChubunrui"><%=cfSetSpace(agstrSinTblData(COL_G_CHUBUNRUINM,0))%></font>
		  </td>
		</tr>
	  
		<!--新仕入先開始日-->
	    <tr>
	      <td align="left" height="23" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">新仕入先開始日</font>
		  </td>
		</center>
	      <td align="left" height="23" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="4" id="idSiire">
	        <p align="left">
	        </p>
		  </td>
	    </tr>

<% 
	'食材マスタ登録モード(GMF420)からはいってきたもの
	'旧仕入先に前画面からの情報を表示
	Case DATA_INS_INS
%>
		<!--仕入先-->
	    <tr>
	      <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">仕入先</font>
		  </td>
		  <td align="left" height="26px" colspan="2" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<%=cfSetSpace(agstrKyuTblData(COL_G_RYAKUSYO,0))%>
		  </td>
		  <td align="left" height="26px" colspan="2" bgcolor="<% = MASTER_TABLE_FIELD %>">　</td>
	    </tr>
	  
		<!--業者食材-->
	    <tr>
	      <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">業者食材</font>
		  </td>
		  <td align="left" height="26px" colspan="2" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<font id="idGKigyoSyokuzai"><%=cfSetSpace(agstrKyuTblData(COL_G_SYOKUZAINM,0))%></FONT>
		  </td>

 		  <td align="left" height="26px" colspan="2" bgcolor="<% = MASTER_TABLE_FIELD %>">
 			<font id="idHKigyoSyokuzai">　</FONT></td>
	    </tr>

	  
		<!--新仕入先開始日-->
	    <tr>
	      <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">新仕入先開始日</font>
		  </td>
		</center>
	      <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="4" id="idSiire">　</td>
	    </tr>

<%
	'食材マスタ登録・更新モード(GMF420)からはいってきたもの
	'新仕入先に前画面からの情報を表示
	Case DATA_INS_UPD
%>
		<!--仕入先-->
	    <tr>
	      <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">仕入先</font>
		  </td>
		  <td align="left" height="26px" colspan="2" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<%=cfSetSpace(agstrKyuTblData(COL_G_RYAKUSYO,0))%>
		　</td>
		  <td align="left" height="26px" colspan="2" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<%=cfSetSpace(agstrSinTblData(COL_G_RYAKUSYO,0))%>
		  </td>
	    </tr>
	  
		<!--業者食材-->
	    <tr>
	      <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">業者食材</font>
		  </td>
		  <td align="left" height="26px" colspan="2" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<font id="idGKigyoSyokuzai"><%=cfSetSpace(agstrKyuTblData(COL_G_SYOKUZAINM,0))%></FONT>
		　</td>

 		  <td align="left" height="26px" colspan="2" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<font id="idHKigyoSyokuzai"><%=cfSetSpace(agstrSinTblData(COL_G_SYOKUZAINM,0))%></FONT>
		  </td>
	    </tr>

	  
		<!--新仕入先開始日-->
	    <tr>
	      <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">新仕入先開始日</font>
		  </td>
		</center>
	      <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="4" id="idSiire">
	        <p align="left">
	        </p>
	    </td>
	    </tr>

<%
	End Select
end sub
%>

<%
Private Sub asMeisaiHTML()
'************************************************************************
'*  関数名　　: asMeisaiHTML() 
'*  版数　　　: 002
'*  機能概要　: 新単価開始日～店舗新売価までを作成
'*  引数　　　: 
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/04/03 Ver 001 版数を001とする  by 林田
'*  　　　　　: 2001/05/16 Ver 002 売価を入力可とする  by 林田
'************************************************************************
	'GMF220,GMF480のとき･･･新・旧どちらも入力可
	'GMF430
	'	DATA_INS_INSのとき･･･旧入力可、　新入力不可
	'	DATA_INS_UPDのとき･･･旧入力不可、新入力可

%>
		<!--新単価開始日-->
	    <tr>
	      <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
	      <font color="white">新単価開始日</font></td>
	      <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" id="idRoopGSpace">
		  </td>
	      <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>"
			align="left" id="idRoopGSpace">
			<font><%=cfSetSpaceDate(agstrKyuTblData(COL_G_SINTANKAKAISI,0))%></font>
		  </td>
	      <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" id="idRoopHSpace">
		  </td>
	      <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>"
			align="left" id="idRoopHSpace">
			<%=cfSetSpaceDate(agstrSinTblData(COL_G_SINTANKAKAISI,0))%>
		  </td>
	    </tr>

		<!--本部売価-->
	    <tr>
	      <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">本部売価</font>
			</td>
	      <td align="right" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" id="idRoopGZero">
		  </td>
	      <td align="right" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" id="idRoopGZero">
			<%=Formatnumber(cfSetZero(agstrKyuTblData(COL_G_HTANKA,0)),2,-1,0,-1)%>
		  </td>
	      <td align="right" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" id="idRoopHZero">
		  </td>
	      <td align="right" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" id="idRoopHZero">
			<%=aglngGHHBaika%>
		  </td>
	    </tr>
	  
		<!--本部新単価-->
	    <tr>
	      <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">本部新売価</font>
		  </td>
	      <td align="right" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" id="idRoopGZero">
		  </td>
	      <td align="right" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" id="idRoopGZero">
			<%=Formatnumber(cfSetZero(agstrKyuTblData(COL_G_NHTANKA,0)),2,-1,0,-1)%>
		  </td>
	      <td align="right" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" id="idRoopHZero">
		  </td>
	      <td align="right" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" id="idRoopHZero">
			<%=aglngGHHSinBaika%>
		  </td>
	    </tr>
	  
		<!--店舗売価-->
	    <tr>
	      <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">店舗売価</font>
			</td>
	      <td align="right" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" id="idRoopGZero">
		  </td>
	      <td align="right" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" id="idRoopGZero">
			<%=Formatnumber(cfSetZero(agstrKyuTblData(COL_G_TTANKA,0)),2,-1,0,-1)%>
		  </td>
	      <td align="right" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" id="idRoopHZero">
		  </td>
	      <td align="right" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" id="idRoopHZero">
			<%=aglngGHTBaika%>
		  </td>
	    </tr>
	  
		<!--店舗新売価-->
	    <tr>
	      <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">店舗新売価</font>
		  </td>
	      <td align="right" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" id="idRoopGZero">
		  </td>
	      <td align="right" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" id="idRoopGZero">
			<%=Formatnumber(cfSetZero(agstrKyuTblData(COL_G_NTTANKA,0)),2,-1,0,-1)%>
		  </td>
	      <td align="right" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" id="idRoopHZero">
		  </td>
	      <td align="right" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" id="idRoopHZero">
			<%=aglngGHTSinBaika%>
		  </td>
	    </tr>

<%
end sub
%>

<%
Sub asErrorHTML_DATA(aplngErr)
'************************************************************************
'*  関数名　　: Sub asNullHTML_Master() 
'*  版数　　　: 001
'*  機能概要　: 検索データ無し時のHTML文作成
'*  引数　　　: aplngErr(IN):エラー
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/23 Ver 001 版数を001とする  by 林田
'************************************************************************
	Dim apstrMsg

	'HTML作成
	if aplngErr = SQL_DATA_NONE then
	%>

		<script language="JavaScript">
		<!--
		function asMaster_NONE_HTML()
		{
			parent.location.href="data_none.asp?progID=" + '<%=agstrProgID%>' + "&xMsg=" + '<%=agstrMsg%>' + "マスタにデータがありませんでした";
		}
		-->
		</script>
		<body onload="asMaster_NONE_HTML();CommandRedrawNone(<%=Request("selHyoujiList")%>,'<%=agstrProgID%>','<%=Request("hdnTankaFlg")%>');" onUnload="asWindowChk();">
		</body>
		</html>
	<%
	else
	%>
		<script language="JavaScript">
		<!--
		function asMaster_ERROR_HTML()
		{
			parent.location.href="data_none.asp?progID=" + '<%=agstrProgID%>' + "&xMsg=処理がタイムアウトになりました<br>時間をおいて再度実行してください";
		}
		-->
		</script>
		<body onload="asMaster_ERROR_HTML();CommandRedrawNone(<%=Request("selHyoujiList")%>,'<%=agstrProgID%>','<%=Request("hdnTankaFlg")%>');" onUnload="asWindowChk();">
		</body>
		</html>
	<%
	end if
	
end sub
%>

<%
function afKoushinData(apintFLG)
'************************************************************************
'*  関数名　　: afKoushinData() 
'*  版数　　　: 001
'*  機能概要　: データ更新
'*  引数　　　: apintFLG(IN):0→DEL,1→UPD 
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/02 Ver 001 版数を001とする  by 林田
'************************************************************************
	Dim apstrKigyo			'企業コード更新用文字列
	Dim apstrKigyoMei		'企業食材名称
	Dim apstrKigyoKana		'企業食材ｶﾅ名称
	Dim apstrKyuGyosya		'旧食材ID更新用文字列
	Dim apstrSinGyosya		'新食材ID更新用文字列
	Dim apintErr			'エラーコード
	Dim apobjCommand		'コマンド
	Dim apintProgId			'プログラムID
	Dim apcurBairitu		'調理倍率
	Dim apcurHaiki			'廃棄率
	Dim apcurBaika			'本部売価
	Dim apcurSinBaika		'本部新売価
	Dim apcurTBaika			'店舗売価
	Dim apcurTSinBaika		'店舗新売価
	Dim	apcurHonbuIrisu		'本部入数
	Dim	apcurHurikae		'振替単価

	Dim apintGyosya			'食材ID変更比較用

	if Request("hdnBairitu") = "" then
		apcurBairitu = "0.000"
	else
		apcurBairitu = Formatnumber(cfSetZero(Request("hdnBairitu")),3,-1,0,0)
	end if	 

	if Request("hdnHaiki") = "" then
		apcurHaiki = "0.00"
	else
		apcurHaiki = Formatnumber(cfSetZero(Request("hdnHaiki")),2,-1,0,0)
	end if	 

	if Request("hdnHonbuIrisu") = "" then
		apcurHonbuIrisu = "0.000"
	else
		apcurHonbuIrisu = Formatnumber(cfSetZero(Request("hdnHonbuIrisu")),3,-1,0,0)
	end if	 

	if Request("hdnHurikae") = "" then
		apcurHurikae = "0.000"
	else
		apcurHurikae = Formatnumber(cfSetZero(Request("hdnHurikae")),2,-1,0,0)
	end if	 

'企業食材マスタ更新分
	apstrKigyo = right("00000000" & aglngKigyoCd,8) & _
				 right(Space(13) & agintSyokuzaiCd,13) & _
				 0 & _
				 right("0000" & Request("hdnDaibunrui"),4) & _
				 right("0000" & Request("hdnTyuBunrui"),4) & _
				 right("0000" & Request("hdnHaisoBumon"),4) & _
				 right("0000" & Request("hdnTani"),4) & _
				 right("0000000000" & CCur(apcurBairitu),10) & _
				 right("0000" & CCur(apcurHaiki),4) & _
				 Request("hdnSiireKBN") & _
				 Request("hdnKeihiKBN") & _
				 right("0000" & Request("hdnTanaban"),4) & _
				 right("000000000000" & trim(aglngKyuID),12) & _
				 right("000000000000" & trim(aglngSinID),12) & _
				 Request("hdnSinSiireYMD") & _
				 right("0000" & Request("hdnZaiko"),4) & _
				 right("0000" & Request("hdnHattyu"),4) & _
				 right("0000000000" & CCur(apcurHonbuIrisu),10) & _
				 right("00000000000" & CCur(apcurHurikae),11)

	apstrKigyoMei  = Request("hdnSyokuzaiNM")
	
	apstrKigyoKana = Request("hdnSyokuzaiKana")

'業者企業食材マスタ更新分(旧)
		
	if Request("hdnKGHBaika") = "" then
		apcurBaika = "0.00"
	else
		apcurBaika = Formatnumber(cfSetZero(Request("hdnKGHBaika")),2,-1,0,0)
	end if	 

	if Request("hdnKGHSinBaika") = "" then
		apcurSinBaika = "0.00"
	else
		apcurSinBaika = Formatnumber(cfSetZero(Request("hdnKGHSinBaika")),2,-1,0,0)
	end if	 

	if Request("hdnKGTBaika") = "" then
		apcurTBaika = "0.00"
	else
		apcurTBaika = Formatnumber(cfSetZero(Request("hdnKGTBaika")),2,-1,0,0)
	end if	 

	if Request("hdnKGTSinBaika") = "" then
		apcurTSinBaika = "0.00"
	else
		apcurTSinBaika = Formatnumber(cfSetZero(Request("hdnKGTSinBaika")),2,-1,0,0)
	end if	 

	apintGyosya = 0

	if Request("hdnKGHBaika") <> replace(Request("hdnGGHBaika"),",","") then
		apintGyosya = 1
	else 
		if Request("hdnKGHSinBaika") <> replace(Request("hdnGGHSinBaika"),",","") then
			apintGyosya = 1
		else 
			if Request("hdnKGTBaika") <> replace(Request("hdnGGTBaika"),",","") then
				apintGyosya = 1
			else 
				if Request("hdnKGTSinBaika") <> replace(Request("hdnGGTSinBaika"),",","") then
					apintGyosya = 1
				else 
					if Request("hdnGKSinTanka") <> replace(Request("hdnGSinTanka"),",","") then
						apintGyosya = 1
					end if
				end if
			end if
		end if
	end if

	if trim(Request("hdnGTanka")) <> trim(Request("hdnKGTanka")) then
		apintGyosya = 1
	else 
		if trim(Request("hdnGHattyu")) <> trim(Request("hdnKGHattyu")) then
			apintGyosya = 1
		else 
			if trim(Request("hdnGSyohizei")) <> trim(Request("hdnKGSyohizei")) then
				apintGyosya = 1
			else 
				if ccur(cfSetZero(Request("hdnGIrisu"))) <> ccur(cfSetZero(Request("txtKGIrisu"))) then
					apintGyosya = 1
				end if
			end if
		end if
	end if

	if Request("hdnKOSoubahin") <> Request("hdnGSoubahin") then
		apintGyosya = 1
	end if

	apstrKyuGyosya = Request("hdnGKSinTanka") & _
					 right("00000000000" & CCur(apcurBaika),11) & _
					 right("00000000000" & CCur(apcurSinBaika),11) & _
					 right("00000000000" & CCur(apcurTBaika),11) & _
					 right("00000000000" & CCur(apcurTSinBaika),11) & apintGyosya & agintKOSoubahinKbn & _
					 right("0000" & clng(Request("selKGTanka")),4) & _
					 right("0000000000" & Formatnumber(cfSetZero(Request("txtKGIrisu")),3,-1,0,-1),10) & _
					 right("0000" & clng(Request("selKGHattyu")),4) & _
					 cint(Request("selKGSyohizei"))
					 
'業者企業食材マスタ更新分(新)

	if (Request("hdnKHHBaika") = "") or (Request("hdnKHHBaika") = "　") then
		apcurBaika = "0.00"
	else
		apcurBaika = Formatnumber(cfSetZero(Request("hdnKHHBaika")),2,-1,0,0)
	end if	 

	if (Request("hdnKHHSinBaika") = "") or (Request("hdnKHHSinBaika") = "　") then
		apcurSinBaika = "0.00"
	else
		apcurSinBaika = Formatnumber(cfSetZero(Request("hdnKHHSinBaika")),2,-1,0,0)
	end if	 

	if (Request("hdnKHTBaika") = "") or (Request("hdnKHTBaika") = "　") then
		apcurTBaika = "0.00"
	else
		apcurTBaika = Formatnumber(cfSetZero(Request("hdnKHTBaika")),2,-1,0,0)
	end if	 

	if (Request("hdnKHTSinBaika") = "") or (Request("hdnKHTSinBaika") = "　") then
		apcurTSinBaika = "0.00"
	else
		apcurTSinBaika = Formatnumber(cfSetZero(Request("hdnKHTSinBaika")),2,-1,0,0)
	end if	 

	apintGyosya=0
	if Request("hdnKHHBaika") <> replace(Request("hdnGHHBaika"),",","") then
		apintGyosya = 1
	else 
		if Request("hdnKHHSinBaika") <> replace(Request("hdnGHHSinBaika"),",","") then
			apintGyosya = 1
		else 
			if Request("hdnKHTBaika") <> replace(Request("hdnGHTBaika"),",","") then
				apintGyosya = 1
			else 
				if Request("hdnKHTSinBaika") <> replace(Request("hdnGHTSinBaika"),",","") then
					apintGyosya = 1
				else 
					if Request("hdnHKSinTanka") <> replace(Request("hdnHSinTanka"),",","") then
						apintGyosya = 1
					end if
				end if
			end if
		end if
	end if

	if trim(Request("hdnHTanka")) <> trim(Request("hdnKHTanka")) then
		apintGyosya = 1
	else 
		if trim(Request("hdnHHattyu")) <> trim(Request("hdnKHHattyu")) then
			apintGyosya = 1
		else 
			if trim(Request("hdnHSyohizei")) <> trim(Request("hdnKHSyohizei")) then
				apintGyosya = 1
			else 
				if ccur(cfSetZero(Request("hdnHIrisu"))) <> ccur(cfSetZero(Request("txtKHIrisu"))) then
					apintGyosya = 1
				end if
			end if
		end if
	end if
	
	if Request("hdnKNSoubahin") <> Request("hdnHSoubahin") then
		apintGyosya = 1
	end if

	apstrSinGyosya = Request("hdnHKSinTanka") & _
					 right("00000000000" & CCur(apcurBaika),11) & _
					 right("00000000000" & CCur(apcurSinBaika),11) & _
					 right("00000000000" & CCur(apcurTBaika),11) & _
					 right("00000000000" & CCur(apcurTSinBaika),11) & apintGyosya & agintKNSoubahinKbn & _
					 right("0000" & clng(Request("selKHTanka")),4) & _
					 right("0000000000" & Formatnumber(cfSetZero(Request("txtKHIrisu")),3,-1,0,-1),10) & _
					 right("0000" & clng(Request("selKHHattyu")),4) & _
					 cint(Request("selKHSyohizei"))
'ストアドをGMF220とGMF430とで使用するため、フラグをつける
	if (agstrProgID = "GMF220") or (agstrProgID = "GMF480") then
		apintProgId = "1"
	else
		apintProgId = "2"
	end if	

'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
On Error Resume Next

	'DB接続
	call cfConnectDatabase

	'ｵﾌﾞｼﾞｪｸﾄ生成
	Set apobjCommand = Server.CreateObject ("ADODB.Command")
	
	'PM_企業食材マスタ更新
	With apobjCommand
		'ｺﾈｸﾄ
		Set .ActiveConnection = objConn
		'TimeOut時間の設定
		.CommandTimeout = SQL_TIMEOUT
		'ｺﾏﾝﾄﾞﾀｲﾌﾟをｽﾄｱﾄﾞに設定
		.CommandType = 4
		'ｽﾄｱﾄﾞ名設定	
		.CommandText = "PM_企業食材ﾏｽﾀ更新"
		'ﾊﾟﾗﾒｰﾀ設定
		.Parameters.Append .CreateParameter("Return_Value",3,4)											'結果戻り値
		.Parameters.Append .CreateParameter("varMeisaiDataKigyo",200,1,200,apstrKigyo)					'M_企業食材更新分
		.Parameters.Append .CreateParameter("varKigyoMei",200,1,50,apstrKigyoMei)						'M_企業食材更新分
		.Parameters.Append .CreateParameter("varKigyoKanaMei",200,1,50,apstrKigyoKana)					'M_企業食材更新分
		.Parameters.Append .CreateParameter("varMeisaiDataKyuGyosya",200,1,100,apstrKyuGyosya)			'M_業者企業食材更新分(旧)
		.Parameters.Append .CreateParameter("varMeisaiDataSinGyosya",200,1,100,apstrSinGyosya)			'M_業者企業食材更新分(新)
		.Parameters.Append .CreateParameter("intKousinPhase",3,1,,apintFLG)								'更新フェイズ
		.Parameters.Append .CreateParameter("intProgId",3,1,,apintProgId)								'更新フェイズ
		.Parameters.Append .CreateParameter("varUserID",200,1,8,Session("LogonID"))						'ユーザID
		
		'実行
		.Execute

	End With
		
	'エラーｺｰﾄﾞｾｯﾄ
	apintErr = apobjCommand.Parameters("Return_Value").value
	
	'データベースクローズ
	call cfCloseDatabase

	'エラーチェック
	if apintErr=0 and apintErr<>"" then
'		if agstrProgID = "GMF430" then
'			if afKoushinDataGyosya <> 0 then
'				afKoushinData = afKoushinDataGyosya
'				exit function
'			end if
'		else
			afKoushinData = 0
'		end if
	else
		if apintErr="" then
			afKoushinData = 99
		else
'			if (apintErr = 300) and (agstrProgID = "GMF430") then
'				if afKoushinDataGyosya <> 0 then
'					afKoushinData = afKoushinDataGyosya
'					exit function
'				end if
'			end if
			afKoushinData = apintErr
		end if
	end if
	
End function
%>

<%
function afKoushinDataGyosya()
'************************************************************************
'*  関数名　　: function afKoushinDataGyosya()
'*  版数　　　: 001
'*  機能概要　: 更新処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2000/02/01 Ver 001 版数を001とする  by 林田
'************************************************************************

Dim apstrSysDate		'システム日付
Dim apintIndex
Dim aplngSiireCd
Dim aplngSyokuzaiCd
Dim aplngReccnt
Dim aplngID

'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
On Error Resume Next
	
	afKoushinDataGyosya=0

	'更新日付セット
	apstrSysDate = cfSetDatetime()
	
'	For apintIndex = 0 to 1
	
		if agintFlg = DATA_INS_INS then
			aplngSiireCd    = aglngKyuSiireCd
			aplngSyokuzaiCd = aglngKyuSyokuzaiCd
			aplngID         = aglngKyuID
		else
			aplngSiireCd    = aglngSinSiireCd
			aplngSyokuzaiCd = aglngSinSyokuzaiCd
			aplngID         = aglngSinID
		end if
	

		'データ存在チェック
		agstrSql = " SELECT" & _
				   " 企業CD" & _
				   " FROM M_業者企業食材" & _
				   " WHERE 食材ID=" & aplngID
				   
		if (aplngSyokuzaiCd <> "") and (cfGetSearchData(agstrSql,aplngReccnt,true) <> SQL_SUCCESS) then
			agintSyokuzaiCd       = aplngSyokuzaiCd
			afKoushinDataGyosya   = 100
			exit function
		end if
				
		'データベース接続
		if cfConnectDatabase = false then	'DB接続
			afKoushinDataGyosya   = 500
			exit function
		end if
			
		objConn.BeginTrans
		'データが存在していたら、UPDATEする	
		'2001/12/13		相場品区分追加	みやぎ
		agstrSql = " UPDATE" & _
				   " M_業者企業食材 SET" & _
				   " 新単価開始日    = 業者新単価開始日" & _
				   ",本部旧売価      = 業者本部旧売価" & _
				   ",本部新売価      = 業者本部新売価" & _
				   ",店舗旧売価      = 業者店舗旧売価" & _
				   ",店舗新売価      = 業者店舗新売価" & _
				   ",単価単位      = 業者単価単位" & _
				   ",発注入数      = 業者発注入数" & _
				   ",発注単位      = 業者発注単位" & _
				   ",消費税区分      = 業者消費税区分" & _
				   ",発注区分      = 業者発注区分" & _
				   ",物流区分      = 業者物流区分" & _
				   ",新二次店開始日      = 業者新二次店開始日" & _
				   ",二次店仕入先CD      = 業者二次店仕入先CD" & _
				   ",新二次店仕入先CD      = 業者新二次店仕入先CD" & _
				   ",前回新単価開始日 = 業者前回新単価開始日" & _
				   ",前回本部旧売価  = 業者前回本部旧売価" & _
				   ",前回本部新売価  = 業者前回本部新売価" & _
				   ",前回店舗旧売価  = 業者前回店舗旧売価" & _
				   ",前回店舗新売価  = 業者前回店舗新売価" & _
				   ",相場品区分		= 業者相場品区分" & _
				   ",企業反映ﾕｰｻﾞID='" & agstrYuzaID  & "'" & _
				   ",企業反映日付='" & apstrSysDate & "'" & _
				   " WHERE 食材ID   =" & trim(aplngID)
				   
		objConn.execute(agstrSql)

		'エラーチェック
		if err=0 then
			'エラー無し
			objConn.CommitTrans
		else
			'エラー有り
			objConn.RollbackTrans
			afKoushinDataGyosya=err
'			exit for
		end if

'	next

	'データベースクローズ
	call cfCloseDatabase

end function
%>

<%
function afHensu_DataGet(aplngFlg,apintSyokuzaiFlg)
'************************************************************************
'*  関数名　　: Sub afHensu_DataGet() 
'*  版数　　　: 001
'*  機能概要　: ゲットしたデータを変数に格納する
'*  引数　　　: aplngFlg=1:初期検索,2:食材検索後,3:確認画面から戻ったとき
'*  引数　　　: apintSyokuzaiFlg=1:旧食材変更後,2:新食材変更後
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/23 Ver 001 版数を001とする  by 林田
'************************************************************************

	afHensu_DataGet = false

	'食材マスタデータゲット
	if afGetSyokuzaiData = false then exit function

	Select Case aplngFlg

	Case 1
		agstrSyokuzaiNM	   = cfSetSpace(agstrTblData(1,0))
		agstrSyokuzaiKana  = cfSetSpace(agstrTblData(2,0))
		aglngDaibunruiCd   = cfSetZero(agstrTblData(8,0))
		aglngTyubunruiCd   = cfSetZero(agstrTblData(9,0))
		aglngHaisobumonCd  = cfSetZero(agstrTblData(10,0))
		aglngTanniCd       = cfSetZero(agstrTblData(11,0))

		'倍率の既定値は1とする
		aglngBairitu       = Formatnumber(cfSetZero(agstrTblData(12,0)),3,-1)

		if aglngBairitu="0.000" then
			aglngBairitu="1.000"
		end if	

		'食材CD
		aglngKyuSyokuzaiCd = agstrKyuTblData(COL_G_SYOKUZAICD,0)
		aglngSinSyokuzaiCd = agstrSinTblData(COL_G_SYOKUZAICD,0)

		aglngHaiki         = Formatnumber(cfSetZero(agstrTblData(13,0)),1,-1)
		agintSiireKBN      = cfSetZero(agstrTblData(14,0))
		agintKeihiKBN      = cfSetZero(agstrTblData(15,0))
		aglngTanabanCd     = cfSetZero(agstrTblData(16,0))

		'新仕入先開始日
		if (agstrTblData(21,0) = "") or (isnull(agstrTblData(21,0)) = true) then
			agstrSinKaishi     = "9999/99/99"
		else
			'GMF220で、更新モードOR削除モードのときには新仕入先開始日は表示しない
			if (aglngSinSyokuzaiCd = "") and ((agintFlg=DATA_UPD) or (agintFlg=DATA_DEL)) then
				agstrSinKaishi     = "9999/99/99"
			else
				agstrSinKaishi     = agstrTblData(21,0)
			end if
		end if

		agstrSinKaishiY    = left(agstrSinKaishi,4)
		agstrSinKaishiM    = mid(agstrSinKaishi,6,2)
		agstrSinKaishiD    = right(agstrSinKaishi,2)

		'新単価開始日現状
		if (agstrKyuTblData(0,0) = "") or (isnull(agstrKyuTblData(0,0)) = true) then
			agstrGKaishi     = "9999/99/99"
		else
			agstrGKaishi     = agstrKyuTblData(0,0)
		end if
		agstrGKaishiY      = left(agstrGKaishi,4)
		agstrGKaishiM      = mid(agstrGKaishi,6,2)
		agstrGKaishiD      = right(agstrGKaishi,2)

		'新単価開始日変更後
		if (agstrSinTblData(0,0) = "") or (isnull(agstrSinTblData(COL_K_SINTANKAKAISI,0)) = true) then
			agstrHKaishi     = "9999/99/99"
		else
			agstrHKaishi     = agstrSinTblData(COL_K_SINTANKAKAISI,0)
		end if
		agstrHKaishiY      = left(agstrHKaishi,4)
		agstrHKaishiM      = mid(agstrHKaishi,6,2)
		agstrHKaishiD      = right(agstrHKaishi,2)

		'業者名称
		agstrGGyosyaNM     = agstrKyuTblData(COL_G_SYOKUZAINM,0)
		agstrHGyosyaNM     = agstrSinTblData(COL_G_SYOKUZAINM,0)
		
		'在庫単位・発注単位・本部入数・振替単価を変数に格納
		aglngZaiko		   = cfSetZero(agstrTblData(24,0))
		aglngHattyu		   = cfSetZero(agstrTblData(25,0))

		'本部発注情報の入数の既定値は1とする
		aglngHonbuIrisu	   = cfSetZero(agstrTblData(26,0))

		if aglngHonbuIrisu="0" then
			aglngHonbuIrisu="1"
		end if	

		aglngHurikae	   = cfSetZero(agstrTblData(27,0))
	
		'現状売価
		aglngKGHBaika     = Formatnumber(cfSetZero(agstrKyuTblData(2,0)),2,-1)
		aglngKGHSinBaika  = Formatnumber(cfSetZero(agstrKyuTblData(4,0)),2,-1)
		aglngKGTBaika     = Formatnumber(cfSetZero(agstrKyuTblData(6,0)),2,-1)
		aglngKGTSinBaika  = Formatnumber(cfSetZero(agstrKyuTblData(8,0)),2,-1)

		if agintFlg <> DATA_INS_INS then
		'食材マスタ更新モード(GMF220)からはいってきたもの
		'食材マスタ登録・更新モード(GMF420)からはいってきたもの
		'新仕入先に前画面からの情報を表示


			aglngKHHBaika     = Formatnumber(cfSetZero(agstrSinTblData(COL_K_HTANKA,0)),2,-1)
			aglngGHHBaika     = Formatnumber(cfSetZero(agstrSinTblData(COL_G_HTANKA,0)),2,-1)
			aglngKHHSinBaika  = Formatnumber(cfSetZero(agstrSinTblData(COL_K_NHTANKA,0)),2,-1)
			aglngGHHSinBaika  = Formatnumber(cfSetZero(agstrSinTblData(COL_G_NHTANKA,0)),2,-1)
			aglngKHTBaika     = Formatnumber(cfSetZero(agstrSinTblData(COL_K_TTANKA,0)),2,-1)
			aglngGHTBaika     = Formatnumber(cfSetZero(agstrSinTblData(COL_G_TTANKA,0)),2,-1)
			aglngKHTSinBaika  = Formatnumber(cfSetZero(agstrSinTblData(COL_K_NTTANKA,0)),2,-1)
			aglngGHTSinBaika  = Formatnumber(cfSetZero(agstrSinTblData(COL_G_NTTANKA,0)),2,-1)
			aglngKHHZBaika    = Formatnumber(cfSetZero(agstrSinTblData(COL_K_ZHTANKA,0)),2,-1)
			aglngGHHZBaika    = Formatnumber(cfSetZero(agstrSinTblData(COL_G_ZHTANKA,0)),2,-1)
			aglngKHHZSinBaika = Formatnumber(cfSetZero(agstrSinTblData(COL_K_ZNHTANKA,0)),2,-1)
			aglngGHHZSinBaika = Formatnumber(cfSetZero(agstrSinTblData(COL_G_ZNHTANKA,0)),2,-1)
			aglngGHTZBaika    = Formatnumber(cfSetZero(agstrSinTblData(COL_K_ZTTANKA,0)),2,-1)
			aglngKHTZBaika    = Formatnumber(cfSetZero(agstrSinTblData(COL_G_ZTTANKA,0)),2,-1)
			aglngKHTZSinBaika = Formatnumber(cfSetZero(agstrSinTblData(COL_K_ZNTTANKA,0)),2,-1)
			aglngGHTZSinBaika = Formatnumber(cfSetZero(agstrSinTblData(COL_G_ZNTTANKA,0)),2,-1)
			aglngHIrisu       = Formatnumber(cfSetZero(agstrSinTblData(COL_K_HATTYUIRISU,0)),3,-1)
		else
		'食材マスタ登録モード(GMF420)からはいってきたもの
		'旧仕入先に前画面からの情報を表示
			aglngKHHBaika     = "　"
			aglngGHHBaika     = "　"
			aglngKHHSinBaika  = "　"
			aglngGHHSinBaika  = "　"
			aglngKHTBaika     = "　"
			aglngGHTBaika     = "　"
			aglngKHTSinBaika  = "　"
			aglngGHTSinBaika  = "　"
			aglngKHHZBaika    = "　"
			aglngGHHZBaika    = "　"
			aglngKHHZSinBaika = "　"
			aglngGHHZSinBaika = "　"
			aglngGHTZBaika    = "　"
			aglngKHTZBaika    = "　"
			aglngKHTZSinBaika = "　"
			aglngGHTZSinBaika = "　"
			aglngHIrisu       = "　"
		
		end if

	Case 2
		
		agstrSyokuzaiNM	   = Request("txtSyokuzaiNM")
		agstrSyokuzaiKana  = Request("txtSyokuzaiKanaNM")
		'aglngDaibunruiCd   = Request("selDaibunrui")
		if Request("selDaibunrui") = "NOSELECT" then
			aglngDaibunruiCd = 0
		else
			aglngDaibunruiCd = Request("selTyubunrui")
		end if

		'aglngTyubunruiCd   = Request("selTyubunrui")
		'NOSELECTのときは0を入れる
		if Request("selTyubunrui") = "NOSELECT" then
			aglngTyubunruiCd = 0
		else
			aglngTyubunruiCd = Request("selTyubunrui")
		end if

		aglngHaisobumonCd  = Request("selHaisoBumon")
		aglngTanniCd       = Request("selTani")
		aglngBairitu       = Request("txtBairitu")
		aglngHaiki         = Request("txtHaiki")
		agintSiireKBN      = Request("selSiireKBN")
		agintKeihiKBN      = Request("selKeihiKBN")
		aglngTanabanCd     = Request("selTanaban")

		if aglngKyuSiireCd="" then
			aglngKyuSiireCd = agstrTblData(17,0)
		end if
		
		if aglngSinSiireCd="" then
			aglngSinSiireCd = agstrTblData(18,0)
		end if
		
		'新仕入先開始日
		if Request("selSinSiireKaishiY") = "0" then
			agstrSinKaishiY    = "9999"
		else
			agstrSinKaishiY    = Request("selSinSiireKaishiY")
		end if
		if Request("selSinSiireKaishiM") = "0" then
			agstrSinKaishiM    = "99"
		else
			agstrSinKaishiM    = Request("selSinSiireKaishiM")
		end if
		if Request("selSinSiireKaishiD") = "0" then
			agstrSinKaishiD    = "99"
		else
			agstrSinKaishiD    = Request("selSinSiireKaishiD")
		end if
		agstrSinKaishi     = agstrSinKaishiY & "/" & agstrSinKaishiM & "/" & agstrSinKaishiD

		'現状・変更後の切替
		if apintSyokuzaiFlg = "1" then

			'新単価開始日現状
			agstrGKaishiY      = left(agstrKyuTblData(COL_K_SINTANKAKAISI,0),4)
			agstrGKaishiM      = mid(agstrKyuTblData(COL_K_SINTANKAKAISI,0),6,2)
			agstrGKaishiD      = right(agstrKyuTblData(COL_K_SINTANKAKAISI,0),2)
			agstrGKaishi       = agstrKyuTblData(COL_K_SINTANKAKAISI,0)

			'現状売価
			aglngKGHBaika       = Formatnumber(cfSetZero(agstrKyuTblData(COL_K_HTANKA,0)),2,-1,0,0)
			aglngKGHSinBaika    = Formatnumber(cfSetZero(agstrKyuTblData(COL_K_NHTANKA,0)),2,-1,0,0)
			aglngKGTBaika       = Formatnumber(cfSetZero(agstrKyuTblData(COL_K_TTANKA,0)),2,-1,0,0)
			aglngKGTSinBaika    = Formatnumber(cfSetZero(agstrKyuTblData(COL_K_NTTANKA,0)),2,-1,0,0)

			'新単価開始日変更後
			if Request("selHSinTankaKaishiY") = "0" then
				agstrHKaishiY    = "9999"
			else
				agstrHKaishiY    = Request("selHSinTankaKaishiY")
			end if
			if Request("selHSinTankaKaishiM") = "0" then
				agstrHKaishiM    = "99"
			else
				agstrHKaishiM    = Request("selHSinTankaKaishiM")
			end if
			if Request("selHSinTankaKaishiD") = "0" then
				agstrHKaishiD    = "99"
			else
				agstrHKaishiD    = Request("selHSinTankaKaishiD")
			end if

			agstrHKaishi       = agstrHKaishiY & "/" & agstrHKaishiM & "/" & agstrHKaishiD

			'変更後売価
			aglngHHBaika       = Request("txtHHonbuBaika")
			aglngHHSinBaika    = Request("txtHHonbuSinBaika")
			aglngHTBaika       = Request("txtHTenpoBaika")
			aglngHTSinBaika    = Request("txtHTenpoSinBaika")
		else

			'新単価開始日現状
			if Request("selGSinTankaKaishiY") = "0" then
				agstrGKaishiY    = "9999"
			else
				agstrGKaishiY    = Request("selGSinTankaKaishiY")
			end if
			if Request("selGSinTankaKaishiM") = "0" then
				agstrGKaishiM    = "99"
			else
				agstrGKaishiM    = Request("selGSinTankaKaishiM")
			end if
			if Request("selGSinTankaKaishiD") = "0" then
				agstrGKaishiD    = "99"
			else
				agstrGKaishiD    = Request("selGSinTankaKaishiD")
			end if

			agstrGKaishi       = agstrGKaishiY & "/" & agstrGKaishiM & "/" & agstrGKaishiD

			'現状売価
			aglngKGHBaika      = Request("txtGHonbuBaika")
			aglngKGHSinBaika   = Request("txtGHonbuSinBaika")
			aglngKGTBaika      = Request("txtGTenpoBaika")
			aglngKGTSinBaika   = Request("txtGTenpoSinBaika")

			'新単価開始日変更後
			agstrHKaishiY      = left(agstrSinTblData(COL_K_SINTANKAKAISI,0),4)
			agstrHKaishiM      = mid(agstrSinTblData(COL_K_SINTANKAKAISI,0),6,2)
			agstrHKaishiD      = right(agstrSinTblData(COL_K_SINTANKAKAISI,0),2)
			agstrHKaishi       = agstrSinTblData(COL_K_SINTANKAKAISI,0)

			'変更後売価
			aglngHHBaika       = Formatnumber(cfSetZero(agstrSinTblData(COL_K_HTANKA,0)),2,-1,0,0)
			aglngHHSinBaika    = Formatnumber(cfSetZero(agstrSinTblData(COL_K_NHTANKA,0)),2,-1,0,0)
			aglngHTBaika       = Formatnumber(cfSetZero(agstrSinTblData(COL_K_TTANKA,0)),2,-1,0,0)
			aglngHTSinBaika    = Formatnumber(cfSetZero(agstrSinTblData(COL_K_NTTANKA,0)),2,-1,0,0)
		end if


		aglngKyuSyokuzaiCd     = Request("hdnGGyosyaCD")
		aglngSinSyokuzaiCd     = Request("hdnHGyosyaCD")
		
		if Request("hdnGGyosyaNM")="0" then
			agstrGGyosyaNM     = null
		else
			agstrGGyosyaNM     = Request("hdnGGyosyaNM")
		end if
		
		if Request("hdnHGyosyaNM")="0" then
			agstrHGyosyaNM     = null
		else
			agstrHGyosyaNM     = Request("hdnHGyosyaNM")
		end if

		'*********	追加
		aglngKyuID             = Request("hdnKyuID")
		aglngSinID             = Request("hdnSinID")

		'在庫単位・発注単位・本部入数・振替単価を変数に格納
		aglngZaiko		       = Request("hdnZaiko")
		aglngHattyu		       = Request("hdnHattyu")
		aglngHonbuIrisu	       = Request("hdnHonbuIrisu")
		aglngHurikae	       = Request("hdnHurikae")

	Case 3
		agintSyokutiKbn = Request("hdnGSyokuti")
		agintNewSyokutiKbn = Request("hdnHSyokuti")
		agintKOSoubahinKbn = Request("hdnKOSoubahin")
		agintKNSoubahinKbn = Request("hdnKNSoubahin")
		agintGOSoubahinKbn = Request("hdnGSoubahin")
		agintGNSoubahinKbn = Request("hdnHSoubahin")

		agstrSyokuzaiNM	   = Request("hdnSyokuzaiNM")
		agstrSyokuzaiKana  = Request("hdnSyokuzaiKana")
		aglngDaibunruiCd   = Request("hdnDaibunrui")
		aglngTyubunruiCd   = Request("hdnTyuBunrui")
		aglngHaisobumonCd  = Request("hdnHaisoBumon")
		aglngTanniCd       = Request("hdnTani")
		aglngBairitu       = Request("hdnBairitu")
		aglngHaiki         = Request("hdnHaiki")
		agintSiireKBN      = Request("hdnSiireKBN")
		agintKeihiKBN      = Request("hdnKeihiKBN")
		aglngTanabanCd     = Request("hdnTanaban")

		agstrSinKaishiY    = left(Request("hdnSinSiireYMD"),4)
		agstrSinKaishiM    = Mid(Request("hdnSinSiireYMD"),6,2)
		agstrSinKaishiD    = Right(Request("hdnSinSiireYMD"),2)
		agstrSinKaishi     = Request("hdnSinSiireYMD")

		agstrGKaishi       = Request("hdnGKSinTanka")
		agstrGKaishiY      = left(Request("hdnGKSinTanka"),4)
		agstrGKaishiM      = Mid(Request("hdnGKSinTanka"),6,2)
		agstrGKaishiD      = Right(Request("hdnGKSinTanka"),2)
		
		if Request("hdnHKSinTanka") <> "　" and Request("hdnHKSinTanka") <> "" then
			agstrHKaishi       = Request("hdnHKSinTanka")
			agstrHKaishiY      = left(Request("hdnHKSinTanka"),4)
			agstrHKaishiM      = Mid(Request("hdnHKSinTanka"),6,2)
			agstrHKaishiD      = Right(Request("hdnHKSinTanka"),2)
		else
			agstrHKaishi       = "9999/99/99"
			agstrHKaishiY      = "9999"
			agstrHKaishiM      = "99"
			agstrHKaishiD      = "99"
		end if

		aglngKyuSyokuzaiCd     = Request("hdnGGyosyaCD")
		aglngSinSyokuzaiCd     = Request("hdnHGyosyaCD")

		if Request("hdnGGyosyaNM")="0" then
			agstrGGyosyaNM     = null
		else
			agstrGGyosyaNM     = Request("hdnGGyosyaNM")
		end if
		
		if Request("hdnHGyosyaNM")="0" then
			agstrHGyosyaNM     = null
		else
			agstrHGyosyaNM     = Request("hdnHGyosyaNM")
		end if

			'現状売価
			aglngKGHBaika     = Request("hdnKGHBaika")
			aglngKGHSinBaika  = Request("hdnKGHSinBaika")
			aglngKGTBaika     = Request("hdnKGTBaika")
			aglngKGTSinBaika  = Request("hdnKGTSinBaika")

		if agintFlg <> DATA_INS_INS then
		'食材マスタ更新モード(GMF220)からはいってきたもの
		'食材マスタ登録・更新モード(GMF420)からはいってきたもの
		'新仕入先に前画面からの情報を表示


			'変更後売価
			aglngKHHBaika     = Request("hdnKHHBaika")
			aglngKHHSinBaika  = Request("hdnKHHSinBaika")
			aglngKHTBaika     = Request("hdnKHTBaika")
			aglngKHTSinBaika  = Request("hdnKHTSinBaika")

			aglngGHHBaika     = Formatnumber(cfSetZero(agstrSinTblData(COL_G_HTANKA,0)),2,-1)
			aglngGHHSinBaika  = Formatnumber(cfSetZero(agstrSinTblData(COL_G_NHTANKA,0)),2,-1)
			aglngGHTBaika     = Formatnumber(cfSetZero(agstrSinTblData(COL_G_TTANKA,0)),2,-1)
			aglngGHTSinBaika  = Formatnumber(cfSetZero(agstrSinTblData(COL_G_NTTANKA,0)),2,-1)
			aglngKHHZBaika    = Formatnumber(cfSetZero(agstrSinTblData(COL_K_ZHTANKA,0)),2,-1)
			aglngGHHZBaika    = Formatnumber(cfSetZero(agstrSinTblData(COL_G_ZHTANKA,0)),2,-1)
			aglngKHHZSinBaika = Formatnumber(cfSetZero(agstrSinTblData(COL_K_ZNHTANKA,0)),2,-1)
			aglngGHHZSinBaika = Formatnumber(cfSetZero(agstrSinTblData(COL_G_ZNHTANKA,0)),2,-1)
			aglngGHTZBaika    = Formatnumber(cfSetZero(agstrSinTblData(COL_K_ZTTANKA,0)),2,-1)
			aglngKHTZBaika    = Formatnumber(cfSetZero(agstrSinTblData(COL_G_ZTTANKA,0)),2,-1)
			aglngKHTZSinBaika = Formatnumber(cfSetZero(agstrSinTblData(COL_K_ZNTTANKA,0)),2,-1)
			aglngGHTZSinBaika = Formatnumber(cfSetZero(agstrSinTblData(COL_G_ZNTTANKA,0)),2,-1)
			aglngHIrisu       = Formatnumber(cfSetZero(agstrSinTblData(COL_K_HATTYUIRISU,0)),3,-1)
		else
		'食材マスタ登録モード(GMF420)からはいってきたもの
		'旧仕入先に前画面からの情報を表示
			aglngKHHBaika     = "　"
			aglngGHHBaika     = "　"
			aglngKHHSinBaika  = "　"
			aglngGHHSinBaika  = "　"
			aglngKHTBaika     = "　"
			aglngGHTBaika     = "　"
			aglngKHTSinBaika  = "　"
			aglngGHTSinBaika  = "　"
			aglngKHHZBaika    = "　"
			aglngGHHZBaika    = "　"
			aglngKHHZSinBaika = "　"
			aglngGHHZSinBaika = "　"
			aglngGHTZBaika    = "　"
			aglngKHTZBaika    = "　"
			aglngKHTZSinBaika = "　"
			aglngGHTZSinBaika = "　"
			aglngHIrisu       = "　"

		end if
		
		'在庫単位・発注単位・本部入数・振替単価を変数に格納
		if Request("hdnZaiko")="" then
			aglngZaiko		       = 0
		else	
			aglngZaiko		       = Request("hdnZaiko")
		end if
		
		if Request("hdnHattyu")="" then
			aglngHattyu		       = 0
		else	
			aglngHattyu		       = Request("hdnHattyu")
		end if
		
		aglngHonbuIrisu	       = Request("hdnHonbuIrisu")
		aglngHurikae	       = Request("hdnHurikae")

	end Select

	afHensu_DataGet = true

end function
%>

<%
Function cfSetSpaceDate(ByVal apstrString)
'************************************************************************
'*  関数名　　: function cfSetSpaceDate()
'*  版数　　　: 001
'*  機能概要　: <TD>にNULLを表示するとき、見た目が悪いので全角スペースに変換する。
'*  　　　　　: 日付が'9999/99/99'のときにも全角スペースに変換する。
'*  引数　　　: ByVal apstrString 比較文字列
'*  戻り値　　: 文字列
'*  備考　　　:
'*  更新履歴　: 2001/05/16 Ver 001 版数を001とする  by 林田
'************************************************************************
	if isnull(apstrString) or apstrString="" or apstrString="9999/99/99" then
		cfSetSpaceDate = "　"
	else
		cfSetSpaceDate = apstrString
	end if
End function

%>


<%
Function asGet_Taisyobi(aplngYear,aplngYearID,aplngYearNM, _
					    aplngMonth,aplngMonthID,aplngMonthNM, _
						aplngDay,aplngDayID,aplngDayNM, _
						aplngHyojiYear,aplngHyojiMonth,aplngHyojiDay,apbolFLG)
'************************************************************************
'*　関数名　　: Function asGet_Taisyobi() 
'*　版数　　　: 001
'*　機能概要　: 日付ゲット
'*　引数　　　: aplngYear(IN):年,aplngYearID(IN):ID,aplngYearNM(IN):名称
'*　　　　　　: aplngMonth(IN):月,aplngMonthID(IN):ID,aplngMonthNM(IN):名称
'*　　　　　　: aplngDay(IN):日,aplngDayID(IN):ID,aplngDayNM(IN):名称
'*　　　　　　: apbolFLG(IN):入力対応
'*　戻り値　　: 無し
'*　　　　　　: aplngHyojiYear(OUT):画面表示する年
'*　　　　　　: aplngHyojiMonth(OUT):画面表示する月
'*　　　　　　: aplngHyojiDay(OUT):画面表示する日
'*　備考　　　:
'*　更新履歴　: 2001/01/23 Ver 001 版数を001とする  by 林田
'************************************************************************

	Dim apintIdx		'ループカウンタ
	Dim aplngHyojiDate	'日付格納用

	'HTML作成
	
	aplngHyojiYear  = right("0000" & aplngYear,4)
	aplngHyojiMonth = right("0" & aplngMonth,2)
	aplngHyojiDay   = right("0" & aplngDay,2)

	aplngHyojiDate  = aplngHyojiYear & "/" & aplngHyojiMonth & "/" & aplngHyojiDay

	'表示日付作成
	'日付として妥当か？？
	if (aplngYear<>"9999") and (IsDate(aplngHyojiDate)=true) then
		if (Clng(Year(Date())) - 5 <= Clng(aplngYear)) AND _
		   (Clng(aplngYear) <= Clng(Year(Date())) + 5) then
			aplngHyojiYear  = aplngYear
			aplngHyojiMonth = aplngMonth
			aplngHyojiDay   = aplngDay
		else
			if (Clng(Year(Date())) - 5 >= Clng(aplngYear)) then
				aplngHyojiYear  = Clng(Year(Date())) - 5
				aplngHyojiMonth = 1
				aplngHyojiDay   = 1
			else
				aplngHyojiYear  = Clng(Year(Date())) + 5
				aplngHyojiMonth = 12
				aplngHyojiDay   = 31
			end if
		end if
	else
		if aplngHyojiDate = "9999/99/99" then
			aplngHyojiYear  = 0
			aplngHyojiMonth = 0
			aplngHyojiDay   = 0
		end if
		if aplngYear="9999" then
			aplngHyojiYear  = 0
		end if
	end if

end Function
%>

<% 
Sub asFuncDateChk()
'***************************************************************************************
'*  関数名　　: sub asFuncDateChk()
'*  版数　　　: 001
'*  機能概要　: 日付チェック
'*  引数　　　: aplngselYear(IN):年	aplngselMonth(IN):月
'*  　　　　　: aplngselDay(IN):日	aplngselDate(IN):年月日
'*  　　　　　: apintFlg(IN):リストボックスの種類(新仕入先,新単価開始日G,新単価開始日H)
'*  戻り値　　: False 失敗
'*  備考　　　:
'*  更新履歴　: 2000/05/16 Ver 001 版数を001とする  by 林田
'***************************************************************************************
%>
function asFuncDateChk(aplngselYear,aplngselMonth,aplngselDay,aplngselDate,apintFlg,apintIndex)
{
	var apstrYear=aplngselYear.value;
	var apstrMonth=aplngselMonth.value;
	var apstrDay=aplngselDay.value;
	var apintChk;

	//月が１０以下だったら、頭に０をつける
	if (eval(apstrMonth)<10){
		apstrMonth = "0" + apstrMonth;
	}
				
	//日が１０以下だったら、頭に０をつける
	if (eval(apstrDay)<10){
		apstrDay = "0" + apstrDay;
	}

	if (apintIndex=='4'){
		apintChk=true;
	}else{
		if (apintIndex!='3'){
			if (document.frmKakunin.selSinSiiresaki.selectedIndex!='0'){
				apintChk=true;
			}
		}
	}

	//日付のテキストが一つでも入力されていたら日付のチェックを行う
	if (apstrYear!='0'||apstrMonth!='00'||apstrDay!='00'){
		if (apstrYear!='0'){

			//年が入力されてなかったらエラー
			if (eval(apstrYear)==0){
				alert("年を選択してください");
				aplngselYear.focus();
				return false;
			}

			//月が入力されてなかったらエラー
			if (eval(apstrMonth)==0){
				alert("月を選択してください");
				aplngselMonth.focus();
				return false;
			}

			//日が入力されてなかったらエラー
			if (eval(apstrDay)==0){
				alert("日を選択してください");
				apstrDay.focus();
				return false;
			}

			if (apintFlg=='1'){
				if (apintChk==true){
					<% csChkDate "document.frmKakunin.selSinSiireKaishiY", _
							     "document.frmKakunin.selSinSiireKaishiM", _
							     "document.frmKakunin.selSinSiireKaishiD" %>
				}else{
					apstrYear='9999';
					apstrMonth='9999';
					apstrDay='9999';
				}
			}else if (apintFlg=='2'){
				<% csChkDate "document.frmKakunin.selGSinTankaKaishiY", _
						     "document.frmKakunin.selGSinTankaKaishiM", _
						     "document.frmKakunin.selGSinTankaKaishiD" %>
			}else{
				<% csChkDate "document.frmKakunin.selHSinTankaKaishiY", _
						     "document.frmKakunin.selHSinTankaKaishiM", _
						     "document.frmKakunin.selHSinTankaKaishiD" %>
			}
			
			aplngselDate.value = 
				apstrYear + '/' + apstrMonth + '/' + apstrDay;

			//新仕入先開始日が入っていて、業者食材コードが選択されていないときエラー
			//新仕入先開始日のみチェック
			if (apintFlg=='1'){
				if ((document.frmKakunin.hdnHGyosyaCD.value!="　")&&(document.frmKakunin.hdnHGyosyaCD.value!="")&&(document.frmKakunin.hdnHGyosyaCD.value!=0)){
				}else{
					alert("業者食材コードを選択してください");
					document.frmKakunin.selSinSiiresaki.focus();
					return false;
				}	
			}
								
		}else{
			alert("日付の設定が誤っています");
			aplngselYear.focus();
			return false;
		}
	}else{
	//日付のテキストに一つも入力されていなかったら"9999/99/99"で登録する
		if (apstrYear=='0'&&apstrMonth=='00'&&apstrDay=='00'){

			//新仕入先開始日が入っていなくて、業者食材コードが選択されているときエラー
			//新仕入先開始日のみチェック
			if (apintFlg=='1'){
				if ((document.frmKakunin.hdnHGyosyaCD.value!="　")&&(document.frmKakunin.hdnHGyosyaCD.value!="")&&(document.frmKakunin.hdnHGyosyaCD.value!=0)){
					alert("新仕入先開始日を入力してください");
					document.frmKakunin.selSinSiireKaishiY.focus();
					return false;
				}else{
					if (document.frmKakunin.selSinSiiresaki.selectedIndex!='0'){
						alert("業者食材コードを選択してください");
						document.frmKakunin.selSinSiiresaki.focus();
						return false;
					}	
				}	
			}

			aplngselDate.value = "9999/99/99";		
		}else{
			aplngselDate.value = 
				apstrYear + '/' + apstrMonth + '/' + apstrDay;
		}
	}

	return true;
	
}
<% 
end sub 
%>

<%
Private Sub asHaisouHTML()
'************************************************************************
'*  関数名　　: asHaisouHTML() 
'*  版数　　　: 001
'*  機能概要　: 更新モードによって表示を変える
'*  引数　　　: 
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/04/03 Ver 001 版数を001とする  by 林田
'************************************************************************
Dim xIdx 
%>

<script Language="JavaScript">
<!--

//------------------//
//	②本部情報		//
//------------------//

var agstrHTML_Tani;
var agstrHTML_Haiso;

	agstrHTML_Haiso="<table WIDTH='500px' ALIGN='center' BORDER='1' CELLSPACING='1' CELLPADDING='2' bordercolor='<% = MASTER_TABLE_BORDERCOLOR %>' bordercolordark='<% = MASTER_TABLE_BORDERCOLORDARK %>' bordercolorlight='<% = MASTER_TABLE_BORDERCOLORLIGHT %>'>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<tr height='26px'>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<td bgcolor='<% = MASTER_TABLE_TITLE %>' align='center' COLSPAN='4'>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<font color='white'>本部発注情報</font>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "</td></tr>";
	//在庫単位
	agstrHTML_Haiso=agstrHTML_Haiso+ "<tr height='26px'>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<td width='22%' bgcolor='<% = MASTER_TABLE_TITLE %>'>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<font color='white'>在庫単位</font></td>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<td noWrap bgcolor='<% = MASTER_TABLE_FIELD %>'>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<select size='1' name='selZaiko' style='HEIGHT: 22px; WIDTH: 160px'>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<% for agintIndx = 0 to ubound(agstrTaniData,2) %>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<% if (cint(aglngZaiko) = cint(agstrTaniData(0,agintIndx))) then %>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<option value=<% = agstrTaniData(0,agintIndx) %> selected><% = agstrTaniData(1,agintIndx) %></option>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<% else %>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<option value=<% = agstrTaniData(0,agintIndx) %>><% = agstrTaniData(1,agintIndx) %></option>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<% end if %>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<% next %>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "</select></td>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "</tr>";
	//発注単位
	agstrHTML_Haiso=agstrHTML_Haiso+ "<tr height='26px'>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<td bgcolor='<% = MASTER_TABLE_TITLE %>'>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<font color='white'>発注単位</font></td>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<td noWrap bgcolor='<% = MASTER_TABLE_FIELD %>'>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<select size='1' name='selHattyu' style='HEIGHT: 22px; WIDTH: 160px'>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<% for agintIndx = 0 to ubound(agstrTaniData,2) %>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<% if (cint(aglngHattyu) = cint(agstrTaniData(0,agintIndx))) then %>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<option value=<% = agstrTaniData(0,agintIndx) %> selected><% = agstrTaniData(1,agintIndx) %></option>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<% else %>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<option value=<% = agstrTaniData(0,agintIndx) %>><% = agstrTaniData(1,agintIndx) %></option>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<% end if %>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<% next %>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "</select></td>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "</tr>";
	//入数
	agstrHTML_Haiso=agstrHTML_Haiso+ "<tr height='26px'>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<td bgcolor='<% = MASTER_TABLE_TITLE %>'>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<font color='white'>入数</font></td>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<td noWrap bgcolor='<% = MASTER_TABLE_FIELD %>'>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<input name='txtIrisu' style='text-align:right' maxlength='10' size='12' value='<%=Formatnumber(cfSetZero(aglngHonbuIrisu),3,-1)%>'>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<img src='../../common/images/necessary.gif' WIDTH='41' HEIGHT='17'></td></tr>";
	//振替単価
	agstrHTML_Haiso=agstrHTML_Haiso+ "<tr height='26px'>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<td bgcolor='<% = MASTER_TABLE_TITLE %>'>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<font color='white'>振替単価</font></td>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<td noWrap bgcolor='<% = MASTER_TABLE_FIELD %>'>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<input name='txtHurikae' style='text-align:right' maxlength='10' size='12' value='<%=Formatnumber(cfSetZero(aglngHurikae),2,-1)%>'>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<img src='../../common/images/necessary.gif' WIDTH='41' HEIGHT='17'></td></tr></table>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<P>";

<%
	for xIdx=0 to ubound(agstrTaniData,2)	%>
	agstrHTML_Tani=agstrHTML_Tani+"<option value='<%=agstrTaniData(0,xIdx)%>'><%=agstrTaniData(1,xIdx)%></option>";
<%	next %>
//-->
</script>
<%

end sub
%>

