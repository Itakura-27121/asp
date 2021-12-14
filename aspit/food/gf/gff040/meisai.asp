<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisai.asp
'*  機能概要    : 経費実績入力の明細画面を作成
'*  備考        :
'*  更新履歴    : 2001/12/10 Ver 001 版数を001とする  by 大谷
'*              : 2006/03/01 Ver 002 システム改変  by toho大森 → 途中で山村引継ぎ
'*              : 2008/02/20 Ver 8.2.20 型変換エラーのﾊﾞｸﾞ修正  by 大庭
'*              : 2011/04/25 Ver 11.4.25 経費入力支援対応 by 池松
'*              : Rev 21.12.10 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No6 by 吉村
'************************************************************************


Dim agstrSessionID				'セッションID
Dim agstrSysDate				'システム日付

Dim agstrUserId					'ﾕｰｻﾞｰID
Dim aglngKigyoCd				'企業CD
Dim aglngTenpoCd				'店舗CD
Dim agstrTaishobi				'対象日

Dim agstrDefaultDay				'初期表示日：月次＝月末／週次＝週末／日次＝当日
Dim aglngKihonCulcFlg			'基本額・比率計算加味判定フラグ(月次＝月末／週次＝週末か判定)
Dim aglngGetuMatuFlg			'月末判定フラグ(月末日か判定)

Dim aglngChikuCd				'地区CD
Dim aglngUriage					'純売上
Dim aglngMonthUriage			'対象月度の純売上

Dim aglngZeiritu				'税率

Dim agvalTempData()				'検索結果データ
Dim agintRcdCnt					'検索データ総数
Dim agintResultFlg				'検索結果フラグ
Dim agvalTempData2()			'検索結果データ
Dim agintRcdCnt2				'検索データ総数
Dim agintResultFlg2				'検索結果フラグ

Dim agintI						'ﾙｰﾌﾟｶｳﾝﾀ
Dim agintKamokuCD				'科目CD
Dim aglngGokei					'実績金額の合計
Dim aglngWeekKei				'実績金額の週合計
Dim aglngWeekKeiMoto			'実績金額の週合計元
Dim aglngMonthKei				'実績金額の月合計
Dim aglngMonthKeiMoto			'実績金額の月合計元

Dim agintMaxSyukei				'集計科目MAX

Dim agstrKikanFrom				'対象期間開始日
Dim agstrKikanTo				'対象期間終了日

Dim agstrNissu					'対象月度日数
Dim agstrKeiNissu				'対象日の経過日数
Dim agstrWeekNissu()			'対象月度の各週の日数：MAX6週
Dim agstrWeekUriage()			'対象月度の各週の売上：MAX6週
Dim agstrNichiUriage()			'対象月度の日々の売上：MAX31日

Dim agstrWeekFst				'週初曜日
Dim agstrKessanbi				'決算日
Dim agstrMarumeKbn				'丸め区分
Dim agstrNichijiKbn				'日次区分
Dim agstrGetudoFlg				'月度ﾌﾗｸﾞ

Dim agstrNendoFlg				'年度ﾌﾗｸﾞ
Dim agstrKessanDuki				'決算月
Dim agstrSimebi		     		'締日

Dim agintHyojiKensu				'1ページの最大表示件数
Dim agstrHyojiResult			'改ページ判断フラグ
Dim aglngRecNum					'ページのレコードナンバー
Dim agintKensakuHoukou			'検索方向

Dim aglngPageMeisaiSu			'ページ明細件数(実際の件数は + 1)
Dim aglngWorkCnt				'ワークテーブル明細件数

Dim apstrMonth
Dim apstrMonthFrom
Dim apstrMonthTo
Dim apstrWeekFrom
Dim apstrWeekTo

'-- add sta Rev 11.4.25 by y.ikematsu
Dim aglngKako12Kei              '過去12ヶ月実績合計
Dim aglngZennenKei              '前年同月合計
'-- add end Rev 11.4.25 by y.ikematsu


'----検索結果配列のｲﾝﾃﾞｯｸｽ
'Const IDX_SYUKEIKAMOKUCD	= 0	'0:集計科目ｺｰﾄﾞ
'Const IDX_SYUKEIKAMOKUNM	= 1	'1:集計科目名称
'Const IDX_KAMOKUCD			= 2	'2:科目ｺｰﾄﾞ
'Const IDX_KAMOKUNM			= 3	'3:科目名称
'Const IDX_HOJOKAMOKUCD		= 4	'4:補助科目ｺｰﾄﾞ
'Const IDX_HOJOKAMOKUNM		= 5	'5:補助科目名称
'Const IDX_KINGAKU			= 6	'6:実績金額
'Const IDX_GOKEIKINGAKU		= 7	'7:集計科目合計金額

Const IDX_KigyoCD	= 0		'企業CD
Const IDX_TenpoCD	= 1		'店舗CD
Const IDX_YYMMDD	= 2		'年月日
Const IDX_KamokuCD	= 3		'科目CD
Const IDX_KamokuNM	= 4		'科目名称
Const IDX_HKamokuCD	= 5		'補助科目CD
Const IDX_HKamokuNM	= 6		'補助科目名称
Const IDX_Henkoubi	= 7		'変更日
Const IDX_KihonGk	= 8		'基本額
Const IDX_Tanka		= 9		'単価
Const IDX_TankaTan	= 10	'単価単位
Const IDX_Hiritu	= 11	'比率
Const IDX_ZeiKbn	= 12	'税区分
Const IDX_TaniNM	= 13	'単位名称
Const IDX_Kingaku	= 14	'実績金額
Const IDX_Siyou		= 15	'使用量
Const IDX_ZenNyu	= 16	'前回入力値
Const IDX_ZenNyuYMD	= 17	'前回入力年月日
Const IDX_KonNyu	= 18	'今回入力値
Const IDX_WeekKei	= 19	'実績金額の週合計
Const IDX_MonthKei	= 20	'実績金額の月合計
Const IDX_UpdYMD	= 21	'更新日付
Const IDX_KinMoto	= 22	'実績金額元
Const IDX_WeekMoto	= 23	'週実績金額元
Const IDX_MonthMoto	= 24	'月実績金額元

'-- add sta Rev 11.4.25 by y.ikematsu
Const IDX_ZennenDogetu = 26 '前年同月
Const IDX_Kako12month  = 27 '過去１２ヶ月
'-- add end Rev 11.4.25 by y.ikematsu

%>

<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="<% = GF_StyleSheet %>">

<SCRIPT Language="JavaScript">
<!--
var aplngJisseki;
var aplngWeekJisseki;
var aplngMonthJisseki;
var aplngKonNyu;
var aplngSiyou;

//ブラウザの戻るボタンを無効化
history.forward();

<% call csFuncIsNumeric2%>
//合計金額を取得して表示
function afSetGokei(apintIdx,aplngValueNew,apblnMsg,aplngKbn)
{
var aplngGokei;
var aplngWeekGokei;
var aplngMonthGokei;
var aplngValueNewCulc;	//今回入力値入力変更時の自動計算実績額
var aplngValueNewCulc2;	//計算用ダミー
var aplngDummy;			//計算用ダミー
var ajZei;

	//今回入力値か使用量
	if (aplngKbn==1 || aplngKbn==2){
		if (aplngKbn==1){
			//空白を考慮
			if (aplngValueNew==''){
				document.frmMeisai.elements['hidKonNyuNew' + apintIdx].value = '';					//今回入力値（計算用）
				document.frmMeisai.elements['txtKonNyu' + apintIdx].value = '';						//今回入力値（表示用・カンマ編集）
				return false;
			}

			//今回入力値
			//数値ﾁｪｯｸでFalseの場合は合計金額を再表示しない
			aplngKonNyu = afNumChk2(apintIdx,aplngValueNew,true,false,aplngKbn);
			if (aplngKonNyu=='false'){return false;}
			document.frmMeisai.elements['hidKonNyuNew' + apintIdx].value = aplngKonNyu;				//今回入力値（計算用）
			document.frmMeisai.elements['txtKonNyu' + apintIdx].value = afCanma(aplngKonNyu);		//今回入力値（表示用・カンマ編集）

			//使用量を自動セット
			//空白を考慮
			if (document.frmMeisai.elements['hidZenNyu' + apintIdx].value==''){
				aplngDummy=0;}
			else{
				aplngDummy=document.frmMeisai.elements['hidZenNyu' + apintIdx].value;}
			aplngSiyou = afNumChk2(apintIdx,(eval(aplngKonNyu*1000) - eval(aplngDummy*1000))/1000,false,true);
			if (aplngSiyou=='false'){return false;}
			document.frmMeisai.elements['hidSiyouNew' + apintIdx].value = aplngSiyou;				//使用量（計算用）
			document.frmMeisai.elements['txtSiyou' + apintIdx].value = afCanma(aplngSiyou);			//使用量（表示用・カンマ編集）
		}else{
			//空白を考慮
			if (aplngValueNew==''){
				document.frmMeisai.elements['hidSiyouNew' + apintIdx].value = '';					//使用量（計算用）
				document.frmMeisai.elements['txtSiyou' + apintIdx].value = '';						//使用量（表示用・カンマ編集）
				return false;
			}

			//使用量
			aplngSiyou = afNumChk2(apintIdx,aplngValueNew,true,false,aplngKbn);
			if (aplngSiyou=='false'){return false;}
			document.frmMeisai.elements['hidSiyouNew' + apintIdx].value = aplngSiyou;				//使用量（計算用）
			document.frmMeisai.elements['txtSiyou' + apintIdx].value = afCanma(aplngSiyou);			//使用量（表示用・カンマ編集）
		}

		//基本額・比率を含んで自動計算：日次の場合も含む
		if (document.frmMeisai.elements['hidZeiKbn' + apintIdx].value==0){
			ajZei=document.frmMeisai.hidZeiritu.value
			//外税：税率を掛ける
		}else{
			ajZei=100;
		}
		
		aplngValueNewCulc = (((eval(document.frmMeisai.elements['hidKihonGk' + apintIdx].value) / eval(document.frmMeisai.hidNissu.value)) * eval(document.frmMeisai.hidKeiNissu.value)) + (eval(document.frmMeisai.hidUriage.value) * (eval(document.frmMeisai.elements['hidHiritu' + apintIdx].value)/100)) + (eval(document.frmMeisai.elements['hidTanka' + apintIdx].value) * eval(aplngSiyou)))* eval(ajZei) / 100 ;
		aplngValueNewCulc = aplngValueNewCulc - eval(document.frmMeisai.elements['hidRironJisseki' + apintIdx].value);
		//丸め
		if (document.frmMeisai.elements['hidMarumeKbn'].value ==0){			//小数第一位で四捨五入(例：22.7845⇒23)
			aplngValueNewCulc = Math.round(eval(aplngValueNewCulc));}
		else if(document.frmMeisai.elements['hidMarumeKbn'].value ==1){	//切上げ
			if (aplngValueNewCulc >=0){										//正数の場合は最大整数値に変換(例：36.45⇒36)
				aplngValueNewCulc = Math.ceil(eval(aplngValueNewCulc));}
			else{															//負数の場合は最小整数値に変換(例：-12.89⇒-12)
				aplngValueNewCulc = Math.floor(eval(aplngValueNewCulc));}}
		else{																//切捨て
			if (aplngValueNewCulc >=0){										//正数の場合は最小整数値に変換(例：12.89⇒12)
				aplngValueNewCulc = Math.floor(eval(aplngValueNewCulc));}
			else{															//負数の場合は最大整数値に変換(例：-36.45⇒-36)
				aplngValueNewCulc = Math.ceil(eval(aplngValueNewCulc));}}
		aplngValueNewCulc = aplngValueNewCulc.toString();


		frmMeisai.elements['txtJisseki' + apintIdx].value=0;	//あらかじめ0をセットしておく
		//数値ﾁｪｯｸでFalseの場合は合計金額を再表示しない
		aplngJisseki = afNumChk(apintIdx,aplngValueNewCulc,false);
		if (aplngJisseki=='false'){return false;}
		//空白を考慮
		if (document.frmMeisai.elements['hidJisseki' + apintIdx].value==''){
			aplngDummy=0;}
		else{
			aplngDummy=document.frmMeisai.elements['hidJisseki' + apintIdx].value;}
		aplngGokei = eval(document.frmMeisai.hidGokei.value) - eval(aplngDummy) + eval(aplngJisseki);

		document.frmMeisai.elements['hidJisseki' + apintIdx].value = aplngJisseki;			//実績金額（計算用）
		document.frmMeisai.elements['txtJisseki' + apintIdx].value = afCanma(aplngJisseki);	//実績金額（表示用・カンマ編集）
		document.frmMeisai.hidGokei.value = aplngGokei;										//合計金額（計算用）
		fntGoukei.innerText = afCanma(aplngGokei);											//合計金額（表示用・カンマ編集）

	//実績
	}else{
		//空白を考慮
		if (aplngValueNew==''){
			document.frmMeisai.elements['hidJisseki' + apintIdx].value = '';				//実績金額（計算用）
			document.frmMeisai.elements['txtJisseki' + apintIdx].value = '';				//実績金額（表示用・カンマ編集）
			return false;
		}

		//数値ﾁｪｯｸでFalseの場合は合計金額を再表示しない
		aplngJisseki = afNumChk(apintIdx,aplngValueNew,false);
		if (aplngJisseki=='false'){return false;}
		//空白を考慮
		if (document.frmMeisai.elements['hidJisseki' + apintIdx].value==''){
			aplngDummy=0;}
		else{
			aplngDummy=document.frmMeisai.elements['hidJisseki' + apintIdx].value;}
		aplngGokei = eval(document.frmMeisai.hidGokei.value) - eval(aplngDummy) + eval(aplngJisseki);

		document.frmMeisai.elements['hidJisseki' + apintIdx].value = aplngJisseki;			//実績金額（計算用）
		document.frmMeisai.elements['txtJisseki' + apintIdx].value = afCanma(aplngJisseki);	//実績金額（表示用・カンマ編集）
		document.frmMeisai.hidGokei.value = aplngGokei;										//合計金額（計算用）
		fntGoukei.innerText = afCanma(aplngGokei);											//合計金額（表示用・カンマ編集）
	}
	//週合計
	//数値ﾁｪｯｸでFalseの場合は合計金額を再表示しない
	//空白を考慮
	if (document.frmMeisai.elements['hidJissekiMoto' + apintIdx].value==''){
		aplngDummy=0;}
	else{
		aplngDummy=document.frmMeisai.elements['hidJissekiMoto' + apintIdx].value;}

	aplngWeekJisseki = afNumChk(apintIdx,eval(document.frmMeisai.elements['hidWeekJisseki' + apintIdx].value) - eval(aplngDummy) + eval(aplngJisseki),false);
	if (aplngWeekJisseki=='false'){return false;}
	aplngWeekGokei = eval(document.frmMeisai.hidWeekGokei.value) 
				   - eval(document.frmMeisai.elements['hidWeekJissekiNew' + apintIdx].value) 
				   + eval(aplngWeekJisseki);

	document.frmMeisai.elements['hidWeekJissekiNew' + apintIdx].value = aplngWeekJisseki;	//実績金額（計算用）
	if (fntWeekKei.length>1){
		fntWeekKei[apintIdx].innerText = afCanma(aplngWeekJisseki);							//合計金額（表示用・カンマ編集）
	}else{
		fntWeekKei.innerText = afCanma(aplngWeekJisseki);									//合計金額（表示用・カンマ編集）
	}
	document.frmMeisai.hidWeekGokei.value = aplngWeekGokei;									//合計金額（計算用）
	fntWeekGoukei.innerText = afCanma(aplngWeekGokei);										//合計金額（表示用・カンマ編集）

	//月合計
	//数値ﾁｪｯｸでFalseの場合は合計金額を再表示しない
	if (document.frmMeisai.elements['hidJissekiMoto' + apintIdx].value==''){
		aplngDummy=0;}
	else{
		aplngDummy=document.frmMeisai.elements['hidJissekiMoto' + apintIdx].value;}

	aplngMonthJisseki = afNumChk(apintIdx,eval(document.frmMeisai.elements['hidMonthJisseki' + apintIdx].value) - eval(aplngDummy) + eval(aplngJisseki),false);
	if (aplngMonthJisseki=='false'){return false;}
	aplngMonthGokei = eval(document.frmMeisai.hidMonthGokei.value) 
				    - eval(document.frmMeisai.elements['hidMonthJissekiNew' + apintIdx].value) 
				    + eval(aplngMonthJisseki);

	document.frmMeisai.elements['hidMonthJissekiNew' + apintIdx].value = aplngMonthJisseki;	//実績金額（計算用）
	if (fntWeekKei.length>1){
		fntMonthKei[apintIdx].innerText = afCanma(aplngMonthJisseki);						//合計金額（表示用・カンマ編集）
	}else{
		fntMonthKei.innerText = afCanma(aplngMonthJisseki);									//合計金額（表示用・カンマ編集）
	}
	document.frmMeisai.hidMonthGokei.value = aplngMonthGokei;								//合計金額（計算用）
	fntMonthGoukei.innerText = afCanma(aplngMonthGokei);									//合計金額（表示用・カンマ編集）
	
	return true;
}



//合計を再計算して表示
function afNumChk(apintIdx,aplngValueNew,apblnMsg){

var Seisu;
var Syosu;
var xFugou;
var xDotChk=0;
var aplngKeisan;

	//①カンマをいったん削除
	aplngKeisan = aplngValueNew.toString()
	while(aplngKeisan.search(",")!=-1){
		aplngKeisan=aplngKeisan.replace(",", "");
	}
	//②数値チェック
	if (aplngKeisan=="") {
		aplngKeisan = "0";
	}else{
		//	半角全角スペースを削除
		while(aplngKeisan.search("[ 　]")!=-1){
			aplngKeisan=aplngKeisan.replace(" ", "").replace("　", "");
		}
		//	先頭に符号があるなら一時退避させる
		if (aplngKeisan.charAt(0)=="+"||aplngKeisan.charAt(0)=="-"){
			xFugou = aplngKeisan.charAt(0);
			aplngKeisan = aplngKeisan.slice(1,99);
		}
		//	先頭が"0"なら取り除く
		i=0;
		while (aplngKeisan.charAt(i)=="0"){
			aplngKeisan = aplngKeisan.slice(1,99)
		}
		if (aplngKeisan=="" && frmMeisai.elements['txtJisseki' + apintIdx].value!=""){
			aplngKeisan = "0";
		}
		//	先頭が"."なら0を先頭に加える
		if (aplngKeisan.charAt(0)=="."){
			aplngKeisan = "0" + aplngKeisan;
		}
		//最後が"."なら"."を取り除く
		if (aplngKeisan.charAt(aplngKeisan.length)=="."){
			aplngKeisan = aplngKeisan.slice(1,eval(aplngKeisan.length) - 1);
		}
		for (i=0; i<aplngKeisan.length; i++){
			if ("0123456789.".indexOf(aplngKeisan.charAt(i),0) < 0){
				if (apblnMsg==true){
					alert("正しい数値を入力してください");
					frmMeisai.elements['txtJisseki' + apintIdx].focus();
					frmMeisai.elements['txtJisseki' + apintIdx].select();
				}
				return 'false';
			}
			if (aplngKeisan.charAt(i)=="."){
				xDotChk = xDotChk + 1;
			}
			if (xDotChk==2){
				if (apblnMsg==true){
					alert("正しい数値を入力してください");
					frmMeisai.elements['txtJisseki' + apintIdx].focus();
					frmMeisai.elements['txtJisseki' + apintIdx].select();
				}
				return 'false';
			}
		}
		//	桁数チェック
		Seisu = Math.floor(aplngKeisan)
		if (("" + Seisu).length > 9){
			if (apblnMsg==true){
				alert("規定以上の数値を入力しています");
				frmMeisai.elements['txtJisseki' + apintIdx].focus();
				frmMeisai.elements['txtJisseki' + apintIdx].select();
			}
			return 'false';
		}
		//	小数桁数チェック
		Syosu = eval(aplngKeisan.length) - eval(("" + Seisu).length) - 1;
		if (Syosu > 0){
			if (apblnMsg==true){
				alert("正しい数値を入力してください");
				frmMeisai.elements['txtJisseki' + apintIdx].focus();
				frmMeisai.elements['txtJisseki' + apintIdx].select();
			}
			return 'false';
		}
	}
	if (xFugou=="-"){
		aplngKeisan = xFugou + aplngKeisan;
		if (aplngKeisan=="-0"){
			aplngKeisan=0;
		}
	}
	return  aplngKeisan;
}

//合計を再計算して表示
function afNumChk2(apintIdx,aplngValueNew,apblnMsg,apblnMinus,aplngKbn){

var Seisu;
var Syosu;
var xFugou;
var xDotChk=0;
var aplngKeisan;

	//①カンマをいったん削除
	aplngKeisan = aplngValueNew.toString()
	while(aplngKeisan.search(",")!=-1){
		aplngKeisan=aplngKeisan.replace(",", "");
	}
	//②数値チェック
	if (aplngKeisan=="") {
		aplngKeisan = "0";
	}else{
		//	半角全角スペースを削除
		while(aplngKeisan.search("[ 　]")!=-1){
			aplngKeisan=aplngKeisan.replace(" ", "").replace("　", "");
		}
		//	先頭に符号があるなら一時退避させる
		if (aplngKeisan.charAt(0)=="+"||aplngKeisan.charAt(0)=="-"){
			xFugou = aplngKeisan.charAt(0);
			aplngKeisan = aplngKeisan.slice(1,99);
		}
		//	先頭が"0"なら取り除く
		i=0;
		while (aplngKeisan.charAt(i)=="0"){
			aplngKeisan = aplngKeisan.slice(1,99)
		}
		//今回入力値
		if (aplngKbn==1){
			if (aplngKeisan=="" && frmMeisai.elements['txtKonNyu' + apintIdx].value!=""){
				aplngKeisan = "0";}
		//使用量
		}else{
			if (aplngKeisan=="" && frmMeisai.elements['txtSiyou' + apintIdx].value!=""){
				aplngKeisan = "0";}
		}
		//	先頭が"."なら0を先頭に加える
		if (aplngKeisan.charAt(0)=="."){
			aplngKeisan = "0" + aplngKeisan;
		}
		//最後が"."なら"."を取り除く
		if (aplngKeisan.charAt(aplngKeisan.length)=="."){
			aplngKeisan = aplngKeisan.slice(1,eval(aplngKeisan.length) - 1);
		}
		for (i=0; i<aplngKeisan.length; i++){
			if ("0123456789.".indexOf(aplngKeisan.charAt(i),0) < 0){
				if (apblnMsg==true){
	//				alert("正しい数値を入力してください");
					//今回入力値
					if (aplngKbn==1){
						frmMeisai.elements['txtKonNyu' + apintIdx].focus();
						frmMeisai.elements['txtKonNyu' + apintIdx].select();
					//使用量
					}else{
						frmMeisai.elements['txtSiyou' + apintIdx].focus();
						frmMeisai.elements['txtSiyou' + apintIdx].select();
					}
				}
				return 'false';
			}
			if (aplngKeisan.charAt(i)=="."){
				xDotChk = xDotChk + 1;
			}
			if (xDotChk==2){
				if (apblnMsg==true){
//					alert("正しい数値を入力してください");
					//今回入力値
					if (aplngKbn==1){
						frmMeisai.elements['txtKonNyu' + apintIdx].focus();
						frmMeisai.elements['txtKonNyu' + apintIdx].select();
					//使用量
					}else{
						frmMeisai.elements['txtSiyou' + apintIdx].focus();
						frmMeisai.elements['txtSiyou' + apintIdx].select();
					}
				}
				return 'false';
			}
		}
		//	桁数チェック
		Seisu = Math.floor(aplngKeisan)
		if (("" + Seisu).length > 7){
			if (apblnMsg==true){
//				alert("規定以上の数値を入力しています");
				//今回入力値
				if (aplngKbn==1){
					frmMeisai.elements['txtKonNyu' + apintIdx].focus();
					frmMeisai.elements['txtKonNyu' + apintIdx].select();
				//使用量
				}else{
					frmMeisai.elements['txtSiyou' + apintIdx].focus();
					frmMeisai.elements['txtSiyou' + apintIdx].select();
				}
			}
			return 'false';
		}
		//	小数桁数チェック
		Syosu = eval(aplngKeisan.length) - eval(("" + Seisu).length) - 1;
		if (Syosu > 3){
			if (apblnMsg==true){
//				alert("正しい数値を入力してください");
				//今回入力値
				if (aplngKbn==1){
					frmMeisai.elements['txtKonNyu' + apintIdx].focus();
					frmMeisai.elements['txtKonNyu' + apintIdx].select();
				//使用量
				}else{
					frmMeisai.elements['txtSiyou' + apintIdx].focus();
					frmMeisai.elements['txtSiyou' + apintIdx].select();
				}
			}
			return 'false';
		}
		if (apblnMinus==true){
		//ﾏｲﾅｽ符号
			if (xFugou=="-"){
				aplngKeisan = xFugou + aplngKeisan;
				if (aplngKeisan=="-0"){
					aplngKeisan=0;
				}
			}
		}
	}
	return aplngKeisan;
}

/* カンマ編集を行う */
function afCanma(xNum)
{	
var xNumeric;
var v_point;
var v_result = "";
var v_offset = 0;
	
	if (xNum < 0){v_offset = 1;}		
	xNumeric = String(xNum);
	v_point = xNumeric.indexOf(".", 0);

	if (v_point >=0){
		v_result = xNumeric.substring(v_point, xNumeric.length);
		v_point = v_point - 1;
	} else {
		v_point = xNumeric.length - 1;
	}
		
	for (var i=v_point; i>=v_offset;){
		for (var j=0; j<3; j++){
			v_result = xNumeric.charAt(i--) + v_result;
			if (i < v_offset){break;}
		}
		if (j == 3){v_result = "," + v_result;}
	}
	if (xNum >= 0){}else{
		v_result = "-" + v_result
	}
	return(v_result);
}

function afUpdateMsg()
{
	if (confirm("更新しますか？")==false){
		return false;
	}else{
		frmMeisai.hidUpFlg.value=2;
	}
	frmMeisai.submit();	
}

//検索実行後のコマンド画面の変更処理(検索データ有り)
function CommandRedrawOK()
{
	parent.fraCommand.imgKensaku.removeAttribute("disabled");
	parent.fraCommand.imgKensaku.src="../images/kensakukaishi.gif";
	parent.fraCommand.imgKoushin.removeAttribute("disabled");
	parent.fraCommand.imgKoushin.src="../images/koushin.gif";
}
//検索実行後のコマンド画面の変更処理(検索データ無し)
function CommandRedrawNone()
{
	parent.fraCommand.imgKensaku.removeAttribute("disabled");
	parent.fraCommand.imgKensaku.src="../images/kensakukaishi.gif";
	parent.fraCommand.imgKoushin.setAttribute("disabled", true);
	parent.fraCommand.imgKoushin.src="../images/koushin_disable.gif";
}

//指定ページへ移動
function MovePage(xNum)
{
	if (ChkKoushin()){
		frmMeisai.hidPageHoukou.value=1;
		frmMeisai.hidUpFlg.value=1;
		frmMeisai.hidRecNum.value=<% = request("selKensu")%> * (xNum - 2);
		frmMeisai.submit();
	}
}
//次(前)ページへ移動
function NextPage(xNum)
{
	if (ChkKoushin()){
		frmMeisai.hidPageHoukou.value=xNum;
		frmMeisai.hidUpFlg.value=1;
		frmMeisai.submit();
	}
}

function ChkKoushin()
{	
	var KonNyu;
	var Siyou;
	var Jisseki;
	var Tanka;
	var idx;
	// 更新時の入力値退避用
	var tai_Jisseki;
	var tai_Siyou;
	var tai_KonNyu;
	var chkErr;

	for (idx=0; idx<=(frmMeisai.hidPageMeisaiSu.value); idx++){
		KonNyu = frmMeisai.elements['txtKonNyu' + idx].value;
		Siyou = frmMeisai.elements['txtSiyou' + idx].value;
		Jisseki = frmMeisai.elements['txtJisseki' + idx].value;
		Tanka = frmMeisai.elements['hidTanka' + idx].value;

		//必須入力チェック：今回入力値か使用量が入力済みで実績が未入力時はアラート ⇒ 単価0時はチェックしない
		if (Tanka!=0 && ((KonNyu!='' || Siyou!='') && Jisseki=='')){
			alert("実績を入力してください");
			frmMeisai.elements['txtJisseki' + idx].focus();
			frmMeisai.elements['txtJisseki' + idx].select();
			return false;
		}
		
		// 入力値を一旦退避してﾁｪｯｸを行う
		tai_KonNyu = frmMeisai.elements['txtKonNyu' + idx].value;
		tai_Siyou  = frmMeisai.elements['txtSiyou' + idx].value;
		tai_Jisseki = frmMeisai.elements['txtJisseki' + idx].value;

		//妥当性・整合性チェック
//		if (frmMeisai.elements['txtKonNyu' + idx].value!=''){
//			frmMeisai.elements['txtKonNyu' + idx].value=cfChgStrToNum(frmMeisai.elements['txtKonNyu' + idx].value)
//			if (csFuncIsNumeric2(frmMeisai.elements['txtKonNyu' + idx],6,3)==false){return false;}}
//		if (frmMeisai.elements['txtSiyou' + idx].value!=''){
//			frmMeisai.elements['txtSiyou' + idx].value=cfChgStrToNum(frmMeisai.elements['txtSiyou' + idx].value)
//			if (csFuncIsNumeric2(frmMeisai.elements['txtSiyou' + idx],6,3)==false){return false;}}
//		if (frmMeisai.elements['txtJisseki' + idx].value!=''){
//			frmMeisai.elements['txtJisseki' + idx].value=cfChgStrToNum(frmMeisai.elements['txtJisseki' + idx].value)
//			if (csFuncIsNumeric2(frmMeisai.elements['txtJisseki' + idx],9,0)==false){return false;}}
		
		// ﾁｪｯｸｴﾗｰ時、更新確認→ｷｬﾝｾﾙ時にｶﾝﾏ編集が外れるのを回避する
		chkErr = true;
		if (frmMeisai.elements['txtKonNyu' + idx].value!=''){
			// ｶﾝﾏ削除
			while(frmMeisai.elements['txtKonNyu' + idx].value.search(",") != -1){
			    frmMeisai.elements['txtKonNyu' + idx].value = frmMeisai.elements['txtKonNyu' + idx].value.replace(",", "");
			}
			if (csFuncIsNumeric2(frmMeisai.elements['txtKonNyu' + idx],6,3)==false){
				chkErr = false;
			}
		}
		if (frmMeisai.elements['txtSiyou' + idx].value!=''){
			// ｶﾝﾏ削除
			while(frmMeisai.elements['txtSiyou' + idx].value.search(",") != -1){
			    frmMeisai.elements['txtSiyou' + idx].value = frmMeisai.elements['txtSiyou' + idx].value.replace(",", "");
			}
			if (csFuncIsNumeric2(frmMeisai.elements['txtSiyou' + idx],6,3)==false){
				chkErr = false;
			}
		}
		if (frmMeisai.elements['txtJisseki' + idx].value!=''){
			// ｶﾝﾏ削除
			while(frmMeisai.elements['txtJisseki' + idx].value.search(",") != -1){
			    frmMeisai.elements['txtJisseki' + idx].value = frmMeisai.elements['txtJisseki' + idx].value.replace(",", "");
			}
			if (csFuncIsNumeric2(frmMeisai.elements['txtJisseki' + idx],9,0)==false){
				chkErr = false;
			}
		}
		// 退避値を元に戻す
		frmMeisai.elements['txtKonNyu' + idx].value = tai_KonNyu;
		frmMeisai.elements['txtSiyou' + idx].value = tai_Siyou;
		frmMeisai.elements['txtJisseki' + idx].value = tai_Jisseki;
		
		if(!chkErr){return false;}
	}
	return true;
}

//-- add sta Rev 11.4.26 by y.ikematsu
function afKingakuBGColorChange(apintIdx)
{
	// 入力値が比較元と異なっている場合、背景色をオレンジ(#ffcc33)に変える
	var aplngKingaku;
	var aplngKingakuSyoki;
	
	aplngKingaku = document.frmMeisai.elements['txtJisseki' + apintIdx].value;
	aplngKingakuSyoki = document.frmMeisai.elements['hidJissekiMoto' + apintIdx].value;
	
	// カンマ削除
	while(aplngKingaku.search(",")!=-1){
		aplngKingaku=aplngKingaku.replace(",", "");
	}
	
	while(aplngKingakuSyoki.search(",")!=-1){
		aplngKingakuSyoki=aplngKingakuSyoki.replace(",", "");
	}

	if(aplngKingaku != aplngKingakuSyoki){
		document.frmMeisai.elements['txtJisseki' + apintIdx].style.backgroundColor = "#ffcc33";
	} else {
		// 比較元と同じ場合は、背景色を戻す
		document.frmMeisai.elements['txtJisseki' + apintIdx].style.backgroundColor = "";
	}
}
//-- add end Rev 11.4.26 by y.ikematsu

-->
</SCRIPT>
<% call cfChgStrToNum %>
</HEAD>

<%
	'メイン
	call Main
	call cfCloseDatabase

Sub Main()
'************************************************************************
'*  関数名　　: sub Main()
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2000/12/01 Ver 001 版数を001とする  by 大谷
'************************************************************************
	Dim xDmy
	Dim xIdx

	'セッションチェック
	if not cfSessionChk then exit sub

	'DB接続
	if Not(cfConnectdatabase) then 
		call asErrorHTML(99)
		exit sub
	end if

    agstrSessionID  = Request("hidSessionID")				'セッションID
	if agstrSessionID = "" then
		agstrSessionID  = Session.SessionID					'セッションID
	end if
    agstrSysDate = Request("hidSysDate")					'作成日付
	if agstrSysDate = "" then
		'システム日付取得
		agstrSysDate = now()								'作成日付
	end if

	agstrUserId   = Session("LogonID")						'ﾕｰｻﾞｰID
	aglngKigyoCd  = Request("hidKigyoCd")					'企業コード

	aglngTenpoCd  = Request("selTenpo")						'店舗コード
	agintKamokuCD = afNoSelectSet(Request("selKamoku"))		'科目コード
	agstrTaishobi = Request("TaishoDay")					'対象日

	agstrDefaultDay = Request("hidDefaultDay")				'初期表示日：月次＝月末／週次＝週末／日次＝当日
	aglngKihonCulcFlg = Request("hidKihonCulcFlg")			'基本額・比率計算加味判定フラグ(月次＝月末／週次＝週末か判定)
	aglngGetuMatuFlg = Request("hidGetuMatuFlg")			'月末判定フラグ(月末日か判定)

    agintKensakuHoukou = Request("hidPageHoukou")			'検索方向
	agintHyojiKensu = request("selKensu")					'1ページの最大表示件数
	aglngRecNum = Request("hidRecNum")						'ページのレコードナンバー

    aglngPageMeisaiSu = Request("hidPageMeisaiSu")			'ページ明細件数
    aglngWorkCnt = Request("hidWorkCnt")					'ワークテーブル明細件数

	agstrWeekFst = Request("hidWeekFst")					'週初曜日
	agstrKessanbi = Request("hidShimebi")					'決算日
	agstrMarumeKbn = Request("hidMarumeKbn")				'丸め区分
	agstrNichijiKbn = Request("hidNichijiKbn")				'日次区分
	agstrGetudoFlg = Request("hidGetudoFlg")				'月度ﾌﾗｸﾞ
	agstrKikanFrom = Request("hidKikanFrom")				'対象期間開始日
	agstrKikanTo = Request("hidKikanTo")					'対象期間終了日
	aglngChikuCd = Request("hidChikuCd")					'地区CD
	aglngUriage = Request("hidUriage")						'純売上
	aglngMonthUriage = Request("hidMonthUriage")			'対象月度の純売上

	aglngZeiritu = Request("hidZeiritu")					'税率

	agstrNissu = Request("hidNissu")						'月度日数
	agstrKeiNissu = Request("hidKeiNissu")					'対象日の経過日数

	apstrWeekFrom = Request("hidWeekFrom")					'週開始
	apstrWeekTo = Request("hidWeekTo")						'週終了
	apstrMonthFrom = Request("hidMonthFrom")				'月開始
	apstrMonthTo = Request("hidMonthTo")					'月終了

	if aglngGetuMatuFlg = 1 then
		select case agstrNichijiKbn		'日次区分
		case "1"	'週次
			xDmy = split(replace(Request("hidWeekNissu")," ",""),",",-1,1)
			for xIdx=0 to ubound(xDmy)
				redim preserve agstrWeekNissu(xIdx)
				agstrWeekNissu(xIdx) = xDmy(xIdx)
			next
			xDmy = split(replace(Request("hidWeekUriage")," ",""),",",-1,1)
			for xIdx=0 to ubound(xDmy)
				redim preserve agstrWeekUriage(xIdx)
				agstrWeekUriage(xIdx) = xDmy(xIdx)
			next
		case "2"	'日次
			xDmy = split(replace(Request("hidNichiUriage")," ","") ,",",-1,1)
			for xIdx=0 to ubound(xDmy)
				redim preserve agstrNichiUriage(xIdx)
				agstrNichiUriage(xIdx) = xDmy(xIdx)
			next
		end select
	end if

	select case Request("hidUpFlg")
	'◆初期表示
	case "0"
		'ワーク作成
		if afCreateWkData = false then exit sub
		'明細表示
		call afGetWk
	'◆ページ移動
	case "1"
		if afWkKoushin then
			call afGetWk
		else
			exit sub
		end if
	'◆更新ボタン
	case "2"
		'マスタにデータ更新
		if afWkKoushin then
			if not (afUpdate()) then exit sub
			'更新終了のHTML表示
			call asMsgHTML(1)
			exit sub
		else
			exit sub
		end if
	end select

end sub
%>

<%
function afCreateWkData()
'************************************************************************
'*  関数名　　: sub afCreateWkData()
'*  版数　　　: 001
'*  機能概要　: データ取得
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2000/12/01 Ver 001 版数を001とする  by 大谷
'*  　　　　　: 2006/03/01 Ver 002 システム改変  by toho大森
'*            : 2011/04/25 Ver 11.4.25 経費入力支援対応 by 池松
'************************************************************************

Dim xMonth
Dim xMonth2
Dim xMonth3
Dim xYoubi 
Dim xFrom
Dim xTo
Dim xIdx
Dim xIdx2
Dim xCnt
Dim xTaishobi
Dim xFromMonth

Dim apvalTempData()
Dim apvalTempData2()
Dim apvalTempData3()
Dim apintRcdCnt
Dim apintRcdCnt2
Dim apintRcdCnt3

Dim apstrCulkWeekFrom
Dim apstrCulkWeekTo


' -- add sta Rev 11.4.25 by y.ikematsu
Dim apstrKisyuF         '期首(FROM)
Dim apstrKisyuT         '期首(TO)
Dim apstrZennenDouF     '前年同月(FROM)
Dim apstrZennenDouT     '前年同月(TO)
Dim xTempDate
Dim xLastYearGetudo     '前年月度
Dim xNendo				'前年年度
' -- add end Rev 11.4.25 by y.ikematsu

	afCreateWkData = false
	
'    'データ取得
'	xStr = "PF_経費実績入力取得 " & aglngKigyoCd & "," & aglngTenpoCd & _
'	           ",'" & agstrTaishobi & "'," & agintKamokuCD
'
'	'検索データの取得
'	agintResultFlg = cfMkArraySearchData(xStr,agintRcdCnt,agvalTempData,true)
'	
'	select case agintResultFlg
'	'データ無し処理
'	case SQL_DATA_NONE
'		call asMsgHTML(2)
'	'他ユーザからのデータ削除時の処理
'	case SQL_DATA_DEL
'		call asMsgHTML(3)
'	case SQL_NG
'		call asMsgHTML(4)
'	'HTML文作成
'	case else
'		call asEditHTML
'		afCreateWkData = true
'	end select

    '損益基本設定データ取得
	xStr = "SELECT M_企業.企業CD,M_企業.週初曜日,M_企業.決算日, "
	xStr = xStr & "ISNULL(M_損益基本.丸め区分,0),ISNULL(M_損益基本.日次区分,0), "
	xStr = xStr & "M_企業.月度ﾌﾗｸﾞ, "
	xStr = xStr & "M_企業.締日,M_企業.決算月,M_企業.年度ﾌﾗｸﾞ "
	xStr = xStr & "FROM M_企業 "
	xStr = xStr & "LEFT JOIN M_損益基本 "
	xStr = xStr & "ON M_企業.企業CD = M_損益基本.企業CD "
	xStr = xStr & "WHERE M_企業.企業CD = " & aglngKigyoCd & " "

	'検索データの取得
	agintResultFlg = cfMkArraySearchData(xStr,apintRcdCnt,apvalTempData,false)
	select case agintResultFlg
	'データ無し処理
	case SQL_DATA_NONE
		call asMsgHTML(2)
		exit function
	'他ユーザからのデータ削除時の処理
	case SQL_DATA_DEL
		call asMsgHTML(3)
		exit function
	case SQL_NG
		Call csOutputLogTxt(Err.Number, "afCreateWkData(): " & Err.Description & " : " & xStr, "Error", SESSION("PROCID"))
		call asMsgHTML(4)
		exit function
	end select

	agstrWeekFst = apvalTempData(1,0)		'週初曜日
	agstrKessanbi = apvalTempData(2,0)		'決算日
	agstrMarumeKbn = apvalTempData(3,0)		'丸め区分
	agstrNichijiKbn = apvalTempData(4,0)	'日次区分
	agstrGetudoFlg = apvalTempData(5,0)		'月度ﾌﾗｸﾞ
	agstrSimebi = apvalTempData(6,0)        '締日
	agstrKessanDuki = apvalTempData(7,0)    '決算月
	agstrNendoFlg = apvalTempData(8,0)		'年度ﾌﾗｸﾞ
	

	'月度の取得
	call csGetGetudo(agstrTaishobi,agstrKessanbi,agstrGetudoFlg,apstrMonth)
	'月度開始日・終了日の取得
	call csGetGetudoDate(apstrMonth,agstrKessanbi,agstrGetudoFlg,apstrMonthFrom,apstrMonthTo)

	'週開始日・終了日の算出
    xYoubi = CInt(weekday(cdate(agstrTaishobi)))	'対象日の曜日を取得
	xFrom=cint(agstrWeekFst)-cint(xYoubi)	'開始日＝週初曜日－対象曜日
	xTo=xFrom+6					'終了日＝開始日＋6日
	apstrWeekFrom=dateadd("d",xFrom,agstrTaishobi)
	apstrWeekFrom=cfFormatDate(Year(apstrWeekFrom),Month(apstrWeekFrom),Day(apstrWeekFrom))
	apstrWeekTo=dateadd("d",xTo,agstrTaishobi)
	apstrWeekTo=cfFormatDate(Year(apstrWeekTo),Month(apstrWeekTo),Day(apstrWeekTo))

	'対象日が月末日ないし週末日か判定：基本額と比率を計算に加味するか否か
	select case agstrNichijiKbn		'日次区分
	case "0"		'月次
		if agstrTaishobi = apstrMonthTo then
			aglngKihonCulcFlg = 1
		else
			aglngKihonCulcFlg = 0
		end if
	case "1"		'週次
		if agstrTaishobi = apstrMonthTo or agstrTaishobi = apstrWeekTo then
			aglngKihonCulcFlg = 1
		else
			aglngKihonCulcFlg = 0
		end if
	case else		'日次：必ず加味する
		aglngKihonCulcFlg = 1
	end select

	'対象日が月末日か判定：自動計算の差額計算の判断基準
	if agstrTaishobi = apstrMonthTo then
		aglngGetuMatuFlg = 1

		'日次売上実績データ取得：対象月度の1ヶ月分
		xStr = "SELECT SUM(純売上) "
		xStr = xStr & "FROM A_日別売上F "
		xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd & " "
		xStr = xStr & "AND   店舗CD = " & aglngTenpoCd & " "
		xStr = xStr & "AND   売上日 BETWEEN '" & apstrMonthFrom & "' AND '" & apstrMonthTo & "' "

		'検索データの取得
		agintResultFlg = cfMkArraySearchData(xStr,apintRcdCnt,apvalTempData,false)
	
		select case agintResultFlg
		'データ無し処理
		case SQL_DATA_NONE
			call asMsgHTML(2)
		'他ユーザからのデータ削除時の処理
		case SQL_DATA_DEL
			call asMsgHTML(3)
		case SQL_NG
			Call csOutputLogTxt(Err.Number, "afCreateWkData(): " & Err.Description & " : " & xStr, "Error", SESSION("PROCID"))
			call asMsgHTML(4)
			exit function
		end select

		aglngMonthUriage = apvalTempData(0,0)		'月度の純売上
		if isnull(aglngMonthUriage) or aglngMonthUriage = "" then aglngMonthUriage = "0"

	else
		aglngGetuMatuFlg = 0
		aglngMonthUriage = ""
	end if

	'対象月度の日数算出
	agstrNissu = datediff("d",apstrMonthFrom,apstrMonthTo) + 1

	'対象期間の判定
	select case agstrNichijiKbn		'日次区分
	case "0"	'月次
		agstrKikanFrom=apstrMonthFrom
		agstrKikanTo=apstrMonthTo
		'対象日の経過日数算出
		agstrKeiNissu = datediff("d",apstrMonthFrom,agstrTaishobi) + 1
	case "1"	'週次
		'対象日の経過日数算出
		'月度の取得：週開始日と週終了日
		call csGetGetudo(apstrWeekFrom,agstrKessanbi,agstrGetudoFlg,xMonth)
		call csGetGetudo(apstrWeekTo,agstrKessanbi,agstrGetudoFlg,xMonth2)

		'月度が違うか比較：一週間が丸々対象月度か判断
		if xMonth < xMonth2 and xMonth2 = apstrMonth then
			'週開始日に1日ずつ加算して週終了日と月を比較
			for xIdx=1 to 6
				agstrKikanFrom=dateadd("d",xIdx,apstrWeekFrom)
				agstrKikanFrom=cfFormatDate(Year(agstrKikanFrom),Month(agstrKikanFrom),Day(agstrKikanFrom))
				'月度の取得：週開始日と週終了日
				call csGetGetudo(agstrKikanFrom,agstrKessanbi,agstrGetudoFlg,xMonth3)
				if xMonth3 = xMonth2 then
					exit for
				end if
			next
			agstrKikanFrom=dateadd("d",xIdx,apstrWeekFrom)
			agstrKikanFrom=cfFormatDate(Year(agstrKikanFrom),Month(agstrKikanFrom),Day(agstrKikanFrom))
			agstrKikanTo=apstrWeekTo
			agstrKeiNissu = datediff("d",agstrKikanFrom,agstrKikanTo) + 1
		elseif xMonth < xMonth2 and xMonth = apstrMonth then
			'週終了日に1日ずつ減算して週開始日と月を比較
			for xIdx=1 to 6
				agstrKikanTo=dateadd("d",-1 * xIdx,apstrWeekTo)
				agstrKikanTo=cfFormatDate(Year(agstrKikanTo),Month(agstrKikanTo),Day(agstrKikanTo))
				'月度の取得：週開始日と週終了日
				call csGetGetudo(agstrKikanTo,agstrKessanbi,agstrGetudoFlg,xMonth3)
				if xMonth = xMonth3 then
					exit for
				end if
			next
			agstrKikanFrom=apstrWeekFrom
			agstrKikanTo=dateadd("d",-1 * xIdx,apstrWeekTo)
			agstrKikanTo=cfFormatDate(Year(agstrKikanTo),Month(agstrKikanTo),Day(agstrKikanTo))
			agstrKeiNissu = datediff("d",agstrKikanFrom,agstrKikanTo) + 1
		else
			agstrKikanFrom=apstrWeekFrom
			agstrKikanTo=apstrWeekTo
			agstrKeiNissu = datediff("d",agstrKikanFrom,agstrTaishobi) + 1
		end if


		'対象日が月末日か判定：自動計算の差額計算の判断基準＝週次の場合の対象月度全週の日数・売上算出
		if agstrTaishobi = apstrMonthTo then
			xCnt = 0	'初期化
			'月度の取得：月初日
			call csGetGetudo(apstrMonthFrom,agstrKessanbi,agstrGetudoFlg,xFromMonth)

			for xIdx=0 to 35 step 7		'6週分ループ
				'月初日の週開始日・終了日の算出
				xTaishobi = dateadd("d",xIdx,apstrMonthFrom)
				xTaishobi = cfFormatDate(Year(xTaishobi),Month(xTaishobi),Day(xTaishobi))

				xYoubi = CInt(weekday(cdate(xTaishobi)))	'月初日の曜日を取得
				xFrom=agstrWeekFst-xYoubi	'開始日＝週初曜日－対象曜日
				xTo=xFrom+6					'終了日＝開始日＋6日
				apstrWeekFrom=dateadd("d",xFrom,xTaishobi)
				apstrWeekFrom=cfFormatDate(Year(apstrWeekFrom),Month(apstrWeekFrom),Day(apstrWeekFrom))
				apstrWeekTo=dateadd("d",xTo,xTaishobi)
				apstrWeekTo=cfFormatDate(Year(apstrWeekTo),Month(apstrWeekTo),Day(apstrWeekTo))

				'経過日数算出
				'月度の取得：週開始日と週終了日
				call csGetGetudo(apstrWeekFrom,agstrKessanbi,agstrGetudoFlg,xMonth)
				call csGetGetudo(apstrWeekTo,agstrKessanbi,agstrGetudoFlg,xMonth2)

				'月度が違うか比較：週開始日と月初日の月度が異なれば対象月度外なのでループを抜ける
				if xCnt > 0 and xMonth <> xFromMonth then exit for

				'月度が違うか比較：一週間が丸々対象月度か判断
				if xMonth <> xMonth2 then
					if xCnt = 0 then	'第一週目の場合
						'週開始日に1日ずつ加算して週終了日と月を比較
						for xIdx2=1 to 6
							apstrCulkWeekFrom=dateadd("d",xIdx2,apstrWeekFrom)
							apstrCulkWeekFrom=cfFormatDate(Year(apstrCulkWeekFrom),Month(apstrCulkWeekFrom),Day(apstrCulkWeekFrom))
							'月度の取得：週開始日と週終了日
							call csGetGetudo(apstrCulkWeekFrom,agstrKessanbi,agstrGetudoFlg,xMonth3)
							if xMonth3 = xMonth2 then
								exit for
							end if
						next
						apstrCulkWeekFrom=dateadd("d",xIdx2,apstrWeekFrom)
						apstrCulkWeekFrom=cfFormatDate(Year(apstrCulkWeekFrom),Month(apstrCulkWeekFrom),Day(apstrCulkWeekFrom))
						apstrCulkWeekTo=apstrWeekTo
						redim preserve agstrWeekNissu(xCnt)
						agstrWeekNissu(xCnt) = datediff("d",apstrCulkWeekFrom,apstrCulkWeekTo) + 1
					else				'第二週目以降の場合
						'週終了日に1日ずつ減算して週開始日と月を比較
						for xIdx2=1 to 6
							apstrCulkWeekTo=dateadd("d",-1 * xIdx2,apstrWeekTo)
							apstrCulkWeekTo=cfFormatDate(Year(apstrCulkWeekTo),Month(apstrCulkWeekTo),Day(apstrCulkWeekTo))
							'月度の取得：週開始日と週終了日
							call csGetGetudo(apstrCulkWeekTo,agstrKessanbi,agstrGetudoFlg,xMonth3)
							if xMonth = xMonth3 then
								exit for
							end if
						next
						apstrCulkWeekFrom=apstrWeekFrom
						apstrCulkWeekTo=dateadd("d",-1 * xIdx2,apstrWeekTo)
						apstrCulkWeekTo=cfFormatDate(Year(apstrCulkWeekTo),Month(apstrCulkWeekTo),Day(apstrCulkWeekTo))
						redim preserve agstrWeekNissu(xCnt)
						agstrWeekNissu(xCnt) = datediff("d",apstrCulkWeekFrom,apstrCulkWeekTo) + 1
					end if
				else
					apstrCulkWeekFrom=apstrWeekFrom
					apstrCulkWeekTo=apstrWeekTo
					redim preserve agstrWeekNissu(xCnt)
					agstrWeekNissu(xCnt) = datediff("d",apstrCulkWeekFrom,apstrCulkWeekTo) + 1
				end if

				'日次売上実績データ取得
				xStr = "SELECT SUM(純売上) "
				xStr = xStr & "FROM A_日別売上F "
				xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd & " "
				xStr = xStr & "AND   店舗CD = " & aglngTenpoCd & " "
				xStr = xStr & "AND   売上日 BETWEEN '" & apstrCulkWeekFrom & "' AND '" & apstrCulkWeekTo & "' "

				'検索データの取得
				agintResultFlg = cfMkArraySearchData(xStr,apintRcdCnt3,apvalTempData3,false)
	
				select case agintResultFlg
				'データ無し処理
				case SQL_DATA_NONE
					call asMsgHTML(2)
				'他ユーザからのデータ削除時の処理
				case SQL_DATA_DEL
					call asMsgHTML(3)
				case SQL_NG
					Call csOutputLogTxt(Err.Number, "afCreateWkData(): " & Err.Description & " : " & xStr, "Error", SESSION("PROCID"))
					call asMsgHTML(4)
					exit function
				end select

				redim preserve agstrWeekUriage(xCnt)
				agstrWeekUriage(xCnt) = apvalTempData3(0,0)		'純売上
				if isnull(agstrWeekUriage(xCnt)) or agstrWeekUriage(xCnt) = "" then agstrWeekUriage(xCnt) = "0"

				xCnt = xCnt + 1		'インクリメント
				if apstrWeekTo>=apstrMonthTo then exit for
			next
		end if
	case "2"	'日次
		'対象日が月末日か判定：自動計算の差額計算の判断基準＝週次の場合の対象月度全週の日数・売上算出
		if agstrTaishobi = apstrMonthTo then
			for xIdx=0 to agstrNissu - 1	'1ヶ月分ループ
				'月初日から1日単位でカウントアップ
				xTaishobi = dateadd("d",xIdx,apstrMonthFrom)

				'日次売上実績データ取得
				xStr = "SELECT SUM(純売上) "
				xStr = xStr & "FROM A_日別売上F "
				xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd & " "
				xStr = xStr & "AND   店舗CD = " & aglngTenpoCd & " "
				xStr = xStr & "AND   売上日 = '" & xTaishobi & "' "

				'検索データの取得
				agintResultFlg = cfMkArraySearchData(xStr,apintRcdCnt3,apvalTempData3,false)
	
				select case agintResultFlg
				'データ無し処理
				case SQL_DATA_NONE
					call asMsgHTML(2)
				'他ユーザからのデータ削除時の処理
				case SQL_DATA_DEL
					call asMsgHTML(3)
				case SQL_NG
					Call csOutputLogTxt(Err.Number, "afCreateWkData(): " & Err.Description & " : " & xStr, "Error", SESSION("PROCID"))
					call asMsgHTML(4)
					exit function
				end select

				redim preserve agstrNichiUriage(xIdx)
				agstrNichiUriage(xIdx) = apvalTempData3(0,0)		'純売上
				if isnull(agstrNichiUriage(xIdx)) or agstrNichiUriage(xIdx) = "" then agstrNichiUriage(xIdx) = "0"

			next
		end if

		agstrKikanFrom=agstrTaishobi
		agstrKikanTo=agstrTaishobi
		'対象日の経過日数算出
		agstrKeiNissu = datediff("d",agstrTaishobi,agstrTaishobi) + 1
	end select

    '日次売上実績データ取得
	xStr = "SELECT SUM(純売上) "
	xStr = xStr & "FROM A_日別売上F "
	xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd & " "
	xStr = xStr & "AND   店舗CD = " & aglngTenpoCd & " "
	xStr = xStr & "AND   売上日 BETWEEN '" & agstrKikanFrom & "' AND '" & agstrKikanTo & "' "

	'検索データの取得
	agintResultFlg = cfMkArraySearchData(xStr,apintRcdCnt2,apvalTempData2,false)
	
	select case agintResultFlg
	'データ無し処理
	case SQL_DATA_NONE
		call asMsgHTML(2)
	'他ユーザからのデータ削除時の処理
	case SQL_DATA_DEL
		call asMsgHTML(3)
	case SQL_NG
		Call csOutputLogTxt(Err.Number, "afCreateWkData(): " & Err.Description & " : " & xStr, "Error", SESSION("PROCID"))
		call asMsgHTML(4)
		exit function
	end select

	aglngUriage = apvalTempData2(0,0)		'純売上
	if isnull(aglngUriage) or aglngUriage = "" then aglngUriage = "0"

    '税率取得
	xStr = "SELECT 新消費税率,新消費税開始日,旧消費税率,旧消費税開始日 "
	xStr = xStr & "FROM M_ｺﾝﾄﾛｰﾙ "
	xStr = xStr & "WHERE ID = 1 "

	'検索データの取得
	agintResultFlg = cfMkArraySearchData(xStr,apintRcdCnt2,apvalTempData2,false)
	
	select case agintResultFlg
	'データ無し処理
	case SQL_DATA_NONE
		call asMsgHTML(2)
	'他ユーザからのデータ削除時の処理
	case SQL_DATA_DEL
		call asMsgHTML(3)
	case SQL_NG
		Call csOutputLogTxt(Err.Number, "afCreateWkData(): " & Err.Description & " : " & xStr, "Error", SESSION("PROCID"))
		call asMsgHTML(4)
		exit function
	end select

	aglngZeiritu = ""
    '税率新旧判断
	if agstrTaishobi >= apvalTempData2(3,0) then		'旧開始日以降
		if agstrTaishobi < apvalTempData2(1,0) then		'新開始日以前
			aglngZeiritu = 100 + ccur(apvalTempData2(2,0))	'旧税率
		else
			aglngZeiritu = 100 + ccur(apvalTempData2(0,0))	'新税率
		end if
	end if
	if isnull(aglngZeiritu) or aglngZeiritu = "" then aglngZeiritu = "100"

    '地区データ取得
	xStr = "SELECT 地区CD FROM M_店舗 "
	xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd & " "
	xStr = xStr & "AND   店舗CD = " & aglngTenpoCd & " "

	'検索データの取得
	agintResultFlg = cfMkArraySearchData(xStr,apintRcdCnt,apvalTempData,false)
	select case agintResultFlg
	'データ無し処理
	case SQL_DATA_NONE
		call asMsgHTML(2)
		exit function
	'他ユーザからのデータ削除時の処理
	case SQL_DATA_DEL
		call asMsgHTML(3)
		exit function
	case SQL_NG
		Call csOutputLogTxt(Err.Number, "afCreateWkData(): " & Err.Description & " : " & xStr, "Error", SESSION("PROCID"))
		call asMsgHTML(4)
		exit function
	end select

	aglngChikuCd = apvalTempData(0,0)		'地区CD

' -- add sta Rev 11.4.25 by y.ikematsu
	xTempDate = cdate(agstrTaishobi)
	
	'現在の月度を取得
	call csGetGetudo(xTempDate,agstrKessanbi,agstrGetudoFlg,xLastYearGetudo)
	
	'現在の月度-1で前年月度を算出
	if Len(Month(xLastYearGetudo)) then
		xLastYearGetudo = Year(xLastYearGetudo) - 1 & "/0" & Month(xLastYearGetudo)
	else
		xLastYearGetudo = Year(xLastYearGetudo) - 1 & "/" & Month(xLastYearGetudo)
	end if
	
	'前年年度の取得
	xNendo = cfGetTaisyoNendo(xLastYearGetudo,agstrKessanDuki,agstrKessanbi,agstrNendoFlg,agstrGetudoFlg)
	
	'前年の期首日と期末日を求める
	call csChangeNendo(xNendo,agstrKessanDuki,agstrKessanbi,agstrNendoFlg,agstrGetudoFlg,apstrKisyuF,apstrKisyuT)
	
	'前年同月の月初～月末を求める
	call csGetGetudoDate(xLastYearGetudo,agstrSimebi,agstrGetudoFlg,apstrZennenDouF,apstrZennenDouT)
' -- add end Rev 11.4.25 by y.ikematsu
	
    '科目データ取得
	xStr = "INSERT INTO WF_経費実績入力 ( "
	xStr = xStr & "SESSIONID,作成日時, "
	xStr = xStr & "企業CD,店舗CD,年月日,科目CD,科目名称,補助科目CD,補助科目名称, "
	xStr = xStr & "変更日,基本額,単価,単価単位,比率,税区分,単位名称, "
' -- upd sta Rev 11.4.25 by y.ikematsu
	'xStr = xStr & "使用量,実績金額,前回入力値,前回入力年月日,今回入力値, "
	xStr = xStr & "使用量,実績金額,前年同月,過去１２ヶ月,前回入力値,前回入力年月日,今回入力値, "
' -- upd end Rev 11.4.25 by y.ikematsu
	xStr = xStr & "週実績金額,月実績金額,科目実績更新日付,今回入力値元,実績金額元,週実績金額元,月実績金額元) "
	xStr = xStr & "SELECT DISTINCT '" & agstrSessionID & "', "
	xStr = xStr & "'" & agstrSysDate & "', "
	xStr = xStr & "M_科目.企業CD," & aglngTenpoCd & ",'" & agstrTaishobi & "',M_科目.科目CD,M_科目.科目名称, "
	xStr = xStr & "ISNULL(M_補助科目.補助科目CD,0),M_補助科目.補助科目名称, "

	xStr = xStr & "ISNULL(ISNULL(ISNULL(M_経費支援店舗.変更日,M_経費支援地区.変更日),M_経費支援企業.変更日),''), "
	xStr = xStr & "ISNULL(CASE WHEN ISNULL(ISNULL(ISNULL(M_経費支援店舗.変更日,M_経費支援地区.変更日),M_経費支援企業.変更日),'') <= '" & agstrTaishobi & "' "
	xStr = xStr & "     THEN ISNULL(ISNULL(ISNULL(M_経費支援店舗.新基本額,M_経費支援地区.新基本額),M_経費支援企業.新基本額),0) "
	xStr = xStr & "     ELSE ISNULL(ISNULL(ISNULL(M_経費支援店舗.旧基本額,M_経費支援地区.旧基本額),M_経費支援企業.旧基本額),0) END,0), "
	xStr = xStr & "ISNULL(CASE WHEN ISNULL(ISNULL(ISNULL(M_経費支援店舗.変更日,M_経費支援地区.変更日),M_経費支援企業.変更日),'') <= '" & agstrTaishobi & "' "
	xStr = xStr & "     THEN ISNULL(ISNULL(ISNULL(M_経費支援店舗.新単価,M_経費支援地区.新単価),M_経費支援企業.新単価),0) "
	xStr = xStr & "     ELSE ISNULL(ISNULL(ISNULL(M_経費支援店舗.旧単価,M_経費支援地区.旧単価),M_経費支援企業.旧単価),0) END,0), "
	xStr = xStr & "ISNULL(CASE WHEN ISNULL(ISNULL(ISNULL(M_経費支援店舗.変更日,M_経費支援地区.変更日),M_経費支援企業.変更日),'') <= '" & agstrTaishobi & "' "
	xStr = xStr & "     THEN ISNULL(ISNULL(ISNULL(M_経費支援店舗.新単価単位,M_経費支援地区.新単価単位),M_経費支援企業.新単価単位),NULL) "
	xStr = xStr & "     ELSE ISNULL(ISNULL(ISNULL(M_経費支援店舗.旧単価単位,M_経費支援地区.旧単価単位),M_経費支援企業.旧単価単位),NULL) END,NULL), "
	xStr = xStr & "ISNULL(CASE WHEN ISNULL(ISNULL(ISNULL(M_経費支援店舗.変更日,M_経費支援地区.変更日),M_経費支援企業.変更日),'') <= '" & agstrTaishobi & "' "
	xStr = xStr & "     THEN ISNULL(ISNULL(ISNULL(M_経費支援店舗.新比率,M_経費支援地区.新比率),M_経費支援企業.新比率),0) "
	xStr = xStr & "     ELSE ISNULL(ISNULL(ISNULL(M_経費支援店舗.旧比率,M_経費支援地区.旧比率),M_経費支援企業.旧比率),0) END,0), "
	xStr = xStr & "ISNULL(CASE WHEN ISNULL(ISNULL(ISNULL(M_経費支援店舗.変更日,M_経費支援地区.変更日),M_経費支援企業.変更日),'') <= '" & agstrTaishobi & "' "
	xStr = xStr & "     THEN ISNULL(ISNULL(ISNULL(M_経費支援店舗.新税区分,M_経費支援地区.新税区分),M_経費支援企業.新税区分),0) "
	xStr = xStr & "     ELSE ISNULL(ISNULL(ISNULL(M_経費支援店舗.旧税区分,M_経費支援地区.旧税区分),M_経費支援企業.旧税区分),0) END,0), "
	xStr = xStr & "M_単位.単位名称,F_経費実績F.使用量, "
'	xStr = xStr & "F_経費実績F.実績金額,F_科目入力実績F.前回入力値, "
'	xStr = xStr & "F_科目入力実績F.前回入力年月日,NULL, "
	
' -- upd sta Rev 11.4.25 by y.ikematsu
	'xStr = xStr & "F_経費実績F.実績金額, "
	
	'実績金額
	xStr = xStr & " CASE WHEN "
	xStr = xStr & " F_経費実績F.実績金額 IS NULL "
	xStr = xStr & " THEN "
	'実績金額･･･入力支援ﾊﾟﾀｰﾝ=3(前年同月)
	xStr = xStr & " CASE WHEN "
	xStr = xStr & "  ISNULL(ISNULL(ISNULL(M_経費支援店舗.初期表示対象, M_経費支援地区.初期表示対象), M_経費支援企業.初期表示対象), 0) = 2 "
	xStr = xStr & "  THEN "
	xStr = xStr & "  CASE WHEN "
	xStr = xStr & "   ISNULL(ISNULL(ISNULL(M_経費支援店舗.入力支援ﾊﾟﾀｰﾝ, M_経費支援地区.入力支援ﾊﾟﾀｰﾝ), M_経費支援企業.入力支援ﾊﾟﾀｰﾝ), 0) = 3 AND "
	xStr = xStr & "   ISNULL(ISNULL(ISNULL(M_経費支援店舗.初期表示条件, M_経費支援地区.初期表示条件), M_経費支援企業.初期表示条件), 0)  = 1 "
	xStr = xStr & "  THEN WK_前年同月平均.実績金額 "
	xStr = xStr & "  WHEN "
	xStr = xStr & "   ISNULL(ISNULL(ISNULL(M_経費支援店舗.入力支援ﾊﾟﾀｰﾝ, M_経費支援地区.入力支援ﾊﾟﾀｰﾝ), M_経費支援企業.入力支援ﾊﾟﾀｰﾝ), 0) = 3 AND "
	xStr = xStr & "   ISNULL(ISNULL(ISNULL(M_経費支援店舗.初期表示条件, M_経費支援地区.初期表示条件), M_経費支援企業.初期表示条件), 0)  = 2 "
	xStr = xStr & "  THEN "
	
	'入力対象日が月末か否かで設定する値を変える
	if aglngGetuMatuFlg = 1 then
		'入力対象日が月末 
		xStr = xStr & " WK_前年同月月末.実績金額 "
	else
		'入力対象日が月末でない
		xStr = xStr & " NULL "
	end if
	
	xStr = xStr & "  WHEN "
	'実績金額･･･入力支援ﾊﾟﾀｰﾝ=4(過去12ヶ月)
	xStr = xStr & "   ISNULL(ISNULL(ISNULL(M_経費支援店舗.入力支援ﾊﾟﾀｰﾝ, M_経費支援地区.入力支援ﾊﾟﾀｰﾝ), M_経費支援企業.入力支援ﾊﾟﾀｰﾝ), 0) = 4 AND "
	xStr = xStr & "   ISNULL(ISNULL(ISNULL(M_経費支援店舗.初期表示条件, M_経費支援地区.初期表示条件), M_経費支援企業.初期表示条件), 0)  = 1 "
	xStr = xStr & "   THEN "
	xStr = xStr & "		CASE WHEN WK_データ存在月数.データ存在月数 = 0 or WK_データ存在月数.データ存在月数 IS NULL " 
	xStr = xStr & "		THEN WK_過去12ヶ月合計.過去12ヶ月合計 "
	xStr = xStr & "		ELSE ROUND(WK_過去12ヶ月合計.過去12ヶ月合計 / WK_データ存在月数.データ存在月数, 0) "
	xStr = xStr & "		END "
	xStr = xStr & "  WHEN "
	xStr = xStr & "   ISNULL(ISNULL(ISNULL(M_経費支援店舗.入力支援ﾊﾟﾀｰﾝ, M_経費支援地区.入力支援ﾊﾟﾀｰﾝ), M_経費支援企業.入力支援ﾊﾟﾀｰﾝ), 0) = 4 AND "
	xStr = xStr & "   ISNULL(ISNULL(ISNULL(M_経費支援店舗.初期表示条件, M_経費支援地区.初期表示条件), M_経費支援企業.初期表示条件), 0)  = 2 "
	xStr = xStr & "  THEN "
	
	'入力対象日が月末か否かで設定する値を変える
	if aglngGetuMatuFlg = 1 then
		'入力対象日が月末 
		xStr = xStr & "		CASE WHEN WK_データ存在月数.データ存在月数 = 0 or WK_データ存在月数.データ存在月数 IS NULL " 
		xStr = xStr & "		THEN WK_過去12ヶ月合計.過去12ヶ月合計 "
		xStr = xStr & "		ELSE ROUND(WK_過去12ヶ月合計.過去12ヶ月合計 / WK_データ存在月数.データ存在月数, 0) "
		xStr = xStr & "		END "
	else
		'入力対象日が月末でない
		xStr = xStr & " NULL "
	end if

	xStr = xStr & "  ELSE NULL "
	xStr = xStr & "  END "
	xStr = xStr & "  ELSE NULL "
	xStr = xStr & "  END "
	xStr = xStr & " ELSE "
	xStr = xStr & " F_経費実績F.実績金額 "
	xStr = xStr & " END, "
	
	'前年同月(支援ﾊﾟﾀｰﾝが"3"の場合のみ表示する)
	xStr = xStr & " CASE WHEN "
	xStr = xStr & " ISNULL(ISNULL(ISNULL(M_経費支援店舗.入力支援ﾊﾟﾀｰﾝ, M_経費支援地区.入力支援ﾊﾟﾀｰﾝ), M_経費支援企業.入力支援ﾊﾟﾀｰﾝ), 0) = 3 THEN "
	xStr = xStr & "		CASE WHEN ISNULL(ISNULL(ISNULL(M_経費支援店舗.初期表示条件, M_経費支援地区.初期表示条件), M_経費支援企業.初期表示条件), 0) = 1 "
	xStr = xStr & "		THEN ISNULL(WK_前年同月平均.実績金額, 0) "
	xStr = xStr & "		WHEN ISNULL(ISNULL(ISNULL(M_経費支援店舗.初期表示条件, M_経費支援地区.初期表示条件), M_経費支援企業.初期表示条件), 0) = 2 "
	
	if aglngGetuMatuFlg = 1 then
		'入力対象日が月末 
		xStr = xStr & " THEN ISNULL(WK_前年同月月末.実績金額, 0) "
	else
		'入力対象日が月末でない
		xStr = xStr & " THEN 0 "
	end if
	
	xStr = xStr & "		ELSE 0 "
	xStr = xStr & "		END "	
	xStr = xStr & " ELSE 0 "
	xStr = xStr & " END, "

	'過去12ヶ月平均
	xStr = xStr & " CASE WHEN WK_データ存在月数.データ存在月数 = 0 or WK_データ存在月数.データ存在月数 IS NULL " 
	xStr = xStr & " THEN 0 "
	xStr = xStr & " ELSE ROUND(WK_過去12ヶ月合計.過去12ヶ月合計 / WK_データ存在月数.データ存在月数, 0) "
	xStr = xStr & " END, "
	
	xStr = xStr & "WK_前回科目実績.前回入力値, "
' -- upd end Rev 11.4.25 by y.ikematsu

	xStr = xStr & "WK_前回科目実績.前回入力年月日,F_科目入力実績F.今回入力値, "
	xStr = xStr & "ISNULL(WK_週実績.実績金額,0),ISNULL(WK_月実績.実績金額,0), "
	xStr = xStr & "LEFT(F_科目入力実績F.更新日付,10),F_科目入力実績F.今回入力値,F_経費実績F.実績金額, "	
	
	xStr = xStr & "ISNULL(WK_週実績.実績金額,0),ISNULL(WK_月実績.実績金額,0) "
	
	xStr = xStr & "FROM M_科目 "
	xStr = xStr & " LEFT JOIN ( "
	xStr = xStr & "  SELECT 企業CD,科目CD,補助科目CD,補助科目名称 FROM M_補助科目 "
	xStr = xStr & "  WHERE 企業CD = " & aglngKigyoCd & " "
	xStr = xStr & "  UNION "
	xStr = xStr & "  SELECT 企業CD,科目CD,0 AS 補助科目CD,'' AS 補助科目名称 FROM M_科目 "
	xStr = xStr & "  WHERE 企業CD = " & aglngKigyoCd & " "
	xStr = xStr & "  AND   経費区分 = 1 "
	xStr = xStr & "  AND   集計区分 = 0 ) AS M_補助科目"
	xStr = xStr & "  ON  M_科目.企業CD = M_補助科目.企業CD "
	xStr = xStr & "  AND M_科目.科目CD = M_補助科目.科目CD "
	'企業分設定
	xStr = xStr & " LEFT JOIN ( "
	xStr = xStr & "  SELECT * FROM M_経費実績入力支援 "
	xStr = xStr & "  WHERE 企業CD = " & aglngKigyoCd & " "
	xStr = xStr & "  AND   地区CD = 0 "
	xStr = xStr & "  AND   店舗CD = 0 "
	xStr = xStr & "           ) AS M_経費支援企業 "
	xStr = xStr & "  ON  M_科目.企業CD = M_経費支援企業.企業CD "
	xStr = xStr & "  AND M_科目.科目CD = M_経費支援企業.科目CD "
	xStr = xStr & "  AND M_経費支援企業.補助科目CD = ISNULL(M_補助科目.補助科目CD,0) "
	'地区分設定
	xStr = xStr & " LEFT JOIN ( "
	xStr = xStr & "  SELECT * FROM M_経費実績入力支援 "
	xStr = xStr & "  WHERE 企業CD = " & aglngKigyoCd & " "
	xStr = xStr & "  AND   地区CD = " & aglngChikuCd & " "
	xStr = xStr & "  AND   店舗CD = 0 "
	xStr = xStr & "           ) AS M_経費支援地区 "
	xStr = xStr & "  ON  M_科目.企業CD = M_経費支援地区.企業CD "
	xStr = xStr & "  AND M_科目.科目CD = M_経費支援地区.科目CD "
	xStr = xStr & "  AND M_経費支援地区.補助科目CD = ISNULL(M_補助科目.補助科目CD,0) "
	'店舗分設定
	xStr = xStr & " LEFT JOIN ( "
	xStr = xStr & "  SELECT * FROM M_経費実績入力支援 "
	xStr = xStr & "  WHERE 企業CD = " & aglngKigyoCd & " "
	xStr = xStr & "  AND   地区CD = 0 "
	xStr = xStr & "  AND   店舗CD = " & aglngTenpoCd & " "
	xStr = xStr & "           ) AS M_経費支援店舗 "
	xStr = xStr & "  ON  M_科目.企業CD = M_経費支援店舗.企業CD "
	xStr = xStr & "  AND M_科目.科目CD = M_経費支援店舗.科目CD "
	xStr = xStr & "  AND M_経費支援店舗.補助科目CD = ISNULL(M_補助科目.補助科目CD,0) "
	xStr = xStr & " LEFT JOIN M_単位 "
	xStr = xStr & "  ON CASE WHEN ISNULL(ISNULL(ISNULL(M_経費支援店舗.変更日,M_経費支援地区.変更日),M_経費支援企業.変更日),'') <= '" & agstrTaishobi & "' "
	xStr = xStr & "          THEN ISNULL(ISNULL(ISNULL(M_経費支援店舗.新単価単位,M_経費支援地区.新単価単位),M_経費支援企業.新単価単位),NULL) "
	xStr = xStr & "          ELSE ISNULL(ISNULL(ISNULL(M_経費支援店舗.旧単価単位,M_経費支援地区.旧単価単位),M_経費支援企業.旧単価単位),NULL) END "
	xStr = xStr & "          = M_単位.単位CD "
	xStr = xStr & " LEFT JOIN F_経費実績F "
	xStr = xStr & "  ON  M_科目.企業CD = F_経費実績F.企業CD "
	xStr = xStr & "  AND M_科目.科目CD = F_経費実績F.科目CD "
	xStr = xStr & "  AND F_経費実績F.店舗CD = " & aglngTenpoCd & " "
	xStr = xStr & "  AND F_経費実績F.補助科目CD = ISNULL(M_補助科目.補助科目CD,0) "
	xStr = xStr & "  AND F_経費実績F.年月日 = '" & agstrTaishobi & "' "

	xStr = xStr & " LEFT JOIN ( "
	xStr = xStr & "   SELECT 企業CD,店舗CD,科目CD,補助科目CD,SUM(実績金額) AS 実績金額 "
	xStr = xStr & "   FROM F_経費実績F "
	xStr = xStr & "   WHERE 年月日 BETWEEN '" & apstrWeekFrom & "' AND '" & apstrWeekTo & "' "
	xStr = xStr & "   AND   企業CD = " & aglngKigyoCd & " "
	xStr = xStr & "   AND   店舗CD = " & aglngTenpoCd & " "
	xStr = xStr & "   GROUP BY 企業CD,店舗CD,科目CD,補助科目CD "
	xStr = xStr & "   ) AS WK_週実績 "
	xStr = xStr & "  ON  M_科目.企業CD = WK_週実績.企業CD "
	xStr = xStr & "  AND M_科目.科目CD = WK_週実績.科目CD "
	xStr = xStr & "  AND WK_週実績.補助科目CD = ISNULL(M_補助科目.補助科目CD,0) "
	xStr = xStr & " LEFT JOIN ( "
	xStr = xStr & "   SELECT 企業CD,店舗CD,科目CD,補助科目CD,SUM(実績金額) AS 実績金額 "
	xStr = xStr & "   FROM F_経費実績F "
	xStr = xStr & "   WHERE 年月日 BETWEEN '" & apstrMonthFrom & "' AND '" & apstrMonthTo & "' "
	xStr = xStr & "   AND   企業CD = " & aglngKigyoCd & " "
	xStr = xStr & "   AND   店舗CD = " & aglngTenpoCd & " "
	xStr = xStr & "   GROUP BY 企業CD,店舗CD,科目CD,補助科目CD "
	xStr = xStr & "   ) AS WK_月実績 "
	xStr = xStr & "  ON  M_科目.企業CD = WK_月実績.企業CD "
	xStr = xStr & "  AND M_科目.科目CD = WK_月実績.科目CD "
	xStr = xStr & "  AND WK_月実績.補助科目CD = ISNULL(M_補助科目.補助科目CD,0) "

	xStr = xStr & " LEFT JOIN ( "
	xStr = xStr & "  SELECT 企業CD,店舗CD,科目CD,補助科目CD,入力値 AS 今回入力値,更新日付 "
	xStr = xStr & "  FROM F_科目入力実績F "
	xStr = xStr & "  WHERE 企業CD = " & aglngKigyoCd & " "
	xStr = xStr & "  AND   入力年月日 = '" & agstrTaishobi & "' "
	xStr = xStr & "           ) AS F_科目入力実績F "
	xStr = xStr & "  ON  M_科目.企業CD = F_科目入力実績F.企業CD "
	xStr = xStr & "  AND M_科目.科目CD = F_科目入力実績F.科目CD "
	xStr = xStr & "  AND F_科目入力実績F.補助科目CD = ISNULL(M_補助科目.補助科目CD,0) "
	xStr = xStr & "  AND F_科目入力実績F.店舗CD = " & aglngTenpoCd & " "
	xStr = xStr & " LEFT JOIN ( "
'	xStr = xStr & "  SELECT 企業CD,科目CD,補助科目CD,入力値 AS 前回入力値,MAX(入力年月日) AS 前回入力年月日 "
	xStr = xStr & "  SELECT 企業CD,店舗CD,科目CD,補助科目CD,入力値 AS 前回入力値,入力年月日 AS 前回入力年月日 "
	xStr = xStr & "  FROM F_科目入力実績F AS A"
	xStr = xStr & "  WHERE 企業CD = " & aglngKigyoCd & " "
	xStr = xStr & "  AND   店舗CD = " & aglngTenpoCd & " "
	xStr = xStr & "  AND   入力年月日 IN("
	xStr = xStr & "   SELECT MAX(入力年月日) FROM F_科目入力実績F AS B"
	xStr = xStr & "   WHERE B.企業CD = " & aglngKigyoCd & " "
	xStr = xStr & "   AND   B.店舗CD = " & aglngTenpoCd & " "
	xStr = xStr & "   AND   B.科目CD = A.科目CD "
	xStr = xStr & "   AND   B.補助科目CD = A.補助科目CD "
	xStr = xStr & "   AND   B.入力年月日 < '" & agstrTaishobi & "') "
'	xStr = xStr & "  GROUP BY 企業CD,科目CD,補助科目CD,入力値 "
	xStr = xStr & "           ) AS WK_前回科目実績 "
	xStr = xStr & "  ON  M_科目.企業CD = WK_前回科目実績.企業CD "
	xStr = xStr & "  AND M_科目.科目CD = WK_前回科目実績.科目CD "
	xStr = xStr & "  AND WK_前回科目実績.補助科目CD = ISNULL(M_補助科目.補助科目CD,0) "
	xStr = xStr & "  AND WK_前回科目実績.店舗CD = " & aglngTenpoCd & " "

' -- add sta Rev 11.4.25 by y.ikematsu
	'前年同月平均の実績金額取得取得
	xStr = xStr & " LEFT JOIN ( "
	xStr = xStr & "  SELECT SUM(実績金額) AS 実績金額,企業CD,店舗CD,科目CD,補助科目CD "
	xStr = xStr & "  FROM F_経費実績F "
	xStr = xStr & "  WHERE 年月日 BETWEEN '" & apstrZennenDouF & "' AND '" & apstrZennenDouT & "' "
	xStr = xStr & "  GROUP BY 企業CD,店舗CD,科目CD,補助科目CD "
	xStr = xStr & "           ) AS WK_前年同月平均 "
	xStr = xStr & "  ON  M_科目.企業CD = WK_前年同月平均.企業CD "
	xStr = xStr & "  AND M_科目.科目CD = WK_前年同月平均.科目CD "
	xStr = xStr & "  AND WK_前年同月平均.補助科目CD = ISNULL(M_補助科目.補助科目CD,0) "
	xStr = xStr & "  AND WK_前年同月平均.店舗CD = " & aglngTenpoCd & " "
	
	'前年同月月末の実績金額取得
	xStr = xStr & " LEFT JOIN ( "
	xStr = xStr & "  SELECT 実績金額  AS 実績金額,企業CD,店舗CD,科目CD,補助科目CD "
	xStr = xStr & "  FROM F_経費実績F "
	xStr = xStr & "   WHERE 年月日 = '" & apstrZennenDouT & "' "
	xStr = xStr & "           ) AS WK_前年同月月末 "
	xStr = xStr & "  ON  M_科目.企業CD = WK_前年同月月末.企業CD "
	xStr = xStr & "  AND M_科目.科目CD = WK_前年同月月末.科目CD "
	xStr = xStr & "  AND WK_前年同月月末.補助科目CD = ISNULL(M_補助科目.補助科目CD,0) "
	xStr = xStr & "  AND WK_前年同月月末.店舗CD = " & aglngTenpoCd & " "
	
	'過去12ヶ月データ存在月数取得
	xStr = xStr & " LEFT JOIN ( "
	xStr = xStr & "  SELECT COUNT(*) AS データ存在月数,企業CD,科目CD,補助科目CD,店舗CD "
	xStr = xStr & "  FROM "
	xStr = xStr & "      (SELECT 企業CD,科目CD,補助科目CD,店舗CD,COUNT(年月日) AS データ件数 "
	xStr = xStr & "       FROM F_経費実績F "
	xStr = xStr & "       WHERE 年月日 BETWEEN '" & apstrKisyuF & "' AND '" & apstrKisyuT & "' "
	xStr = xStr & "       GROUP BY SUBSTRING(CONVERT(VARCHAR, 年月日, 111), 1, 7),企業CD,店舗CD,科目CD,補助科目CD "
	xStr = xStr & "       ) AS WK_件数 "
	xStr = xStr & "  GROUP BY 企業CD,店舗CD,科目CD,補助科目CD "
	xStr = xStr & "           ) AS WK_データ存在月数 "
	xStr = xStr & "  ON M_科目.企業CD = WK_データ存在月数.企業CD "
	xStr = xStr & "  AND M_科目.科目CD = WK_データ存在月数.科目CD "
	xStr = xStr & "  AND WK_データ存在月数.補助科目CD = ISNULL(M_補助科目.補助科目CD,0) "
	xStr = xStr & "  AND WK_データ存在月数.店舗CD = " & aglngTenpoCd & " "
	
	'過去12ヶ月実績金額合計取得
	xStr = xStr & " LEFT JOIN ( "
	xStr = xStr & "  SELECT SUM(実績金額) AS 過去12ヶ月合計,企業CD,店舗CD,科目CD,補助科目CD "
	xStr = xStr & "  FROM F_経費実績F "
	xStr = xStr & "        WHERE 年月日 BETWEEN '" & apstrKisyuF & "' AND '" & apstrKisyuT & "' "
	xStr = xStr & "  GROUP BY 企業CD,店舗CD,科目CD,補助科目CD "
	xStr = xStr & "           ) AS WK_過去12ヶ月合計 "
	xStr = xStr & "  ON  M_科目.企業CD = WK_過去12ヶ月合計.企業CD "
	xStr = xStr & "  AND M_科目.科目CD = WK_過去12ヶ月合計.科目CD "
	xStr = xStr & "  AND WK_過去12ヶ月合計.補助科目CD = ISNULL(M_補助科目.補助科目CD,0) "
	xStr = xStr & "  AND WK_過去12ヶ月合計.店舗CD = " & aglngTenpoCd & " "
' -- add sta Rev 11.4.25 by y.ikematsu

	xStr = xStr & "WHERE M_科目.企業CD = " & aglngKigyoCd & " "
	if agintKamokuCD <> "0" then
		xStr = xStr & "AND   M_科目.科目CD = " & agintKamokuCD & " "
	end if
	xStr = xStr & "AND   M_科目.経費区分 = 1 "
	xStr = xStr & "AND   M_科目.集計区分 = 0 "

    '実行
    objConn.EXECUTE xStr,aglngWorkCnt
    'エラー
    if err<>0 then
		Call csOutputLogTxt(Err.Number, "afCreateWkData(): " & Err.Description & " : " & xStr, "Error", SESSION("PROCID"))
		call asMsgHTML(4)
        exit function
    end if

	afCreateWkData = true
	
end function
%>

<%
sub afGetWk()
'************************************************************************
'*  関数名　　: sub afGetWk()
'*  版数　　　: 001
'*  機能概要　: WG_食材振替一括入力よりデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2006/02/15 Ver 001 版数を001とする  toho大森
'*            : 2011/04/25 Ver 11.4.25 経費入力支援対応 by 池松
'************************************************************************
Dim xSql

	Dim apblnGokeiFlg				'合計ﾌﾗｸﾞ[False:ﾍｯﾀﾞ True:合計行]
	Dim apintSyukeiCnt				'集計ｺｰﾄﾞｶｳﾝﾄ(innerText用)
	Dim apintSiyouDmy				'使用量ダミー
	Dim apintCulcDmy				'計算用ダミー
	Dim apintCulcDmyWeek			'計算用ダミー週
	Dim apintCulcDmyMonth			'計算用ダミー月

	Dim xIdx2
	Dim apintCulcDmy2				'計算用ダミー
	Dim apintChosei
	Dim xZeiRate

	xSql = "SELECT  "
	xSql = xSql & "企業CD,店舗CD,年月日,科目CD,科目名称,補助科目CD,補助科目名称, "
	xSql = xSql & "変更日,基本額,単価,単価単位,比率,税区分,単位名称,実績金額,使用量,前回入力値, "
	xSql = xSql & "RIGHT(前回入力年月日,5) AS 前回入力年月日,今回入力値,週実績金額,月実績金額, "
	xSql = xSql & "科目実績更新日付,実績金額元,週実績金額元,月実績金額元,調整金額 "
'-- add sta Rev 11.4.25 by y.ikematsu
	xSql = xSql & ",前年同月,過去１２ヶ月 "
'-- add end Rev 11.4.25 by y.ikematsu
	
	xSql = xSql & "FROM WF_経費実績入力 "
	xSql = xSql & "WHERE SESSIONID='" & agstrSessionID & "' "
	xSql = xSql & "AND   作成日時='" & agstrSysDate & "' "

	if Request("hidUpFlg") ="0" then
		'検索データの取得：合計用
		agintResultFlg2 = cfMkArraySearchData(xSql,agintRcdCnt2,agvalTempData2,false)
		select case agintResultFlg2
		case SQL_SUCCESS
			'実績の自動計算処理
			apintSiyouDmy=""
			apintCulcDmy=""
			apintCulcDmyWeek=""
			apintCulcDmyMonth=""

			for agintI=0 to ubound(agvalTempData2,2)
				apintChosei="0"
				xZeirate=0
				'基本額が0以外または比率が0以外で且つ実績金額が存在しない場合、自動計算する
				if ((agvalTempData2(IDX_KihonGk,agintI)<>"0" and isnull(agvalTempData2(IDX_KihonGk,agintI))=false) OR _ 
				    (agvalTempData2(IDX_Hiritu,agintI)<>"0" and isnull(agvalTempData2(IDX_Hiritu,agintI))=false)) and _
				    Request("hidUpFlg") ="0" then
		'		    (agvalTempData2(IDX_Hiritu,agintI)<>"0" and isnull(agvalTempData2(IDX_Hiritu,agintI))=false)) AND _ 
		'		   (isnull(agvalTempData2(IDX_Kingaku,agintI))) then

					'基本額・比率を含んで自動計算：日次の場合も含む
					if aglngKihonCulcFlg = 1 then
						'月末日の場合、差額算出する
						if aglngGetuMatuFlg = 1 then
							if isnull(agvalTempData2(IDX_Siyou,agintI)) then 
								apintSiyouDmy = 0	'初期化
							else
								apintSiyouDmy = agvalTempData2(IDX_Siyou,agintI)
							end if

							select case agstrNichijiKbn		'日次区分
							case "0"	'月次
								if agvalTempData2(IDX_ZeiKbn,agintI) = "0" then	'外税：税率を掛ける
									xZeirate=aglngZeiritu
								else
									xZeirate=100
								end if
								'調整金額
								'実績の計算式((基本額÷月度日数)×対象日の経過日数)＋(対象売上額×比率)＋(単価×使用量：空白時は0)×税率
								apintCulcDmy = (((ccur(agvalTempData2(IDX_KihonGk,agintI)) / ccur(agstrNissu)) * ccur(agstrKeiNissu)) + (ccur(aglngUriage) * (ccur(agvalTempData2(IDX_Hiritu,agintI))/100)) + (ccur(agvalTempData2(IDX_Tanka,agintI)) * ccur(apintSiyouDmy))) * ccur(xZeirate) / 100

								'丸め
								if agstrMarumeKbn="0" then		'小数第一位で四捨五入(例：22.7845⇒23)
									apintCulcDmy = Round(apintCulcDmy,0)
								elseif agstrMarumeKbn="1" then	'切上げ
									if apintCulcDmy>=0 then		'正数の場合は最大整数値に変換(例：36.45⇒37)
										apintCulcDmy = ccur(int((ccur(apintCulcDmy) * ccur(10 ^ 1) + ccur(9)) / 10) / ccur(ccur(10 ^ 1) / 10))
									else						'負数の場合は最小整数値に変換(例：-12.89⇒-13)
										apintCulcDmy = int(apintCulcDmy)
									end if
								else							'切捨て
									if apintCulcDmy>=0 then		'正数の場合は最小整数値に変換(例：12.89⇒12)
										apintCulcDmy = fix(apintCulcDmy)
									else						'負数の場合は最大整数値に変換(例：-36.45⇒-36)
										apintCulcDmy = fix(apintCulcDmy)
									end if
								end if
								
							case "1"	'週次
								if agvalTempData2(IDX_ZeiKbn,agintI) = "0" then	'外税：税率を掛ける
									xZeirate=aglngZeiritu
								else
									xZeirate=100
								end if
								'実績の計算式：当該週の実績＝((基本額÷月度日数)×対象日の経過日数)＋(対象売上額×比率)＋(単価×使用量：空白時は0)×税率
								'　　　　　　　⇒差額加味した実績＝当該週の実績－((当該月度の週毎の実績×当該月度の週毎の日数)－基本額)
								apintCulcDmy = (((ccur(agvalTempData2(IDX_KihonGk,agintI)) / ccur(agstrNissu)) * ccur(agstrKeiNissu)) + (ccur(aglngUriage) * (ccur(agvalTempData2(IDX_Hiritu,agintI))/100)) + (ccur(agvalTempData2(IDX_Tanka,agintI)) * ccur(apintSiyouDmy))) * ccur(xZeirate) / 100
								'丸め
								if agstrMarumeKbn="0" then		'小数第一位で四捨五入(例：22.7845⇒23)
									apintCulcDmy = Round(apintCulcDmy,0)
								elseif agstrMarumeKbn="1" then	'切上げ
									if apintCulcDmy>=0 then		'正数の場合は最大整数値に変換(例：36.45⇒37)
										apintCulcDmy = ccur(int((ccur(apintCulcDmy) * ccur(10 ^ 1) + ccur(9)) / 10) / ccur(ccur(10 ^ 1) / 10))
									else						'負数の場合は最小整数値に変換(例：-12.89⇒-13)
										apintCulcDmy = int(apintCulcDmy)
									end if
								else							'切捨て
									if apintCulcDmy>=0 then		'正数の場合は最小整数値に変換(例：12.89⇒12)
										apintCulcDmy = fix(apintCulcDmy)
									else						'負数の場合は最大整数値に変換(例：-36.45⇒-36)
										apintCulcDmy = fix(apintCulcDmy)
									end if
								end if

								apintCulcDmy2 = 0	'初期化
								for xIdx2=0 to Ubound(agstrWeekNissu)	'MAX6週分
									apintCulcDmy2 = apintCulcDmy2 + (((ccur(agvalTempData2(IDX_KihonGk,agintI)) / ccur(agstrNissu)) * ccur(agstrWeekNissu(xIdx2))) + (ccur(agstrWeekUriage(xIdx2)) * (ccur(agvalTempData2(IDX_Hiritu,agintI))/100)) + (ccur(agvalTempData2(IDX_Tanka,agintI)) * ccur(apintSiyouDmy))) * ccur(xZeirate) / 100
									'丸め
									if agstrMarumeKbn="0" then		'小数第一位で四捨五入(例：22.7845⇒23)
										apintCulcDmy2 = Round(apintCulcDmy2,0)
									elseif agstrMarumeKbn="1" then	'切上げ
										if apintCulcDmy2>=0 then		'正数の場合は最大整数値に変換(例：36.45⇒37)
											apintCulcDmy2 = ccur(int((ccur(apintCulcDmy2) * ccur(10 ^ 1) + ccur(9)) / 10) / ccur(ccur(10 ^ 1) / 10))
										else						'負数の場合は最小整数値に変換(例：-12.89⇒-13)
											apintCulcDmy2 = int(apintCulcDmy2)
										end if
									else							'切捨て
										if apintCulcDmy2>=0 then		'正数の場合は最小整数値に変換(例：12.89⇒12)
											apintCulcDmy2 = fix(apintCulcDmy2)
										else						'負数の場合は最大整数値に変換(例：-36.45⇒-36)
											apintCulcDmy2 = fix(apintCulcDmy2)
										end if
									end if
								next
								
								apintChosei=(ccur(agvalTempData2(IDX_KihonGk,agintI)) + (ccur(aglngMonthUriage) * (ccur(agvalTempData2(IDX_Hiritu,agintI))/100)) + (ccur(agvalTempData2(IDX_Tanka,agintI)) * ccur(apintSiyouDmy))) * ccur(xZeirate) / 100
								select case agstrMarumeKbn
								case "0"
									apintChosei=ccur(apintCulcDmy2)-Round(ccur(apintChosei),2)
								case "1"
									if ccur(apintChosei)>0 then
										apintChosei=ccur(apintCulcDmy2)-ccur(int((ccur(apintChosei) * ccur(10 ^ 1) + ccur(9)) / 10) / ccur(ccur(10 ^ 1) / 10))
									else
										apintChosei=ccur(apintCulcDmy2)+Int(ccur(apintChosei))
									end if
								case else
									apintChosei=ccur(apintCulcDmy2)-Fix(ccur(apintChosei))
								end select

								apintCulcDmy = apintCulcDmy - apintChosei
							case "2"	'日次
								if agvalTempData2(IDX_ZeiKbn,agintI) = "0" then	'外税：税率を掛ける
									xZeirate=aglngZeiritu
								else
									xZeirate=100
								end if
								
								'実績の計算式：1日の実績＝((基本額÷月度日数)×対象日の経過日数)＋(対象売上額×比率)＋(単価×使用量：空白時は0)×税率
								'　　　　　　　⇒差額加味した実績＝1日の実績－((1日の実績×月度日数)－基本額)
								apintCulcDmy = (((ccur(agvalTempData2(IDX_KihonGk,agintI)) / ccur(agstrNissu)) * ccur(agstrKeiNissu)) + (ccur(aglngUriage) * (ccur(agvalTempData2(IDX_Hiritu,agintI))/100)) + (ccur(agvalTempData2(IDX_Tanka,agintI)) * ccur(apintSiyouDmy))) * ccur(xZeirate) / 100
								'丸め
								if agstrMarumeKbn="0" then		'小数第一位で四捨五入(例：22.7845⇒23)
									apintCulcDmy = Round(apintCulcDmy,0)
								elseif agstrMarumeKbn="1" then	'切上げ
									if apintCulcDmy>=0 then		'正数の場合は最大整数値に変換(例：36.45⇒37)
										apintCulcDmy = ccur(int((ccur(apintCulcDmy) * ccur(10 ^ 1) + ccur(9)) / 10) / ccur(ccur(10 ^ 1) / 10))
									else						'負数の場合は最小整数値に変換(例：-12.89⇒-13)
										apintCulcDmy = int(apintCulcDmy)
									end if
								else							'切捨て
									if apintCulcDmy>=0 then		'正数の場合は最小整数値に変換(例：12.89⇒12)
										apintCulcDmy = fix(apintCulcDmy)
									else						'負数の場合は最大整数値に変換(例：-36.45⇒-36)
										apintCulcDmy = fix(apintCulcDmy)
									end if
								end if

								apintCulcDmy2 = 0	'初期化
								for xIdx2=0 to Ubound(agstrNichiUriage)	'MAX31日分
									apintCulcDmy2 = apintCulcDmy2 + (((ccur(agvalTempData2(IDX_KihonGk,agintI)) / ccur(agstrNissu)) * ccur(1)) + (ccur(agstrNichiUriage(xIdx2)) * (ccur(agvalTempData2(IDX_Hiritu,agintI))/100)) + (ccur(agvalTempData2(IDX_Tanka,agintI)) * ccur(apintSiyouDmy))) * ccur(aglngZeiritu) / 100
									'丸め
									if agstrMarumeKbn="0" then		'小数第一位で四捨五入(例：22.7845⇒23)
										apintCulcDmy2 = Round(apintCulcDmy2,0)
									elseif agstrMarumeKbn="1" then	'切上げ
										if apintCulcDmy2>=0 then		'正数の場合は最大整数値に変換(例：36.45⇒37)
											apintCulcDmy2 = ccur(int((ccur(apintCulcDmy2) * ccur(10 ^ 1) + ccur(9)) / 10) / ccur(ccur(10 ^ 1) / 10))
										else						'負数の場合は最小整数値に変換(例：-12.89⇒-13)
											apintCulcDmy2 = int(apintCulcDmy2)
										end if
									else							'切捨て
										if apintCulcDmy2>=0 then		'正数の場合は最小整数値に変換(例：12.89⇒12)
											apintCulcDmy2 = fix(apintCulcDmy2)
										else						'負数の場合は最大整数値に変換(例：-36.45⇒-36)
											apintCulcDmy2 = fix(apintCulcDmy2)
										end if
									end if
								next
								apintChosei=(ccur(agvalTempData2(IDX_KihonGk,agintI)) + (ccur(aglngMonthUriage) * (ccur(agvalTempData2(IDX_Hiritu,agintI))/100)) + (ccur(agvalTempData2(IDX_Tanka,agintI)) * ccur(apintSiyouDmy))) * ccur(xZeirate) / 100
								select case agstrMarumeKbn
								case "0"
									apintChosei=ccur(apintCulcDmy2)-Round(ccur(apintChosei),2)
								case "1"
									if ccur(apintChosei)>0 then
											apintChosei=ccur(apintCulcDmy2)-ccur(int((ccur(apintChosei) * ccur(10 ^ 1) + ccur(9)) / 10) / ccur(ccur(10 ^ 1) / 10))
									else
										apintChosei=ccur(apintCulcDmy2)+Int(ccur(apintChosei))
									end if
								case else
									apintChosei=ccur(apintCulcDmy2)-Fix(ccur(apintChosei))
								end select

								apintCulcDmy = apintCulcDmy - apintChosei

							end select

						else	'差額算出しない：週末日ないし日次の場合
							if isnull(agvalTempData2(IDX_Siyou,agintI)) then 
								apintSiyouDmy = 0	'初期化
							else
								apintSiyouDmy = agvalTempData2(IDX_Siyou,agintI)
							end if
							if agvalTempData2(IDX_ZeiKbn,agintI) = "0" then	'外税：税率を掛ける
								'実績の計算式((基本額÷月度日数)×対象日の経過日数)＋(対象売上額×比率)＋(単価×使用量：空白時は0)×税率
								apintCulcDmy = (((ccur(agvalTempData2(IDX_KihonGk,agintI)) / ccur(agstrNissu)) * ccur(agstrKeiNissu)) + (ccur(aglngUriage) * (ccur(agvalTempData2(IDX_Hiritu,agintI))/100)) + (ccur(agvalTempData2(IDX_Tanka,agintI)) * ccur(apintSiyouDmy))) * ccur(aglngZeiritu) / 100
							else
								'実績の計算式((基本額÷月度日数)×対象日の経過日数)＋(対象売上額×比率)＋(単価×使用量：空白時は0)
								apintCulcDmy = ((ccur(agvalTempData2(IDX_KihonGk,agintI)) / ccur(agstrNissu)) * ccur(agstrKeiNissu)) + (ccur(aglngUriage) * (ccur(agvalTempData2(IDX_Hiritu,agintI))/100)) + (ccur(agvalTempData2(IDX_Tanka,agintI)) * ccur(apintSiyouDmy))
							end if

							'丸め
							if agstrMarumeKbn="0" then		'小数第一位で四捨五入(例：22.7845⇒23)
								apintCulcDmy = Round(apintCulcDmy,0)
							elseif agstrMarumeKbn="1" then	'切上げ
								if apintCulcDmy>=0 then		'正数の場合は最大整数値に変換(例：36.45⇒37)
									apintCulcDmy = ccur(int((ccur(apintCulcDmy) * ccur(10 ^ 1) + ccur(9)) / 10) / ccur(ccur(10 ^ 1) / 10))
								else						'負数の場合は最小整数値に変換(例：-12.89⇒-13)
									apintCulcDmy = int(apintCulcDmy)
								end if
							else							'切捨て
								if apintCulcDmy>=0 then		'正数の場合は最小整数値に変換(例：12.89⇒12)
									apintCulcDmy = fix(apintCulcDmy)
								else						'負数の場合は最大整数値に変換(例：-36.45⇒-36)
									apintCulcDmy = fix(apintCulcDmy)
								end if
							end if
						end if
					else	'基本額・比率を含まない：月次・週次の末日以外の日となる
						if isnull(agvalTempData2(IDX_Siyou,agintI)) then 
							apintSiyouDmy = 0
						else
							apintSiyouDmy = agvalTempData2(IDX_Siyou,agintI)
						end if
						if agvalTempData2(IDX_ZeiKbn,agintI) = "0" then	'外税：税率を掛ける
							'実績の計算式(単価×使用量：空白時は0)×税率
							apintCulcDmy = (ccur(agvalTempData2(IDX_Tanka,agintI)) * ccur(apintSiyouDmy)) * ccur(aglngZeiritu) / 100
						else
							'実績の計算式(単価×使用量：空白時は0)
							apintCulcDmy = (ccur(agvalTempData2(IDX_Tanka,agintI)) * ccur(apintSiyouDmy))
						end if

						'丸め
						if agstrMarumeKbn="0" then		'小数第一位で四捨五入(例：22.7845⇒23)
							apintCulcDmy = Round(apintCulcDmy,0)
						elseif agstrMarumeKbn="1" then	'切上げ
							if apintCulcDmy>=0 then		'正数の場合は最大整数値に変換(例：36.45⇒37)
								apintCulcDmy = ccur(int((ccur(apintCulcDmy) * ccur(10 ^ 1) + ccur(9)) / 10) / ccur(ccur(10 ^ 1) / 10))
							else						'負数の場合は最小整数値に変換(例：-12.89⇒-13)
								apintCulcDmy = int(apintCulcDmy)
							end if
						else							'切捨て
							if apintCulcDmy>=0 then		'正数の場合は最小整数値に変換(例：12.89⇒12)
								apintCulcDmy = fix(apintCulcDmy)
							else						'負数の場合は最大整数値に変換(例：-36.45⇒-36)
								apintCulcDmy = fix(apintCulcDmy)
							end if
						end if
					end if

					apintCulcDmyWeek  = ccur(agvalTempData2(IDX_WeekKei,agintI)) +ccur(apintCulcDmy)
					apintCulcDmyMonth = ccur(agvalTempData2(IDX_MonthKei,agintI))+ccur(apintCulcDmy)

					'丸め
					if agstrMarumeKbn="0" then		'小数第一位で四捨五入(例：22.7845⇒23)
						apintCulcDmyWeek = Round(apintCulcDmyWeek,0)
						apintCulcDmyMonth = Round(apintCulcDmyMonth,0)
					elseif agstrMarumeKbn="1" then	'切上げ
						if apintCulcDmy>=0 then		'正数の場合は最大整数値に変換(例：36.45⇒37)
							apintCulcDmyWeek = ccur(int((ccur(apintCulcDmyWeek) * ccur(10 ^ 1) + ccur(9)) / 10) / ccur(ccur(10 ^ 1) / 10))
							apintCulcDmyMonth = ccur(int((ccur(apintCulcDmyMonth) * ccur(10 ^ 1) + ccur(9)) / 10) / ccur(ccur(10 ^ 1) / 10))
						else						'負数の場合は最小整数値に変換(例：-12.89⇒-13)
							apintCulcDmyWeek = int(apintCulcDmyWeek)
							apintCulcDmyMonth = int(apintCulcDmyMonth)
						end if
					else							'切捨て
						if apintCulcDmy>=0 then		'正数の場合は最小整数値に変換(例：12.89⇒12)
							apintCulcDmyWeek = fix(apintCulcDmyWeek)
							apintCulcDmyMonth = fix(apintCulcDmyMonth)
						else						'負数の場合は最大整数値に変換(例：-36.45⇒-36)
							apintCulcDmyWeek = fix(apintCulcDmyWeek)
							apintCulcDmyMonth = fix(apintCulcDmyMonth)
						end if
					end if

					'自動計算した場合のみ、UPDATE
					xStr = "UPDATE WF_経費実績入力 SET "
					if isnull(agvalTempData2(IDX_Kingaku,agintI)) then
						xStr = xStr & " 実績金額 = " & apintCulcDmy & ", "
						xStr = xStr & " 週実績金額 = " & apintCulcDmyWeek & ", "
						xStr = xStr & " 月実績金額 = " & apintCulcDmyMonth & ", "
					end if
					xStr = xStr & " 調整金額 = " & apintChosei & " "
					xStr = xStr & " WHERE SESSIONID = '" & agstrSessionID & "'"
					xStr = xStr & "  AND  作成日時 = '" & agstrSysDate & "'"
					xStr = xStr & "  AND  企業CD = " & agvalTempData2(IDX_KigyoCD,agintI) & " "
					xStr = xStr & "  AND  店舗CD = " & agvalTempData2(IDX_TenpoCD,agintI) & " "
					xStr = xStr & "  AND  年月日 = '" & agvalTempData2(IDX_YYMMDD,agintI) & "' "
					xStr = xStr & "  AND  科目CD = " & agvalTempData2(IDX_KamokuCD,agintI) & " "
					xStr = xStr & "  AND  補助科目CD = " & agvalTempData2(IDX_HKamokuCD,agintI) & " "
					objConn.execute xStr

					'ｴﾗｰﾁｪｯｸ
					if err <> 0 then
						Call csOutputLogTxt(Err.Number, "afCreateWkData(): " & Err.Description & " : " & xStr, "Error", SESSION("PROCID"))
						call asMsgHTML(4)
						exit Sub
					end if
				else		'実績の既存データが存在するのでそのまま表示
		'			apintCulcDmy = agvalTempData2(IDX_Kingaku,agintI)

		'			apintCulcDmyWeek  = agvalTempData2(IDX_WeekKei,agintI)
		'			apintCulcDmyMonth = agvalTempData2(IDX_MonthKei,agintI)
				end if
				
'-- add sta Rev 11.4.25 by y.ikematsu
				'実績金額元がNULLかつ実績金額がNULL以外の場合、週実績金額、月実績金額をUPDATEする
				if isnull(agvalTempData2(IDX_Kingaku,agintI)) = false and isnull(agvalTempData2(IDX_KinMoto,agintI)) then
					apintCulcDmyWeek = ccur(agvalTempData2(IDX_Kingaku,agintI)) + ccur(agvalTempData2(IDX_WeekKei,agintI))
					apintCulcDmyMonth = ccur(agvalTempData2(IDX_Kingaku,agintI)) + ccur(agvalTempData2(IDX_MonthKei,agintI))
					
					'金額合計をUPDATE
					xStr = "UPDATE WF_経費実績入力 SET "
					xStr = xStr & " 週実績金額 = " & apintCulcDmyWeek & ", "
					xStr = xStr & " 月実績金額 = " & apintCulcDmyMonth & " "
					xStr = xStr & " WHERE SESSIONID = '" & agstrSessionID & "'"
					xStr = xStr & "  AND  作成日時 = '" & agstrSysDate & "'"
					xStr = xStr & "  AND  企業CD = " & agvalTempData2(IDX_KigyoCD,agintI) & " "
					xStr = xStr & "  AND  店舗CD = " & agvalTempData2(IDX_TenpoCD,agintI) & " "
					xStr = xStr & "  AND  年月日 = '" & agvalTempData2(IDX_YYMMDD,agintI) & "' "
					xStr = xStr & "  AND  科目CD = " & agvalTempData2(IDX_KamokuCD,agintI) & " "
					xStr = xStr & "  AND  補助科目CD = " & agvalTempData2(IDX_HKamokuCD,agintI) & " "
					objConn.execute xStr

					'ｴﾗｰﾁｪｯｸ
					if err <> 0 then
						Call csOutputLogTxt(Err.Number, "afCreateWkData(): " & Err.Description & " : " & xStr, "Error", SESSION("PROCID"))
						call asMsgHTML(4)
						exit Sub
					end if
				end if
'-- add end Rev 11.4.25 by y.ikematsu	
				
			next
			
		end select
	end if

	'◆再度検索データの取得：合計用
	agintResultFlg2 = cfMkArraySearchData(xSql,agintRcdCnt2,agvalTempData2,false)
	select case agintResultFlg2
	'データ無し処理
	case SQL_DATA_NONE
		call asMsgHTML(2)
		exit Sub
	'他ユーザからのデータ削除時の処理
	case SQL_DATA_DEL
		call asMsgHTML(3)
		exit Sub
	case SQL_NG
		Call csOutputLogTxt(Err.Number, "afCreateWkData(): " & Err.Description & " : " & xSql, "Error", SESSION("PROCID"))
		call asMsgHTML(4)
		exit Sub
	case else
	end select


	'検索データの取得：明細用
	agintResultFlg = cfMkSearchTbl(xSql,Request("hidPageHoukou"),agintHyojiKensu,aglngRecNum,agintRcdCnt,agvalTempData,false)
	select case agintResultFlg
	'データ無し処理
	case SQL_DATA_NONE
		call asMsgHTML(2)
	'他ユーザからのデータ削除時の処理
	case SQL_DATA_DEL
		call asMsgHTML(3)
	case SQL_NG
		Call csOutputLogTxt(Err.Number, "afCreateWkData(): " & Err.Description & " : " & xSql, "Error", SESSION("PROCID"))
		call asMsgHTML(4)
	case else
		'ページ明細件数のセット
		aglngPageMeisaiSu = ubound(agvalTempData,2)
		'HTML文作成
		call asEditHTML
	end select

end Sub
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 明細表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/12/01 Ver 001 版数を001とする  by 大谷
'*            : 2011/04/25 Ver 11.4.25 経費入力支援対応 by 池松
'************************************************************************
	Dim apintSyukeiKamokuCD			'比較用集計科目ｺｰﾄﾞ
	Dim apstrSyukeiKamokuNM			'比較用集計科目名称
	Dim apblnGokeiFlg				'合計ﾌﾗｸﾞ[False:ﾍｯﾀﾞ True:合計行]
	Dim apintSyukeiCnt				'集計ｺｰﾄﾞｶｳﾝﾄ(innerText用)
	Dim apintSiyouDmy				'使用量ダミー
	Dim apintCulcDmy				'計算用ダミー
	Dim apintCulcDmyWeek			'計算用ダミー週
	Dim apintCulcDmyMonth			'計算用ダミー月
	Dim apintCulcFlg				'初期表示計算フラグ

	Dim xIdx2
	Dim apintCulcDmy2				'計算用ダミー

	apintSiyouDmy=""
	apintCulcDmy=""
	apintCulcDmyWeek=""
	apintCulcDmyMonth=""
	apintCulcFlg=0

	apintSyukeiKamokuCD = 0
	agintI = 0
	apblnGokeiFlg = False
	aglngGokei = 0
	aglngWeekKei = 0
	aglngMonthKei = 0
	apintSyukeiCnt = -1

	Dim xButtonBack
	Dim xButtonNext
	Dim xIdx

'-- add sta Rev 11.4.25 by y.ikematsu
Dim agstrKingakuBGColor         '実績金額背景色

'合計用変数初期化
aglngZennenKei = 0
aglngKako12Kei = 0
'-- add end Rev 11.4.25 by y.ikematsu

	select case agintResultFlg
	case BUTTON_NONE
	'ボタン無し
		xButtonBack="&nbsp;"
		xButtonNext="&nbsp;"
	case BUTTON_NEXT
	'次へボタン
		xButtonBack="&nbsp;"
		xButtonNext="<input type='button' value='次のデータ' name='btnNext' style='HEIGHT: 23px; WIDTH: 80px' onclick='NextPage(1);'>"
	case BUTTON_BACK
	'前へボタン
		xButtonBack="<input type='button' value='前のデータ' name='btnBack' style='HEIGHT: 23px; WIDTH: 80px' onclick='NextPage(2);'>"
		xButtonNext="&nbsp;"
	case BUTTON_BOTH
	'両ボタン
		xButtonBack="<input type='button' value='前のデータ' name='btnBack' style='HEIGHT: 23px; WIDTH: 80px' onclick='NextPage(2);'>"
		xButtonNext="<input type='button' value='次のデータ' name='btnNext' style='HEIGHT: 23px; WIDTH: 80px' onclick='NextPage(1);'>"
	end select

	'HTML作成
	%>
	
	<BODY OnLoad="CommandRedrawOK();"><!--frmMeisai.txtKonNyu0.focus();frmMeisai.txtKonNyu0.select();">-->
	<form action="meisai.asp" method="post" name="frmMeisai" target="fraMeisai" onsubmit="return false">

	<table width="100%" BORDER="0" CELLSPACING="0" CELLPADDING="0" align="left">
	<tr height="20px"><td>

	<!--ヘッダ表示域-->
	<table width="100%" BORDER="0" CELLSPACING="0" CELLPADDING="0" align="left">
	<tr height="20px"><td>
		<TABLE WIDTH="100%" ALIGN="left" BORDER="1" CELLSPACING="1" CELLPADDING="1" 
			   bordercolor		=<% = GF_TABLE_BORDERCOLOR %> 
			   bordercolordark	=<% = GF_TABLE_BORDERCOLORDARK %> 
			   bordercolorlight	=<% = GF_TABLE_BORDERCOLORLIGHT %>>
		<tr bgcolor=<% = GF_TABLE_TITLE %>  height="20px">
			<td align="center" width="10%"><FONT color=white>日次区分</FONT></td>
			<td align="center" width="25%"><FONT color=white>実績対象期間</FONT></td>
			<td align="center" width="25%"><FONT color=white>週合計期間</FONT></td>
			<td align="center" width="25%"><FONT color=white>月合計期間</FONT></td>
			<td align="center" width="15%"><FONT color=white>対象期間売上</FONT></td></tr>
		<tr bgcolor=<% = GF_TABLE_FIELD %>  height="20px">
			<td align="center" >
				<input type="hidden" name="hidNichijiKbn" value="<%=agstrNichijiKbn%>">
<%				select case agstrNichijiKbn		'日次区分
				case "0"	'月次 %>
					月次
<%				case "1"	'週次 %>
					週次
<%				case "2"	'日次 %>
					日次
<%				end select %>
			</td>
			<td align="center">
				<%= year(agstrKikanFrom) & "年" & month(agstrKikanFrom) & "月" & day(agstrKikanFrom) & "日～" & year(agstrKikanTo) & "年" & month(agstrKikanTo) & "月" & day(agstrKikanTo) & "日" %>
				<INPUT type="hidden" name="hidKikanFrom" value="<%=agstrKikanFrom%>">		<!--対象期間開始日-->
				<INPUT type="hidden" name="hidKikanTo" value="<%=agstrKikanTo%>">			<!--対象期間終了日-->
			</td>
			<td align="center">
				<input type="hidden" name="hidWeekFrom" value="<%=apstrWeekFrom%>">
				<input type="hidden" name="hidWeekTo" value="<%=apstrWeekTo%>">
				<%= year(apstrWeekFrom) & "年" & month(apstrWeekFrom) & "月" & day(apstrWeekFrom) & "日～" & year(apstrWeekTo) & "年" & month(apstrWeekTo) & "月" & day(apstrWeekTo) & "日" %>
			</td>
			<td align="center">
				<input type="hidden" name="hidMonthFrom" value="<%=apstrMonthFrom%>">
				<input type="hidden" name="hidMonthTo" value="<%=apstrMonthTo%>">
				<%= year(apstrMonthFrom) & "年" & month(apstrMonthFrom) & "月" & day(apstrMonthFrom) & "日～" & year(apstrMonthTo) & "年" & month(apstrMonthTo) & "月" & day(apstrMonthTo) & "日" %>
			</td>
			<td align="right" colspan=3><%=formatnumber(aglngUriage,0,,,-1) %>
				<INPUT type="hidden" name="hidUriage" value="<%=aglngUriage%>">				<!--純売上-->
				<INPUT type="hidden" name="hidMonthUriage" value="<%=aglngMonthUriage%>"></td>	<!--対象月度の純売上-->
		</tr>
		</table>
	</td></tr>
	</table>
	</td></tr>
	<tr height="35px" valign="bottom"><td>
	
	<!--ボタン・件数部-->
	<table width="100%" BORDER="0" CELLSPACING="0" CELLPADDING="0" align="left">
	<tr height="20px" valign="bottom"><td>
		<table WIDTH="100%" height="28px" ALIGN="left" BORDER="0" CELLSPACING="0" CELLPADDING="0">
		<tr height="100%" valign="bottom">
			<td width="35%" align="right"><%=xButtonBack%></td>
			<td NOWRAP align="center" width="30%">
				<table align="center" border="1" cellPadding="0" cellSpacing="0" width="100%">
				<tr><td NOWRAP bgcolor="<% = GF_table_TITLE %>" height="21px" align="center">
					<font color="white">件数：</font>
					<font color="white"><strong><% = agintRcdCnt %></strong></font>
					<font color="white">件（</font>
					<select name="selPage" style="WIDTH: 45px" onchange="MovePage(frmMeisai.selPage.value);">
					<%for xIdx=1 to (clng(agintRcdCnt)+clng(agintHyojiKensu)-1)\clng(agintHyojiKensu)
						if xIdx = clng(aglngRecNum)/clng(agintHyojiKensu)+1 then
							%><option value="<%=xIdx%>" selected><%=xIdx%></option><%
						else
							%><option value="<%=xIdx%>"><%=xIdx%></option><%
						end if
					next%></select>
					<font color="white"> / <% = (clng(agintRcdCnt)+clng(agintHyojiKensu)-1)\clng(agintHyojiKensu) %>ページ）
					</font></td></tr>
				</table></td>
			<td width="21%" align="left"><%=xButtonNext%></td>
<% ' -- add sta Rev 11.4.25 by y.ikematsu %>
			<td width="14%" align="right" nowrap>
				<table><tr><td width="30px" bgcolor="ffcc33" nowrap>&nbsp;</td><td>&nbsp;：未反映</td></tr></table>
			</td>
<% ' -- add end Rev 11.4.25 by y.ikematsu %>
		</tr>
		</table></td></tr>
	</table>
	
	<tr height="20px"><td>
	<!--見出し・明細部-->
	<TABLE WIDTH="100%" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" 
		   bordercolor		=<% = GF_TABLE_BORDERCOLOR %> 
		   bordercolordark	=<% = GF_TABLE_BORDERCOLORDARK %> 
		   bordercolorlight	=<% = GF_TABLE_BORDERCOLORLIGHT %>>
		<TR bgcolor=<% = GF_TABLE_TITLE %>  height=20px >
			<TD nowrap align=center colspan=2 >
				<FONT color=white>経費科目/補助科目</FONT></TD>
			<TD nowrap align=center rowspan=2 width="6%">
				<FONT color=white>基本額</FONT></TD>
			<TD nowrap align=center rowspan=2 width="5%">
				<FONT color=white>単価</FONT></TD>
			<TD nowrap align=center rowspan=2 width="5%">
				<FONT color=white>比率</FONT></TD>
			<TD nowrap align=center rowspan=2 width="5%">
				<FONT color=white>前回<BR>入力日</FONT></TD>
			<TD nowrap align=center rowspan=2 width="5%">
				<FONT color=white>前回<BR>入力値</FONT></TD>
			<TD nowrap align=center rowspan=2 width="8%">
				<FONT color=white>今回<BR>入力値</FONT></TD>
			<TD nowrap align=center rowspan=2 width="7%">
				<FONT color=white>使用量</FONT></TD>
			<TD nowrap align=center rowspan=2 width="5%">
				<FONT color=white>単位</FONT></TD>
<% ' -- add sta Rev 11.4.25 by y.ikematsu %>
			<TD nowrap align=center rowspan=2 width="5%">
				<FONT color=white>前年同月</FONT></TD>
			<TD nowrap align=center rowspan=2 width="5%">
				<FONT color=white>過去12ヶ月</FONT></TD>
<% ' -- add end Rev 11.4.25 by y.ikematsu %>
			<TD nowrap align=center rowspan=2 width="8%">
				<FONT color=white>実績金額</FONT></TD>
			<TD nowrap align=center colspan=2>
				<FONT color=white>週合計実績</FONT></TD>
			<TD nowrap align=center colspan=2>
				<FONT color=white>月合計実績</FONT></TD>
		</TR>
		<TR bgcolor=<% = GF_TABLE_TITLE %>  height=20px >
			<TD nowrap align=center width="4%">
				<FONT color=white>ｺｰﾄﾞ</FONT></TD>
			<TD nowrap align=center width="14%">
				<FONT color=white>名称</FONT></TD>
			<TD nowrap align=center width="7%">
				<FONT color=white>現在</FONT></TD>
			<TD nowrap align=center width="7%">
				<FONT color=white>変更後</FONT></TD>
			<TD nowrap align=center width="7%">
				<FONT color=white>現在</FONT></TD>
			<TD nowrap align=center width="7%">
				<FONT color=white>変更後</FONT></TD>
		</TR>
		
<%
'	Do
'		if (cint(apintSyukeiKamokuCD) = cint(agvalTempData(0,agintI))) or _
'			cint(agvalTempData(IDX_SYUKEIKAMOKUCD,agintI)) = 0 then
'			
'			if cint(agvalTempData(IDX_SYUKEIKAMOKUCD,agintI)) = 0 and apblnGokeiFlg = True then
	for agintI=0 to ubound(agvalTempData,2)
%>
				<!-- ﾌｯﾀ -->
				<!--経費科目名称-->
<!--				<tr bgcolor=<% = GF_TABLE_TITLE %>  height="20px">
					<TD height="20px" align="center" bgcolor="<% = GF_TABLE_SUBFIELD %>" colspan="4">
						<%' = cfSetSpace(apstrSyukeiKamokuNM) %>合計
					</TD>
					<TD height="20px" align="right" bgcolor=<%=GF_TABLE_FIELD %>>
						<font id="fntJissekiGoukei">
							<%'= formatnumber(agvalTempData(IDX_GOKEIKINGAKU,cint(agintI)-1),0,,,-1) %>
						</font>
						<INPUT type="hidden" name="hidJissekiGoukei<%=apintSyukeiKamokuCD%>" 
											value="<%' = agvalTempData(IDX_GOKEIKINGAKU,cint(agintI)-1) %>">
					</TD>
				</tr>
-->
<%
'				apblnGokeiFlg = False
'			end if
%>
			<!-- 明細 -->
<%			'補助科目ではない場合、目立つように表示：背景色等
			if agvalTempData(IDX_HKamokuCD,agintI) = "0" then %>
			<tr height="20px" bgcolor="#FEE5CD">
				<!--経費科目CD＆経費科目名称-->
				<td align=left colspan=2>
					<% = agvalTempData(IDX_KamokuCD,agintI) %>
					&nbsp;&nbsp;
					<% = cfSetSpace(agvalTempData(IDX_KamokuNM,agintI)) %>
				</td>
<%			else %>
			<tr height="20px" bgcolor=<% = GF_TABLE_FIELD %>>
				<!--補助科目CD-->
				<td align=right ><% = afSetSpace(agvalTempData(IDX_HKamokuCD,agintI)) %></td>
				<!--補助科目名称-->
				<td><% = cfSetSpace(agvalTempData(IDX_HKamokuNM,agintI)) %></td>
<%			end if %>
				<!--経費科目CD-->
				<INPUT type="hidden" name="hidKamokuCd<%=agintI%>" 
						value="<% = agvalTempData(IDX_KamokuCD,agintI) %>">
				<!--補助科目CD-->
				<INPUT type="hidden" name="hidHojoKamokuCd<%=agintI%>" 
						value="<% = agvalTempData(IDX_HKamokuCD,agintI) %>">
				<!--基本額-->
				<td align=right>
				<% if agvalTempData(IDX_KihonGk,agintI)="0" then %>
					&nbsp;
				<% else %>
					<% = formatnumber(agvalTempData(IDX_KihonGk,agintI),0,,,-1)  %>
				<% end if %>
				</td>
					<INPUT type="hidden" name="hidKihonGk<%=agintI%>" value="<%=agvalTempData(IDX_KihonGk,agintI)%>">
				<!--単価-->
				<td align=right>
				<% if agvalTempData(IDX_Tanka,agintI)="0" then %>
					&nbsp;
				<% else %>
					<% = agvalTempData(IDX_Tanka,agintI) %>
				<% end if %>
				</td>
					<INPUT type="hidden" name="hidTanka<%=agintI%>" value="<%=agvalTempData(IDX_Tanka,agintI)%>">
				<!--比率-->
				<td align=right>
				<% if agvalTempData(IDX_Hiritu,agintI)="0" then %>
					&nbsp;
				<% else %>
					<% = agvalTempData(IDX_Hiritu,agintI) %>
				<% end if %>
				</td>
					<INPUT type="hidden" name="hidHiritu<%=agintI%>" value="<%=agvalTempData(IDX_Hiritu,agintI)%>">
				<!--前回入力日-->
				<td align=center><% = cfSetSpace(agvalTempData(IDX_ZenNyuYMD,agintI)) %></td>
					<INPUT type="hidden" name="hidZenNyuYMD<%=agintI%>" value="<%=agvalTempData(IDX_ZenNyuYMD,agintI) %>">
				<!--前回入力値-->
				<td align=right>
				<%	if isnull(agvalTempData(IDX_ZenNyu,agintI)) then %>
					<% = cfSetSpace(agvalTempData(IDX_ZenNyu,agintI)) %>
				<%	else %>
					<% = formatnumber(agvalTempData(IDX_ZenNyu,agintI),3,,,-1) %>
				<%	end if %>
				</td>
					<INPUT type="hidden" name="hidZenNyu<%=agintI%>" value="<%=agvalTempData(IDX_ZenNyu,agintI) %>">
				<!--今回入力値-->
				<td align="center" >
				<%	if agvalTempData(IDX_Tanka,agintI)="0" then %>
						<INPUT type="hidden" name="txtKonNyu<%=agintI%>" value="<%=agvalTempData(IDX_KonNyu,agintI) %>">
				<%	else %>
<% ' -- upd sta Rev 11.4.25 by y.ikematsu %>
						<!-- INPUT name="txtKonNyu<%=agintI%>" style="text-align:right" style="WIDTH:100%" maxlength="11"
						value=
						"<% if isnull(agvalTempData(IDX_KonNyu,agintI)) then %>
							<%=agvalTempData(IDX_KonNyu,agintI) %>
						<% else %>
							<%=formatnumber(agvalTempData(IDX_KonNyu,agintI),3,,,-1) %>
						<% end if %>"
						onchange="afSetGokei('<%=agintI%>',frmMeisai.txtKonNyu<%=agintI%>.value,false,1);" onFocus="this.select();" -->
						<INPUT name="txtKonNyu<%=agintI%>" style="text-align:right" style="WIDTH:100%" maxlength="11"
						value=
						"<% if isnull(agvalTempData(IDX_KonNyu,agintI)) then %>
							<%=agvalTempData(IDX_KonNyu,agintI) %>
						<% else %>
							<%=formatnumber(agvalTempData(IDX_KonNyu,agintI),3,,,-1) %>
						<% end if %>"
						onchange="afSetGokei('<%=agintI%>',frmMeisai.txtKonNyu<%=agintI%>.value,false,1);afKingakuBGColorChange('<%=agintI%>');" 
						onFocus="this.select();">
<% ' -- upd end Rev 11.4.25 by y.ikematsu %>
				<%	end if %>
					<INPUT type="hidden" name="hidKonNyu<%=agintI%>" value="<%=agvalTempData(IDX_KonNyu,agintI) %>">
					<INPUT type="hidden" name="hidKonNyuNew<%=agintI%>" value="<%=agvalTempData(IDX_KonNyu,agintI) %>">
				</td>
				<!--使用量-->
				<td align=right >
				<%	if agvalTempData(IDX_Tanka,agintI)="0" then %>
						<INPUT type="hidden" name="txtSiyou<%=agintI%>" value="<%=agvalTempData(IDX_Siyou,agintI) %>">
				<%	else %>
<% ' -- upd sta Rev 11.4.25 by y.ikematsu %>
						<!-- INPUT name="txtSiyou<%=agintI%>" style="text-align:right" style="WIDTH:100%" 
						maxlength="11" value=
					"<%	if isnull(agvalTempData(IDX_Siyou,agintI)) then %>
						<%=agvalTempData(IDX_Siyou,agintI) %>
					<%	else %>
						<%=formatnumber(agvalTempData(IDX_Siyou,agintI),3,,,-1) %>
					<%	end if %>"
						onchange="afSetGokei('<%=agintI%>',frmMeisai.txtSiyou<%=agintI%>.value,false,2);"onFocus="this.select();" -->
						<INPUT name="txtSiyou<%=agintI%>" style="text-align:right" style="WIDTH:100%" 
						maxlength="11" value=
					"<%	if isnull(agvalTempData(IDX_Siyou,agintI)) then %>
						<%=agvalTempData(IDX_Siyou,agintI) %>
					<%	else %>
						<%=formatnumber(agvalTempData(IDX_Siyou,agintI),3,,,-1) %>
					<%	end if %>"
						onchange="afSetGokei('<%=agintI%>',frmMeisai.txtSiyou<%=agintI%>.value,false,2); afKingakuBGColorChange('<%=agintI%>');" 
						onFocus="this.select();">
<% ' -- upd end Rev 11.4.25 by y.ikematsu %>
				<%	end if %>
					<INPUT type="hidden" name="hidSiyou<%=agintI%>" value="<%=agvalTempData(IDX_Siyou,agintI) %>">
					<INPUT type="hidden" name="hidSiyouNew<%=agintI%>" value="<%=agvalTempData(IDX_Siyou,agintI) %>">

					<font id="fntSiyou">
					<%'  if (isnumeric(agvalTempData(IDX_ZenNyu,agintI)) and agvalTempData(IDX_ZenNyu,agintI)<>0) and isnumeric(agvalTempData(IDX_KonNyu,agintI)) then %>
						<%'=formatnumber(agvalTempData(IDX_ZenNyu,agintI) - agvalTempData(IDX_KonNyu,agintI),3,,,-1) %>
					<%'  else %>
						<%'=formatnumber(agvalTempData(IDX_Siyou,agintI),3,,,-1) %>
					<%'  end if %>
					</font>
				</td>
				<!--単位名称-->
				<td align="center"><% = cfSetSpace(agvalTempData(IDX_TaniNM,agintI)) %></td>

			<% 'add sta Rev 11.4.25 by y.ikematsu %>
				<!-- 前年同月 -->
				<td align="right">
				<% if agvalTempData(IDX_ZennenDogetu,agintI)="0" then %>
					&nbsp;
				<% else %>
					<% = formatnumber(agvalTempData(IDX_ZennenDogetu,agintI),0,,,-1)  %>
				<% end if %>
				</td>
				
				<!-- 過去12ヶ月平均 -->
				<td align="right">
				<% if agvalTempData(IDX_Kako12month,agintI)="0" then %>
					&nbsp;
				<% else %>
					<% = formatnumber(agvalTempData(IDX_Kako12month,agintI),0,,,-1)  %>
				<% end if %>
				</td>
			<% 'add end Rev 11.4.25 by y.ikematsu %>
				
				<%	
				apintCulcDmy=agvalTempData(IDX_Kingaku,agintI)
				apintCulcDmyWeek=agvalTempData(IDX_WeekKei,agintI)
				apintCulcDmyMonth=agvalTempData(IDX_MonthKei,agintI)
				%>
				<!--実績金額-->
				<%
				' add sta Rev 11.4.25 by y.ikematsu	
					' 実績金額と実績金額元の値が異なる場合、背景色をオレンジに設定する
					agstrKingakuBGColor = "background-color:#ffcc33"

					' 実績金額と実績金額元が同じ場合、背景色なし
					if not isnull(apintCulcDmy) and not isnull(agvalTempData(IDX_KinMoto,agintI)) then
						' 実績金額、金額元ともにNOT NULLの場合
						if clng(apintCulcDmy) = clng(agvalTempData(IDX_KinMoto,agintI)) then
							agstrKingakuBGColor = ""
						end if
					elseif (isnull(apintCulcDmy) = true or apintCulcDmy = "0") and (isnull(agvalTempData(IDX_KinMoto,agintI)) = true or agvalTempData(IDX_KinMoto,agintI) = "0") then
						' 実績金額、金額元ともにNULLの場合
						agstrKingakuBGColor = ""
					end if
				' add end Rev 11.4.25 by y.ikematsu
				%>
				<td align="center" >
				<% 'upd sta Rev 11.4.25 by y.ikematsu %>
					<!-- INPUT name="txtJisseki<%=agintI%>" style="text-align:right;" style="WIDTH:100%" maxlength="9"
					value= "<% if apintCulcDmy="0" OR isnull(apintCulcDmy) then'if (apintCulcFlg=1 AND apintCulcDmy="0") OR isnull(apintCulcDmy) then %>
							<% else %>
								<%= formatnumber(apintCulcDmy,0,,,-1) %>
							<% end if %>"
					onchange="afSetGokei('<%=agintI%>',frmMeisai.txtJisseki<%=agintI%>.value,false,3);" onFocus="this.select();" -->
					
					<INPUT name="txtJisseki<%=agintI%>" style="text-align:right;" style="WIDTH:100%;<%=agstrKingakuBGColor%>" maxlength="9"
					value= "<% if apintCulcDmy="0" OR isnull(apintCulcDmy) then'if (apintCulcFlg=1 AND apintCulcDmy="0") OR isnull(apintCulcDmy) then %>
							<% else %>
								<%= formatnumber(apintCulcDmy,0,,,-1) %>
							<% end if %>"
					onchange="afSetGokei('<%=agintI%>',frmMeisai.txtJisseki<%=agintI%>.value,false,3); afKingakuBGColorChange('<%=agintI%>');" 
					onFocus="this.select();">
					
					<!--実績金額-->
					<INPUT type="hidden" name="hidJissekiMoto<%=agintI%>" value="<%=agvalTempData(IDX_KinMoto,agintI)%>">
					<INPUT type="hidden" name="hidJisseki<%=agintI%>" value="<%=apintCulcDmy%>">
					<INPUT type="hidden" name="hidRironJisseki<%=agintI%>" value="<%=agvalTempData(25,agintI)%>">
				</td>
				<!--週合計実績-->
				<td align=right><% = formatnumber(agvalTempData(IDX_WeekMoto,agintI),0,,,-1) %></td>
				<td align=right><font id="fntWeekKei"><% = formatnumber(apintCulcDmyWeek,0,,,-1) %></font>
					<!--週合計実績-->
					<INPUT type="hidden" name="hidWeekJisseki<%=agintI%>" value="<%=agvalTempData(IDX_WeekMoto,agintI)%>">
					<INPUT type="hidden" name="hidWeekJissekiNew<%=agintI%>" value="<%=apintCulcDmyWeek%>">
				</td>
				<!--月合計実績-->
				<td align=right><% = formatnumber(agvalTempData(IDX_MonthMoto,agintI),0,,,-1) %></td>
				<td align=right><font id="fntMonthKei"><% = formatnumber(apintCulcDmyMonth,0,,,-1) %></font>
					<!--月合計実績-->
					<INPUT type="hidden" name="hidMonthJisseki<%=agintI%>" value="<%=agvalTempData(IDX_MonthMoto,agintI)%>">
					<INPUT type="hidden" name="hidMonthJissekiNew<%=agintI%>" value="<%=apintCulcDmyMonth%>">
				</td>
				<!--科目実績更新日付-->
				<INPUT type="hidden" name="hidUpdYMD<%=agintI%>" value="<%=agvalTempData(IDX_UpdYMD,agintI)%>">
				<!--税区分-->
				<INPUT type="hidden" name="hidZeiKbn<%=agintI%>" value="<%=agvalTempData(IDX_ZeiKbn,agintI)%>">
			</tr>

<%
'			apintSyukeiKamokuCD = agvalTempData(IDX_SYUKEIKAMOKUCD,agintI)
'			apstrSyukeiKamokuNM = agvalTempData(IDX_SYUKEIKAMOKUNM,agintI)

'			if not isnull(apintCulcDmy) then
'				aglngGokei = aglngGokei + clng(apintCulcDmy)								'実績金額の合計
'			end if
'
'			aglngWeekKeiMoto = aglngWeekKeiMoto + clng(agvalTempData(IDX_WeekKei,agintI))	'実績金額の週合計元
'			aglngWeekKei = aglngWeekKei + clng(apintCulcDmyWeek)							'実績金額の週合計
'
'			aglngMonthKeiMoto = aglngMonthKeiMoto + clng(agvalTempData(IDX_MonthKei,agintI))'実績金額の月合計元
'			aglngMonthKei = aglngMonthKei + clng(apintCulcDmyMonth)							'実績金額の月合計

'			agintI = agintI + 1
'		else
'			if 	apblnGokeiFlg = False then
%>
				<!-- ﾍｯﾀﾞ -->
<!--				<tr bgcolor=<% = GF_TABLE_TITLE %> height="20px">
-->					<!--経費科目CD-->
<!--					<TD height="20px" bgcolor="<% = GF_TABLE_SUBFIELD %>" align="right">
						<%'=agvalTempData(IDX_SYUKEIKAMOKUCD,agintI) %>
					</TD>
-->					<!--経費科目名称-->
<!--					<TD height="20px" bgcolor="<% = GF_TABLE_SUBFIELD %>" colspan="4">
						<%'=cfSetSpace(agvalTempData(IDX_SYUKEIKAMOKUNM,agintI)) %>
					</TD>
				</tr>
-->
<%
'				apintSyukeiCnt = cint(apintSyukeiCnt) + 1
'				apintSyukeiKamokuCD = agvalTempData(IDX_SYUKEIKAMOKUCD,agintI)
'				apstrSyukeiKamokuNM = agvalTempData(IDX_SYUKEIKAMOKUNM,agintI)
'				apblnGokeiFlg = True
'			else
%>
				<!-- ﾌｯﾀ -->
<!--				<tr bgcolor=<% = GF_TABLE_TITLE %>  height="20px">
-->					<!--経費科目名称-->
<!--					<TD height="20px" align="center" bgcolor="<% = GF_TABLE_SUBFIELD %>" colspan="4">
						<% = cfSetSpace(apstrSyukeiKamokuNM) %>合計
					</TD>
					<TD height="20px" align="right" bgcolor=<%=GF_TABLE_FIELD %>>
						<font id="fntJissekiGoukei">
							<%'= formatnumber(agvalTempData(IDX_GOKEIKINGAKU,cint(agintI)-1),0,,,-1) %>
						</font>
						<INPUT type="hidden" name="hidJissekiGoukei<%=apintSyukeiKamokuCD%>" 
											value="<%' = agvalTempData(IDX_GOKEIKINGAKU,cint(agintI)-1) %>">
					</TD>
				</tr>
-->
<%
'				apblnGokeiFlg = False
'			end if 
'			
'		end if
'
'	Loop Until agintI > ubound(agvalTempData,2)
	next

'	'集計科目合計が最終行の場合
'	if apblnGokeiFlg = True then
%>					
		<!-- ﾌｯﾀ -->
<!--		<tr bgcolor=<% = GF_TABLE_TITLE %> height="20px">
-->			<!--経費科目名称-->
<!--			<TD height=20px align="center" bgcolor="<% = GF_TABLE_SUBFIELD %>" colspan="4">
				<% = cfSetSpace(apstrSyukeiKamokuNM) %>合計
			</TD>
			<TD height=20px align=right bgcolor="<%=GF_TABLE_FIELD %>">
				<font id="fntJissekiGoukei">
					<%'= formatnumber(agvalTempData(IDX_GOKEIKINGAKU,cint(agintI)-1),0,,,-1) %>
				</font>
				<INPUT type="hidden" name="hidJissekiGoukei<%=apintSyukeiKamokuCD%>" 
									value="<%' = agvalTempData(IDX_GOKEIKINGAKU,cint(agintI)-1) %>">
			</TD>
		</tr>
-->
<%
'	end if

'	'集計ｶｳﾝﾄの最大値
'	agintMaxSyukei = apintSyukeiCnt

	for agintI=0 to ubound(agvalTempData2,2)
		'合計欄用の金額積上げ
		if isnull(agvalTempData2(IDX_Kingaku,agintI)) = false then
			aglngGokei = aglngGokei + clng(agvalTempData2(IDX_Kingaku,agintI))				'実績金額の合計
		end if

		aglngWeekKeiMoto = aglngWeekKeiMoto + clng(agvalTempData2(IDX_WeekMoto,agintI))		'実績金額の週合計元
		aglngWeekKei = aglngWeekKei + clng(agvalTempData2(IDX_WeekKei,agintI))				'実績金額の週合計

		aglngMonthKeiMoto = aglngMonthKeiMoto + clng(agvalTempData2(IDX_MonthMoto,agintI))	'実績金額の月合計元
		aglngMonthKei = aglngMonthKei + clng(agvalTempData2(IDX_MonthKei,agintI))			'実績金額の月合計
		
' -- add sta Rev 11.4.25 by y.ikematsu
		'前年同月、過去12ヶ月平均の合計値を集計する
		aglngZennenKei = aglngZennenKei + clng(agvalTempData2(IDX_ZennenDogetu,agintI))     '前年同月実績の合計
		aglngKako12Kei = aglngKako12Kei + clng(agvalTempData2(IDX_Kako12month,agintI))  '過去12ヶ月実績の合計
' -- add end Rev 11.4.25 by y.ikematsu
		
	next
%>
		<tr>
			<td height="20px" align="center" bgcolor="<% = GF_TABLE_TITLE %>" colspan="10">
				<FONT color=white>合計</FONT>
			</td>
<% ' -- add sta Rev 11.4.25 by y.ikematsu %>
			<td align="right" bgcolor="<% = GF_TABLE_FIELD %>">
				<font id="fntZennenGoukei"><% = formatnumber(aglngZennenKei,0,,,-1) %></font>
			</td>
			<td align="right" bgcolor="<% = GF_TABLE_FIELD %>">
				<font id="fntHeikinGoukei"><% = formatnumber(aglngKako12Kei,0,,,-1) %></font>
			</td>
<% ' -- add end Rev 11.4.25 by y.ikematsu %>
			<td align="right" bgcolor="<% = GF_TABLE_FIELD %>">
				<font id="fntGoukei"><% = formatnumber(aglngGokei,0,,,-1) %></font>
				<INPUT type="hidden" name="hidGokei" value="<% = aglngGokei %>">
			</td>
			<td align="right" bgcolor="<% = GF_TABLE_FIELD %>">
				<font id="fntWeekGoukeiMoto"><% = formatnumber(aglngWeekKeiMoto,0,,,-1) %></font>
				<INPUT type="hidden" name="hidWeekGokeiMoto" value="<% = aglngWeekKeiMoto %>">
			</td>
			<td align="right" bgcolor="<% = GF_TABLE_FIELD %>">
				<font id="fntWeekGoukei"><% = formatnumber(aglngWeekKei,0,,,-1) %></font>
				<INPUT type="hidden" name="hidWeekGokei" value="<% = aglngWeekKei %>">
			</td>
			<td align="right" bgcolor="<% = GF_TABLE_FIELD %>">
				<font id="fntMonthGoukeiMoto"><% = formatnumber(aglngMonthKeiMoto,0,,,-1) %></font>
				<INPUT type="hidden" name="hidMonthGokeiMoto" value="<% = aglngMonthKeiMoto %>">
			</td>
			<td align="right" bgcolor="<% = GF_TABLE_FIELD %>">
				<font id="fntMonthGoukei"><% = formatnumber(aglngMonthKei,0,,,-1) %></font>
				<INPUT type="hidden" name="hidMonthGokei" value="<% = aglngMonthKei %>">
			</td>
		</tr>
		
	</TABLE>
	</td></tr>
	</TABLE>

	<INPUT type="hidden" name="hidKigyoCd"		value="<% = aglngKigyoCd %>">			<!--企業CD-->
	<INPUT type="hidden" name="hidUserId"		value="<% = agstrUserId %>">			<!--ﾕｰｻﾞｰID-->
	<INPUT type="hidden" name="selTenpo"		value="<% = aglngTenpoCd %>">			<!--店舗CD-->
	<INPUT type="hidden" name="selKamoku"		value="<% = agintKamokuCD %>">			<!--科目CD-->
	<INPUT type="hidden" name="hidMaxSyukei"	value="<% = agintMaxSyukei %>">			<!--企業CD-->
	<INPUT type="hidden" name="TaishoDay"		value="<%= agstrTaishobi %>">			<!--年月日-->

	<INPUT type="hidden" name="hidDefaultDay"	value="<%= agstrDefaultDay %>">			<!--初期表示日：月次＝月末／週次＝週末／日次＝当日-->
	<INPUT type="hidden" name="hidKihonCulcFlg"	value="<%= aglngKihonCulcFlg %>">		<!--基本額・比率計算加味判定フラグ(月次＝月末／週次＝週末か判定)-->
	<INPUT type="hidden" name="hidGetuMatuFlg"	value="<%= aglngGetuMatuFlg %>">		<!--月末判定フラグ(月末日か判定)-->

	<INPUT type="hidden" name="hidZeiritu"		value="<%= aglngZeiritu %>">			<!--税率-->

	<INPUT type="hidden" name="hidUpFlg"		value="0">								<!--更新ﾌﾗｸﾞ-->
	<INPUT type="hidden" name="hidRecCnt"		value="<%= cint(agintI)-1 %>">			<!--ﾚｺｰﾄﾞｶｳﾝﾄ-->

	<input type="hidden" name="selKensu"		value="<%=Request("selKensu")%>">		<!--表示件数-->
	<input type="hidden" name="radSort"			value="<%=Request("radSort")%>">		<!--表示順-->
	<input type="hidden" name="hidRecNum"		value="<%=aglngRecNum%>">
	<input type="hidden" name="hidPageHoukou">

	<input type="hidden" name="hidNissu"		value="<%=agstrNissu%>">				<!--月度日数-->
	<input type="hidden" name="hidKeiNissu"		value="<%=agstrKeiNissu%>">				<!--対象日の経過日数-->

	<input type="hidden" name="hidChikuCd"		value="<%=aglngChikuCd%>">				<!--地区CD-->
	<input type="hidden" name="hidWeekFst"		value="<%=agstrWeekFst%>">				<!--週初曜日-->
	<input type="hidden" name="hidMarumeKbn"	value="<%=agstrMarumeKbn%>">			<!--丸め区分-->
	<input type="hidden" name="hidGetudoFlg"	value="<%=agstrGetudoFlg%>">			<!--月度ﾌﾗｸﾞ-->

    <input type="hidden" name="hidSessionID"	value="<%=agstrSessionID%>">			<!--ｾｯｼｮﾝID-->
    <input type="hidden" name="hidSysDate"		value="<%=agstrSysDate %>">				<!--作成日付-->

    <input type="hidden" name="hidPageMeisaiSu"	value="<%=aglngPageMeisaiSu %>">		<!--ページ明細件数-->
    <input type="hidden" name="hidWorkCnt"		value="<%=aglngWorkCnt %>">				<!--ワークテーブル明細件数-->

<%
	if aglngGetuMatuFlg = 1 then
		select case agstrNichijiKbn		'日次区分
		case "1"	'週次
			for agintI=0 to ubound(agstrWeekNissu)
%>
			<input type="hidden" name="hidWeekNissu" value="<%=agstrWeekNissu(agintI) %>">	<!--対象月度の各週の日数：MAX6週-->
			<input type="hidden" name="hidWeekUriage"value="<%=agstrWeekUriage(agintI) %>">	<!--対象月度の各週の売上：MAX6週-->
<%
			next
		case "2"	'日次
			for agintI=0 to ubound(agstrNichiUriage)
%>
			<input type="hidden" name="hidNichiUriage" value="<%=agstrNichiUriage(agintI) %>">	<!--対象月度の日々の売上：MAX31日-->
<%
			next
		end select
	end if
%>


	</form>
	</BODY>
	</HTML>
	
<script language="JavaScript">
<!--
<%
	call csFuncIsCode
%>

function afKousinChk()
{
var i=0;

<%	for agintI = 0 to ubound(agvalTempData,2)
%>
		if (afSetGokei(i,document.frmMeisai.elements['txtJisseki' + i].value,true)==false){
			return false;
		};
		i=i+1;

<%
	 next
%>
	return true;
}
-->
</script>
<%
end sub
%>

<%
function afWkKoushin()
'************************************************************************
'*  関数名　　: function afWkKoushin() 
'*  版数　　　: 001
'*  機能概要　: ワークテーブルを更新
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2006/03/09 Ver 001 版数を001とする  toho大森
'************************************************************************
Dim xSql		'SQL
Dim xIdx
Dim xKamokuCd
Dim xHojoKamokuCd
Dim xKonNyu
Dim xJisseki
Dim xSiyou
Dim xWeekJisseki
Dim xMonthJisseki

Dim xKihonGk
Dim xTanka
Dim xHiritu

Dim xUpdateFlg

on error resume next

	afWkKoushin = false

	objConn.BeginTrans		'ﾄﾗﾝｻﾞｸｼｮﾝ開始

	for xIdx=0 to aglngPageMeisaiSu
		xUpdateFlg=0	'初期化

		xKamokuCd=Request("hidKamokuCd" & xIdx)
		xHojoKamokuCd=Request("hidHojoKamokuCd" & xIdx)
		xKonNyu=Request("hidKonNyuNew" & xIdx)
		if xKonNyu="" then xKonNyu="NULL"
		xJisseki=Request("hidJisseki" & xIdx)
		if xJisseki="" then xJisseki="NULL"
		xSiyou=Request("hidSiyouNew" & xIdx)
		if xSiyou="" then xSiyou="NULL"
		xWeekJisseki=Request("hidWeekJissekiNew" & xIdx)
		xMonthJisseki=Request("hidMonthJissekiNew" & xIdx)

		xKihonGk=Request("hidKihonGk" & xIdx)
		xTanka=Request("hidTanka" & xIdx)
		xHiritu=Request("hidHiritu" & xIdx)

'		'基本額・単価・比率が0の場合、更新非対象
'		if xKihonGk="0" and xTanka="0" and xHiritu="0" then xUpdateFlg=1
'		'単価0以外で且つ使用量が空白の場合、更新非対象
'		if xTanka<>"0" and xSiyou="NULL" then xUpdateFlg=1

		if xUpdateFlg=0 then
			xSql = "UPDATE WF_経費実績入力 SET "
			xSql = xSql & " 今回入力値 = " & xKonNyu & ", "
			xSql = xSql & " 実績金額 = " & xJisseki & ", "
			xSql = xSql & " 使用量 = " & xSiyou & ", "
			xSql = xSql & " 週実績金額 = " & xWeekJisseki & ", "
			xSql = xSql & " 月実績金額 = " & xMonthJisseki & " "
			xSql = xSql & " WHERE SESSIONID = '" & agstrSessionID & "'"
			xSql = xSql & "  AND  作成日時 = '" & agstrSysDate & "'"
			xSql = xSql & "  AND  企業CD = " & aglngKigyoCd & " "
			xSql = xSql & "  AND  店舗CD = " & aglngTenpoCd & " "
			xSql = xSql & "  AND  年月日 = '" & agstrTaishobi & "' "
			xSql = xSql & "  AND  科目CD = " & xKamokuCd & " "
			xSql = xSql & "  AND  補助科目CD = " & xHojoKamokuCd & " "
			objConn.execute xSql
		
			'ｴﾗｰﾁｪｯｸ
			if err <> 0 then
				objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
				Call csOutputLogTxt(Err.Number, "afWkKoushin(): " & Err.Description & " : " & xSql, "Error", SESSION("PROCID"))
				call asMsgHTML(4)
				exit function
			end if
		end if
	next
	
	objConn.CommitTrans	'ｺﾐｯﾄ
	afWkKoushin = true
	
End function
%>

<%
function afUpdate()
'************************************************************************
'*  関数名　　: function afUpdate()
'*  版数　　　: 001
'*  機能概要　: 更新処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2000/12/01 Ver 001 版数を001とする  by 大谷
'************************************************************************
	Dim apintIndex
	Dim apintValue
	Dim apintFlg
	Dim apintRecCont

	Dim apstrSysDate
	Dim xSql

	Dim xUpdateFlg

'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
On Error Resume Next
	
	afUpdate=false

	apstrSysDate = cfSetDateTime()

'	'DB接続
'	call cfConnectDatabase

	xSql = "SELECT  "
	xSql = xSql & "科目CD,補助科目CD,実績金額,今回入力値,使用量,科目実績更新日付,今回入力値元, "
	xSql = xSql & "基本額,単価,比率 "
	xSql = xSql & "FROM WF_経費実績入力 "
	xSql = xSql & "WHERE SESSIONID='" & agstrSessionID & "' "
	xSql = xSql & "AND   作成日時='" & agstrSysDate & "' "

	'検索データの取得
	agintResultFlg = cfMkArraySearchData(xSql,agintRcdCnt,agvalTempData,false)
	select case agintResultFlg
	'データ無し処理
	case SQL_DATA_NONE
		call asMsgHTML(2)
	'他ユーザからのデータ削除時の処理
	case SQL_DATA_DEL
		call asMsgHTML(3)
	case SQL_NG
		Call csOutputLogTxt(Err.Number, "afUpdate(): " & Err.Description & " : " & xSql, "Error", SESSION("PROCID"))
		call asMsgHTML(4)
	end select

'	for apintIndex = 0 to cint(Request("hidRecCnt"))
'		'F_経費実績F
'		if Request("txtJisseki" & apintIndex) <> "0" OR Request("txtKonNyu" & apintIndex) <> "0" then
'			if afKousinChk(Request("hidKamokuCd" & apintIndex), _
'				Request("hidHojoKamokuCd" & apintIndex),apintIndex,apstrSysDate) = false then
	for apintIndex = 0 to ubound(agvalTempData,2)
		'F_経費実績F
''		if agvalTempData(2,apintIndex) <> "0" OR agvalTempData(3,apintIndex) <> "0" then
'		if agvalTempData(2,apintIndex) <> "0" OR agvalTempData(4,apintIndex) <> "0" then

		xUpdateFlg=0
'		'基本額・単価・比率が0の場合、更新非対象
'		if agvalTempData(7,apintIndex)="0" and agvalTempData(8,apintIndex)="0" and agvalTempData(9,apintIndex)="0" then xUpdateFlg=1
'		'単価0以外で且つ使用量が空白の場合、更新非対象
'		if agvalTempData(8,apintIndex)<>"0" and isnull(agvalTempData(4,apintIndex)) then xUpdateFlg=1
		'使用量も実績もNULLの場合、更新非対象
		if isnull(agvalTempData(2,apintIndex)) and isnull(agvalTempData(4,apintIndex)) then xUpdateFlg=1

		if xUpdateFlg=0 then
			if afKousinChk(agvalTempData(0,apintIndex),agvalTempData(1,apintIndex), _
						   agvalTempData(2,apintIndex),agvalTempData(4,apintIndex), _
						   apintIndex,apstrSysDate) = false then
				apintFlg = 0
				exit for
			end if
'		'Delete
'		else
'			xStr = "DELETE F_経費実績F "
'			xStr = xStr & " WHERE 企業CD=" & aglngKigyoCd
'			xStr = xStr & " AND 店舗CD =" & aglngTenpoCd
'			xStr = xStr & " AND 年月日 ='" & agstrTaishobi & "'"
''			xStr = xStr & " AND 科目CD =" & Request("hidKamokuCd" & apintIndex)
''			xStr = xStr & " AND 補助科目CD =" & Request("hidHojoKamokuCd" & apintIndex)
'			xStr = xStr & " AND 科目CD =" & agvalTempData(0,apintIndex)
'			xStr = xStr & " AND 補助科目CD =" & agvalTempData(1,apintIndex)
'		end if

			select case cfExecSql(xStr)
			case false
				'エラー
				apintFlg = 2
				exit for
			case true 
			end select

		end if

		xUpdateFlg=0
'		'F_科目入力実績F
'		if Request("txtJisseki" & apintIndex) <> "0" OR Request("txtKonNyu" & apintIndex) <> "0" then
'			if afKousinChk2(Request("hidKamokuCd" & apintIndex), _
'				Request("hidHojoKamokuCd" & apintIndex),apintIndex,apstrSysDate) = false then
		'F_科目入力実績F
''		if agvalTempData(2,apintIndex) <> "0" OR agvalTempData(3,apintIndex) <> "0" then
'		if agvalTempData(6,apintIndex) <> "0" OR agvalTempData(3,apintIndex) <> "0" then
		'今回入力値がNULLの場合、更新非対象
		if isnull(agvalTempData(3,apintIndex)) then xUpdateFlg=1

		if xUpdateFlg=0 then
			if afKousinChk2(agvalTempData(0,apintIndex),agvalTempData(1,apintIndex), _
							agvalTempData(2,apintIndex),agvalTempData(3,apintIndex), _
							agvalTempData(5,apintIndex),agvalTempData(6,apintIndex), _
							apintIndex,apstrSysDate) = false then
				apintFlg = 0
				exit for
			end if
'		'Delete
'		else
'			xStr = "DELETE F_科目入力実績F "
'			xStr = xStr & " WHERE 企業CD=" & aglngKigyoCd
''			xStr = xStr & " AND 科目CD =" & Request("hidKamokuCd" & apintIndex)
''			xStr = xStr & " AND 補助科目CD =" & Request("hidHojoKamokuCd" & apintIndex)
'			xStr = xStr & " AND 科目CD =" & agvalTempData(0,apintIndex)
'			xStr = xStr & " AND 補助科目CD =" & agvalTempData(1,apintIndex)
'		end if

			select case cfExecSql(xStr)
			case false
				'エラー
				apintFlg = 2
				exit for
			case true 
			end select

		end if
	next
	
	Select Case apintFlg
	Case "0","2"
		if apintFlg = "2" then
			CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		end if
		'ﾛｰﾙﾊﾞｯｸ
		objConn.RollbackTrans	
'		'データベース接続解除
'		call cfCloseDatabase
		'ﾒｯｾｰｼﾞ表示
		Call csOutputLogTxt(Err.Number, "afUpdate(): " & Err.Description & " : " & xStr, "Error", SESSION("PROCID"))
		call asMsgHTML(4)
		exit function
	Case else
'		'データベース接続解除
'		call cfCloseDatabase
	end Select
	
	afUpdate=true
	
end function
%>

<%
'Function afKousinChk(apintKamokuCd,apintHojyoKamokuCd,apintIndex,apstrSysDate)
Function afKousinChk(apintKamokuCd,apintHojyoKamokuCd,apintJisseki,apintSiyou,apintIndex,apstrSysDate)
'************************************************************************
'*  関数名　　: Function afKousinChk() 
'*  版数　　　: 001
'*  機能概要　: 更新前ﾁｪｯｸ
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/12/01 Ver 001 版数を001とする  by 大谷
'************************************************************************
	Dim apintData

	afKousinChk = false

	if isnull(apintJisseki) then apintJisseki="NULL"
	if isnull(apintSiyou) then apintSiyou="NULL"

	xStr = "SELECT 企業CD FROM F_経費実績F "
	xStr = xStr & " WHERE 企業CD=" & aglngKigyoCd & " "
	xStr = xStr & " AND   店舗CD=" & aglngTenpoCd & " "
	xStr = xStr & " AND   年月日='" & agstrTaishobi & "' "
	xStr = xStr & " AND   科目CD=" & apintKamokuCd & " "
	xStr = xStr & " AND   補助科目CD=" & apintHojyoKamokuCd

	select case cfGetSearchData(xStr,apintData,false)
	'データ無し処理
	case SQL_DATA_NONE
		xStr = "INSERT INTO F_経費実績F ("
		xStr = xStr & "企業CD,"
		xStr = xStr & "店舗CD,"
		xStr = xStr & "年月日,"
		xStr = xStr & "科目CD,"
		xStr = xStr & "補助科目CD,"
		xStr = xStr & "実績金額,"
		xStr = xStr & "使用量,"
		xStr = xStr & "ﾕｰｻﾞID,"
		xStr = xStr & "更新日付"
		xStr = xStr & ") VALUES ("
		xStr = xStr & aglngKigyoCd & ","							'企業CD
		xStr = xStr & aglngTenpoCd & ","							'店舗CD
		xStr = xStr & "'" & agstrTaishobi & "',"					'年月日
'		xStr = xStr & Request("hidKamokuCd" & apintIndex) & ","		'科目CD
'		xStr = xStr & Request("hidHojoKamokuCd" & apintIndex) & ","	'補助科目CD
'		xStr = xStr & Request("hidJisseki" & apintIndex) & ","		'実績金額
'		xStr = xStr & Request("hidSiyouNew" & apintIndex) & ","		'使用量
		xStr = xStr & apintKamokuCd & ","							'科目CD
		xStr = xStr & apintHojyoKamokuCd & ","						'補助科目CD
		xStr = xStr & apintJisseki & ","							'実績金額
		xStr = xStr & apintSiyou & ","								'使用量
		xStr = xStr & "'" & agstrUserId & "',"
		xStr = xStr & "'" & apstrSysDate & "')"
	case SQL_NG
		Call csOutputLogTxt(Err.Number, "afKousinChk(): " & Err.Description & " : " & xStr, "Error", SESSION("PROCID"))
		call asMsgHTML(4)
		exit function
	'HTML文作成
	case else
		xStr = "UPDATE F_経費実績F SET"
'		xStr = xStr & " 実績金額=" & Request("hidJisseki" & apintIndex) & ","
'		xStr = xStr & " 使用量=" & Request("hidSiyouNew" & apintIndex) & ","
		xStr = xStr & " 実績金額=" & apintJisseki & ","
		xStr = xStr & " 使用量=" & apintSiyou & ","
		xStr = xStr & " ﾕｰｻﾞID='" & agstrUserId & "',"
		xStr = xStr & " 更新日付='" & apstrSysDate & "'"
		xStr = xStr & " WHERE 企業CD=" & aglngKigyoCd
		xStr = xStr & " AND   店舗CD =" & aglngTenpoCd
		xStr = xStr & " AND   年月日 ='" & agstrTaishobi & "'"
'		xStr = xStr & " AND   科目CD =" & Request("hidKamokuCd" & apintIndex)
'		xStr = xStr & " AND   補助科目CD =" & Request("hidHojoKamokuCd" & apintIndex)
		xStr = xStr & " AND   科目CD =" & apintKamokuCd
		xStr = xStr & " AND   補助科目CD =" & apintHojyoKamokuCd
	end select

	afKousinChk = true

end Function
%>

<%
Function afKousinChk2(apintKamokuCd,apintHojyoKamokuCd,apintJisseki,apintKonNyu,apintUpdYMD,apintKonNyuMoto,apintIndex,apstrSysDate)
'************************************************************************
'*  関数名　　: Function afKousinChk2() 
'*  版数　　　: 001
'*  機能概要　: 更新前ﾁｪｯｸ
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/03/13 Ver 001 版数を001とする  by toho大森
'************************************************************************
	Dim apintData

	afKousinChk2 = false

	if isnull(apintJisseki) then apintJisseki="NULL"
	if isnull(apintKonNyu) then apintKonNyu="NULL"
	if isnull(apintKonNyuMoto) then apintKonNyuMoto="NULL"

	xStr = "SELECT 企業CD FROM F_科目入力実績F "
	xStr = xStr & " WHERE 企業CD=" & aglngKigyoCd & " "
	xStr = xStr & " AND   店舗CD=" & aglngTenpoCd & " "
	xStr = xStr & " AND   科目CD=" & apintKamokuCd & " "
	xStr = xStr & " AND   補助科目CD=" & apintHojyoKamokuCd
	xStr = xStr & " AND   入力年月日='" & year(agstrTaishobi) & "/" & right("0" & month(agstrTaishobi),2) & "/" & right("0" & day(agstrTaishobi),2) & "' "

	select case cfGetSearchData(xStr,apintData,false)
	'データ無し処理
	case SQL_DATA_NONE
		xStr = "INSERT INTO F_科目入力実績F ("
		xStr = xStr & "企業CD,"
		xStr = xStr & "店舗CD,"
		xStr = xStr & "科目CD,"
		xStr = xStr & "補助科目CD,"
		xStr = xStr & "入力年月日,"
		xStr = xStr & "入力値,"
		xStr = xStr & "ﾕｰｻﾞID,"
		xStr = xStr & "更新日付"
		xStr = xStr & ") VALUES ("
		xStr = xStr & aglngKigyoCd & ","							'企業CD
		xStr = xStr & aglngTenpoCd & ","							'店舗CD
		xStr = xStr & apintKamokuCd & ","							'科目CD
		xStr = xStr & apintHojyoKamokuCd & ","						'補助科目CD
		xStr = xStr & "'" & year(agstrTaishobi) & "/" & right("0" & month(agstrTaishobi),2) & "/" & right("0" & day(agstrTaishobi),2) & "',"	'入力年月日
		xStr = xStr & apintKonNyu & ","								'入力値
		xStr = xStr & "'" & agstrUserId & "',"
		xStr = xStr & "'" & apstrSysDate & "')"
	case SQL_NG
		Call csOutputLogTxt(Err.Number, "afKousinChk2(): " & Err.Description & " : " & xStr, "Error", SESSION("PROCID"))
		call asMsgHTML(4)
		exit function
	'HTML文作成
	case else
		xStr = "UPDATE F_科目入力実績F SET"
'		xStr = xStr & " 入力年月日='"  & year(agstrTaishobi) & "/" & right("0" & month(agstrTaishobi),2) & "/" & right("0" & day(agstrTaishobi),2) & "',"
		xStr = xStr & " 入力値=" & apintKonNyu & ","
		xStr = xStr & " ﾕｰｻﾞID='" & agstrUserId & "',"
		xStr = xStr & " 更新日付='" & apstrSysDate & "'"
		xStr = xStr & " WHERE 企業CD=" & aglngKigyoCd
		xStr = xStr & " AND   店舗CD =" & aglngTenpoCd
		xStr = xStr & " AND   科目CD =" & apintKamokuCd
		xStr = xStr & " AND   補助科目CD =" & apintHojyoKamokuCd
		xStr = xStr & " AND   入力年月日='"  & year(agstrTaishobi) & "/" & right("0" & month(agstrTaishobi),2) & "/" & right("0" & day(agstrTaishobi),2) & "' "
	end select

	afKousinChk2 = true

end Function
%>

<%
Sub asMsgHTML(apintError)
'************************************************************************
'*  関数名　　: Sub asMsgHTML() 
'*  版数　　　: 001
'*  機能概要　: メッセージHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/12/01 Ver 001 版数を001とする  by 大谷
'************************************************************************
	Dim apstrMsg

	'エラー分別
	select case apintError
	case 1
		apstrMsg = "更新が終了しました"
	case 2
		apstrMsg = "検索データはありませんでした"
	case 3
		apstrMsg = "ユーザによりデータが削除されています<BR>検索をやり直してください"
	case 4
		apstrMsg = "処理がタイムアウトになりました<BR>時間をおいて再度実行してください" 
	end select

	'HTML作成
	%>
	<BODY onload="CommandRedrawNone();">
	<CENTER>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
			<center>
				<font color="red"><strong><%=apstrMsg%></strong></font>
			</center>
			</td>
		</tr>
	</table>
	</CENTER>
	</BODY>
	</HTML>
	<%
end sub
%>

<%
function afNoSelectSet(apstrSel)
'************************************************************************
'*  関数名　　: function afNoSelectSet() 
'*  版数　　　: 001
'*  機能概要　: 
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/12/01 Ver 001 版数を001とする  by 大谷
'************************************************************************

	if (apstrSel = "NOSELECT") then
		afNoSelectSet = 0
	else
		afNoSelectSet = apstrSel
	end if

end function
%>

<%
Function afSetSpace(ByVal aplngNum)
'************************************************************************
'*  関数名　　: function afSetSpace()
'*  版数　　　: 001
'*  機能概要　: ゼロの場合にNULLに変換。
'*  引数　　　: ByVal aplngNum 比較文字列
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2001/01/24 Ver 001 版数を001とする  by 大谷
'************************************************************************
	if (aplngNum = "0") then
		afSetSpace = "　"
	else
		afSetSpace = aplngNum
	end if
End function

%>