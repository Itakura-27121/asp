<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : nyuryoku.asp
'*  版数　　　　　: 002
'*  機能概要　　　: 登録画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2000/01/24 Ver 001 版数を001とする  by 中本
'*				 : 2001/04/17 Ver 002 METAﾀｸﾞの位置変更　by 林田
'************************************************************************

'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">

<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

//曜日名表示
function afGetYoubi_Hiduke()
{
	<% csGetDayname "document.frmNyuryoku.selHiduke_Year","document.frmNyuryoku.selHiduke_Month","document.frmNyuryoku.selHiduke_Day","Youbi_Hiduke" %>
	return true;
}
function afGetYoubi_Hacchu()
{
	<% csGetDayname "document.frmNyuryoku.selHacchu_Year","document.frmNyuryoku.selHacchu_Month","document.frmNyuryoku.selHacchu_Day","Youbi_Hacchu" %>
	return true;
}
function afGetYoubi_Nouhin()
{
	<% csGetDayname "document.frmNyuryoku.selNouhin_Year","document.frmNyuryoku.selNouhin_Month","document.frmNyuryoku.selNouhin_Day","Youbi_Nouhin" %>
	return true;
}

//日付編集
function afFormat_Date(apstrYear,apstrMonth,apstrDay)
{
	var asstrDate;

	asstrDate = apstrYear;
	//From月のフォーマット
	if (apstrMonth < 10){
		asstrDate = asstrDate + "/0" + apstrMonth;
	}else{
		asstrDate = "" + asstrDate + "/" +apstrMonth;
	}
	//From日のフォーマット
	if (apstrDay < 10){
		asstrDate = asstrDate + "/0" + apstrDay;
	}else{
		asstrDate = "" + asstrDate + "/" +apstrDay;
	}
	return asstrDate;			
}

//発注日・納品日変更
function afSet_HacchuAndNouhin()
{
	var apstrYear=document.frmNyuryoku.selHiduke_Year.value;
	var apstrMonth=document.frmNyuryoku.selHiduke_Month.value;
	var apstrDay=document.frmNyuryoku.selHiduke_Day.value;
	var apIdx;

	//日付が妥当なときのみ発注日・納品日変更可能
	var apDate = new Date(apstrYear,apstrMonth - 1,apstrDay);
	var apchkMonth;
	apchkMonth = apDate.getMonth();
	if (apstrMonth - 1 != apchkMonth){
		return true;		
	}	
	
	//発注日：指定された日付－1日
	var apstrHacchu = new Date(apstrYear,apstrMonth-1,apstrDay);
	apstrHacchu.setDate(apstrHacchu.getDate() - 1);
	var apHacchu_Year = apstrHacchu.getYear();
	var apHacchu_Month = apstrHacchu.getMonth()+1;
	var apHacchu_Day = apstrHacchu.getDate();

	for (apIdx=0; apIdx<=(document.frmNyuryoku.selHacchu_Year.length-1) ; apIdx++)
	{
		if (document.frmNyuryoku.selHacchu_Year.options[apIdx].value == apHacchu_Year){
			document.frmNyuryoku.selHacchu_Year[apIdx].selected = true;
			break;
		}	 
	}
	for (apIdx=0; apIdx<=(document.frmNyuryoku.selHacchu_Month.length-1) ; apIdx++)
	{
		if (document.frmNyuryoku.selHacchu_Month.options[apIdx].value == apHacchu_Month){
			document.frmNyuryoku.selHacchu_Month[apIdx].selected = true;
			break;
		}	 
	}
	for (apIdx=0; apIdx<=(document.frmNyuryoku.selHacchu_Day.length-1) ; apIdx++)
	{
		if (document.frmNyuryoku.selHacchu_Day.options[apIdx].value == apHacchu_Day){
			document.frmNyuryoku.selHacchu_Day[apIdx].selected = true;
			break;
		}	 
	}

	//納品日：指定された日付＋1日
	var apstrNouhin = new Date(apstrYear,apstrMonth-1,apstrDay);
	apstrNouhin.setDate(apstrNouhin.getDate() + 1);
	var apNouhin_Year = apstrNouhin.getYear();
	var apNouhin_Month = apstrNouhin.getMonth()+1;
	var apNouhin_Day = apstrNouhin.getDate();

	for (apIdx=0; apIdx<=(document.frmNyuryoku.selNouhin_Year.length-1) ; apIdx++)
	{
		if (document.frmNyuryoku.selNouhin_Year.options[apIdx].value == apNouhin_Year){
			document.frmNyuryoku.selNouhin_Year.options[apIdx].selected = true;
			break;
		}	 
	}
	for (apIdx=0; apIdx<=(document.frmNyuryoku.selNouhin_Month.length-1) ; apIdx++)
	{
		if (document.frmNyuryoku.selNouhin_Month.options[apIdx].value == apNouhin_Month){
			document.frmNyuryoku.selNouhin_Month.options[apIdx].selected = true;
			break;
		}	 
	}
	for (apIdx=0; apIdx<=(document.frmNyuryoku.selNouhin_Day.length-1) ; apIdx++)
	{
		if (document.frmNyuryoku.selNouhin_Day.options[apIdx].value == apNouhin_Day){
			document.frmNyuryoku.selNouhin_Day.options[apIdx].selected = true;
			break;
		}	 
	}
	afGetYoubi_Hacchu();
	afGetYoubi_Nouhin();
	return true;
}

//登録前チェック(更新ボタン押下時)
function afAddDateChk()
{

	//更新件数エラー
	if(parent.fraMeisai.document.frmIchiran.hidUpdCnt.value>=25){
		alert("1ページにつき25件まで更新可能です");
		return false;
	}

	//妥当チェック
	<% csChkDate "document.frmNyuryoku.selHiduke_Year","document.frmNyuryoku.selHiduke_Month","document.frmNyuryoku.selHiduke_Day" %>
	<% csChkDate "document.frmNyuryoku.selHacchu_Year","document.frmNyuryoku.selHacchu_Month","document.frmNyuryoku.selHacchu_Day" %>
	<% csChkDate "document.frmNyuryoku.selNouhin_Year","document.frmNyuryoku.selNouhin_Month","document.frmNyuryoku.selNouhin_Day" %>

	var apstrHiduke = afFormat_Date(document.frmNyuryoku.selHiduke_Year.value,document.frmNyuryoku.selHiduke_Month.value,document.frmNyuryoku.selHiduke_Day.value); 
	var apstrHacchu = afFormat_Date(document.frmNyuryoku.selHacchu_Year.value,document.frmNyuryoku.selHacchu_Month.value,document.frmNyuryoku.selHacchu_Day.value); 
	var apstrNouhin = afFormat_Date(document.frmNyuryoku.selNouhin_Year.value,document.frmNyuryoku.selNouhin_Month.value,document.frmNyuryoku.selNouhin_Day.value);

	//日付＝発注日はエラー
	if (apstrHiduke==apstrHacchu){
		alert("日付の設定が誤っています");
		return false;
	}
	//日付＝納品日はエラー(休日区分が休日のときのみ)	
	if (apstrHiduke==apstrNouhin && document.frmNyuryoku.selKyujituKbnList.value=="0"){
		alert("日付の設定が誤っています");
		return false;
	}
	//発注日>=納品日はエラー
	if (apstrHacchu>=apstrNouhin){
		alert("日付の設定が誤っています");
		return false;
	}
	
	//追加した行に同一営業所・同一日付・同一休日区分・同一企業のデータが存在したらエラー
	var apIdx = 0;
	while (apIdx <= parent.fraMeisai.document.frmIchiran.hidRecCnt.value){
		var aphidUpdPhase = parent.fraMeisai.document.frmIchiran.elements["hidUpdPhase" + apIdx].value;
		//追加行
		var apMeisaiHiduke = parent.fraMeisai.document.frmIchiran.elements["hidHiduke" + apIdx].value;
		var apMeisaiEigyoshoCd = parent.fraMeisai.document.frmIchiran.elements["hidEigyoshoCd" + apIdx].value;
		var apMeisaiKyujituKbn = parent.fraMeisai.document.frmIchiran.elements["hidKyujituKbn" + apIdx].value;
		var apMeisaiKigyoCd = parent.fraMeisai.document.frmIchiran.elements["hidKigyoCd" + apIdx].value;
		//入力部
		var apNyuryokuEigyoshoCd = document.frmNyuryoku.selEigyoshoList.value;
		var apNyuryokuKyujituKbn = document.frmNyuryoku.selKyujituKbnList.value;
		
		if(apNyuryokuKyujituKbn=='1'){
			var apNyuryokuKigyoCd = document.frmNyuryoku.selKigyoList.value;
		}
		//登録行か？
		if ((aphidUpdPhase == "1") || (aphidUpdPhase == "4")){
			if ((apMeisaiHiduke == apstrHiduke) && 
				((apMeisaiEigyoshoCd == apNyuryokuEigyoshoCd) || (apMeisaiEigyoshoCd == "0") || (apNyuryokuEigyoshoCd == 0)) && 
				(apMeisaiKyujituKbn == apNyuryokuKyujituKbn)){
				//企業CDが同一か？
				if((apNyuryokuKyujituKbn=='0') || ((apNyuryokuKyujituKbn=='1') && ((apMeisaiKigyoCd == apNyuryokuKigyoCd) || (apMeisaiKigyoCd == "0") || (apNyuryokuKigyoCd == 0)))){ 
					alert("既に登録されています");
					return false;
				}
			}
		}		
		apIdx++;
	}

	//休日区分が1（：配送）の場合は納品日に日付をセット
	if (document.frmNyuryoku.selKyujituKbnList.value=="1"){

		var apstrYear=document.frmNyuryoku.selHiduke_Year.value;
		var apstrMonth=document.frmNyuryoku.selHiduke_Month.value;
		var apstrDay=document.frmNyuryoku.selHiduke_Day.value;
		var apIdx;

		for (apIdx=0; apIdx<=(document.frmNyuryoku.selNouhin_Year.length-1) ; apIdx++)
		{
			if (document.frmNyuryoku.selNouhin_Year.options[apIdx].value == apstrYear){
				document.frmNyuryoku.selNouhin_Year.options[apIdx].selected = true;
				break;
			}	 
		}
		for (apIdx=0; apIdx<=(document.frmNyuryoku.selNouhin_Month.length-1) ; apIdx++)
		{
			if (document.frmNyuryoku.selNouhin_Month.options[apIdx].value == apstrMonth){
				document.frmNyuryoku.selNouhin_Month.options[apIdx].selected = true;
				break;
			}	 
		}
		for (apIdx=0; apIdx<=(document.frmNyuryoku.selNouhin_Day.length-1) ; apIdx++)
		{
			if (document.frmNyuryoku.selNouhin_Day.options[apIdx].value == apstrDay){
				document.frmNyuryoku.selNouhin_Day.options[apIdx].selected = true;
				break;
			}	 
		}
		afGetYoubi_Nouhin();
		
		//納品月・納品日のFormat
		if(apstrMonth<10){
			apstrMonth = "0" + apstrMonth;
		}
		if(apstrDay<10){
			apstrDay = "0" + apstrDay;
		}
		alert("納品日は" + apstrYear + "/" + apstrMonth + "/" + apstrDay + "にセットされます");
	}

	return true;
}

//更新前チェック(検索ボタン押下時)
function afUpdChk()
{
	var apstrHacchu; 
	var apstrNouhin;

	//更新件数エラー
	if(parent.fraMeisai.document.frmIchiran.hidUpdCnt.value>=25){
		alert("1ページにつき25件まで更新可能です");
		return false;
	}

	//妥当チェック
	<% csChkDate "document.frmNyuryoku.selHacchu_Year","document.frmNyuryoku.selHacchu_Month","document.frmNyuryoku.selHacchu_Day" %>
	<% csChkDate "document.frmNyuryoku.selNouhin_Year","document.frmNyuryoku.selNouhin_Month","document.frmNyuryoku.selNouhin_Day" %>

	//日付＝発注日はエラー
	apstrHacchu = afFormat_Date(document.frmNyuryoku.selHacchu_Year.value,document.frmNyuryoku.selHacchu_Month.value,document.frmNyuryoku.selHacchu_Day.value);
	if (document.frmNyuryoku.hidUpdHiduke.value==apstrHacchu){
		alert("日付の設定が誤っています");
		return false;
	}
	//日付＝納品日はエラー(休日区分が休日のときのみ)	
	apstrNouhin = afFormat_Date(document.frmNyuryoku.selNouhin_Year.value,document.frmNyuryoku.selNouhin_Month.value,document.frmNyuryoku.selNouhin_Day.value);
	if (document.frmNyuryoku.hidUpdHiduke.value==apstrNouhin && document.frmNyuryoku.hidKyujituKbn.value=="0"){
		alert("日付の設定が誤っています");
		return false;
	}
	//発注日>=納品日はエラー
	if (apstrHacchu>=apstrNouhin){
		alert("日付の設定が誤っています");
		return false;
	}

	//休日区分が1（：配送）の場合は納品日に日付をセット
	if (document.frmNyuryoku.hidKyujituKbn.value=='1'){

		var apstrHiduke = new Date(document.frmNyuryoku.hidUpdHiduke.value);
		apstrHiduke.setDate(apstrHiduke.getDate());
		var apstrYear = apstrHiduke.getYear();
		var apstrMonth = apstrHiduke.getMonth()+1;
		var apstrDay = apstrHiduke.getDate();
		var apIdx;
		
		for (apIdx=0; apIdx<=(document.frmNyuryoku.selNouhin_Year.length-1) ; apIdx++)
		{
			if (document.frmNyuryoku.selNouhin_Year.options[apIdx].value == apstrYear){
				document.frmNyuryoku.selNouhin_Year.options[apIdx].selected = true;
				break;
			}	 
		}
		for (apIdx=0; apIdx<=(document.frmNyuryoku.selNouhin_Month.length-1) ; apIdx++)
		{
			if (document.frmNyuryoku.selNouhin_Month.options[apIdx].value == apstrMonth){
				document.frmNyuryoku.selNouhin_Month.options[apIdx].selected = true;
				break;
			}	 
		}
		for (apIdx=0; apIdx<=(document.frmNyuryoku.selNouhin_Day.length-1) ; apIdx++)
		{
			if (document.frmNyuryoku.selNouhin_Day.options[apIdx].value == apstrDay){
				document.frmNyuryoku.selNouhin_Day.options[apIdx].selected = true;
				break;
			}	 
		}
		afGetYoubi_Nouhin();

		alert("納品日は" + document.frmNyuryoku.hidUpdHiduke.value + "にセットされます");
	}

	return true;
}

//明細更新(画面)
function afUpdMeisai(apIndex,apPhase)
{
	//発注日
	var apstrHacchu = afFormat_Date(document.frmNyuryoku.selHacchu_Year.value,document.frmNyuryoku.selHacchu_Month.value,document.frmNyuryoku.selHacchu_Day.value);
	parent.fraMeisai.fntHacchu<%= Request("hidIndex") %>.innerText=apstrHacchu; 
	parent.fraMeisai.document.frmIchiran.elements["hidHacchu" + apIndex].value=apstrHacchu; 

	//納品日
	var apstrNouhin = afFormat_Date(document.frmNyuryoku.selNouhin_Year.value,document.frmNyuryoku.selNouhin_Month.value,document.frmNyuryoku.selNouhin_Day.value);
	parent.fraMeisai.fntNouhin<%= Request("hidIndex") %>.innerText=apstrNouhin; 
	parent.fraMeisai.document.frmIchiran.elements["hidNouhin" + apIndex].value=apstrNouhin; 

	//削除行の場合、更新行（Moccasin）に戻す
	if (parent.fraMeisai.document.frmIchiran.elements["hidUpdPhase" + apIndex].value >= "3"){
		parent.fraMeisai.trDataRow<%= Request("hidIndex") %>.style.backgroundColor = "Moccasin";
	}

	//登録行の場合、追加HTMLの書き換えを行う
	if ((parent.fraMeisai.document.frmIchiran.elements["hidUpdPhase" + apIndex].value == "1")||
		(parent.fraMeisai.document.frmIchiran.elements["hidUpdPhase" + apIndex].value == "4")){
		if (parent.fraMeisai.afChange_AddMeisai(
			parent.fraMeisai.document.frmIchiran.hidShiiresakiCd.value,
			parent.fraMeisai.document.frmIchiran.elements["hidEigyoshoCd" + apIndex].value,
			parent.fraMeisai.document.frmIchiran.elements["hidEigyoshoNm" + apIndex].value,
			parent.fraMeisai.document.frmIchiran.elements["hidHiduke" + apIndex].value,
			parent.fraMeisai.document.frmIchiran.elements["hidKyujituKbn" + apIndex].value,
			parent.fraMeisai.document.frmIchiran.elements["hidKigyoCd" + apIndex].value,
			parent.fraMeisai.document.frmIchiran.elements["hidKigyoNm" + apIndex].value,
			apstrHacchu,apstrNouhin,apIndex,0)==false){
			return false;
		}
	}
	
	//更新フェイズ変更 
	if ((parent.fraMeisai.document.frmIchiran.elements["hidUpdPhase" + apIndex].value != "1") && 
		(parent.fraMeisai.document.frmIchiran.elements["hidUpdPhase" + apIndex].value != "4")){
		parent.fraMeisai.document.frmIchiran.elements["hidUpdPhase" + apIndex].value = "2";
	}else{
		parent.fraMeisai.document.frmIchiran.elements["hidUpdPhase" + apIndex].value = "1";
	}
	
	//入力部のフェイズ変更
	document.frmNyuryoku.hidPhase.value="0";

	//明細部の更新行数変更
	parent.fraMeisai.document.frmIchiran.hidUpdCnt.value++; 
	
	return true;
}

//明細削除(画面)
function afDeleteMeisai(apIndex)
{

	//更新件数エラー
	if(parent.fraMeisai.document.frmIchiran.hidUpdCnt.value>=25){
		alert("1ページにつき25件まで更新可能です");
		return false;
	}

	//指定行を削除行（灰色）に
	parent.fraMeisai.trDataRow<%= Request("hidIndex") %>.style.backgroundColor = "Gray";

	//登録行の場合、追加HTMLの書き換えを行う
	if ((parent.fraMeisai.document.frmIchiran.elements["hidUpdPhase" + apIndex].value == "1")||
		(parent.fraMeisai.document.frmIchiran.elements["hidUpdPhase" + apIndex].value == "4")){
		if (parent.fraMeisai.afChange_AddMeisai(
			parent.fraMeisai.document.frmIchiran.hidShiiresakiCd.value,
			parent.fraMeisai.document.frmIchiran.elements["hidEigyoshoCd" + apIndex].value,
			parent.fraMeisai.document.frmIchiran.elements["hidEigyoshoNm" + apIndex].value,
			parent.fraMeisai.document.frmIchiran.elements["hidHiduke" + apIndex].value,
			parent.fraMeisai.document.frmIchiran.elements["hidKyujituKbn" + apIndex].value,
			parent.fraMeisai.document.frmIchiran.elements["hidKigyoCd" + apIndex].value,
			parent.fraMeisai.document.frmIchiran.elements["hidKigyoNm" + apIndex].value,
			parent.fraMeisai.document.frmIchiran.elements["hidHacchu" + apIndex].value,
			parent.fraMeisai.document.frmIchiran.elements["hidNouhin" + apIndex].value,
			apIndex,1)==false){
			return false;
		}
	}

	//更新フェイズ変更 
	if (parent.fraMeisai.document.frmIchiran.elements["hidUpdPhase" + apIndex].value == "1"){
		parent.fraMeisai.document.frmIchiran.elements["hidUpdPhase" + apIndex].value = "4";
	}else{
		parent.fraMeisai.document.frmIchiran.elements["hidUpdPhase" + apIndex].value = "3";
	}	

	//入力部のフェイズ変更
	document.frmNyuryoku.hidPhase.value="0";

	//明細部の更新行数変更
	parent.fraMeisai.document.frmIchiran.hidUpdCnt.value++; 

	return true;

}

//営業所名取得
function afDataSendToCommand()
{
	document.frmNyuryoku.hidEigyoshoNm.value = document.frmNyuryoku.selEigyoshoList[document.frmNyuryoku.selEigyoshoList.selectedIndex].text;
	if(document.frmNyuryoku.selKyujituKbnList.value=="1"){	
		document.frmNyuryoku.hidKigyoNm.value = document.frmNyuryoku.selKigyoList[document.frmNyuryoku.selKigyoList.selectedIndex].text;
	}else{
		document.frmNyuryoku.hidKigyoNm.value = "";
	}
}

//営業所名取得失敗時、明細画面の変更処理
function afRedraw_fraMeisai()
{
	parent.fraMeisai.location.href="../null.asp";
}


var agKigyoArray = new Array;

//入力部に企業名をセット
function afSetKigyoList(apstrKigyoCd,apKigyoDataCnt)
{
	var htmlstr="";
	var aplngIdx;
	var apstrKyujituKbn;
	var apstrListKigyoCd;
	
	apstrKyujituKbn = document.frmNyuryoku.selKyujituKbnList.value;
	
	if(apstrKyujituKbn == 1){ 
		//休日区分=1(:配送)のとき
		htmlstr = "<select id='selKigyoList' name='selKigyoList' style='WIDTH:190px'>";
		if (apstrKigyoCd == '0'){
			htmlstr = htmlstr + "<option value='0' selected>全企業</option>";
		}else{						
			htmlstr = htmlstr + "<option value='0'>全企業</option>";
		}
		for (aplngIdx = 0; aplngIdx < apKigyoDataCnt; aplngIdx++) {
			apstrListKigyoCd = agKigyoArray[aplngIdx][0];
			if (apstrKigyoCd == apstrListKigyoCd){
				htmlstr = htmlstr + "<option value='" + agKigyoArray[aplngIdx][0] + "' selected>" + agKigyoArray[aplngIdx][1] + "</option>";
			}else{
				htmlstr = htmlstr + "<option value='" + agKigyoArray[aplngIdx][0] + "'>" + agKigyoArray[aplngIdx][1] + "</option>";
			}
		}
		htmlstr = htmlstr + "</select>";
	}else{
		//休日区分=0(:休日)のとき
		htmlstr = "<select id='selKigyoList' name='selKigyoList' style='WIDTH:190px;' disabled>";
		htmlstr = htmlstr + "</select>";
	}

	//企業リストをセット
	parent.fraUpdate.divKigyo.innerHTML= htmlstr;
	
	return true;
}

-->
</script>
</head>

<%
	Dim agstrEigyoshoMData()	'M_仕入先営業所データ
	Dim agstrTblData()			'検索結果データ
	Dim aglngRcdNum				'レコードナンバー
	Dim aglngTotalData			'検索データ総数
	Dim agblnResultFlg			'検索結果フラグ
	Dim agstrKigyoMData()		'M_企業データ
	
	Dim aglngHyojiKensu			'検索結果表示件数
	Dim agstrFrom				'検索FROM
	Dim agstrTo					'検索To
	Dim aglngShiiresakiCd		'仕入先コード	
	
	Dim agintPhase				'更新フェイズ（登録／更新）		
	Dim agintUpdPhase			'明細行の状態（0:未更新行 1:追加行 2:更新行 3:削除行 4:追加した行を削除）		
	Dim agintPhase_Tuika		'追加フェイズ		
	Dim agstrEigyoshoCd			'営業所コード
	Dim agstrEigyoshoNM			'営業所名
	Dim agstrHiduke				'日付
	Dim agstrKyujituKbn			'休日区分
	Dim agstrKigyoCd			'企業コード
	Dim agstrKigyoNM			'企業名
	Dim agstrHacchu				'発注日
	Dim agstrNouhin				'納品日
	dim aglngRecCnt				'明細表示行数
	Dim apEigyoushoTotalData	'仕入先マスタ取得件数
	Dim agKigyoTotalData		'企業マスタ取得件数
	Dim agstrhidIndex			'明細の何行目を編集しているか			
	
	Const agSHORI_ADD = 0		'登録モード時
	Const agSHORI_UPD = 1		'更新モード時
	
	Const agPHASE_TUIKA = 1		'追加フェイズ時
	Const agPHASE_CANCEL = 2	'追加キャンセル時
	
	'メイン
	call Main

Sub Main()

	'セッションチェック
	if not cfSessionChk then exit sub

	'引継情報を変数に格納
	aglngShiiresakiCd = Request("hidShiiresakiCd")		
	agintPhase = cint(Request("hidPhase"))
	agintPhase_Tuika = cint(Request("hidPhase_Tuika"))
	agstrhidIndex = Request("hidIndex")
			
	if agintPhase_Tuika = agPHASE_TUIKA then
		'登録チェック時
		agstrEigyoshoCd = Request("selEigyoshoList")		
		agstrEigyoshoNm = Request("hidEigyoshoNm")		
		agstrHiduke = afFormatDate(Request("selHiduke_Year"),Request("selHiduke_Month"),Request("selHiduke_Day"))			 
		agstrKyujituKbn = Request("selKyujituKbnList")
		if agstrKyujituKbn = "0" then	'休日区分が0(:休日)の場合は企業CDを登録しない
			agstrKigyoCd = "0"		
			agstrKigyoNm = ""		
		else
			agstrKigyoCd = Request("selKigyoList")		
			agstrKigyoNm = Request("hidKigyoNm")		
		end if
		agstrHacchu = afFormatDate(Request("selHacchu_Year"),Request("selHacchu_Month"),Request("selHacchu_Day"))
		agstrNouhin = afFormatDate(Request("selNouhin_Year"),Request("selNouhin_Month"),Request("selNouhin_Day"))				
		agintUpdPhase = cint(Request("hidUpdPhase"))	
		'マスタの存在チェック
		if not afAddMasterChk() then
			exit sub
		end if
	else			
		agstrEigyoshoCd = Request("hidEigyoshoCd")		
		agstrEigyoshoNm = Request("hidEigoshoNm")		
		agstrHiduke = Request("hidHiduke")			 
		agstrKyujituKbn = Request("hidKyujituKbn")
		agstrKigyoCd = Request("hidKigyoCd")		
		agstrKigyoNm = Request("hidKigyoNm")		
		agstrHacchu = Request("hidHacchu")
		agstrNouhin = Request("hidNouhin")			
		agintUpdPhase = cint(Request("hidUpdPhase"))	
	end if

	'Listbox用のデータを取得(登録時のみ）
	if agintPhase <> agSHORI_UPD then
		'営業所データ
		if afSelect_EigyoushoM = false then exit sub
		'企業データ
		if afSelect_KigyoM = false then exit sub
	end if

%>
	<center>
<%	select case agintPhase
	case agSHORI_ADD
		if agintPhase_Tuika = agPHASE_TUIKA then%>
			<body onload="parent.fraMeisai.afAddMeisai(<%=aglngShiiresakiCd%>,<%=agstrEigyoshoCd%>,'<%=agstrEigyoshoNm%>','<%=agstrHiduke%>',<%=agstrKyujituKbn%>,<%=agstrKigyoCd%>,'<%=cfSetSpace(agstrKigyoNm)%>','<%=agstrHacchu%>','<%=agstrNouhin%>');frmNyuryoku.selEigyoshoList.focus();afGetYoubi_Hiduke();afGetYoubi_Hacchu();afGetYoubi_Nouhin();afSetKigyoList('',<%=agKigyoTotalData%>);">
<%		else%>
			<body onload="frmNyuryoku.selEigyoshoList.focus();afGetYoubi_Hiduke();afGetYoubi_Hacchu();afGetYoubi_Nouhin();afSetKigyoList('<%=trim(agstrKigyoCd)%>',<%=agKigyoTotalData%>);">
<%		end if%>		
<%	case agSHORI_UPD%>
		<body onload="frmNyuryoku.selHacchu_Year.focus();afGetYoubi_Hacchu();afGetYoubi_Nouhin();">
<%	end select%>
	<form action="nyuryoku.asp" method="post" name="frmNyuryoku" target="fraUpdate" onsubmit="return false">
<%	'明細画面からの引継情報%>
	<INPUT type="hidden" name="hidPhase" value="0">									<%'更新フェイズ%>
	<INPUT type="hidden" name="hidUpdPhase" value="1">								<%'明細行の状態フェイズ%>
	<INPUT type="hidden" name="hidShiiresakiCd" value="<%=aglngShiiresakiCd%>" >	<%'仕入先コード%>
	<INPUT type="hidden" name="hidEigyoshoCd">										<%'営業所コード%>
	<INPUT type="hidden" name="hidEigyoshoNm">										<%'営業所名%>
	<INPUT type="hidden" name="hidPhase_Tuika" value="0">							<%'追加フェイズ%>
	<INPUT type="hidden" name="hidRowIndex" value="<%=agstrhidIndex%>">				<%'修正行Index%>
	<INPUT type="hidden" name="hidKigyoNm" value="<% = agstrKigyoNm %>">
	<p>

	<table align ="center">
	<tr>
	<td>
		<table WIDTH="320px" HEIGHT="20px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<%	'入力部編集 %>
			<tr>
				<%	'営業所 
					call asEditHTML_EigyoshoM
					'日付	
					call asEditHTML_DefaultHiduke 
				%>
			</tr>
			<tr>
				<%	'企業 
					call asEditHTML_KigyoM
					'発注日	
					call asEditHTML_DefaultHacchu 
				%>
			</tr>
			<tr>	
				<%	'休日区分	
					call asEditHTML_DefaultKyujituKbn 
					'納品日	
					call asEditHTML_DefaultNouhin 
				%>
			</tr>
		</table>
	</td>
	<td colspan=2 WIDTH="154px">
<%	if agintPhase = agSHORI_ADD then%>
		<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="0" height="100%">
			<TR>
			<TD width="75px" height="20px">
				<input type="button" value="登録" style="WIDTH: 75px" onclick="if(afAddDateChk()){frmNyuryoku.hidPhase_Tuika.value='1';afDataSendToCommand();frmNyuryoku.submit();}" id="btnUpd" name="btnUpd">
			</TD>
			</TR>
		</TABLE>
<%	else%>
		<TABLE align="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" height="100%">
			<TR>
			<TD width="75px" height="20px">
				<input type="button" value="更新" style="WIDTH: 75px" onclick="if(afUpdChk()){afUpdMeisai('<%=agstrhidIndex%>',<%=agintPhase%>);frmNyuryoku.submit();}" id="btnUpd" name="btnUpd">
			</TD>
			<TD width="2px" height="20px"></TD>
			<TD width="75px" height="20px">
<%			if agintUpdPhase >= "3" then%> 
				<input type="button" value="削除" style="WIDTH: 75px" id="btnDelete2" name="btnDelete" disabled>
<%			else%>
				<input type="button" value="削除" style="WIDTH: 75px" onclick="if(afDeleteMeisai('<%=agstrhidIndex%>')){frmNyuryoku.submit();}" id="btnDelete2" name="btnDelete">
<%			end if%>
			</TD>
			</TR>
		</TABLE>
<%	end if%>
	</td>
	</tr>
	</table>
	</form>
	</center>
	</body>
	</html>
<%
end sub
%>

<%
Sub asEditHTML_EigyoshoM()
'************************************************************************
'*  関数名　　: Sub asEditHTML_EigyoshoM() 
'*  版数　　　: 001
'*  機能概要　: 営業所名表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/01/25 Ver 001 版数を001とする  by 中本
'*			 : 2001/03/27 Ver 002 営業所のない仕入先を考慮　by 山村
'************************************************************************

	Dim aplngIdx	'ループカウンタ
	Dim aplngCd		'
	
%>
	<td NOWRAP WIDTH="65px" bgcolor="<% = MASTER_TABLE_TITLE %>" align="left">
	<font color="white">営業所名</font>
	</td>
<%
	'登録モード時
	if agintPhase = agSHORI_ADD then%>
		<td NOWRAP WIDTH="230x" HEIGHT="20px" bgcolor="<% = MASTER_TABLE_FIELD %>" >
			<select id="selEigyoshoList" name="selEigyoshoList" style="WIDTH:190px" >
<%			if agintPhase_Tuika = agPHASE_CANCEL then
					'営業所名称セット
					if agstrEigyoshoCd = "0" then%>
						<option value='0' selected>全営業所</option>
<%					else%>						
						<option value='0'>全営業所</option>
<%					end if%>						
<%					aplngIdx = 0
					if apEigyoushoTotalData > 0 then
						Do until aplngIdx > ubound(agstrEigyoshoMData,2) 
							if agstrEigyoshoCd = cstr(agstrEigyoshoMData(0,aplngIdx)) then%>
								<option value="<% = agstrEigyoshoMData(0,aplngIdx) %>" selected><% = agstrEigyoshoMData(1,aplngIdx) %></option>
	<%						else%>
								<option value="<% = agstrEigyoshoMData(0,aplngIdx) %>"><% = agstrEigyoshoMData(1,aplngIdx) %></option>
	<%						end if
							aplngIdx = aplngIdx + 1
						Loop
					end if
			else%>
				'営業所名称セット
				<option value='0' selected>全営業所</option>
<%				aplngIdx = 0
				if apEigyoushoTotalData > 0 then
					Do until aplngIdx > ubound(agstrEigyoshoMData,2) %>
						<option value="<% = agstrEigyoshoMData(0,aplngIdx) %>"><% = agstrEigyoshoMData(1,aplngIdx) %></option>
	<%					aplngIdx = aplngIdx + 1
					Loop
				end if
			end if%>
			
			</select>
		</td>
<%	else
	'更新モード時%>
<%		if agstrEigyoshoCd = 0 then 
			agstrEigyoshoNm = "全営業所"
		end if	
%>		
		<td NOWRAP WIDTH="230px" HEIGHT="20px" bgcolor="<% = MASTER_TABLE_FIELD %>" >
			<INPUT type="hidden" name="hidEigyoshoCd" value="<% = agstrEigyoshoCd %>">
			<label name="lblEigyoshoNm"><%=agstrEigyoshoNm%></label>
		</td>
<%	end if
end sub
%>

<%
Sub asEditHTML_DefaultHiduke()
'************************************************************************
'*  関数名　　: Sub asEditHTML_DefaultHiduke() 
'*  版数　　　: 001
'*  機能概要　: 入力部の日付データセット
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: 
'*  更新履歴　: 2000/01/25 Ver 001 版数を001とする  by 中本
'************************************************************************
	Dim aplngYear_First		'年始め
	Dim aplngYear_Last		'年終わり
	Dim aplngIdx			'ループカウンタ
	dim apstrHiduke			'更新時の日付

	Dim apstrHiduke_Y		'日付(年)		 
	Dim	apstrHiduke_M		'日付(月) 
	Dim	apstrHiduke_D		'日付(日) 

	'年始め、終わりセット
	aplngYear_First = DatePart("yyyy",dateadd("yyyy",-2,now))
	aplngYear_Last = DatePart("yyyy",dateadd("yyyy",2,now))

	'日付セット
	'登録モード時
%>
	<td NOWRAP WIDTH="65px" bgcolor="<% = MASTER_TABLE_TITLE %>" align="left">
	<font color="white">日付</font>
	</td>
<%
	if agintPhase = agSHORI_ADD then

		'キャンセルモード時
		if agintPhase_Tuika = agPHASE_CANCEL then
			apstrHiduke = agstrHiduke
		else
			apstrHiduke = now
		end if%>

		<td noWrap width="230px" HEIGHT="20px" bgcolor=<% = MASTER_TABLE_FIELD %>>
		<%'年%>
			<select id="selHiduke_Year" name="selHiduke_Year" style="HEIGHT: 20px; WIDTH: 55px" onChange="afGetYoubi_Hiduke();afSet_HacchuAndNouhin();">
		   <%for aplngIdx = aplngYear_First to  aplngYear_Last
				if aplngIdx = DatePart("yyyy",apstrHiduke) then	'システム年か？%>
					<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option>
				<%else%>
					<option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
				end if			
			 next%>
			</select>
			年
		<%'月%>
			<select id="selHiduke_Month" name="selHiduke_Month" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubi_Hiduke();afSet_HacchuAndNouhin();">
		   <%for aplngIdx = 1 to  12
				if aplngIdx = DatePart("m",apstrHiduke) then	'システム月か？%>
					<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option>
				<%else%>
					<option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
				end if			
			 next%>
			</select>
			月
		<%'日%>
			<select id="selHiduke_Day" name="selHiduke_Day" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubi_Hiduke();afSet_HacchuAndNouhin();">
		   <%for aplngIdx = 1 to  31
				if aplngIdx = DatePart("d",apstrHiduke) then	'システム日か？%>
					<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option>
				<%else%>
					<option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
				end if			
			 next%>
			</select>
			日
			<FONT id="Youbi_Hiduke"></FONT>
		</td>
<%	else
	'更新モード時
		apstrHiduke_Y = DatePart("yyyy",agstrHiduke)	'日付(年)		 
		apstrHiduke_M = DatePart("m",agstrHiduke)		'日付(月) 
		apstrHiduke_D = DatePart("d",agstrHiduke)		'日付(日) 
	
		'日付編集
		apstrHiduke = apstrHiduke_Y & "年"
		if apstrHiduke_M < 10 then
			apstrHiduke = apstrHiduke & "0" & apstrHiduke_M & "月"  
		else
			apstrHiduke = apstrHiduke & apstrHiduke_M & "月"  
		end if
		if apstrHiduke_D < 10 then
			apstrHiduke = apstrHiduke & "0" & apstrHiduke_D & "日"  
		else
			apstrHiduke = apstrHiduke & apstrHiduke_D & "日"  
		end if
%>		
		<td noWrap width="230px" HEIGHT="20px" bgcolor=<% = MASTER_TABLE_FIELD %>>
			<INPUT type="hidden" name="hidUpdHiduke" value="<% = agstrHiduke %>">
			<label name="lblHiduke"><%=apstrHiduke%><%=afGet_WeekDay(apstrHiduke)%></label>
		</td>
<%  end if%>		
		
<%
end sub
%>

<%
Sub asEditHTML_KigyoM()
'************************************************************************
'*  関数名　　: Sub asEditHTML_KigyoM() 
'*  版数　　　: 001
'*  機能概要　: 企業名表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/05/16 Ver 001 版数を001とする  by 中本
'************************************************************************
	Dim aplngIdx	'ループカウンタ
	Dim aplngCd		'
	
%>
	<td NOWRAP WIDTH="65px" bgcolor="<% = MASTER_TABLE_TITLE %>" align="left">
	<font color="white">企業名</font>
	</td>
<%	'登録モード時
	if agintPhase = agSHORI_ADD then%>
		<td NOWRAP WIDTH="230x" HEIGHT="20px" bgcolor="<% = MASTER_TABLE_FIELD %>" >
			<div id="divKigyo">
		</td>
<%	else
	'更新モード時%>
<%		if agstrKigyoCd = "0" then 
			agstrKigyoNm = "全企業"
		end if%>		
		<td NOWRAP WIDTH="230px" HEIGHT="20px" bgcolor="<% = MASTER_TABLE_FIELD %>" >
			<INPUT type="hidden" name="hidKigyoCd" value="<% = agstrKigyoCd %>">
			<label name="lblKigyoNm"><%=agstrKigyoNm%></label>
		</td>
<%	end if
end sub
%>

<%
Sub asEditHTML_DefaultKyujituKbn()
'************************************************************************
'*  関数名　　: Sub asEditHTML_DefaultKyujituKbn() 
'*  版数　　　: 001
'*  機能概要　: 入力部の休日区分セット
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: 
'*  更新履歴　: 2000/03/26 Ver 001 版数を001とする  by 中本
'************************************************************************
	Dim apstrKyujituKbnNm	'休日区分名

	'休日区分セット
%>
	<td NOWRAP WIDTH="65px" bgcolor="<% = MASTER_TABLE_TITLE %>" align="left">
	<font color="white">休日区分</font>
	</td>
<%
	'登録モードまたはキャンセルモード時
	if agintPhase = agSHORI_ADD then%>
		<td noWrap width="100px" HEIGHT="20px" bgcolor=<% = MASTER_TABLE_FIELD %>>
			<select id="selKyujituKbnList" name="selKyujituKbnList" style="HEIGHT: 20px; WIDTH: 55px" onchange="afSetKigyoList('',<%=agKigyoTotalData%>);">
<%		if agintPhase_Tuika = agPHASE_CANCEL then%>
<%			if agstrKyujituKbn = "0" then%>
					<option value="0" selected>休日</option>
					<option value="1">配送</option>
<%			else%>
					<option value="0">休日</option>
					<option value="1" selected>配送</option>
<%			end if
		else%>
			<option value="0" selected>休日</option>
			<option value="1">配送</option>
<%		end if%>		
			</select>
		</td>
<%	else
		if agstrKyujituKbn = "0" then
			apstrKyujituKbnNm = "休日"
		else
			apstrKyujituKbnNm = "配送"
		end if%>
		<td noWrap width="100px" HEIGHT="20px" bgcolor=<% = MASTER_TABLE_FIELD %>>
			<INPUT type="hidden" name="hidKyujituKbn" value="<% = agstrKyujituKbn %>">
			<label name="lblKyujituKbnNm"><%=apstrKyujituKbnNm%></label>
		</td>
<%  end if
end sub
%>

<%
Sub asEditHTML_DefaultHacchu()
'************************************************************************
'*  関数名　　: Sub asEditHTML_DefaultHacchu() 
'*  版数　　　: 001
'*  機能概要　: 入力部の対象期間データセット
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: 
'*  更新履歴　: 2001/05/16 Ver 001 版数を001とする  by 中本
'************************************************************************
	Dim aplngYear_First		'年始め
	Dim aplngYear_Last		'年終わり
	Dim aplngIdx			'ループカウンタ
	dim apstrHiduke			'更新時の日付
	
	Dim apDefault_Hacchu	'発注日のデフォルト値 

	Dim apstrHiduke_Y		'日付(年)		 
	Dim	apstrHiduke_M		'日付(月) 
	Dim	apstrHiduke_D		'日付(日) 

	'年始め、終わりセット
	aplngYear_First = DatePart("yyyy",dateadd("yyyy",-2,now))
	aplngYear_Last = DatePart("yyyy",dateadd("yyyy",2,now))

	'登録モード時
	if agintPhase = agSHORI_ADD and agintPhase_Tuika <> agPHASE_CANCEL then
		apDefault_Hacchu = dateadd("d",-1,now)
	else
	'更新モードまたはキャンセルモード時
		apDefault_Hacchu = agstrHacchu
	end if

	'発注日セット%>
		<td NOWRAP WIDTH="65px" bgcolor="<% = MASTER_TABLE_TITLE %>" align="left">
		<font color="white">発注日</font>
		</td>
		<td noWrap width="230px" HEIGHT="20px" bgcolor=<% = MASTER_TABLE_FIELD %>>
	<%'年%>
			<select id="selHacchu_Year" name="selHacchu_Year" style="HEIGHT: 20px; WIDTH: 55px" onChange=afGetYoubi_Hacchu();>
		   <%for aplngIdx = aplngYear_First to  aplngYear_Last
				if aplngIdx = DatePart("yyyy",apDefault_Hacchu) then	'設定値であれば選択行に%>
					<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option>
				<%else%>
					<option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
				end if			
			 next%>
			</select>
			年
	<%'月%>
			<select id="selHacchu_Month" name="selHacchu_Month" style="HEIGHT: 20px; WIDTH: 40px" onChange=afGetYoubi_Hacchu();>
		   <%for aplngIdx = 1 to  12
				if aplngIdx = DatePart("m",apDefault_Hacchu) then	'設定値であれば選択行に%>
					<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option>
				<%else%>
					<option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
				end if			
			 next%>
			</select>
			月
	<%'日%>
			<select id="selHacchu_Day" name="selHacchu_Day" style="HEIGHT: 20px; WIDTH: 40px" onChange=afGetYoubi_Hacchu();>
		   <%for aplngIdx = 1 to  31
				if aplngIdx = DatePart("d",apDefault_Hacchu) then	'設定値であれば選択行に%>
					<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option>
				<%else%>
					<option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
				end if			
			 next%>
			</select>
			日
			<FONT id="Youbi_Hacchu"></FONT>
		</td>
<%
end sub
%>

<%
Sub asEditHTML_DefaultNouhin()
'************************************************************************
'*  関数名　　: Sub asEditHTML_DefaultNouhin() 
'*  版数　　　: 001
'*  機能概要　: 入力部の対象期間データセット
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: 
'*  更新履歴　: 2001/05/16 Ver 001 版数を001とする  by 中本
'************************************************************************
	Dim aplngYear_First		'年始め
	Dim aplngYear_Last		'年終わり
	Dim aplngIdx			'ループカウンタ
	dim apstrHiduke			'更新時の日付
	
	Dim apDefault_Nouhin	'納品日のデフォルト値 

	Dim apstrHiduke_Y		'日付(年)		 
	Dim	apstrHiduke_M		'日付(月) 
	Dim	apstrHiduke_D		'日付(日) 

	'年始め、終わりセット
	aplngYear_First = DatePart("yyyy",dateadd("yyyy",-2,now))
	aplngYear_Last = DatePart("yyyy",dateadd("yyyy",2,now))

	'登録モード時
	if agintPhase = agSHORI_ADD and agintPhase_Tuika <> agPHASE_CANCEL then
		apDefault_Nouhin = dateadd("d",1,now)
	else
	'更新モードまたはキャンセルモード時
		apDefault_Nouhin = agstrNouhin
	end if

	'納品日セット%>
		<td NOWRAP WIDTH="65px" bgcolor="<% = MASTER_TABLE_TITLE %>" align="left">
		<font color="white">納品日</font>
		</td>
		<td noWrap width="230px" HEIGHT="20px" bgcolor=<% = MASTER_TABLE_FIELD %>>
	<%'年%>
			<select id="selNouhin_Year" name="selNouhin_Year" style="HEIGHT: 20px; WIDTH: 55px" onChange=afGetYoubi_Nouhin();>
		   <%for aplngIdx = aplngYear_First to  aplngYear_Last
				if aplngIdx = DatePart("yyyy",apDefault_Nouhin) then	'設定値であれば選択行に%>
					<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option>
				<%else%>
					<option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
				end if			
			 next%>
			</select>
			年
	<%'月%>
			<select id="selNouhin_Month" name="selNouhin_Month" style="HEIGHT: 20px; WIDTH: 40px" onChange=afGetYoubi_Nouhin();>
		   <%for aplngIdx = 1 to  12
				if aplngIdx = DatePart("m",apDefault_Nouhin) then	'設定値であれば選択行に%>
					<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option>
				<%else%>
					<option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
				end if			
			 next%>
			</select>
			月
	<%'日%>
			<select id="selNouhin_Day" name="selNouhin_Day" style="HEIGHT: 20px; WIDTH: 40px" onChange=afGetYoubi_Nouhin();>
		   <%for aplngIdx = 1 to  31
				if aplngIdx = DatePart("d",apDefault_Nouhin) then	'設定値であれば選択行に%>
					<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option>
				<%else%>
					<option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
				end if			
			 next%>
			</select>
			日
			<FONT id="Youbi_Nouhin"></FONT>
		</td>		
<%
end sub
%>

<%
Function afSelect_EigyoushoM()
'************************************************************************
'*  関数名　　: Function afSelect_EigyoushoM() 
'*  版数　　　: 001
'*  機能概要　: 検索条件部の仕入先名データセット
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/01/18 Ver 001 版数を001とする  by 中本
'*			 : 2001/03/27 Ver 002 営業所のない仕入先を考慮　by 山村
'************************************************************************

'	Dim apEigyoushoTotalData	'仕入先マスタ取得件数

	afSelect_EigyoushoM = false

	'HTML作成		
	xStr = "SELECT 営業所CD, 営業所略称 FROM M_仕入先営業所"
	xStr = xStr & " WHERE (((仕入先CD)=" & aglngShiiresakiCd & "))"
	xStr = xStr & " ORDER BY 営業所CD"

	'検索データの取得
	agblnResultFlg = cfMkArraySearchData(xStr,apEigyoushoTotalData,agstrEigyoshoMData,True)
		
	select case agblnResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
	'	call asErrorHTML_EigyoshoNM(SQL_DATA_NONE)		'Del by 山村 2001/03/27
	'	exit function									'Del by 山村 2001/03/27
	case SQL_NG
	'Dbエラー時処理
		call asErrorHTML_EigyoshoNM(SQL_NG)
		exit function 
	end select

	afSelect_EigyoushoM = true

end Function
%>

<%
Sub asErrorHTML_EigyoshoNM(apintErrorNumber)
'************************************************************************
'*  関数名　　: Sub asErrorHTML_EigyoshoNM() 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: apintErrorNumber:エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/01/22 Ver 001 版数を001とする  by 中本
'************************************************************************

	'HTML作成
%>
	<body onload="afRedraw_fraMeisai();">
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center"><td NOWRAP align="center">
	<center>
<%	if apintErrorNumber = SQL_DATA_NONE then%>	
		<font color="red" ><strong>営業所マスタにデータがありませんでした</strong></font>
<%	else%>	
		<font color="red" ><strong>データベースエラー(管理者に問い合わせてください)</strong></font>	
<%	end if%>	
	</center>
	</td></tr></table>
	</body>
	</html>
<%	
end sub
%>

<%
Function afGet_WeekDay(apstrDay)
'************************************************************************
'*  関数名　　: Function afGet_WeekDay() 
'*  版数　　　: 001
'*  機能概要　: 曜日取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/01/26 Ver 001 版数を001とする  by 中本
'************************************************************************
	
	select case WeekDay(apstrDay)
	case 1
		afGet_WeekDay = "（日）"
	case 2
		afGet_WeekDay = "（月）"
	case 3
		afGet_WeekDay = "（火）"
	case 4
		afGet_WeekDay = "（水）"
	case 5
		afGet_WeekDay = "（木）"
	case 6
		afGet_WeekDay = "（金）"
	case 7
		afGet_WeekDay = "（土）"
	end select		

end function
%>

<%
Function afAddMasterChk()
'************************************************************************
'*  関数名　　: Sub afAddMasterChk() 
'*  版数　　　: 001
'*  機能概要　: 実行前マスタ存在チェック
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/01/29 Ver 001 版数を001とする  by 中本
'************************************************************************
	Dim agstrMsg	'表示メッセージ

	afAddMasterChk = false

	'データベース接続
	call cfConnectDatabase

	'データ重複チェック
	xStr ="select 仕入先CD From M_仕入先ｶﾚﾝﾀﾞ " 
	xStr = xStr & "WHERE 仕入先CD = " & trim(aglngShiiresakiCd) & " AND "
	if agstrEigyoshoCd <> "0" then
		xStr = xStr & "(営業所CD = " & trim(agstrEigyoshoCd)  & " OR "
		xStr = xStr & "営業所CD = 0) AND "
	end if
	xStr = xStr & "日付 = '" & agstrHiduke & "' AND "
	xStr = xStr & "休日区分 = " & agstrKyujituKbn 
	if agstrKigyoCd <> "0" then
		xStr = xStr & " AND (企業CD = " & trim(agstrKigyoCd)  & " OR "
		xStr = xStr & "企業CD = 0) "
	end if

	objRS.Open xStr,objConn

	if objRS.EOF=false then
		if agstrEigyoshoCd = 0 then
			agstrMsg = agstrHiduke & "は、各営業所または全営業所で登録済みです" 
		else
			agstrMsg = agstrHiduke & "は、営業所CD「" & agstrEigyoshoCd  & "」または全営業所で登録済みです" 
		end if	
		%>
		<body onload="">
		<center>
		<font color="red">
		<strong><%=agstrMsg%></strong>
		</font>
		<p>
		<FORM action="nyuryoku.asp?hidPhase=0&hidPhase_Tuika=2&hidShiiresakiCd=<% = aglngShiiresakiCd %>
								  &hidEigyoshoCd=<%= agstrEigyoshoCd %>&hidHiduke=<%= agstrHiduke %>
								  &hidKyujituKbn=<%= agstrKyujituKbn %>&hidKigyoCd=<%= agstrKigyoCd %>
								  &hidHacchu=<%= agstrHacchu %>&hidNouhin=<%= agstrNouhin %>" 
			  method="post" name="frmJuhuku" target="fraUpdate" >
		<INPUT type="submit" value="入力画面に戻る" id=button1 name=subBack>
		</FORM>	
		</center>
		</body>
		</html>
		<%

		objRS.Close
		Set objRS = Nothing
		objConn.Close
		Set objConn = Nothing
		exit function
	end if
	
	objRS.Close

	afAddMasterChk = true
	
end function
%>

<%
function afFormatDate(apstr_Y,apstr_M,apstr_D)
'************************************************************************
'*  関数名　　: function afFormatDate() 
'*  版数　　　: 001
'*  機能概要　: 日付編集
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/01/30 Ver 001 版数を001とする  by 中本
'************************************************************************

	dim apstrDate	'編集された日付

	if (apstr_M < 10) then
		apstrDate = apstr_Y & "/" & "0" & apstr_M
	else
		apstrDate = apstr_Y & "/" & apstr_M
	end if
	if (apstr_D < 10) then
		apstrDate = apstrDate & "/" & "0" & apstr_D
	else
		apstrDate = apstrDate & "/" & apstr_D
	end if
	
	afFormatDate = apstrDate

end function
%>

<%
Function afSelect_KigyoM()
'************************************************************************
'*  関数名　　: Function afSelect_KigyoM() 
'*  版数　　　: 001
'*  機能概要　: 条件入力部の企業名データセット
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/05/16 Ver 001 版数を001とする  by 中本
'************************************************************************

	afSelect_KigyoM = false

	'HTML作成		
	xStr = "SELECT M_企業選択.企業CD, M_企業.企業略称 "
	xStr = xStr & "FROM M_企業選択 INNER JOIN M_企業 ON M_企業選択.企業CD = M_企業.企業CD "
	xStr = xStr & "WHERE (M_企業選択.仕入先CD=" & aglngShiiresakiCd & ") "
	xStr = xStr & "ORDER BY M_企業選択.企業CD"

	'検索データの取得
	agblnResultFlg = cfMkArraySearchData(xStr,agKigyoTotalData,agstrKigyoMData,True)
		
	select case agblnResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML_KigyoM(SQL_DATA_NONE)
		exit function 
	case SQL_NG
	'Dbエラー時処理
		call asErrorHTML_KigyoM(SQL_NG)
		exit function 
	end select

	'JavaScriptの配列にデータを格納
	Call asMK_KigyoArrow()

	afSelect_KigyoM = true

end Function
%>

<%
Sub asErrorHTML_KigyoM(apintErrorNumber)
'************************************************************************
'*  関数名　　: Sub asErrorHTML_KigyoM() 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: apintErrorNumber:エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/05/16 Ver 001 版数を001とする  by 中本
'************************************************************************

	'HTML作成
%>
	<body onload="afRedraw_fraMeisai();">
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center"><td NOWRAP align="center">
	<center>
<%	if apintErrorNumber = SQL_DATA_NONE then%>	
		<font color="red" ><strong>企業マスタにデータがありませんでした</strong></font>
<%	else%>	
		<font color="red" ><strong>データベースエラー(管理者に問い合わせてください)</strong></font>	
<%	end if%>	
	</center>
	</td></tr></table>
	</body>
	</html>
<%	
end sub
%>

<%
Sub asMK_KigyoArrow()
'************************************************************************
'*  関数名　　: Sub asMK_KigyoArrow() 
'*  版数　　　: 001
'*  機能概要　: Java用の配列に企業マスタ情報を格納する
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/05/16 Ver 001 版数を001とする  by 中本 
'************************************************************************
%>
		<SCRIPT LANGUAGE="JavaScript">
		<!--

<%		Dim aplngIdx	%>
		for (aplngIdx=0;aplngIdx < <%=ubound(agstrKigyoMData,2) + 1%>;aplngIdx++) {
			agKigyoArray[aplngIdx] = new Array;
		}
<%
		for aplngIdx =0 to ubound(agstrKigyoMData,2)
%>
			agKigyoArray[<%=aplngIdx%>][0] = "<%= cfSetZero(agstrKigyoMData(0,aplngIdx)) %>";
			agKigyoArray[<%=aplngIdx%>][1] = "<%= cfSetSpace(agstrKigyoMData(1,aplngIdx)) %>";
<%
		next
%>
		-->
		</script>

<%
end sub
%>
