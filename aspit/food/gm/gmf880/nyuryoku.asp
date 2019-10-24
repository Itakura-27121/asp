<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : nyuryoku.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 登録画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2002/06/12 Ver 001 版数を001とする  by 中本
'*                : 2005/07/14 Rev5.7.15 配送パターン追加対応 by 安倍
'*                : 2012/12/27 Rev12.12.27 登録時のメッセージ追加 by 渡邉
'*                : Rev 14.1.28 発注日と納品日チェック方法修正 by 土井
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
	<% 'csGetDayname "document.frmNyuryoku.selNouhin_Year","document.frmNyuryoku.selNouhin_Month","document.frmNyuryoku.selNouhin_Day","Youbi_Nouhin" %>
	return true;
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
//	var apstrNouhin = new Date(apstrYear,apstrMonth-1,apstrDay);
//	apstrNouhin.setDate(apstrNouhin.getDate() + 1);
//	var apNouhin_Year = apstrNouhin.getYear();
//	var apNouhin_Month = apstrNouhin.getMonth()+1;
//	var apNouhin_Day = apstrNouhin.getDate();

//	for (apIdx=0; apIdx<=(document.frmNyuryoku.selNouhin_Year.length-1) ; apIdx++)
//	{
//		if (document.frmNyuryoku.selNouhin_Year.options[apIdx].value == apNouhin_Year){
//			document.frmNyuryoku.selNouhin_Year.options[apIdx].selected = true;
//			break;
//		}	 
//	}
//	for (apIdx=0; apIdx<=(document.frmNyuryoku.selNouhin_Month.length-1) ; apIdx++)
//	{
//		if (document.frmNyuryoku.selNouhin_Month.options[apIdx].value == apNouhin_Month){
//			document.frmNyuryoku.selNouhin_Month.options[apIdx].selected = true;
//			break;
//		}	 
//	}
//	for (apIdx=0; apIdx<=(document.frmNyuryoku.selNouhin_Day.length-1) ; apIdx++)
//	{
//		if (document.frmNyuryoku.selNouhin_Day.options[apIdx].value == apNouhin_Day){
//			document.frmNyuryoku.selNouhin_Day.options[apIdx].selected = true;
//			break;
//		}	 
//	}
	afGetYoubi_Hacchu();
//	afGetYoubi_Nouhin();
	return true;
}

//登録前チェック(更新ボタン押下時)
function afAddDateChk()
{
	
	//店舗選択ﾁｪｯｸ  休日区分が配送のとき、店舗選択時に全企業指定になっていたらエラー
	if((document.frmNyuryoku.selKyujituKbnList.value=="1") && 
	   (document.frmNyuryoku.radSentaku[1].checked==true) && 
	   (document.frmNyuryoku.selKigyoList_N.value=="0")){
		alert("店舗登録のときは、企業を選択後、店舗を指定してください");
		return false;
	}

	//休日区分が1（：配送）の場合は納品日に日付をセット
//	if (document.frmNyuryoku.selKyujituKbnList.value=="1"){

//		var apstrYear=document.frmNyuryoku.selHiduke_Year.value;
//		var apstrMonth=document.frmNyuryoku.selHiduke_Month.value;
//		var apstrDay=document.frmNyuryoku.selHiduke_Day.value;
//		var apIdx;

//		for (apIdx=0; apIdx<=(document.frmNyuryoku.selNouhin_Year.length-1) ; apIdx++)
//		{
//			if (document.frmNyuryoku.selNouhin_Year.options[apIdx].value == apstrYear){
//				document.frmNyuryoku.selNouhin_Year.options[apIdx].selected = true;
//				break;
//			}	 
//		}
//		for (apIdx=0; apIdx<=(document.frmNyuryoku.selNouhin_Month.length-1) ; apIdx++)
//		{
//			if (document.frmNyuryoku.selNouhin_Month.options[apIdx].value == apstrMonth){
//				document.frmNyuryoku.selNouhin_Month.options[apIdx].selected = true;
//				break;
//			}	 
//		}
//		for (apIdx=0; apIdx<=(document.frmNyuryoku.selNouhin_Day.length-1) ; apIdx++)
//		{
//			if (document.frmNyuryoku.selNouhin_Day.options[apIdx].value == apstrDay){
//				document.frmNyuryoku.selNouhin_Day.options[apIdx].selected = true;
//				break;
//			}	 
//		}
//		afGetYoubi_Nouhin();
		
		//納品月・納品日のFormat
//		if(apstrMonth<10){
//			apstrMonth = "0" + apstrMonth;
//		}
//		if(apstrDay<10){
//			apstrDay = "0" + apstrDay;
//		}
//		alert("納品日は" + apstrYear + "/" + apstrMonth + "/" + apstrDay + "にセットされます");
//	}

	//妥当チェック
	<% csChkDate "document.frmNyuryoku.selHiduke_Year","document.frmNyuryoku.selHiduke_Month","document.frmNyuryoku.selHiduke_Day" %>
	<% csChkDate "document.frmNyuryoku.selHacchu_Year","document.frmNyuryoku.selHacchu_Month","document.frmNyuryoku.selHacchu_Day" %>
	<%' csChkDate "document.frmNyuryoku.selNouhin_Year","document.frmNyuryoku.selNouhin_Month","document.frmNyuryoku.selNouhin_Day" %>

	var apstrHiduke = parent.fraCommand.afFormat_Date(document.frmNyuryoku.selHiduke_Year.value,document.frmNyuryoku.selHiduke_Month.value,document.frmNyuryoku.selHiduke_Day.value); 
	var apstrHacchu = parent.fraCommand.afFormat_Date(document.frmNyuryoku.selHacchu_Year.value,document.frmNyuryoku.selHacchu_Month.value,document.frmNyuryoku.selHacchu_Day.value); 
//	var apstrNouhin = parent.fraCommand.afFormat_Date(document.frmNyuryoku.selNouhin_Year.value,document.frmNyuryoku.selNouhin_Month.value,document.frmNyuryoku.selNouhin_Day.value);

//	//日付＝発注日はエラー
//	if (apstrHiduke==apstrHacchu){
//		alert("日付の設定が誤っています");
//		return false;
//	}
	//日付＝納品日はエラー(休日区分が休日のときのみ)	
//	if (apstrHiduke==apstrNouhin && document.frmNyuryoku.selKyujituKbnList.value=="0"){
//		alert("日付の設定が誤っています");
//		return false;
//	}
	if (apstrHacchu<frmNyuryoku.hidNow.value || apstrHiduke<frmNyuryoku.hidNow.value){
		alert("過去日付は設定できません");
		return false;
	}
		
	//発注日>納品日はエラー
// Rev 14.1.28
/*
	if (apstrHacchu>=apstrHiduke){
*/
	if (apstrHacchu>apstrHiduke){
		alert("日付の設定が誤っています");
		return false;
	}
	if (apstrHiduke<frmNyuryoku.hidNow.value){
		alert("過去日付は設定できません");
		return false;
	}
	
	//全営業所＆全企業チェック
	//営業所数の取得	
	var aglngEigyoushoCount = document.frmNyuryoku.hidEigyoshoCount.value;
	
	//休日区分が「休日」の時
	if(document.frmNyuryoku.selKyujituKbnList.value=="0"){
		//店舗選択時に全企業指定
		if((document.frmNyuryoku.radSentaku[1].checked==true) && 
		  (document.frmNyuryoku.selKigyoList_N.value=="0")){
			if (confirm("全企業の受注が受けられなくなりますが、\n よろしいですか？")==false){
				return false;
			}
		}else{
			//営業所数確認
			if(aglngEigyoushoCount=="0"){
			}else{
				//営業所選択時に全営業所指定
				if((document.frmNyuryoku.radSentaku[0].checked==true) && 
				(document.frmNyuryoku.selEigyoshoList.value=="0")){
					if (confirm("全営業所の受注が受けられなくなりますが、\n よろしいですか？")==false){
						return false;  
					}
				}
				//営業所選択時に全企業指定
				if((document.frmNyuryoku.radSentaku[0].checked==true) && 
				(document.frmNyuryoku.selKigyoList_N.value=="0")){
					if (confirm("全企業の受注が受けられなくなりますが、\n よろしいですか？")==false){
						return false;  
					}
				}
			}
		}
	}else{
	//休日区分が「配送」の時
		//店舗選択時に全企業指定
		if((document.frmNyuryoku.radSentaku[1].checked==true) && 
		  (document.frmNyuryoku.selKigyoList_N.value=="0")){
			if (confirm("全企業の受注を受けることになりますが、\n よろしいですか？")==false){
				return false;
			}
		}else{
			//営業所数確認
			if(aglngEigyoushoCount=="0"){
			}else{
				//営業所選択時に全営業所指定
				if((document.frmNyuryoku.radSentaku[0].checked==true) && 
					(document.frmNyuryoku.selEigyoshoList.value=="0")){
					if (confirm("全営業所の受注を受けることになりますが、\n よろしいですか？")==false){
						return false;
					}
				}
				//営業所選択時に全企業指定
				if((document.frmNyuryoku.radSentaku[0].checked==true) && 
					(document.frmNyuryoku.selKigyoList_N.value=="0")){
					if (confirm("全企業の受注を受けることになりますが、\n よろしいですか？")==false){
						return false;
					}
				}
			}
		}
	}

	return true;
}

//更新前チェック(検索ボタン押下時)
function afUpdChk()
{
	var apstrHacchu; 
	var apstrNouhin;

	//休日区分が1（：配送）の場合は納品日に日付をセット
	if (document.frmNyuryoku.hidKyujituKbn.value=='1'){

		var apstrHiduke = new Date(document.frmNyuryoku.hidHiduke.value);
		apstrHiduke.setDate(apstrHiduke.getDate());
		var apstrYear = apstrHiduke.getYear();
		var apstrMonth = apstrHiduke.getMonth()+1;
		var apstrDay = apstrHiduke.getDate();
		var apIdx;
	    apstrHacchu = parent.fraCommand.afFormat_Date(document.frmNyuryoku.selHacchu_Year.value,document.frmNyuryoku.selHacchu_Month.value,document.frmNyuryoku.selHacchu_Day.value); 
		
//		for (apIdx=0; apIdx<=(document.frmNyuryoku.selNouhin_Year.length-1) ; apIdx++)
//		{
//			if (document.frmNyuryoku.selNouhin_Year.options[apIdx].value == apstrYear){
//				document.frmNyuryoku.selNouhin_Year.options[apIdx].selected = true;
//				break;
//			}	 
//		}
//		for (apIdx=0; apIdx<=(document.frmNyuryoku.selNouhin_Month.length-1) ; apIdx++)
//		{
//			if (document.frmNyuryoku.selNouhin_Month.options[apIdx].value == apstrMonth){
//				document.frmNyuryoku.selNouhin_Month.options[apIdx].selected = true;
//				break;
//			}	 
//		}
//		for (apIdx=0; apIdx<=(document.frmNyuryoku.selNouhin_Day.length-1) ; apIdx++)
//		{
//			if (document.frmNyuryoku.selNouhin_Day.options[apIdx].value == apstrDay){
//				document.frmNyuryoku.selNouhin_Day.options[apIdx].selected = true;
//				break;
//			}	 
//		}
//		afGetYoubi_Nouhin();

//		alert("納品日は" + document.frmNyuryoku.hidHiduke.value + "にセットされます");
	//妥当チェック
	<% csChkDate "document.frmNyuryoku.selHacchu_Year","document.frmNyuryoku.selHacchu_Month","document.frmNyuryoku.selHacchu_Day" %>
		//発注日>納品日はエラー
	if (apstrHacchu<frmNyuryoku.hidNow.value || apstrHiduke<frmNyuryoku.hidNow.value){
		alert("過去日付は設定できません");
		return false;
	}
// Rev 14.1.28 edit
/*
		if (apstrHacchu>=apstrHiduke){
*/
		if (apstrHacchu>apstrHiduke){
			alert("日付の設定が誤っています");
			return false;
		}
	}

	<% 'csChkDate "document.frmNyuryoku.selNouhin_Year","document.frmNyuryoku.selNouhin_Month","document.frmNyuryoku.selNouhin_Day" %>
	if (apstrHiduke<frmNyuryoku.hidNow.value){
		alert("過去日付は設定できません");
		return false;
	}

//	//日付＝発注日はエラー
//	apstrHacchu = afFormat_Date(document.frmNyuryoku.selHacchu_Year.value,document.frmNyuryoku.selHacchu_Month.value,document.frmNyuryoku.selHacchu_Day.value);
//	if (document.frmNyuryoku.hidHiduke.value==apstrHacchu){
//		alert("日付の設定が誤っています");
//		return false;
//	}
	//日付＝納品日はエラー(休日区分が休日のときのみ)	
//	apstrNouhin = parent.fraCommand.afFormat_Date(document.frmNyuryoku.selNouhin_Year.value,document.frmNyuryoku.selNouhin_Month.value,document.frmNyuryoku.selNouhin_Day.value);
//	if (document.frmNyuryoku.hidHiduke.value==apstrNouhin && document.frmNyuryoku.hidKyujituKbn.value=="0"){
//		alert("日付の設定が誤っています");
//		return false;
//	}

	return true;
}


//営業所名取得失敗時、明細画面の変更処理
function afRedraw_fraMeisai()
{
	parent.fraMeisai.location.href="../null.asp";
}

var agKigyoArray = new Array;
var agTenpoArray = new Array;
var agTenpoDataCnt;
var agHaisoArray = new Array;
var	agHaisoDataCnt;

//入力部に企業名をセット
function afSetKigyoList(apstrKigyoCd,apKigyoDataCnt)
{
	var htmlstr="";
	var aplngIdx;
	var apstrKyujituKbn;
	var apstrListKigyoCd;
	
	apstrKyujituKbn = document.frmNyuryoku.selKyujituKbnList.value;
	
	if(apstrKyujituKbn == 1){ 
	
		frmNyuryoku.selHacchu_Year.disabled=false;
		frmNyuryoku.selHacchu_Month.disabled=false;
		frmNyuryoku.selHacchu_Day.disabled=false;
		
//		document.frmNyuryoku.radSentaku[0].disabled=false;
//		document.frmNyuryoku.radSentaku[1].disabled=false;
		
		if(document.frmNyuryoku.radSentaku[0].checked==true){
			document.frmNyuryoku.radSentaku.value="1";
		}else{
			document.frmNyuryoku.radSentaku.value="2";
		}

		//休日区分=1(:配送)のとき
		
	}else{
		//休日区分=0(:休日)のとき

		frmNyuryoku.selHacchu_Year.disabled=true;
		frmNyuryoku.selHacchu_Month.disabled=true;
		frmNyuryoku.selHacchu_Day.disabled=true;
		
//		document.frmNyuryoku.radSentaku[0].checked=true;
		if(document.frmNyuryoku.radSentaku[0].checked==true){
			document.frmNyuryoku.radSentaku.value="1";
		}else{
			document.frmNyuryoku.radSentaku.value="2";
		}
//		document.frmNyuryoku.radSentaku[0].disabled=true;
//		document.frmNyuryoku.radSentaku[1].disabled=true;

//		htmlstr = "<select id='selKigyoList' name='selKigyoList' style='WIDTH:100%;' disabled>";
//		htmlstr = htmlstr + "</select>";

	}
	
	htmlstr = "<select id='selKigyoList_N' name='selKigyoList_N' style='WIDTH:100%' " + "onchange='JavaScript:if(frmNyuryoku.selTenpo.disabled==false){ csChgSecondListValue(frmNyuryoku.selTenpo,frmNyuryoku.selKigyoList_N.selectedIndex,null,false,false,valTenpo,txtTenpo,cntTenpo); } csChgSecondListValue(frmNyuryoku.selHaiso_N,frmNyuryoku.selKigyoList_N.selectedIndex,null,false,false,valHaiso,txtHaiso,cntHaiso);'>";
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

	//企業リストをセット
	parent.fraUpdate.divKigyo.innerHTML= htmlstr;

	afchngSentaku();
	
	// 配送先パターンリストボックスを設定
	if(afSetHaisoList(1) == false){
		return false;
	}
	return true;
}

//入力部に店舗名/営業所名をセット
function afSetTenpoList(apFlg)
{
	var htmlstr="";
	var aplngIdx;
	var apstrKyujituKbn;
	var apstrListTenpoCd;
	var apstrListKigyoCd;
	
	if(apFlg == 1){ 
	
		htmlstr = "<select id='selTenpo' name='selTenpo' style='WIDTH:100%'>";

		for (aplngIdx = 0; aplngIdx < agTenpoDataCnt; aplngIdx++) {
			apstrListKigyoCd = document.frmNyuryoku.selKigyoList_N.value;
			if (apstrListKigyoCd ==  agTenpoArray[aplngIdx][0]){
				htmlstr = htmlstr + "<option value='" + agTenpoArray[aplngIdx][1] + "'>" + agTenpoArray[aplngIdx][2] + "</option>";
			}
		}

		htmlstr = htmlstr + "</select>";

	}else{
		htmlstr = "<select id='selTenpo' name='selTenpo' style='WIDTH:100%;' disabled>";
		htmlstr = htmlstr + "</select>";
	}

	//企業リストをセット
	parent.fraUpdate.divTenpo.innerHTML= htmlstr;
	
	return true;
}

// 引数: apFlg == 1: 登録ボタン押下時
//     : apFlg != 1: 削除/更新ボタン押下時
function afSetHaisoList(apFlg)
{
	var htmlstr = "";
	var aplngIdx;

	// 登録時
	if(apFlg == 1){
		// 配送パターンセレクトボックスを作成
		htmlstr = "<select id='selHaiso_N' name='selHaiso_N' style='WIDTH:100%'>";
		for(aplngIdx = 0; aplngIdx < agHaisoDataCnt; aplngIdx++){
			// 保持している配送パターン配列の中から選択中の企業CDと一致するものをセレクトボックスの要素に設定
			if(document.frmNyuryoku.selKigyoList_N.value == agHaisoArray[aplngIdx][0]){
				htmlstr = htmlstr + "<option value='" + agHaisoArray[aplngIdx][1] + "'>" + agHaisoArray[aplngIdx][2] + "</option>";
			}
		}
		htmlstr = htmlstr + "</select>"
	}
	// 更新/削除時
	else{
	}

	// 配送パターンセレクトボックスをセット
	parent.fraUpdate.divHaiso.innerHTML = htmlstr;
	return true;
}

//店舗または営業所のListBox制御
function afchngSentaku()
{
	//営業所を選択している場合はリストの営業所を選択済みにする
	var aglngEigyoushoIndex = document.frmNyuryoku.hidEigyoshoIndex.value;
	frmNyuryoku.selEigyoshoList.selectedIndex = aglngEigyoushoIndex;
		
	if(frmNyuryoku.radSentaku.value!="2"){
		frmNyuryoku.selEigyoshoList.disabled=false;
//		frmNyuryoku.selTenpo.selectedIndex = 0;
//		frmNyuryoku.selTenpo.disabled=true;
		if(parent.fraUpdate.afSetTenpoList(0)==false){
			return false;
		}
	}else{
		frmNyuryoku.selEigyoshoList.selectedIndex = 0;	
		frmNyuryoku.selEigyoshoList.disabled=true;
//		frmNyuryoku.selTenpo.disabled=false;
		if(parent.fraUpdate.afSetTenpoList(1)==false){
			return false;
		}
	}
	
	
	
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
	Dim agstrTenpoMData()		'M_店舗データ
	
	Dim aglngHyojiKensu			'検索結果表示件数
	Dim agstrFrom				'検索FROM
	Dim agstrTo					'検索To
	Dim aglngKensakuHoukou		'明細部検索方向
	Dim aglngShiiresakiCd		'仕入先コード	
	
	Dim agintPhase				'更新フェイズ（登録／更新）		
	Dim agintUpdPhase			'明細行の状態（0:未更新行 1:追加行 2:更新行 3:削除行 4:追加した行を削除）		
	Dim agstrEigyoshoCd			'営業所コード
	Dim agstrEigyoshoNM			'営業所名
	Dim agstrTenpoCd			'店舗コード
	Dim agstrTenpoNM			'店舗名
	Dim agstrHiduke				'日付
	Dim agstrKyujituKbn			'休日区分
	Dim agstrKigyoCd			'企業コード
	Dim agstrKigyoNM			'企業名
	Dim agstrHacchu				'発注日
	Dim agstrNouhin				'納品日
	dim aglngRecCnt				'明細表示行数
	Dim apEigyoushoTotalData	'仕入先マスタ取得件数
	Dim agKigyoTotalData		'企業マスタ取得件数
	Dim agTenpoTotalData		'店舗マスタ取得件数

	Dim agstrHaisoMTbl()		'検索配送パターン格納配列
	Dim aglngHaisoCount			'配送パターン検索結果件数
	Dim agintHaisoResult		'配送パターン検索結果
	Dim agstrHaisoCd			'配送パターンコード
	Dim agstrHaisoNm			'配送パターン名称
	Dim aglngEigyoushoCount		'営業所数
	Dim agstrOpningEigyoshoCd	'初期営業所コード
	
	
	Const agSHORI_ADD = 0		'登録モード時
	Const agSHORI_UPD = 1		'更新モード時
	
	'メイン
	call Main

Sub Main()

	'セッションチェック
	if not cfSessionChk then exit sub

	'引継情報を変数に格納
	aglngShiiresakiCd	= Session("wk_ComCD")
	agintPhase			= cint(Request("hidPhase"))
	agstrOpningEigyoshoCd = cstr(SESSION("wk_BrcCD"))	
		
	aglngHyojiKensu		= Request("hidHyoujikensu")
	agstrFrom			= Request("hidTaishoFrom")
	agstrTo				= Request("hidTaishoTo")
	if Request("hidKensakuHoukou") = "" then
		aglngKensakuHoukou	= "0"
	else
		aglngKensakuHoukou	= Request("hidKensakuHoukou")
	end if

	agstrEigyoshoCd = Request("hidEigyoshoCd")		
	agstrEigyoshoNm = Request("hidEigoshoNm")		
	agstrTenpoCd = Request("hidTenpoCd")
	agstrTenpoNm = Request("hidTenpoNm")
	agstrHiduke = Request("hidHiduke")			 
	agstrKyujituKbn = Request("hidKyujituKbn")
	agstrKigyoCd = CLng(Request("hidKigyoCd"))
	agstrKigyoNm = Request("hidKigyoNm")		
	agstrHacchu = Request("hidHacchu")
	agstrNouhin = Request("hidNouhin")			
	agintUpdPhase = cint(Request("hidUpdPhase"))	
	agstrHaisoCd = Request("hidHaisoCd")
	agstrHaisoNm = Request("hidHaisoNm")
	aglngEigyoushoCount =  "0"

	'Listbox用のデータを取得(登録時のみ）
	if agintPhase <> agSHORI_UPD then
		'営業所データ
		if afSelect_EigyoushoM = false then exit sub
		'企業データ
		if afSelect_KigyoM = false then exit sub
		'店舗データ
		if afSelect_TenpoM = false then exit sub
		' 配送パターン
		if afSelect_HaisoM = false then exit sub
	end if

%>
	<center>
<%	select case agintPhase
	case agSHORI_ADD%>	
		<body onload="frmNyuryoku.selEigyoshoList.focus();afGetYoubi_Hiduke();afGetYoubi_Hacchu();afGetYoubi_Nouhin();afSetKigyoList('<%=trim(agstrKigyoCd)%>',<%=agKigyoTotalData%>); csChgSecondListValue(frmNyuryoku.selHaiso_N,frmNyuryoku.selKigyoList_N.selectedIndex,null,false,false,valHaiso,txtHaiso,cntHaiso);">
<%	case agSHORI_UPD
		if agstrKyujituKbn = "1" then%>
		<body onload="frmNyuryoku.selHacchu_Year.focus();afGetYoubi_Hacchu();afGetYoubi_Nouhin();">
<%		else%>
		<body>
<%		end if
	end select%>
	<form action="meisai.asp" method="post" name="frmNyuryoku" target="fraMeisai" onsubmit="return false">
<%	'明細画面からの引継情報%>
	<INPUT type="hidden" name="hidPhase" value="0">									<%'更新フェイズ%>
	<INPUT type="hidden" name="hidUpdPhase" value="1">								<%'明細行の状態フェイズ%>
	<INPUT type="hidden" name="hidPhase_Tuika" value="0">							<%'追加フェイズ%>
	<INPUT type="hidden" name="hidUpFlg" value="1">
	<INPUT type="hidden" name="hidHyoujikensu" value="<%=aglngHyojiKensu%>">		<%'明細部表示件数%>
	<INPUT type="hidden" name="hidTaishoFrom" value="<%=agstrFrom%>">				<%'引継対象期間From%>
	<INPUT type="hidden" name="hidTaishoTo" value="<%=agstrTo%>">					<%'引継対象期間To%>
	<INPUT type="hidden" name="hidKensakuHoukou" value="<%=aglngKensakuHoukou%>">	<%'検索方向%>
	<INPUT type="hidden" name="hidNow" value="<%=format(now,"yyyy/mm/dd")%>">	<%'検索方向%>
	<input type="hidden" name="selHaiso_L" value="<% = Request("selHaiso_L") %>">
	<input type="hidden" name="selKigyoList_L" value="<% = Request("selKigyoList_L") %>">

	<table align ="center">
	<tr>
	<td>
		<table WIDTH="320px" HEIGHT="20px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<%	'入力部編集 %>
			<tr>
				<%	
					'休日区分	
					call asEditHTML_DefaultKyujituKbn 
					'営業所 
					call asEditHTML_EigyoshoM
					'日付	
					call asEditHTML_DefaultHiduke 
				%>
			</tr>
			<tr>
				<%	
					'選択条件	
					call asEditHTML_Joken 
					'企業 
					call asEditHTML_KigyoM
					'発注日	
					call asEditHTML_DefaultHacchu 
				%>
			</tr>
			<tr>	
				<%
					' 配送パターン名
					Call asEditHTML_HaisoM
					'店舗	
					call asEditHTML_TenpoM
				'	call asEditHTML_DefaultNouhin	
				%>
				<td noWrap HEIGHT="20px" bgcolor=<% = MASTER_TABLE_FIELD %> align="center" colspan="2">&nbsp;
<%	if agintPhase = agSHORI_ADD then%>
				<input type="button" value="登録" style="WIDTH: 50px" 
				onclick="javascript:if(confirm('登録しますか？')==false){return false;}else{if (afAddDateChk()){frmNyuryoku.hidUpdPhase.value='1';frmNyuryoku.submit();}}" id="btnUpd" name="btnUpd">
<%	else
		if agstrKyujituKbn="1" then%>
				<input type="button" value="更新" style="WIDTH: 50px" 
				onclick="javascript:if(confirm('更新しますか？')==false){return false;}else{if (afUpdChk()){frmNyuryoku.hidUpdPhase.value='2';frmNyuryoku.submit();}}" id="btnUpd" name="btnUpd">
<%		end if
			if agintUpdPhase >= "3" then%> 
				<input type="button" value="削除" style="WIDTH: 50px" id="btnDelete2" name="btnDelete" disabled>
<%			else%>
				<input type="button" value="削除" style="WIDTH: 50px" 
				onclick="javascript:if (confirm('削除しますか？')==false){return false;}else{frmNyuryoku.hidUpdPhase.value='3';frmNyuryoku.submit();}" id="btnDelete2" name="btnDelete">
<%			end if%>
<%	end if%>
			</td></tr>

		</table>
	</td>
	<td colspan=2 WIDTH="50px">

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
    Dim aplngCount	'営業所数カウント
    dim aplngEigyoIndex  
    
%>
	<td NOWRAP WIDTH="60px" bgcolor="<% = MASTER_TABLE_TITLE %>" align="left">
	<font color="white">営業所名</font>
	</td>
<%
	'登録モード時
	if agintPhase = agSHORI_ADD then%>
		<td NOWRAP WIDTH="170px" HEIGHT="20px" bgcolor="<% = MASTER_TABLE_FIELD %>" >
			<select id="selEigyoshoList" name="selEigyoshoList" style="WIDTH:100%">
<%				'営業所名称セット%>
				<option value='0' selected>全営業所</option>
<%				aplngIdx = 0
				aplngCount = 0
				aplngEigyoIndex = 0
				if apEigyoushoTotalData > 0 then
					Do until aplngIdx > ubound(agstrEigyoshoMData,2) %>
						<option value="<% = agstrEigyoshoMData(0,aplngIdx) %>"><% = agstrEigyoshoMData(1,aplngIdx) %></option>
						
						<%
						'営業所確認
						if Cstr(agstrOpningEigyoshoCd) = Cstr(agstrEigyoshoMData(0,aplngIdx)) then
							aplngEigyoIndex = aplngIdx + 1
						end if
						%>
						
	<%					aplngIdx = aplngIdx + 1
					Loop
				aplngCount = aplngIdx
				end if%>
			</select>
		</td>
		<INPUT type="hidden" name="hidEigyoshoCount" value="<% = aplngCount %>">
		<INPUT type="hidden" name="hidEigyoshoIndex" value="<% = aplngEigyoIndex %>">
<%	else
	'更新モード時%>
<%		if agstrEigyoshoCd = 0 then 
			agstrEigyoshoNm = "全営業所"
		end if	
%>		
		<td NOWRAP WIDTH="170px" HEIGHT="20px" bgcolor="<% = MASTER_TABLE_FIELD %>" >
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
	<td NOWRAP WIDTH="80px" bgcolor="<% = MASTER_TABLE_TITLE %>" align="left">
	<font color="white">日付(納品日)</font>
	</td>
<%
	if agintPhase = agSHORI_ADD then
			apstrHiduke = dateadd("d",1,now)
%>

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
			</select>年
		<%'月%>
			<select id="selHiduke_Month" name="selHiduke_Month" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubi_Hiduke();afSet_HacchuAndNouhin();">
		   <%for aplngIdx = 1 to  12
				if aplngIdx = DatePart("m",apstrHiduke) then	'システム月か？%>
					<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option>
				<%else%>
					<option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
				end if			
			 next%>
			</select>月
		<%'日%>
			<select id="selHiduke_Day" name="selHiduke_Day" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubi_Hiduke();afSet_HacchuAndNouhin();">
		   <%for aplngIdx = 1 to  31
				if aplngIdx = DatePart("d",apstrHiduke) then	'システム日か？%>
					<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option>
				<%else%>
					<option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
				end if			
			 next%>
			</select>日<FONT id="Youbi_Hiduke"></FONT>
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
			<INPUT type="hidden" name="hidHiduke" value="<% = agstrHiduke %>">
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
	<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" align="left">
	<font color="white">企業名</font>
	</td>
<%	'登録モード時
	if agintPhase = agSHORI_ADD then%>
		<td NOWRAP width="170px" HEIGHT="20px" bgcolor="<% = MASTER_TABLE_FIELD %>" >
			<div id="divKigyo">
		</td>
<%	else
	'更新モード時%>
<%		if agstrKigyoCd = "0" then 
			agstrKigyoNm = "全企業"
		end if%>		
		<td NOWRAP HEIGHT="20px" bgcolor="<% = MASTER_TABLE_FIELD %>" >
			<INPUT type="hidden" name="hidKigyoCd" value="<% = agstrKigyoCd %>">
			<label name="lblKigyoNm"><%=agstrKigyoNm%></label>
		</td>
<%	end if
end sub
%>

<%
Sub asEditHTML_TenpoM()
'************************************************************************
'*  関数名　　: Sub asEditHTML_TenpoM() 
'*  版数　　　: 001
'*  機能概要　: 店舗名表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/06/10 Ver 001 版数を001とする  by 中本
'************************************************************************
	Dim aplngIdx	'ループカウンタ
	Dim aplngCd		'
%>
	<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" align="left">
	<font color="white">店舗名</font>
	</td>
<%	'登録モード時
	if agintPhase = agSHORI_ADD then%>
		<td NOWRAP width="170px" HEIGHT="20px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<div id="divTenpo">
		</td>
<%	else
	'更新モード時%>
<%		if agstrTenpoCd = "0" then 
			agstrTenpoNm = ""
		end if%>		
		<td NOWRAP HEIGHT="20px" bgcolor="<% = MASTER_TABLE_FIELD %>" >
			<INPUT type="hidden" name="hidTenpoCd" value="<% = agstrTenpoCd %>">
			<label name="lblTenpoNm"><%=agstrTenpoNm%></label>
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
	<td NOWRAP WIDTH="80px" bgcolor="<% = MASTER_TABLE_TITLE %>" align="left">
	<font color="white">休日区分</font>
	</td>
<%
	'登録時
	if agintPhase = agSHORI_ADD then%>
		<td noWrap width="150px" HEIGHT="20px" bgcolor=<% = MASTER_TABLE_FIELD %>>
			<select id="selKyujituKbnList" name="selKyujituKbnList" style="HEIGHT: 20px; WIDTH: 55px" onchange="afSetKigyoList('',<%=agKigyoTotalData%>);">
			<option value="0" selected>休日</option>
			<option value="1">配送</option>
			</select>
		</td>
<%	else
		if agstrKyujituKbn = "0" then
			apstrKyujituKbnNm = "休日"
		else
			apstrKyujituKbnNm = "配送"
		end if%>
		<td noWrap width="150px" HEIGHT="20px" bgcolor=<% = MASTER_TABLE_FIELD %>>
			<INPUT type="hidden" name="hidKyujituKbn" value="<% = agstrKyujituKbn %>">
			<label name="lblKyujituKbnNm"><%=apstrKyujituKbnNm%></label>
		</td>
<%  end if
end sub
%>


<%
Sub asEditHTML_Joken()
'************************************************************************
'*  関数名　　: Sub asEditHTML_Joken() 
'*  版数　　　: 001
'*  機能概要　: 選択条件（営業所／店舗）
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: 
'*  更新履歴　: 2002/06/12 Ver 001 版数を001とする  by 中本
'************************************************************************

%>
	<td NOWRAP WIDTH="60px" bgcolor="<% = MASTER_TABLE_TITLE %>" align="left">
	<font color="white">選択条件</font>
	</td>
<%
	'登録モード時
	if agintPhase = agSHORI_ADD then%>
		<td noWrap width="120px" HEIGHT="20px" bgcolor=<% = MASTER_TABLE_FIELD %>>
			<INPUT type='radio' name='radSentaku' value='1' checked onclick="frmNyuryoku.radSentaku.value=this.value;afchngSentaku();">営業所
			<INPUT type='radio' name='radSentaku' value='2' onclick="frmNyuryoku.radSentaku.value=this.value;afchngSentaku();">店舗
		</td>
<%	else%>
		<td noWrap width="120px" HEIGHT="20px" bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;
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
	aplngYear_First = DatePart("yyyy",dateadd("yyyy",-1,now))
	aplngYear_Last = DatePart("yyyy",dateadd("yyyy",1,now))

	'登録モード時
	if agintPhase = agSHORI_ADD then
		apDefault_Hacchu = now
	else
	'更新モード時
		apDefault_Hacchu = agstrHacchu
	end if

	'発注日セット%>
		<td NOWRAP WIDTH="80px" bgcolor="<% = MASTER_TABLE_TITLE %>" align="left">
		<font color="white">発注日</font>
		</td>
		<td noWrap width="230px" HEIGHT="20px" bgcolor=<% = MASTER_TABLE_FIELD %>>
<%	if agintPhase = agSHORI_ADD or agstrKyujituKbn <> "0" then	%> 
	<%'年%>
			<select id="selHacchu_Year" name="selHacchu_Year" style="HEIGHT: 20px; WIDTH: 55px" onChange=afGetYoubi_Hacchu();>
		   <%for aplngIdx = aplngYear_First to  aplngYear_Last
				if aplngIdx = DatePart("yyyy",apDefault_Hacchu) then	'設定値であれば選択行に%>
					<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option>
				<%else%>
					<option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
				end if			
			 next%>
			</select>年
	<%'月%>
			<select id="selHacchu_Month" name="selHacchu_Month" style="HEIGHT: 20px; WIDTH: 40px" onChange=afGetYoubi_Hacchu();>
		   <%for aplngIdx = 1 to  12
				if aplngIdx = DatePart("m",apDefault_Hacchu) then	'設定値であれば選択行に%>
					<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option>
				<%else%>
					<option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
				end if			
			 next%>
			</select>月
	<%'日%>
			<select id="selHacchu_Day" name="selHacchu_Day" style="HEIGHT: 20px; WIDTH: 40px" onChange=afGetYoubi_Hacchu();>
		   <%for aplngIdx = 1 to  31
				if aplngIdx = DatePart("d",apDefault_Hacchu) then	'設定値であれば選択行に%>
					<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option>
				<%else%>
					<option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
				end if			
			 next%>
			</select>日<FONT id="Youbi_Hacchu"></FONT>
<%	else	%>
		 <input type="hidden"name="selHacchu_Year" >
		 <input type="hidden"name="selHacchu_Month" >
		 <input type="hidden"name="selHacchu_Day" >
<%	end if	%>
		&nbsp;</td>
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
	aplngYear_First = DatePart("yyyy",dateadd("yyyy",-1,now))
	aplngYear_Last = DatePart("yyyy",dateadd("yyyy",1,now))

	'登録モード時
	if agintPhase = agSHORI_ADD then
		apDefault_Nouhin = dateadd("d",1,now)
	else
	'更新モード時
		apDefault_Nouhin = agstrNouhin
	end if

	'納品日セット%>
		<td NOWRAP WIDTH="50px" bgcolor="<% = MASTER_TABLE_TITLE %>" align="left">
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
		call asErrorHTML(SQL_NG)
		exit function 
	end select

	afSelect_EigyoushoM = true

end Function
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
'	xStr = "SELECT 0 as 企業CD,'全企業' as 企業略称 FROM M_企業 "
'	xStr = xStr & "UNION "
	xStr = "SELECT M_企業選択.企業CD, M_企業.企業略称 "
	xStr = xStr & "FROM M_企業選択 INNER JOIN M_企業 ON M_企業選択.企業CD = M_企業.企業CD "
	xStr = xStr & "WHERE (M_企業選択.仕入先CD=" & aglngShiiresakiCd & ") "
	xStr = xStr & "ORDER BY M_企業選択.企業CD"

	'検索データの取得
	agblnResultFlg = cfMkArraySearchData(xStr,agKigyoTotalData,agstrKigyoMData,True)
		
	select case agblnResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML(1)
		exit function 
	case SQL_NG
	'Dbエラー時処理
		call asErrorHTML(SQL_NG)
		exit function 
	end select

	'JavaScriptの配列にデータを格納
	Call asMK_KigyoArrow()

	afSelect_KigyoM = true

end Function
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

<%
Sub asMK_TenpoArrow()
'************************************************************************
'*  関数名　　: Sub asMK_TenpoArrow() 
'*  版数　　　: 001
'*  機能概要　: Java用の配列に店舗マスタ情報を格納する
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/06/13 Ver 001 版数を001とする  by 中本 
'************************************************************************
%>
		<SCRIPT LANGUAGE="JavaScript">
		<!--

<%		Dim aplngIdx	%>
		for (aplngIdx=0;aplngIdx < <%=ubound(agstrTenpoMData,2) + 1%>;aplngIdx++) {
			agTenpoArray[aplngIdx] = new Array;
		}
<%
		for aplngIdx =0 to ubound(agstrTenpoMData,2)
%>
			agTenpoArray[<%=aplngIdx%>][0] = "<%= cfSetZero(agstrTenpoMData(0,aplngIdx)) %>";
			agTenpoArray[<%=aplngIdx%>][1] = "<%= cfSetSpace(agstrTenpoMData(1,aplngIdx)) %>";
			agTenpoArray[<%=aplngIdx%>][2] = "<%= cfSetSpace(agstrTenpoMData(2,aplngIdx)) %>";
<%
		next
%>
		agTenpoDataCnt = "<%= agTenpoTotalData %>";
		-->
		</script>

<%
end sub
%>


<%
Function afSelect_TenpoM()
'************************************************************************
'*  関数名　　: Function afSelect_TenpoM() 
'*  版数　　　: 001
'*  機能概要　: 条件入力部の企業名データセット
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/05/16 Ver 001 版数を001とする  by 中本
'************************************************************************
	Dim apIdx 'ﾙｰﾌﾟｶｳﾝﾀ
	Dim apIdx2 'ﾙｰﾌﾟｶｳﾝﾀ
	Dim apstrKigyoMData_List

	afSelect_TenpoM = false

	'HTML作成		
	xStr = "SELECT M_店舗.企業CD,M_店舗.店舗CD, M_店舗.店舗名称" & _ 
			" FROM M_企業選択 INNER JOIN M_企業 ON M_企業選択.企業CD = M_企業.企業CD" & _
			" INNER JOIN M_店舗 ON M_企業.企業CD = M_店舗.企業CD" & _
			" WHERE M_企業選択.仕入先CD=" & aglngShiiresakiCd & _
			" UNION" & _
			" SELECT 0 as 企業CD,0 as 店舗CD,' ' as 店舗名称" & _
			" FROM M_店舗" & _
			" ORDER BY M_店舗.企業CD,M_店舗.店舗CD" 


	'検索データの取得
	agblnResultFlg = cfMkArraySearchData(xStr,agTenpoTotalData,agstrTenpoMData,True)
		
	select case agblnResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML(2)
		exit function 
	case SQL_NG
	'Dbエラー時処理
		call asErrorHTML(SQL_NG)
		exit function 
	end select

'	'JavaScriptの配列にデータを格納
'	Call asMK_KigyoArrow()

    '親子ドロップダウンリスト用配列作成
	cgstrSecondValueNm	= "valTenpo"								        '店舗リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtTenpo"									        '店舗リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntTenpo"								        '店舗リスト組織上位毎カウント JAVA格納配列名

	redim apstrKigyoMData_List(1,agKigyoTotalData)
	apstrKigyoMData_List(0,0) = 0
	apstrKigyoMData_List(1,0) = "全企業"
	for apIdx = 1 to agKigyoTotalData
		apstrKigyoMData_List(0,apIdx) = agstrKigyoMData(0,apIdx-1)
		apstrKigyoMData_List(1,apIdx) = agstrKigyoMData(1,apIdx-1)
	next	

	call csMoveArray(apstrKigyoMData_List,cgintFirst)					     '配列セット(企業)

	call csMoveArray(agstrTenpoMData,cgintSecond)					        '配列セット(店舗)
	call csMakeSecondArray(SQL_SUCCESS,agKigyoTotalData+1,0,0,1,2)	        'Java配列セット
	call csChgSecondListValue

	'JavaScriptの配列にデータを格納
	Call asMK_TenpoArrow()

	afSelect_TenpoM = true

end Function
%>

<%
Sub asErrorHTML(apintErrorNumber)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: apintErrorNumber:エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/06/12 Ver 001 版数を001とする  by 中本
'*            : 2005/07/20 Rev5.7.15 配送パターン追加対応 by 安倍
'************************************************************************
	'HTML作成

%>
	<body onload="afRedraw_fraMeisai();">
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center"><td NOWRAP align="center">
	<center>
<%	select case apintErrorNumber%>	
<%	case 1%>	
		<font color="red" ><strong>企業マスタに必要なデータが存在しませんでした</strong></font>
<%	case 2%>	
		<font color="red" ><strong>店舗マスタに必要なデータが存在しませんでした</strong></font>
<%	case 3%>
		<font color="red" ><strong>配送パターンマスタに必要なデータが存在しませんでした</strong></font>
<%	case SQL_NG%>	
		<font color="red" ><strong>処理がタイムアウトになりました<br>時間をおいて再度実行してください<br></strong></font>	
<%	end select%>	
	</center>
	</td></tr></table>
	</body>
	</html>
<%	
end sub
%>

<%
Sub asEditHTML_HaisoM()
'************************************************************************
'*  関数名　　: Sub asEditHTML_HaisoM() 
'*  版数　　　: 001
'*  機能概要　: 配送パターン名表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/07/14 Rev5.7.15 版数を001とする  by 安倍
'************************************************************************
%>
	<td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>" align="left">
	<font color="white">配送パターン名</font>
	</td>
<%	'登録時
	If agintPhase = agSHORI_ADD Then
%>		<td nowrap width="150px" height="20px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<div id="divHaiso">
		</td>
<%	Else 
		If agstrHaisoCd = "0" Then
			agstrHaisoNm = "基本配送"
		End If
%>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" align="left">
			<INPUT type="hidden" name="hidHaisoCd" value="<% = agstrHaisoCd %>" >
			<!-- 配送パターンCDを表示 -->
			<LABEL name="lblHaisoNm"><% = agstrHaisoNm %></LABEL>
		</td>
<%
	End If
End Sub
%>

<%
Function afSelect_HaisoM()
'************************************************************************
'*  関数名　　: Function afSelect_HaisoM() 
'*  版数　　　: 001
'*  機能概要　: 条件入力部の配送パターン名データセット
'*  引数　　　: 無し
'*  戻り値　　: 正常: true, 失敗: false
'*  備考　　　:
'*  更新履歴　: 2005/07/14 Rev5.7.15 版数を001とする  by 安倍
'************************************************************************
	Dim xSql
	Dim apIdx
	Dim apstrKigyoMData_List

	afSelect_HaisoM = false

	' 検索クエリを作成
	xSql = " SELECT M_仕入先配送パターン.企業CD "
	xSql = xSql & " ,M_仕入先配送パターン.配送パターンCD "
	xSql = xSql & " ,M_仕入先配送パターン.配送パターン名称 "
	xSql = xSql & " FROM M_仕入先配送パターン "
	xSql = xSql & " WHERE M_仕入先配送パターン.仕入先CD = " & aglngShiiresakiCd
	xSql = xSql & " UNION SELECT M_企業.企業CD ,99999 ,'全配送' FROM M_企業 "
	xSql = xSql & " UNION SELECT M_企業.企業CD ,0 ,'基本配送' FROM M_企業 "
	xSql = xSql & " UNION SELECT 0 ,99999 ,'全配送' FROM M_企業 "
	xSql = xSql & " UNION SELECT 0 ,0 ,'基本配送' FROM M_企業 "
	xSql = xSql & " ORDER BY 企業CD ASC, M_仕入先配送パターン.配送パターンCD ASC "

	' クエリを実行して検索結果を取得する
	agintHaisoResult = cfMkArraySearchData(xSql, aglngHaisoCount, agstrHaisoMTbl, true)

	Select Case agintHaisoResult
		Case SQL_NG		' SQLエラー発生
			Call asErrorHTML(SQL_NG)
			Exit Function
		Case SQL_DATA_NONE	' 検索該当データ無し
			Call asErrorHTML(3)
			Exit Function
	End Select

	'親子リスト配列作成
	cgstrSecondValueNm = "valHaiso"		' 配送パターンリストボックスVALUE JavaScript格納配列名
	cgstrSecondTextNm  = "txtHaiso"		' 配送パターンリストボックスTEXT JavaScript格納配列名
	cgstrSecondCountNm = "cntHaiso"		' 配送パターンリスト組織上位毎カウント JavaScript格納配列

	' 企業データ(親)データに全企業を設定
	redim apstrKigyoMData_List(1, agKigyoTotalData)
	apstrKigyoMData_List(0,0) = 0
	apstrKigyoMData_List(1,0) = "全企業"
	for apIdx = 1 to agKigyoTotalData
		apstrKigyoMData_List(0,apIdx) = agstrKigyoMData(0,apIdx-1)
		apstrKigyoMData_List(1,apIdx) = agstrKigyoMData(1,apIdx-1)
	next

	' 企業データ(親側)データをセット
	Call csMoveArray(apstrKigyoMData_List, cgintFirst)
	' 配送パターンデータ(子側)データをセット
	Call csMoveArray(agstrHaisoMTbl, cgintSecond)
	' 親子関係を作成
	Call csMakeSecondArray(SQL_SUCCESS, agKigyoTotalData + 1, 0, 0, 1, 2)
	Call csChgSecondListValue

	' JavaScript配列に配送パターンのデータを格納
	Call asMK_HaisoArrow

	afSelect_HaisoM = true
End Function
%>

<%
Sub asMK_HaisoArrow()
'************************************************************************
'*  関数名　　: Sub asMK_HaisoArrow
'*  版数　　　: 001
'*  機能概要　: Java用の配列に配送パターンマスタ情報を格納する
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/07/15 Rev5.7.15 版数を001とする  by 安倍
'************************************************************************
%>
	<SCRIPT LANGUAGE="JavaScript">
	<!--
	// 配送パターン配列の要素数分JavaScript用配列を確保
	for(aplngIdx = 0; aplngIdx < <% = UBound(agstrHaisoMTbl,2) + 1 %>; aplngIdx++){
		agHaisoArray[aplngIdx] = new Array;
	}
<%
	Dim	aplngIdx
	For aplngIdx = 0 To UBound(agstrHaisoMTbl,2)
%>
		// 企業CDをJavaScript配列に格納
		agHaisoArray[<% = aplngIdx %>][0] = "<% = cfSetZero(agstrHaisoMTbl(0,aplngIdx)) %>";
		// 配送パターンCDをJavaScript配列に格納
		agHaisoArray[<% = aplngIdx %>][1] = "<% = cfSetZero(agstrHaisoMTbl(1,aplngIdx)) %>";
		// 配送パターン名称をJavaScript配列に格納
		agHaisoArray[<% = aplngIdx %>][2] = "<% = cfSetSpace(agstrHaisoMTbl(2,aplngIdx)) %>";
<%
	Next
%>
	// データ件数をJavaScript変数に格納
	agHaisoDataCnt = "<% = aglngHaisoCount %>";
	//-->
	</SCRIPT>
<%
End Sub
%>
