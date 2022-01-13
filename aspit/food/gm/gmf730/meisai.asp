<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  機能概要　　　: メイン画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/12/17 Ver 001 版数を001とする  by 志藤
'*				　: 2007/09/03 Rev 7.9.3 顧客分析個別設定追加 by 田村
'*				　: Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp" -->


<%
dim agDataTbl()			'M_顧客分析設定データ保存配列
dim agPhase				'フェイズフラグ
dim agTenpoData()		'店舗データ配列
dim agstrTenpoMeisyo	'店舗名称
dim agintKbn			'店舗区分(0:店舗,1:本部)

dim agDataTblKobetu()			'M_顧客分析個別設定データ保存配列
dim agintGetKokyakuKobetuKbn	'M_顧客分析個別設定マスタデータフラグ(0:無,1:有)

dim agSetteiMeisyo		'分析設定名称
dim agKoubaiBi			'購買日(数値)
dim agKoubaiBiKbn		'購買日(区分)
dim agKoubaiKaisu		'購買回数(数値)
dim agKoubaiKaisuKbn	'購買回数(区分)
dim agKoubaiKingaku		'購買金額(数値)
dim agKoubaiKingakuKbn	'購買金額(区分)

	'メイン
	call asMain
	
sub asMain()
	'セッションチェック
	if not cfSessionChk then exit sub
	
	if not(afGetKbn()) then exit sub
	
'	select case afGetKbn
'	case SQL_NG
'		call asDisplayMsg(7)
'	case SQL_DATA_NONE
'		call asDisplayMsg(8)
'	end select
	
	select case Request("hidPhase") 
	case "1","2"
	'更新&新規登録
		call asDataTouroku()
		exit sub
	case else
	'初期表示
		if not(afDataGet()) then exit sub
		call asHTML
		'画面表示
'		select case afDataGet
'		case SQL_SUCCESS
		'更新画面表示
'			agPhase = 1
'			call asHTML
'		case SQL_DATA_NONE
		'新規画面表示
'			redim agDataTbl(28,0)
'			agPhase = 2
'			call asHTML
'		case SQL_NG
		'エラー
'			call asDisplayMsg(7)
'		end select
	end select

End sub

%>
<%function afGetKbn()
'************************************************************************
'*  関数名　　: afDataGet() 
'*  版数　　　: 001
'*  機能概要　: 店舗データの取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: 2001/12/17 Ver 1.0.0 版数を001とする  by 志藤
'*				　: 2007/09/03 Rev 7.9.3 顧客分析個別設定追加 by 田村
'************************************************************************

dim agintCnt

	afGetKbn = false
	
	xStr = "select 店舗名称,店舗区分 from M_店舗 where 企業CD = " & Session("wk_ComCD") & " and 店舗CD = " & request("selTenpo")
	'検索データの取得
	select case  cfMkArraySearchData(xStr,agintCnt,agTenpoData,True)
	case SQL_NG
		call csOutputLogTxt(Err.Number, "afGetKbn(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf730")
		call asDisplayMsg(7)
		exit function
	case SQL_DATA_NONE
		call asDisplayMsg(8)
		exit function
	end select
	
	agstrTenpoMeisyo = agTenpoData(0,0)
	agintKbn = agTenpoData(1,0)
	
	afGetKbn = true
	
end function
%>
<%
function afDataGet()
'************************************************************************
'*  関数名　　: afDataGet() 
'*  版数　　　: 001
'*  機能概要　: 明細データの取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: 2001/12/17 Ver 1.0.0 版数を001とする  by 志藤
'*				　: 2007/09/03 Rev 7.9.3 顧客分析個別設定追加 by 田村
'************************************************************************
dim xTemp
dim xTempKobetu
dim xIdx
dim xIdx1
dim apstrSetteiMeisyo		'設定名称
dim apintKoubaiBi			'購買日(数値)
dim apintKoubaiBiKbn		'購買日(区分)
dim apintKoubaiKaisu		'購買回数(数値)
dim apintKoubaiKaisuKbn		'購買回数(区分)
dim apintKoubaiKingaku		'購買金額(数値)
dim apintKoubaiKingakuKbn	'購買金額(区分)
dim apflg					'個別データ有無フラグ

	afDataGet=false

	'SQL文作成
	xStr = "SELECT 0,分析範囲,R2日付,R3日付,R4日付,R5日付,"
	xStr = xStr & "F2回数,F3回数,F4回数,F5回数,M2金額,M3金額,M4金額,M5金額,"
	xStr = xStr & "R指数,F指数,M指数 "
	xStr = xStr & ",予約2ﾗﾝｸ率,予約3ﾗﾝｸ率,予約4ﾗﾝｸ率 "
	xStr = xStr & " FROM M_顧客分析設定 WHERE 企業CD = " & Session("wk_ComCD")
	xStr = xStr & " AND 店舗CD = " & request("selTenpo")
	'データ取得
	select case cfMkArraySearchData(xStr,xTemp,agDataTbl,true)
	case SQL_SUCCESS
		agPhase = 1
	case SQL_DATA_NONE,SQL_DATA_DEL
		agPhase = 2
		redim agDataTbl(28,0)
	case SQL_NG
		call csOutputLogTxt(Err.Number, "afDataGet(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf730")
		call asDisplayMsg(7)
		exit function
	end select
			
	xStr = "SELECT 設定番号,分析設定名称,R数値,R区分,F数値,F区分,M数値,M区分,ﾕｰｻﾞID,更新日付 "
	xStr = xStr & " FROM M_顧客分析個別設定 "
	xStr = xStr & " WHERE 企業CD = " & Session("wk_ComCD") & " AND 店舗CD = " & request("selTenpo")
	xStr = xStr & " ORDER BY 設定番号"

	select case cfMkArraySearchData(xStr,xTempKobetu,agDataTblKobetu,true)
		case SQL_SUCCESS
			agintGetKokyakuKobetuKbn = 1		
		case SQL_NG
			call csOutputLogTxt(Err.Number, "afDataGet(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf730")
			call asDisplayMsg(7)
			exit function
		case SQL_DATA_NONE,SQL_DATA_DEL
			agintGetKokyakuKobetuKbn = 0
		end select
		
	for xIdx1 = 0 to 9
		apflg=0
		for xIdx = 0 to (xTempKobetu -1)
			if (xIdx1 = cint(agDataTblKobetu(0,xIdx)) -1) then
				apstrSetteiMeisyo = apstrSetteiMeisyo + "," + agDataTblKobetu(1,xIdx)
				if (clng(agDataTblKobetu(2,xIdx))=0) then
					apintKoubaiBi = apintKoubaiBi + ","
				else
					apintKoubaiBi = apintKoubaiBi + "," + cstr(agDataTblKobetu(2,xIdx))
				end if
				apintKoubaiBiKbn = apintKoubaiBiKbn + "," + cstr(agDataTblKobetu(3,xIdx))
				if (clng(agDataTblKobetu(4,xIdx))=0) then
					apintKoubaiKaisu = apintKoubaiKaisu + ","
				else
					apintKoubaiKaisu = apintKoubaiKaisu + "," + cstr(agDataTblKobetu(4,xIdx))
				end if
				apintKoubaiKaisuKbn = apintKoubaiKaisuKbn + "," + cstr(agDataTblKobetu(5,xIdx))
				if (clng(agDataTblKobetu(7,xIdx))=0) then
					apintKoubaiKingaku = apintKoubaiKingaku + ","
				else
					apintKoubaiKingaku = apintKoubaiKingaku + "," + cstr(agDataTblKobetu(6,xIdx))
				end if
				apintKoubaiKingakuKbn = apintKoubaiKingakuKbn + "," + cstr(agDataTblKobetu(7,xIdx))
				apflg = 1
			end if
		next
		if apflg <> 1 then
			apstrSetteiMeisyo = apstrSetteiMeisyo + ","
			apintKoubaiBi = apintKoubaiBi + ","
			apintKoubaiBiKbn = apintKoubaiBiKbn + ","
			apintKoubaiKaisu = apintKoubaiKaisu + ","
			apintKoubaiKaisuKbn = apintKoubaiKaisuKbn + ","
			apintKoubaiKingaku = apintKoubaiKingaku + ","
			apintKoubaiKingakuKbn = apintKoubaiKingakuKbn + ","
		end if
	next
	
	apstrSetteiMeisyo = mid(apstrSetteiMeisyo,2)
	apintKoubaiBi = mid(apintKoubaiBi,2)
	apintKoubaiBiKbn = mid(apintKoubaiBiKbn,2)
	apintKoubaiKaisu = mid(apintKoubaiKaisu,2)
	apintKoubaiKaisuKbn = mid(apintKoubaiKaisuKbn,2)
	apintKoubaiKingaku = mid(apintKoubaiKingaku,2)
	apintKoubaiKingakuKbn = mid(apintKoubaiKingakuKbn,2)
	
	agSetteiMeisyo = split(apstrSetteiMeisyo,",")
	agKoubaiBi = split(apintKoubaiBi,",")
	agKoubaiBiKbn = split(apintKoubaiBiKbn,",")
	agKoubaiKaisu = split(apintKoubaiKaisu,",")
	agKoubaiKaisuKbn = split(apintKoubaiKaisuKbn,",")
	agKoubaiKingaku = split(apintKoubaiKingaku,",")
	agKoubaiKingakuKbn = split(apintKoubaiKingakuKbn,",")
	
	afDataGet=true
	
end function
%>

<%
Sub asHTML()
'************************************************************************
'*  関数名　　: Sub asShinkiHTML() 
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/07/11 Ver 1.0.0 版数を001とする  by 志藤
'*			　: 2007/09/03 Rev 7.9.3 顧客分析個別設定追加 by 田村
'*			　: Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************************
'HTML作成
dim i
dim xTemp1
dim xTemp2
dim xTemp3
dim xIdx
dim xstr
	

%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();


function csGetDaynameTo(){
	R5date.innerHTML = '';
	//if (csFuncGetDayname(frmKoushin.selYearTo,frmKoushin.selMonthTo,frmKoushin.selDayTo,idWeekTo) == true){
		R5date.innerHTML = '　当日　～　'//}
}
//日付変更
function write_rdate(xTxt,xHtml){
var xDay;
	if (xHtml.id == 'R1date'){
		xHtml.innerHTML = '　＊日以前';
	}else{
		xHtml.innerHTML = '　＊日　～　';}
	if (csFuncIsBlank_Blur(xTxt,'')==false){return false;}
	if (csFuncToHankaku(xTxt)==false){return false;}
	if (csFuncIsNumeric2_Blur(xTxt,8,0)==false){return false;}
	if (eval(xTxt.value) < 0){return false;}
	if (xTxt.value == 0){
		xDay = 0;
	}else{
		xDay = eval(xTxt.value) + 1;}
	if (xHtml.id == 'R1date'){
		xHtml.innerHTML = '　' + xDay + '日以前';
	}else{
		xHtml.innerHTML = '　' + xDay + '日　～　';}
}
//回数変更
function write_fkaisu(xTxt,xHtml){
var xNum;
	xHtml.innerHTML = '　～　＊回以内';
	if (csFuncIsBlank_Blur(xTxt,'')==false){return false;}
	if (csFuncToHankaku(xTxt)==false){return false;}
	if (csFuncIsNumeric2_Blur(xTxt,8,0)==false){return false;}
	if (eval(xTxt.value) < 0){return false;}
	if (xTxt.value == 0){
		xNum = 0;
	}else{
		xNum = eval(xTxt.value) - 1;}
		xHtml.innerHTML = '　～　' + xNum + '回以内';
}
//金額変更
function write_mkingaku(xTxt,xHid,xHtml){
var xNum;
	xHtml.innerHTML = '　～　＊円以内';
	xHid.value = "";
	if (csFuncIsBlank_Blur(xTxt,'')==false){return false;}
	if (csFuncToHankaku(xTxt)==false){return false;}
	while(xTxt.value.search("[,]")!=-1){
		xTxt.value=xTxt.value.replace(",", "");
	}
	xHid.value = xTxt.value;
	if (csFuncIsNumeric2_Blur(xTxt,8,0)==false){return false;}
	if (eval(xTxt.value) < 0){return false;}
	cfFormatNumber(xTxt,9,0,1,true)	
	if (xHid.value == 0){
		xNum = 0;
	}else{
		xNum = eval(xHid.value) - 1;}
	frmKoushin.hiddummy.value = xNum;
	cfFormatNumber(frmKoushin.hiddummy,9,0,1,true)
	xHtml.innerHTML = '　～　' + frmKoushin.hiddummy.value + '円以内';
}
<% 'ins-sta 2002/02/13 by にしむら %>
//予約ﾗﾝｸ率変更
function write_yRank(xTxt,xHid,xHtml){
var xNum;
	xHtml.innerHTML = '　～　＊%未満';
	xHid.value = "";
	if (csFuncIsBlank_Blur(xTxt,'')==false){return false;}
	if (csFuncToHankaku(xTxt)==false){return false;}
	while(xTxt.value.search("[,]")!=-1){
		xTxt.value=xTxt.value.replace(",", "");
	}
	xHid.value = xTxt.value;
	if (csFuncIsNumeric2_Blur(xTxt,8,0)==false){return false;}
	if (eval(xTxt.value) < 0){return false;}
	xNum = eval(xHid.value);	
	frmKoushin.hiddummy.value = xNum;
	xHtml.innerHTML = '　～　' + frmKoushin.hiddummy.value + '%未満';
}
<% 'ins-end 2002/02/13 %>

//更新前チェック
function ChkKoushin(){
	if (csFuncIsBlank(frmKoushin.txtMonth,'分析範囲')==false){return false;}
	if (csFuncToHankaku(frmKoushin.txtMonth)==false){return false;}
	if (csFuncIsNumeric2(frmKoushin.txtMonth,8,0)==false){return false;}
	if (ChkMinus(frmKoushin.txtMonth)==false){return false;}
	
	if (csFuncIsBlank(frmKoushin.txtR5,'R5日付')==false){return false;}
	if (csFuncToHankaku(frmKoushin.txtR5)==false){return false;}
	if (csFuncIsNumeric2(frmKoushin.txtR5,8,0)==false){return false;}
	if (ChkMinus(frmKoushin.txtR5)==false){return false;}
	if (csFuncIsBlank(frmKoushin.txtR4,'R4日付')==false){return false;}
	if (csFuncToHankaku(frmKoushin.txtR4)==false){return false;}
	if (csFuncIsNumeric2(frmKoushin.txtR4,8,0)==false){return false;}
	if (ChkMinus(frmKoushin.txtR4)==false){return false;}
	if (csFuncIsBlank(frmKoushin.txtR3,'R3日付')==false){return false;}
	if (csFuncToHankaku(frmKoushin.txtR3)==false){return false;}
	if (csFuncIsNumeric2(frmKoushin.txtR3,8,0)==false){return false;}
	if (ChkMinus(frmKoushin.txtR3)==false){return false;}
	if (csFuncIsBlank(frmKoushin.txtR2,'R2日付')==false){return false;}
	if (csFuncToHankaku(frmKoushin.txtR2)==false){return false;}
	if (csFuncIsNumeric2(frmKoushin.txtR2,8,0)==false){return false;}
	if (ChkMinus(frmKoushin.txtR2)==false){return false;}
	if (Number(frmKoushin.txtR2.value)+1>Math.ceil(frmKoushin.txtMonth.value*30.5)){
		alert("日付が分析範囲を超えています");
		frmKoushin.txtR2.focus();
		return false}
	if (Rcompare(frmKoushin.txtR4,frmKoushin.txtR5,'R4日付','R5日付')==false){return false;}
	if (Rcompare(frmKoushin.txtR3,frmKoushin.txtR4,'R3日付','R4日付')==false){return false;}
	if (Rcompare(frmKoushin.txtR2,frmKoushin.txtR3,'R2日付','R3日付')==false){return false;}
	if (csFuncIsBlank(frmKoushin.txtF5,'F5回数')==false){return false;}
	if (csFuncToHankaku(frmKoushin.txtF5)==false){return false;}
	if (csFuncIsNumeric2(frmKoushin.txtF5,8,0)==false){return false;}
	if (ChkMinus(frmKoushin.txtF5)==false){return false;}
	if (csFuncIsBlank(frmKoushin.txtF4,'F4回数')==false){return false;}
	if (csFuncToHankaku(frmKoushin.txtF4)==false){return false;}
	if (csFuncIsNumeric2(frmKoushin.txtF4,8,0)==false){return false;}
	if (ChkMinus(frmKoushin.txtF4)==false){return false;}
	if (csFuncIsBlank(frmKoushin.txtF3,'F3回数')==false){return false;}
	if (csFuncToHankaku(frmKoushin.txtF3)==false){return false;}
	if (csFuncIsNumeric2(frmKoushin.txtF3,8,0)==false){return false;}
	if (ChkMinus(frmKoushin.txtF3)==false){return false;}
	if (csFuncIsBlank(frmKoushin.txtF2,'F2回数')==false){return false;}
	if (csFuncToHankaku(frmKoushin.txtF2)==false){return false;}
	if (csFuncIsNumeric2(frmKoushin.txtF2,8,0)==false){return false;}
	if (ChkMinus(frmKoushin.txtF2)==false){return false;}
	if (Fcompare(frmKoushin.txtF4,frmKoushin.txtF5,'F4回数','F5回数')==false){return false;}
	if (Fcompare(frmKoushin.txtF3,frmKoushin.txtF4,'F3回数','F4回数')==false){return false;}
	if (Fcompare(frmKoushin.txtF2,frmKoushin.txtF3,'F2回数','F3回数')==false){return false;}
	if (eval(0) == eval(frmKoushin.txtF2.value)){
		alert("F2回数に、0は入力できません");
		frmKoushin.txtF2.focus();
		return false;}
	if (csFuncIsBlank(frmKoushin.txtM5,'M5金額')==false){return false;}
	if (csFuncToHankaku(frmKoushin.txtM5)==false){return false;}
	if (csFuncIsNumeric2_kingaku(frmKoushin.txtM5,8,0,frmKoushin.hidM5)==false){return false;}
	if (ChkMinus_kingaku(frmKoushin.txtM5,frmKoushin.hidM5)==false){return false;}
	if (csFuncIsBlank(frmKoushin.txtM4,'M4金額')==false){return false;}
	if (csFuncToHankaku(frmKoushin.txtM4)==false){return false;}
	if (csFuncIsNumeric2_kingaku(frmKoushin.txtM4,8,0,frmKoushin.hidM4)==false){return false;}
	if (ChkMinus_kingaku(frmKoushin.txtM4,frmKoushin.hidM4)==false){return false;}
	if (csFuncIsBlank(frmKoushin.txtM3,'M3金額')==false){return false;}
	if (csFuncToHankaku(frmKoushin.txtM3)==false){return false;}
	if (csFuncIsNumeric2_kingaku(frmKoushin.txtM3,8,0,frmKoushin.hidM3)==false){return false;}
	if (ChkMinus_kingaku(frmKoushin.txtM3,frmKoushin.hidM3)==false){return false;}
	if (csFuncIsBlank(frmKoushin.txtM2,'M2金額')==false){return false;}
	if (csFuncToHankaku(frmKoushin.txtM2)==false){return false;}
	if (csFuncIsNumeric2_kingaku(frmKoushin.txtM2,8,0,frmKoushin.hidM2)==false){return false;}
	if (ChkMinus_kingaku(frmKoushin.txtM2,frmKoushin.hidM2)==false){return false;}
	if (Fcompare_kingaku(frmKoushin.hidM4,frmKoushin.hidM5,'M4金額','M5金額',frmKoushin.txtM4)==false){return false;}
	if (Fcompare_kingaku(frmKoushin.hidM3,frmKoushin.hidM4,'M3金額','M4金額',frmKoushin.txtM3)==false){return false;}
	if (Fcompare_kingaku(frmKoushin.hidM2,frmKoushin.hidM3,'M2金額','M3金額',frmKoushin.txtM2)==false){return false;}
	if (eval(0) == eval(frmKoushin.hidM2.value)){
		alert("M2金額に、0は入力できません");
		frmKoushin.txtM2.focus();
		return false;}
	if (csFuncIsBlank(frmKoushin.txtR,'R指数')==false){return false;}
	if (csFuncToHankaku(frmKoushin.txtR)==false){return false;}
	if (csFuncIsNumeric2(frmKoushin.txtR,8,0)==false){return false;}
	if (ChkMinus(frmKoushin.txtR)==false){return false;}	
	if (csFuncIsBlank(frmKoushin.txtF,'F指数')==false){return false;}
	if (csFuncToHankaku(frmKoushin.txtF)==false){return false;}
	if (csFuncIsNumeric2(frmKoushin.txtF,8,0)==false){return false;}
	if (ChkMinus(frmKoushin.txtF)==false){return false;}	
	if (csFuncIsBlank(frmKoushin.txtM,'M指数')==false){return false;}
	if (csFuncToHankaku(frmKoushin.txtM)==false){return false;}
	if (csFuncIsNumeric2(frmKoushin.txtM,8,0)==false){return false;}
	if (ChkMinus(frmKoushin.txtM)==false){return false;}
	<%if agintKbn = "1" then%>
	<% 'ins-sta 2002/02/13 by にしむら %>
	if (csFuncIsBlank(frmKoushin.txtY2Rank,'予約2ﾗﾝｸ率')==false){return false;}
	if (csFuncToHankaku(frmKoushin.txtY2Rank)==false){return false;}
	if (csFuncIsNumeric2(frmKoushin.txtY2Rank,3,0)==false){return false;}
	if (ChkMinus(frmKoushin.txtY2Rank)==false){return false;}
	if (csFuncIsBlank(frmKoushin.txtY3Rank,'予約3ﾗﾝｸ率')==false){return false;}
	if (csFuncToHankaku(frmKoushin.txtY3Rank)==false){return false;}
	if (csFuncIsNumeric2(frmKoushin.txtY3Rank,3,0)==false){return false;}
	if (ChkMinus(frmKoushin.txtY3Rank)==false){return false;}
	if (csFuncIsBlank(frmKoushin.txtY4Rank,'予約4ﾗﾝｸ率')==false){return false;}
	if (csFuncToHankaku(frmKoushin.txtY4Rank)==false){return false;}
	if (csFuncIsNumeric2(frmKoushin.txtY4Rank,3,0)==false){return false;}
	if (ChkMinus(frmKoushin.txtY4Rank)==false){return false;}
	if (Rcompare(frmKoushin.txtY2Rank,frmKoushin.hidY1Rank,'予約2ﾗﾝｸ率','予約1ﾗﾝｸ率')==false){return false;}
	if (Rcompare(frmKoushin.txtY3Rank,frmKoushin.txtY2Rank,'予約3ﾗﾝｸ率','予約2ﾗﾝｸ率')==false){return false;}
	if (Rcompare(frmKoushin.txtY4Rank,frmKoushin.txtY3Rank,'予約4ﾗﾝｸ率','予約3ﾗﾝｸ率')==false){return false;}
	<% 'ins-end 2002/02/13 %>
	<%end if%>
//個別設定部チェック(始)
	for (xjIdx=0;xjIdx < 10;xjIdx++){
		if (frmKoushin.selKoubaiBi[xjIdx].value==1){
			if (frmKoushin.txtKoubaiBi[xjIdx].value>Math.ceil(frmKoushin.txtMonth.value*30.5)){
				alert("日付が分析範囲を超えています");
				frmKoushin.txtKoubaiBi[xjIdx].focus();
			return false}
		}else if (frmKoushin.selKoubaiBi[xjIdx].value==2){
			if (Number(frmKoushin.txtKoubaiBi[xjIdx].value)-1 >Math.ceil(frmKoushin.txtMonth.value*30.5)){
				alert("日付が分析範囲を超えています");
				frmKoushin.txtKoubaiBi[xjIdx].focus();
			return false}
		}
				
		if (csFuncChkLength(frmKoushin.txtSetteiMeisyo[xjIdx],30)==false){return false;}	//文字数制限
		
		if (csFuncToHankaku(frmKoushin.txtKoubaiBi[xjIdx])==false){return false;}			//全角→半角
		if (csFuncToHankaku(frmKoushin.txtKoubaiKaisu[xjIdx])==false){return false;}
		if (csFuncToHankaku(frmKoushin.txtKoubaiKingaku[xjIdx])==false){return false;}
	
		if (csFuncIsNumeric2(frmKoushin.txtKoubaiBi[xjIdx],5,0)==false){return false;}		//整数桁指定,小数桁指定を含んだ数値チェック
		if (csFuncIsNumeric2(frmKoushin.txtKoubaiKaisu[xjIdx],5,0)==false){return false;}
		if (csFuncIsNumeric2(frmKoushin.txtKoubaiKingaku[xjIdx],8,0)==false){return false;}
		
		if (ChkMinus(frmKoushin.txtKoubaiBi[xjIdx])==false){return false;}					//マイナス値チェック
		if (ChkMinus(frmKoushin.txtKoubaiKaisu[xjIdx])==false){return false;}
		if (ChkMinus(frmKoushin.txtKoubaiKingaku[xjIdx])==false){return false;}

		if ((Number(frmKoushin.selKoubaiBi[xjIdx].value)!=0) || (Number(frmKoushin.selKoubaiKaisu[xjIdx].value)!=0) || (Number(frmKoushin.selKoubaiKingaku[xjIdx].value)!=0) || (frmKoushin.txtKoubaiBi[xjIdx].value!="") || (frmKoushin.txtKoubaiKaisu[xjIdx].value!="") || (frmKoushin.txtKoubaiKingaku[xjIdx].value!="")){
			if (csFuncIsBlank(frmKoushin.txtSetteiMeisyo[xjIdx],'設定名称')==false){return false};	//ブランクチェック
		}else{
			if (frmKoushin.txtSetteiMeisyo[xjIdx].value!=""){
				alert("個別分析設定を入力して下さい");
				frmKoushin.txtKoubaiBi[xjIdx].focus();
				return false;
			}
		}
		if (Number(frmKoushin.selKoubaiBi[xjIdx].value)!=0){
			if (csFuncIsBlank(frmKoushin.txtKoubaiBi[xjIdx],'購買日')==false){return false};	//ブランクチェック

			if (frmKoushin.txtKoubaiBi[xjIdx].value==0){
				alert("購買日に、0は入力できません");
				frmKoushin.txtKoubaiBi[xjIdx].focus();
				return false;
			}		
		}

		if  (Number(frmKoushin.selKoubaiKaisu[xjIdx].value)!=0){
			if (csFuncIsBlank(frmKoushin.txtKoubaiKaisu[xjIdx],'購買回数')==false){return false};	//ブランクチェック
			if (frmKoushin.txtKoubaiKaisu[xjIdx].value==0){
				alert("購買回数に、0は入力できません");
				frmKoushin.txtKoubaiKaisu[xjIdx].focus();
				return false;
			}	
		}
		if (Number(frmKoushin.selKoubaiKingaku[xjIdx].value)!=0){
			if (csFuncIsBlank(frmKoushin.txtKoubaiKingaku[xjIdx],'購買金額')==false){return false};	//ブランクチェック
			if (frmKoushin.txtKoubaiKingaku[xjIdx].value==0){
				alert("購買金額に、0は入力できません");
				frmKoushin.txtKoubaiKingaku[xjIdx].focus();
				return false;
			}
		}
		
		if (frmKoushin.txtKoubaiBi[xjIdx].value!=""){
			if (Number(frmKoushin.selKoubaiBi[xjIdx].value)==0){
				alert("購買日の区分を指定して下さい");
				frmKoushin.selKoubaiBi[xjIdx].focus();
				return false;
			}
		}
		if (frmKoushin.txtKoubaiKaisu[xjIdx].value!=""){
			if (Number(frmKoushin.selKoubaiKaisu[xjIdx].value)==0){
				alert("購買回数の区分を指定して下さい");
				frmKoushin.selKoubaiKaisu[xjIdx].focus();
				return false;
			}
		}
		if (frmKoushin.txtKoubaiKingaku[xjIdx].value!=""){
			if (Number(frmKoushin.selKoubaiKingaku[xjIdx].value)==0){
				alert("購買金額の区分を指定して下さい");
				frmKoushin.selKoubaiKingaku[xjIdx].focus();
				return false;
			}
		}
	}
//個別設定チェック(終)
	return true;
}
function Rcompare(xSmall,xBig,xSmallNm,xBigNm){
	if (eval(xSmall.value) <= eval(xBig.value)){
		alert(xSmallNm + "は、" + xBigNm + "より大きい数値を入力してください");
		xSmall.focus();
		return false;}
	return true;
}
function Fcompare(xSmall,xBig,xSmallNm,xBigNm){
	if (eval(xSmall.value) >= eval(xBig.value)){
		alert(xSmallNm + "は、" + xBigNm + "より小さい数値を入力してください");
		xSmall.focus();
		return false;}
	return true;
}
<% call csFuncIsBlank%>
<% call csFuncIsNumeric2%>
<% call csFuncToHankaku%>	
<% call csFuncGetDayname%>
<% call csFuncChkDate%>
<% call csFuncChkLength%>

function ChkMinus(xTxt){
	if (eval(xTxt.value) < 0){
		alert("マイナス値は入力できません");xTxt.focus();
		return false;}
	return true;
}
function csFuncIsBlank_Blur(txtBox,xName)
{
	var xValue=txtBox.value;
	while(xValue.search("[']")!=-1){
		xValue=xValue.replace("'", "");
	}
	while(xValue.charAt(0)==" "||xValue.charAt(0)=="　"){xValue = xValue.slice(1,99)}
	while(xValue.charAt(xValue.length-1)==" "||xValue.charAt(xValue.length-1)=="　"){xValue = xValue.slice(0,xValue.length-1)}
	
	txtBox.value = xValue;
	if (xValue == "") {	
		return false;
	}
	return true;
}
function csFuncIsNumeric2_Blur(txtBox,xNumSeisu,xNumSyosu)
{
	var xValue=txtBox.value;
	var xFugou="";
	var xDotChk=0;
	var xSeisu=0;
	var xSyosu=0;
	
	<%'半角全角スペースを削除%>
	while(xValue.search("[ 　]")!=-1){
		xValue=xValue.replace(" ", "").replace("　", "");
	}
	<%'先頭に符号があるなら一時退避させる%>
	if (xValue.charAt(0)=="+"||xValue.charAt(0)=="-"){
		xFugou = xValue.charAt(0);
		xValue = xValue.slice(1,99);
	}
	<%'先頭が"0"なら取り除く%>
	i=0;
	while (xValue.charAt(i)=="0"){
		xValue = xValue.slice(1,99)
	}
	if (xValue=="" && txtBox.value!=""){
		xValue = "0";
	}
	<%'先頭が"."なら0を先頭に加える%>
	if (xValue.charAt(0)=="."){
		xValue = "0" + xValue;
	}
	<%'最後が"."なら"."を取り除く%>
	if (xValue.charAt(xValue.length)=="."){
		xValue = xValue.slice(1,eval(xValue.length) - 1);
	}
	
	for (i=0; i<xValue.length; i++){
		if ("0123456789.".indexOf(xValue.charAt(i),0) < 0){
			return false;
		}
		if (xValue.charAt(i)=="."){
			xDotChk = xDotChk + 1;
		}
		if (xDotChk==2){
			return false;
		}
	}
	if (xFugou=="-"){
		txtBox.value = xFugou + xValue;
	}else{
		txtBox.value = xValue;
	}
	
	xSeisu = Math.floor(xValue)
	if (("" + xSeisu).length>xNumSeisu){
		return false;
	}
	xSyosu = eval(xValue.length) - eval(("" + xSeisu).length) - 1
	if (xSyosu>xNumSyosu){
		return false;
	}
	return true;
}
function loadHTML(){
	csGetDaynameTo();
	write_rdate(frmKoushin.txtR5,R4date);
	write_rdate(frmKoushin.txtR4,R3date);
	write_rdate(frmKoushin.txtR3,R2date);
	write_rdate(frmKoushin.txtR2,R1date);
	write_fkaisu(frmKoushin.txtF5,F4date);
	write_fkaisu(frmKoushin.txtF4,F3date);
	write_fkaisu(frmKoushin.txtF3,F2date);
	write_fkaisu(frmKoushin.txtF2,F1date);
	write_mkingaku(frmKoushin.txtM5,frmKoushin.hidM5,M4date);
	write_mkingaku(frmKoushin.txtM4,frmKoushin.hidM4,M3date);
	write_mkingaku(frmKoushin.txtM3,frmKoushin.hidM3,M2date);
	write_mkingaku(frmKoushin.txtM2,frmKoushin.hidM2,M1date);
	<%if agintKbn = "1" then%>
	<% 'ins-sta 2002/02/13 by にしむら%>
	write_yRank(frmKoushin.txtY2Rank,frmKoushin.hidY2Rank,Y1Rank);
	write_yRank(frmKoushin.txtY3Rank,frmKoushin.hidY3Rank,Y2Rank);
	write_yRank(frmKoushin.txtY4Rank,frmKoushin.hidY4Rank,Y3Rank);
	<% 'ins-end 2002/02/13 %>
	<%end if%>
	frmKoushin.txtMonth.focus();
}	

function ChkMinus_kingaku(xTxt,xHid){
	if (eval(xHid.value) < 0){
		alert("マイナス値は入力できません");xTxt.focus();
		return false;}
	return true;
}
function Fcompare_kingaku(xSmall,xBig,xSmallNm,xBigNm,xTxtSmall){
	if (eval(xSmall.value) >= eval(xBig.value)){
		alert(xSmallNm + "は、" + xBigNm + "より小さい数値を入力してください");
		xTxtSmall.focus();
		return false;}
	return true;
}
function csFuncIsNumeric2_kingaku(txtBox,xNumSeisu,xNumSyosu,hidBox)
{
	var xValue=hidBox.value;
	var xFugou="";
	var xDotChk=0;
	var xSeisu=0;
	var xSyosu=0;
	
	<%'半角全角スペースを削除%>
	while(xValue.search("[ 　]")!=-1){
		xValue=xValue.replace(" ", "").replace("　", "");
	}
	<%'先頭に符号があるなら一時退避させる%>
	if (xValue.charAt(0)=="+"||xValue.charAt(0)=="-"){
		xFugou = xValue.charAt(0);
		xValue = xValue.slice(1,99);
	}
	<%'先頭が"0"なら取り除く%>
	i=0;
	while (xValue.charAt(i)=="0"){
		xValue = xValue.slice(1,99)
	}
	if (xValue=="" && txtBox.value!=""){
		xValue = "0";
	}
	<%'先頭が"."なら0を先頭に加える%>
	if (xValue.charAt(0)=="."){
		xValue = "0" + xValue;
	}
	<%'最後が"."なら"."を取り除く%>
	if (xValue.charAt(xValue.length)=="."){
		xValue = xValue.slice(1,eval(xValue.length) - 1);
	}
	
	for (i=0; i<xValue.length; i++){
		if ("0123456789.".indexOf(xValue.charAt(i),0) < 0){
			alert("正しい数値を入力してください");
			<%'ロックされていない場合のみセットフォーカス%>
			if(parent.fraCommand.afIsEnabled(txtBox)){
				txtBox.focus();
			}
			return false;
		}
		if (xValue.charAt(i)=="."){
			xDotChk = xDotChk + 1;
		}
		if (xDotChk==2){
			alert("正しい数値を入力してください");
			<%'ロックされていない場合のみセットフォーカス%>
			if(parent.fraCommand.afIsEnabled(txtBox)){
				txtBox.focus();
			}
			return false;
		}
	}
	if (xFugou=="-"){
		txtBox.value = xFugou + xValue;
	}else{
		txtBox.value = xValue;
	}
	
	xSeisu = Math.floor(xValue)
	if (("" + xSeisu).length>xNumSeisu){
		alert("規定以上の数値を入力しています");
		<%'ロックされていない場合のみセットフォーカス%>
		if(parent.fraCommand.afIsEnabled(txtBox)){
			txtBox.focus();
		}
		return false;
	}
	xSyosu = eval(xValue.length) - eval(("" + xSeisu).length) - 1
	if (xSyosu>xNumSyosu){
		if (xNumSyosu==0){
			alert("小数は入力できません");
		}else{
			alert("小数部分は" + xNumSyosu + "桁以内です");}
		<%'ロックされていない場合のみセットフォーカス%>
		if(parent.fraCommand.afIsEnabled(txtBox)){
			txtBox.focus();
		}
		return false;
	}
	hidBox.value = txtBox.value;
	cfFormatNumber(txtBox,9,0,1,true)
	return true;
}

//-->
</script>
<%cfFormatNumber()%>
</head>
<body OnLoad="loadHTML();parent.fraCommand.imgKensakuKoushinDisableF();">
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center" >
		<td NOWRAP align="center">			
		<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai" onsubmit="return false">
			<input type="hidden" name="hidPhase" value="<% = agPhase %>">
			<input type="hidden" name="hiddummy">
			<table WIDTH="70%" height="26px" ALIGN="center"  BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
				<tr height="25px">
					<td align="center" width="100%" colspan="3">
						<table WIDTH="100%" height="25px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
							<tr>
								<td width="15%" height="25px" bgcolor="<% = MASTER_TABLE_TITLE %>">
									<font color="white">店舗名</font>
								</td>
								<td width="35%" height="25px" bgcolor="<% = MASTER_TABLE_FIELD %>">
								<% if agintKbn = "1" then%>
									標準設定
								<% else	%>
									<%=agstrTenpoMeisyo%>
								<% end if	%>
								</td>
								<td width="15%" height="25px" bgcolor="<% = MASTER_TABLE_TITLE %>">
									<font color="white">分析範囲</font>
								</td>
								<td width="35%" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
									<input type="text" name="txtMonth" maxlength="2" value="<% = agDataTbl(1,0) %>" style="width: 30px">ヶ月以前
									<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">
									<input type="hidden" name="hidFrom" value="<% = agDataTbl(0,0) %>">
									<input type="hidden" name="hidTo" value="<% = agDataTbl(1,0) %>">
								</td>
							</tr>
						</table>
					</td>
				</tr>
				<tr height="26px">
					<td align="center" width="33%">
						<table width="100%" height="26px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
							<tr>
								<td width="100%" align="center" height="25px" bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2">
									<font color="white">Recency:最新購買日</font>
								</td>
							</tr>
							<tr>
								<td noWrap width="25px" height="25px" bgcolor="<% = MASTER_TABLE_TITLE %>">
									<font color="white">R5</font>
								</td>
								<td width="300px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
									<font id="R5date"></font>
									<input name="txtR5" value="<% = agDataTbl(5,0) %>" style="HEIGHT: 22px; WIDTH:75px; text-align:right" maxlength="8"
									onblur="write_rdate(frmKoushin.txtR5,R4date);">
									日以内<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">
								</td>
							</tr>
							<tr>
								<td noWrap width="25px" height="25px" bgcolor="<% = MASTER_TABLE_TITLE %>">
									<font color="white">R4</font>
								</td>
								<td width="300px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
									<font id="R4date"></font>
									<input name="txtR4" value="<% = agDataTbl(4,0) %>" style="HEIGHT: 22px; WIDTH:75px; text-align:right" maxlength="8"
									onblur="write_rdate(frmKoushin.txtR4,R3date);">
									日以内<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">
								</td>
							</tr>
							<tr>
								<td noWrap width="25px" height="25px" bgcolor="<% = MASTER_TABLE_TITLE %>">
									<font color="white">R3</font>
								</td>
								<td width="300px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
									<font id="R3date"></font>
									<input name="txtR3" value="<% = agDataTbl(3,0) %>" style="HEIGHT: 22px; WIDTH:75px; text-align:right" maxlength="8"
									onblur="write_rdate(frmKoushin.txtR3,R2date);">
									日以内<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">
								</td>
							</tr>
							<tr>
								<td noWrap width="25px" height="25px" bgcolor="<% = MASTER_TABLE_TITLE %>">
									<font color="white">R2</font>
								</td>
								<td width="300px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
									<font id="R2date"></font>
									<input name="txtR2" value="<% = agDataTbl(2,0) %>" style="HEIGHT: 22px; WIDTH:75px; text-align:right" maxlength="8"
									onblur="write_rdate(frmKoushin.txtR2,R1date);">
									日以内<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">
								</td>
							</tr>
							<tr>
								<td noWrap width="25px" height="25px" bgcolor="<% = MASTER_TABLE_TITLE %>">
									<font color="white">R1</font>
								</td>
								<td width="300px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
									<font id="R1date"></font>
								</td>
							</tr>
						</table>
					</td>
					<td align="center" width="33%">
						<table  width="100%" height="26px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
							<tr>
								<td width="100%" align="center" height="25px" bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2">
									<font color="white">Frequency：累計購買回数</font>
								</td>
							</tr>
							<tr>
								<td width="25px" height="25px" bgcolor="<% = MASTER_TABLE_TITLE %>">
									<font noWrap color="white">F5</font>
								</td>
								<td width="300px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
									<input name="txtF5" value="<% = agDataTbl(9,0) %>" style="HEIGHT: 22px; WIDTH:75px; text-align:right" maxlength="8"
									onblur="write_fkaisu(frmKoushin.txtF5,F4date);">
									回以上<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">
								</td>
							</tr>
							<tr>
								<td noWrap width="25px" height="25px" bgcolor="<% = MASTER_TABLE_TITLE %>">
									<font color="white">F4</font>
								</td>
								<td width="300px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
									<input name="txtF4" value="<% = agDataTbl(8,0) %>" style="HEIGHT: 22px; WIDTH:75px; text-align:right" maxlength="8"
									onblur="write_fkaisu(frmKoushin.txtF4,F3date);">
									回以上
									<font id="F4date"></font><img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">
								</td>
							</tr>
							<tr>
								<td noWrap width="25px" height="25px" bgcolor="<% = MASTER_TABLE_TITLE %>">
									<font color="white">F3</font>
								</td>
								<td width="300px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
									<input name="txtF3" value="<% = agDataTbl(7,0) %>" style="HEIGHT: 22px; WIDTH:75px; text-align:right" maxlength="8"
									onblur="write_fkaisu(frmKoushin.txtF3,F2date);">
									回以上
									<font id="F3date"></font><img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">
								</td>
							</tr>
							<tr>
								<td noWrap width="25px" height="25px" bgcolor="<% = MASTER_TABLE_TITLE %>">
									<font color="white">F2</font>
								</td>
								<td width="300px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
									<input name="txtF2" value="<% = agDataTbl(6,0) %>" style="HEIGHT: 22px; WIDTH:75px; text-align:right" maxlength="8"
									onblur="write_fkaisu(frmKoushin.txtF2,F1date);">
									回以上
									<font id="F2date"></font><img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">
								</td>
							</tr>
							<tr>
								<td noWrap width="25px" height="25px" bgcolor="<% = MASTER_TABLE_TITLE %>">
									<font color="white">F1</font>
								</td>
								<td width="300px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
								　0回以上<font id="F1date"></font>
								</td>
							</tr>
						</table>
					</td>
					<td align="center" width="33%">
						<table width="100%" height="26px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
							<tr>
								<td width="100%" align="center" height="25px" bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2">
									<font color="white">Monetary：累計購買金額</font>
								</td>
							</tr>
							<tr>
								<td noWrap width="25px" height="25px" bgcolor="<% = MASTER_TABLE_TITLE %>">
									<font color="white">M5</font>
								</td>
								<td width="300px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
									<input name="txtM5" value="<% = agDataTbl(13,0) %>" style="HEIGHT: 22px; WIDTH:75px; text-align:right" maxlength="10"
									onblur="write_mkingaku(frmKoushin.txtM5,frmKoushin.hidM5,M4date);">
									円以上<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">
									<input type="hidden" name="hidM5" value="<% = agDataTbl(13,0) %>">
								</td>
							</tr>
							<tr>
								<td width="25px" height="25px" bgcolor="<% = MASTER_TABLE_TITLE %>">
									<font color="white">M4</font>
								</td>
								<td width="300px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
									<input name="txtM4" value="<% = agDataTbl(12,0) %>" style="HEIGHT: 22px; WIDTH:75px; text-align:right" maxlength="10"
									onblur="write_mkingaku(frmKoushin.txtM4,frmKoushin.hidM4,M3date);">
									円以上
									<font id="M4date"></font><img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">
									<input type="hidden" name="hidM4" value="<% = agDataTbl(12,0) %>">
								</td>
							</tr>
							<tr>
								<td width="25px" height="25px" bgcolor="<% = MASTER_TABLE_TITLE %>">
									<font color="white">M3</font>
								</td>
								<td width="300px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
									<input name="txtM3" value="<% = agDataTbl(11,0) %>" style="HEIGHT: 22px; WIDTH:75px; text-align:right" maxlength="10"
									onblur="write_mkingaku(frmKoushin.txtM3,frmKoushin.hidM3,M2date);">
									円以上
									<font id="M3date"></font><img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">
									<input type="hidden" name="hidM3" value="<% = agDataTbl(11,0) %>">
								</td>
							</tr>
							<tr>
								<td width="25px" height="25px" bgcolor="<% = MASTER_TABLE_TITLE %>">
									<font color="white">M2</font>
								</td>
								<td width="300px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
									<input name="txtM2" value="<% = agDataTbl(10,0) %>" style="HEIGHT: 22px; WIDTH:75px; text-align:right" maxlength="10"
									onblur="write_mkingaku(frmKoushin.txtM2,frmKoushin.hidM2,M1date);">
									円以上
									<font id="M2date"></font><img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">
									<input type="hidden" name="hidM2" value="<% = agDataTbl(10,0) %>">
								</td>
							</tr>
							<tr>
								<td width="25px" height="25px" bgcolor="<% = MASTER_TABLE_TITLE %>">
									<font color="white">M1</font>
								</td>
								<td width="300px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
									　0円以上<font id="M1date"></font>
								</td>
							</tr>
						</table>
					</td>
				</tr>
				<tr>
					<td colspan="3">
						<table WIDTH="100%" height="26px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
							<tr>
								<td height="25px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="6">
									<font color="white">総合ランク指数</font>
								</td>
							</tr>
							<tr>
								<td width="70px" height="25px" bgcolor="<% = MASTER_TABLE_TITLE %>" >
									<font color="white">R指数</font>
								</td>
								<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
									<input name="txtR" value="<% = agDataTbl(14,0) %>" style="HEIGHT: 22px; WIDTH:75px; text-align:right" maxlength="8">
									<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">
								</td>
								<td width="70px" height="25px" bgcolor="<% = MASTER_TABLE_TITLE %>">
									<font color="white">F指数</font>
								</td>
								<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
									<input name="txtF" value="<% = agDataTbl(15,0) %>" style="HEIGHT: 22px; WIDTH:75px; text-align:right" maxlength="8">
									<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">	
								</td>
								<td width="70px" height="25px" bgcolor="<% = MASTER_TABLE_TITLE %>">
									<font color="white">M指数</font>
								</td>
								<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
									<input name="txtM" value="<% = agDataTbl(16,0) %>" style="HEIGHT: 22px; WIDTH:75px; text-align:right" maxlength="8">
									<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">	
								</td>
							</tr>
							<tr>
								<td bgcolor="<% = MASTER_TABLE_FIELD %>" height="25px" align="center" colspan="6">
									総合ランク計算式：(Rランク*R指数+Fランク*F指数+Mランク*M指数)/(R指数+F指数+M指数)
								</td>
							</tr>
						</table>
					</td>	
				</tr>
			<%if agintKbn = "1" then%>
				<tr>
					<td colspan="3">
						<table WIDTH="100%" height="26px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
							<tr>
								<td height="26px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="8">
									<font color="white">予約率ランク</font>
								</td>
							</tr>
							<tr>
								<td width="8%" height="25px" bgcolor="<% = MASTER_TABLE_TITLE %>">
									<font color="white">ランク１</font>
								</td>
								<td width="16%" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
									　0%以上<input type = "hidden" name = "hidY1Rank" value = "0"><font id="Y1Rank"></font>
								</td>
								<td width="8%"  height="25px" bgcolor="<% = MASTER_TABLE_TITLE %>">
									<font color="white">ランク２</font>
								</td>
								<td width="16%" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
									<input name="txtY2Rank" value="<% = agDataTbl(17,0) %>" style="HEIGHT: 22px; WIDTH:75px; text-align:right" maxlength="3"
									onblur="write_yRank(frmKoushin.txtY2Rank,frmKoushin.hidY2Rank,Y1Rank);">
									%以上
									<font id="Y2Rank"></font><img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">
									<input type="hidden" name="hidY2Rank" value="<% = agDataTbl(17,0) %>">
								</td>
								<td width="8%" height="25px" bgcolor="<% = MASTER_TABLE_TITLE %>">
									<font color="white">ランク３</font>
								</td>
								<td width="16%" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
									<input name="txtY3Rank" value="<% = agDataTbl(18,0) %>" style="HEIGHT: 22px; WIDTH:75px; text-align:right" maxlength="3"
									onblur="write_yRank(frmKoushin.txtY3Rank,frmKoushin.hidY3Rank,Y2Rank);">
									%以上
									<font id="Y3Rank"></font><img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">
									<input type="hidden" name="hidY3Rank" value="<% = agDataTbl(18,0) %>">
								</td>
								<td width="8%" height="25px" bgcolor="<% = MASTER_TABLE_TITLE %>" nowrap>
									<font color="white">ランク４</font>
								</td>
								<td width="16%" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
									<input name="txtY4Rank" value="<% = agDataTbl(19,0) %>" style="HEIGHT: 22px; WIDTH:75px; text-align:right" maxlength="3"
									onblur="write_yRank(frmKoushin.txtY4Rank,frmKoushin.hidY4Rank,Y3Rank);">
									%以上
									<font id="Y4Rank"></font><img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">
									<input type="hidden" name="hidY4Rank" value="<% = agDataTbl(19,0) %>">
								</td>
							</tr>
						</table>
					</td>
				</tr>
			<%end if%>
				<tr>
					<td colspan="3">
						<table WIDTH="100%" height="26px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
							<tr>
								<td height="25px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="4">
									<font color="white">個別分析設定</font>
								</td>
							</tr>
							<tr>
								<td align="center" width="46%">
									<table WIDTH="100%" height="26px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
										<tr>
											<td height="25px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2">
												<font color="white">設定名称</font>
											</td>
										</tr>
									<% for xIdx=0 to 9	%>
										<tr>
											<td width="10%" height="25px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>">
												<font color="white"><%=xIdx +1%></font>
											</td>
											<td align="center">
												<input type="text" name="txtSetteiMeisyo" value="<% = agSetteiMeisyo(xIdx)%>" style="HEIGHT: 22px; WIDTH:100%;" maxlength="30">
											</td>
										</tr>
									<% next	%>
									</table>
								</td>
								<td align="center" width="18%">
									<table WIDTH="100%" height="25px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
										<tr>
											<td height="26px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>">
												<font color="white">購買日</font>
											</td>
										</tr>
									<% for xIdx=0 to 9	%>
										<tr>
											<td noWrap height="25px" align="center">
												<input type="text" name="txtKoubaiBi" value="<% = agKoubaiBi(xIdx)%>" style="HEIGHT: 22px; WIDTH:60px; text-align:right" maxlength="5">
												&nbsp;日&nbsp;&nbsp;
												<select size="1" name="selKoubaiBi" value="<% = agKoubaiBiKbn(xIdx)%>"  style="HEIGHT: 22px; WIDTH:65px;">
											<% if agKoubaiBiKbn(xIdx)="0" then	%>
													<option value="0" selected></option>
											<% else	%>
													<option value="0"></option>
											<% end if	%>
											<% if agKoubaiBiKbn(xIdx)="1" then	%>
													<option value="1" selected>以上</option>
											<% else	%>
													<option value="1">以上</option>
											<% end if	%>
											<% if agKoubaiBiKbn(xIdx)="2" then	%>
													<option value="2" selected>未満</option>
											<% else	%>
													<option value="2">未満</option>
											<% end if	%>							
												</select>
											</td>
										</tr>
									<% next	%>
									</table>
								</td>
								<td align="center" width="18%">
									<table WIDTH="100%" height="26px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
										<tr>
											<td height="25px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>">
												<font color="white">購買回数</font>
											</td>
										</tr>
									<% for xIdx=0 to 9	%>
										<tr>
											<td noWrap height="25px" align="center">
												<input type="text" name="txtKoubaiKaisu" value="<% = agKoubaiKaisu(xIdx)%>" style="HEIGHT: 22px; WIDTH:60px; text-align:right" maxlength="5">
												&nbsp;回&nbsp;&nbsp;
												<select size="1" name="selKoubaiKaisu" value="<% = agKoubaiKaisuKbn(xIdx)%>" style="HEIGHT: 22px; WIDTH:65px;">
											<% if agKoubaiKaisuKbn(xIdx)="0" then	%>
													<option value="0" selected></option>
											<% else	%>
													<option value="0"></option>
											<% end if	%>
											<% if agKoubaiKaisuKbn(xIdx)="1" then	%>
													<option value="1" selected>以上</option>
											<% else	%>
													<option value="1">以上</option>
											<% end if	%>
											<% if agKoubaiKaisuKbn(xIdx)="2" then	%>
													<option value="2" selected>未満</option>
											<% else	%>
													<option value="2">未満</option>
											<% end if	%>						
												</select>
											</td>
										</tr>
									<% next	%>
									</table>
								</td>
								<td align="center" width="18%">
									<table WIDTH="100%" height="25px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
										<tr>
											<td height="26px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>">
												<font color="white">購買金額</font>
											</td>
										</tr>
									<% for xIdx=0 to 9	%>
										<tr>
											<td noWrap height="25px" align="center">
												<input type="text" name="txtKoubaiKingaku" value="<% = agKoubaiKingaku(xIdx)%>" style="HEIGHT: 22px; WIDTH:65px; text-align:right" maxlength="8">
												&nbsp;円&nbsp;&nbsp;
												<select size="1" name="selKoubaiKingaku" value="<% = agKoubaiKingakuKbn(xIdx)%>" style="HEIGHT: 22px; WIDTH:65px;">
											<% if agKoubaiKingakuKbn(xIdx)="0" then	%>
													<option value="0" selected></option>
											<% else	%>
													<option value="0"></option>
											<% end if	%>
											<% if agKoubaiKingakuKbn(xIdx)="1" then	%>
													<option value="1" selected>以上</option>
											<% else	%>
													<option value="1">以上</option>
											<% end if	%>
											<% if agKoubaiKingakuKbn(xIdx)="2" then	%>
													<option value="2" selected>未満</option>
											<% else	%>
													<option value="2">未満</option>
											<% end if	%>					
												</select>
											</td>
										</tr>
									<% next	%>
									</table>
								</td>
							</tr>
						</table>
					</td>
				</tr>
			</table>
				<input type="hidden" name="hidZero" value="0">
				<input type="hidden" name="selTenpo" value="<%=request("selTenpo")%>">
				<input type="hidden" name="sysYear" value="<%=year(now)%>">
				<input type="hidden" name="sysMonth" value="<%=month(now)%>">
				<input type="hidden" name="sysDay" value="<%=day(now)%>">
				<input type="hidden" name="hidKbn" value="<%=agintKbn%>">
				<input type="hidden" name="hidGetKobetu" value="<%=agintGetKokyakuKobetuKbn%>">
		</form></td></tr>
	</table>

</body>
</html>

<%
End sub
%>

<%
Sub asDropbox_Date(xDef_Y,xDef_M,xDef_D,sel_Y,sel_M,sel_D,CtrYoubi,JavaFuncNm)
'************************************************************************
'*  関数名　　: asDropbox_Date() 
'*  版数　　　: 001
'*  機能概要　: ドロップボックス作成(日付 9999年99月99日(曜日名))
'*  引数　　　: xDef_Y:デフォルト年, xDef_M:デフォルト月, xDef_D:デフォルト日
'*  引数　　　: sel_Y:年コントロール名, sel_M:月コントロール名, sel_D:日コントロール名, 
'*  引数　　　: CtrYoubi:曜日コントロール名, JavaFuncNm:曜日名取得JAVA関数名
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/17 Ver 1.0.0 版数を001とする  by 志藤
'************************************************************************
Dim xIndex
Dim xNow
	xNow = cfSetDateTime()
	exit sub	
%>
<%if sel_Y <> "" then%>
	<select name="<%=sel_Y%>" style="WIDTH: 55px" onchange="<%=JavaFuncNm%>"
	onfocus="frmKoushin.<%=sel_Y%>.focus();"><%
	if xDef_Y = "" then
		xDef_Y = left(xNow,4)
	end if
	for xIndex= cint(left(xNow,4)) - 1 to cint(left(xNow,4)) + 1 '年の幅を設定
		if cstr(xIndex) = cstr(xDef_Y) then%>
			<option value="<% = xIndex %>" selected><% = xIndex %></option>
		<%else%>
			<option value="<% = xIndex %>"><% = xIndex %></option>
		<%end if
	next%>
	</select>年
<%end if%>
<%if sel_M <> "" then%>
	<select name="<%=sel_M%>" style="WIDTH: 40px" onchange="<%=JavaFuncNm%>"><%
	if xDef_M = "" then
		xDef_M = mid(xNow,6,2)
	end if
	for xIndex=1 to 12
		if cint(xIndex) = cint(xDef_M) then%>
			<option value="<% = right("0" & xIndex,2) %>" selected><% = xIndex %></option>
		<%else%>
			<option value="<% = right("0" & xIndex,2) %>"><% = xIndex %></option>
		<%end if
	next%>
	</select>月
<%end if%>
<%if sel_D <> "" then%>
	<select name="<%=sel_D%>" style="WIDTH: 40px" onchange="<%=JavaFuncNm%>"><%
	if xDef_D = "" then
		xDef_D = mid(xNow,9,2)
	end if
	for xIndex=1 to 31
		if cint(xIndex) = cint(xDef_D) then%>
			<option value="<% = right("0" & xIndex,2) %>" selected><% = xIndex %></option>
		<%else%>
			<option value="<% = right("0" & xIndex,2) %>"><% = xIndex %></option>
		<%end if
	next%>
	</select>日<font id="<%=CtrYoubi%>"></font>
<%end if%>
<%
End sub
%>

<%
sub asDataTouroku()
'************************************************************************
'*  関数名　　: asDataTouroku() 
'*  版数　　　: 001
'*  機能概要　: 明細データの取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/18 Ver 1.0.0 版数を001とする  by 志藤
'*			　: 2007/09/03 Rev 7.9.3 顧客分析個別設定追加 by 田村
'************************************************************************
dim apintRecCont
dim apintMsgCd
dim xIdx
dim agstrSetteiMeisyo		'設定名称
dim agintKoubaiBi			'購買日(数値)
dim agintKoubaiBiKbn		'購買日(区分)
dim agintKoubaiKaisu		'購買回数(数値)
dim agintKoubaiKaisuKbn		'購買回数(区分)
dim agintKoubaiKingaku		'購買金額(数値)
dim agintKoubaiKingakuKbn	'購買金額(区分)

	agstrSetteiMeisyo = split(replace(request("txtSetteiMeisyo"),", ",","),",")
	agintKoubaiBi = split(request("txtKoubaiBi"),",")
	agintKoubaiBiKbn = split(request("selKoubaiBi"),",")
	agintKoubaiKaisu = split(request("txtKoubaiKaisu"),",")
	agintKoubaiKaisuKbn = split(request("selKoubaiKaisu"),",")
	agintKoubaiKingaku = split(request("txtKoubaiKingaku"),",")
	agintKoubaiKingakuKbn = split(request("selKoubaiKingaku"),",")

	on error resume next

	'データベース接続
	if not(cfConnectDatabase) then
		call csOutputLogTxt(Err.Number, "asDataTouroku(meisai.asp):" & Err.Description, "Error", "gmf730")
		call asDisplayMsg(7)
		exit sub
	end if

	objConn.begintrans
	
	'SQL文作成
	xStr = "SELECT 企業CD "
	xStr = xStr & "FROM M_顧客分析設定 WHERE 企業CD = " & Session("wk_ComCD")
	xStr = xStr & " and 店舗Cd = " & request("selTenpo")
	
	objRS.Open xStr,objConn
	if err<>0 then
	'ﾒｯｾｰｼﾞ表示
		call csOutputLogTxt(Err.Number, "asDataTouroku(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf730")
		call asDisplayMsg(7)
		call cfCloseDatabase
		exit sub
	end if
	
	
	if objRS.EOF then
	'新規登録
		xStr = "INSERT INTO M_顧客分析設定 ("
		xStr = xStr & "企業CD,店舗CD,分析範囲,R2日付,R3日付,R4日付,R5日付,"
		xStr = xStr & "F2回数,F3回数,F4回数,F5回数,M2金額,M3金額,M4金額,M5金額,R指数,F指数,M指数,"
		'---ins-sta 2002/02/13 by にしむら
		xStr = xStr & "予約2ﾗﾝｸ率,予約3ﾗﾝｸ率,予約4ﾗﾝｸ率,"
		'---ins-end 2002/02/13 
		xStr = xStr & "ﾕｰｻﾞID,更新日付"
		xStr = xStr & ") VALUES ("
		xStr = xStr & Session("wk_ComCD") & ","
		xStr = xStr & request("selTenpo") & ",'"
		xStr = xStr & Request("txtMonth") & "',"
		xStr = xStr & Request("txtR2") & ","
		xStr = xStr & Request("txtR3") & ","
		xStr = xStr & Request("txtR4") & ","
		xStr = xStr & Request("txtR5") & ","
		xStr = xStr & Request("txtF2") & ","
		xStr = xStr & Request("txtF3") & ","
		xStr = xStr & Request("txtF4") & ","
		xStr = xStr & Request("txtF5") & ","
		xStr = xStr & Request("hidM2") & ","
		xStr = xStr & Request("hidM3") & ","
		xStr = xStr & Request("hidM4") & ","
		xStr = xStr & Request("hidM5") & ","
		xStr = xStr & Request("txtR") & ","
		xStr = xStr & Request("txtF") & ","
		xStr = xStr & Request("txtM") & ","
		if agintKbn = "1" then
		'---ins-sta 2002/02/13 by にしむら
			xStr = xStr & Request("txtY2Rank") & ","
			xStr = xStr & Request("txtY3Rank") & ","
			xStr = xStr & Request("txtY4Rank") & ","
		'---ins-end 2002/02/13 
		else
			xStr = xStr & "0,"
			xStr = xStr & "0,"
			xStr = xStr & "0,"
		end if
		xStr = xStr & "'" & Session("LogonID") & "',"
		xStr = xStr & "'" & cfSetDateTime() & "')"
		apintMsgCd = 4
	else
	'更新
		xStr = "UPDATE M_顧客分析設定 SET "
		xStr = xStr & "分析範囲 = '" & Request("txtMonth")  & "',"
		xStr = xStr & "R2日付 = " & Request("txtR2") & ","
		xStr = xStr & "R3日付 = " & Request("txtR3") & ","
		xStr = xStr & "R4日付 = " & Request("txtR4") & ","
		xStr = xStr & "R5日付 = " & Request("txtR5") & ","
		xStr = xStr & "F2回数 = " & Request("txtF2") & ","
		xStr = xStr & "F3回数 = " & Request("txtF3") & ","
		xStr = xStr & "F4回数 = " & Request("txtF4") & ","
		xStr = xStr & "F5回数 = " & Request("txtF5") & ","
		xStr = xStr & "M2金額 = " & Request("hidM2") & ","
		xStr = xStr & "M3金額 = " & Request("hidM3") & ","
		xStr = xStr & "M4金額 = " & Request("hidM4") & ","
		xStr = xStr & "M5金額 = " & Request("hidM5") & ","
		xStr = xStr & "R指数 = " & Request("txtR") & ","
		xStr = xStr & "F指数 = " & Request("txtF") & ","
		xStr = xStr & "M指数 = " & Request("txtM") & ","
		
		if agintKbn = "1" then
		'---ins-sta 2002/02/13 by にしむら
		xStr = xStr & "予約2ﾗﾝｸ率 = " & Request("txtY2Rank") & ","
		xStr = xStr & "予約3ﾗﾝｸ率 = " & Request("txtY3Rank") & ","
		xStr = xStr & "予約4ﾗﾝｸ率 = " & Request("txtY4Rank") & ","
		'---ins-end 2002/02/13 
		end if 
		
		xStr = xStr & "ﾕｰｻﾞID = '" & Session("LogonID")  & "',"
		xStr = xStr & "更新日付 = '" & cfSetDatetime()  & "'"
		xStr = xStr & " where 企業CD = " & Session("wk_ComCD")
		xStr = xStr & " and 店舗CD = " & request("selTenpo")
		apintMsgCd = 6
	end if
	
	objConn.EXECUTE xStr,apintRecCont
	if err<>0 then
	'ﾒｯｾｰｼﾞ表示
		call csOutputLogTxt(Err.Number, "asDataTouroku(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf730")
		CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(7)
		objConn.RollbackTrans
		call cfCloseDatabase
		exit sub
	else
		CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end if
	
	'M_顧客分析個別設定削除
	if request("hidGetKobetu") = 1 then

		xStr = "DELETE FROM M_顧客分析個別設定 "
		xStr = xStr & " WHERE 企業CD =" & Session("wk_ComCD")
		xStr = xStr & " AND 店舗CD = " & request("selTenpo")
	
		objConn.EXECUTE xStr,apintRecCont		

		if err<>0 then
		'ﾒｯｾｰｼﾞ表示
			call csOutputLogTxt(Err.Number, "asDataTouroku(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf730")
			CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(7)
			objConn.RollbackTrans
			call cfCloseDatabase
			exit sub			
		else
			CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		end if
	end if
	
	'M_顧客分析個別設定登録
	for xIdx =0 to 9
		
		if Trim(agstrSetteiMeisyo(xIdx)) <>"" then
			xStr = "INSERT INTO M_顧客分析個別設定 ("
			xStr = xStr & "企業CD,店舗CD,設定番号,分析設定名称,R数値,R区分,F数値,F区分,M数値,M区分,"
			xStr = xStr & "ﾕｰｻﾞID,更新日付"
			xStr = xStr & ") VALUES ("
			xStr = xStr & Session("wk_ComCD") & ","
			xStr = xStr & request("selTenpo") & ","
			xStr = xStr & cint(xIdx +1) & ",'"
			xStr = xStr & agstrSetteiMeisyo(xIdx) & "',"
			if (Trim(agintKoubaiBi(xIdx))="") then
				xStr = xStr & "0,"
			else
				xStr = xStr & clng(agintKoubaiBi(xIdx)) & ","
			end if
			xStr = xStr & cint(agintKoubaiBiKbn(xIdx)) & ","
			if (Trim(agintKoubaiKaisu(xIdx))="") then
				xStr = xStr & "0,"
			else
				xStr = xStr & clng(agintKoubaiKaisu(xIdx)) & ","
			end if
			xStr = xStr & cint(agintKoubaiKaisuKbn(xIdx)) & ","
			if (Trim(agintKoubaiKingaku(xIdx))="") then
				xStr = xStr & "0,"
			else
				xStr = xStr & clng(agintKoubaiKingaku(xIdx)) & ","
			end if
			xStr = xStr & cint(agintKoubaiKingakuKbn(xIdx)) & ","
			xStr = xStr & "'" & Session("LogonID") & "',"
			xStr = xStr & "'" & cfSetDateTime() & "')"
	
			objConn.EXECUTE xStr,apintRecCont		

			if err<>0 then
			'ﾒｯｾｰｼﾞ表示
				call csOutputLogTxt(Err.Number, "asDataTouroku(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf730")
				CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				call asDisplayMsg(7)
				objConn.RollbackTrans
				call cfCloseDatabase
				exit sub
			else
				CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			end if
		end if
	next
	'更新完了メッセージ表示
	call asDisplayMsg(apintMsgCd)
	
    objConn.CommitTrans
	'データベース接続解除
	call cfCloseDatabase
end sub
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
'*  更新履歴　: 2001/07/11 Ver 1.0.0 版数を001とする  by 志藤
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
	case 4
		apstrMsg = "登録が終了しました"
	case 5
		apstrMsg = "削除が終了しました"
	case 6
		apstrMsg = "更新が終了しました"
	case 7
		apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	case 8
		apstrMsg = "店舗マスタに必要なデータが存在しませんでした"
	case 99
		apstrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	end select	
	
	%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">

	</head>
	<body onLoad="parent.fraCommand.imgKensakuDisableF();">
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
				<center>
				<font color="red"><strong><%=apstrMsg%></strong></font>
				</center></td></tr>
		</table>
	</body>
	
	</html>
	<% 

End sub
%>




