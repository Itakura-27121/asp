<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/10/19 Ver 001 版数を001とする  by 志藤
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<%
Dim agintError				'エラーCD
Dim agstrKigyoCd			'企業CD
Dim agstrTenpoCd			'店舗CD
Dim agstrTokuisakiCd		'得意先CD
Dim agstrNyukinDenpyo		'入金伝票番号
Dim agstrNyukinbi			'入金日
Dim agstrHyojiTbl()			'表示用配列
Dim agstrNyukingaku			'計算用入金額(最終行を除いた売掛金額-入金済み金額の合計)
Dim xTemp					'Temp変数
Dim i						'カウンタ
Dim j						'カウンタ
Dim agstrMaxNyukinDenpyo	'現最大入金伝票番号(データ登録時チェックに使用)
Dim agstrSumNyukin			'現入金額集計(データ登録時チェックに使用)

'メイン
call asMain
%>

<%	
Sub asMain()
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	agstrKigyoCd = Session("wk_ComCD")					'企業CD
	agstrTenpoCd = Session("wk_BrcCD")
	agstrTokuisakiCd = Request("hidTokuisakiCd")
	agstrNyukinDenpyo = Request("hidNyukinDenpyo")		'入金伝票番号
	agstrNyukinbi = Request("hidNyukinbi")				'入金日
	agintError = 0										'エラーコード(初期化)
	
	select case Request("hidPhase")
	case "1"
	'消込データ更新
		'データ更新
		if afDataKoushin = false then 
			if agintError <> 0 then
				'エラー
				call asErrorHTML
				exit sub
			end if
			exit sub
		end if
		call asKoushinHTML(2)
		exit sub
	case "2"
	'取消データ更新
		'データ更新
		if afDataKoushin_Torikeshi = false then 
			if agintError <> 0 then
				'エラー
				call asErrorHTML
				exit sub
			end if
			exit sub
		end if
		call asKoushinHTML(4)
		exit sub
	case "3"
	'消込検索
		'表示データ取得
		if afGetData = false then 
			'エラー
			call asErrorHTML
			exit sub
		end if
		'HTML出力
		call asMakeHTML	
	case "4"
	'取消検索
		'表示データ取得
		if afGetData_Torikeshi = false then 
			'エラー
			call asErrorHTML
			exit sub
		end if
		'HTML出力
		call asMakeHTML_Torikeshi
	case "5"
	'検索データなし表示
		'HTML出力
		call asKoushinHTML(99)
	end select
End sub
%>

<%
function afGetData()
'************************************************************************
'*  関数名　　: function afGetData() 
'*  版数　　　: 001
'*  機能概要　: 表示データを取得
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2001/10/19 Ver 001 版数を001とする  by 志藤
'************************************************************************
dim xTempTbl()
dim xTempTbl2()
dim xCnt
dim xFlg
dim xHonbuFlg
	
	xHonbuFlg = Request("hidHonbuFlg")	'店舗OR本部
	
	afGetData = false
	
	'データ正規性チェック対応
	'入金伝票番号の最大,入金の集計を取得
	xStr = "SELECT Max(入金伝票番号) FROM C_入金F "
	xStr = xStr & "WHERE 企業CD = " & agstrKigyoCd
	select case cfMkArraySearchData(xStr,xTemp,xTempTbl,true)	
	case SQL_SUCCESS
		if Isnull(xTempTbl(0,0)) = false then
			agstrMaxNyukinDenpyo = xTempTbl(0,0)
		else
			agstrMaxNyukinDenpyo = 0
			err.clear
		end if
	case SQL_DATA_NONE
		
	case SQL_NG
	'エラー
		agintError = 99
		exit function
	end select
	xStr = "SELECT Sum(入金額) FROM C_入金F "
	xStr = xStr & "WHERE 企業CD = " & agstrKigyoCd & " "
	xStr = xStr & "AND 得意先CD = " & agstrTokuisakiCd & " "
	if xHonbuFlg = "0" then
		xStr = xStr & "AND 店舗CD = " & agstrTenpoCd & " "
	end if
	select case cfMkArraySearchData(xStr,xTemp,xTempTbl,true)	
	case SQL_SUCCESS
		if Isnull(xTempTbl(0,0)) = false then
			agstrSumNyukin = xTempTbl(0,0)
		else
			agstrSumNyukin = 0
			err.clear
		end if
	case SQL_DATA_NONE
	case SQL_NG
	'エラー
		agintError = 99
		exit function
	end select
	
	
	'C_売掛Fより取得
	xStr = "SELECT C_売掛F.伝票番号,C_売掛F.売上日,C_売掛F.売上時間,C_売掛F.客数,"
	xStr = xStr & "C_売掛F.売掛金額,C_売掛F.店舗CD,M_店舗.店舗名称,C_売掛F.請求番号 "
	xStr = xStr & "FROM C_売掛F INNER JOIN M_店舗 ON "
	xStr = xStr & "C_売掛F.企業CD = M_店舗.企業CD AND C_売掛F.店舗CD = M_店舗.店舗CD "
	xStr = xStr & "WHERE C_売掛F.得意先CD = " & agstrTokuisakiCd & " "
	xStr = xStr & "AND C_売掛F.企業CD = " & agstrKigyoCd & " "
	xStr = xStr & "AND C_売掛F.請求番号 <> 0 "
	if xHonbuFlg = "0" then
		xStr = xStr & "AND C_売掛F.店舗CD = " & agstrTenpoCd & " "
	end if
	xStr = xStr & "ORDER BY C_売掛F.売上日,C_売掛F.売上時間,C_売掛F.店舗CD,C_売掛F.伝票番号"
	select case cfMkArraySearchData(xStr,xTemp,xTempTbl,true)	
	case SQL_SUCCESS
		
	case SQL_DATA_NONE
		call asKoushinHTML(99)
		exit function
	case SQL_NG
	'エラー
		agintError = 99
		exit function
	end select
	
	'C_入金Fより取得
	erase xTempTbl2
	xStr = "SELECT C_入金F.売掛店舗CD,C_入金F.売上日,C_入金F.売掛伝票番号,Sum(C_入金F.入金額) "
	xStr = xStr & "FROM C_入金F INNER JOIN C_売掛F ON "
	xStr = xStr & "(C_入金F.売掛伝票番号 = C_売掛F.伝票番号) "
	xStr = xStr & "AND (C_入金F.企業CD = C_売掛F.企業CD) "
	xStr = xStr & "AND (C_入金F.売掛店舗CD = C_売掛F.店舗CD) "
	xStr = xStr & "AND (C_入金F.売上日 = C_売掛F.売上日) "
	xStr = xStr & "WHERE C_入金F.企業CD = " & agstrKigyoCd & " "
	xStr = xStr & "GROUP BY C_入金F.企業CD,C_入金F.売掛店舗CD,C_入金F.売上日,C_入金F.売掛伝票番号 "
	xStr = xStr & "ORDER BY C_入金F.売掛店舗CD,C_入金F.売上日,C_入金F.売掛伝票番号"
	select case cfMkArraySearchData(xStr,xTemp,xTempTbl2,true)	
	case SQL_SUCCESS
		
	case SQL_DATA_NONE
		redim xTempTbl2(2,0)
	case SQL_NG
	'エラー
		agintError = 99
		exit function
	end select

	xCnt = -1
	for i=0 to ubound(xTempTbl,2)
		xFlg = false
		for j=0 to ubound(xTempTbl2,2)
			if cstr(xTempTbl(5,i)) = cstr(xTempTbl2(0,j)) and _
			   cstr(xTempTbl(1,i)) = cstr(xTempTbl2(1,j)) and _
			   cstr(xTempTbl(0,i)) = cstr(xTempTbl2(2,j)) then
			'入金済金額ありデータ登録
				if ccur(xTempTbl(4,i)) - ccur(xTempTbl2(3,j)) <> 0 then
				'売掛金額 - 入金済金額 = 0のデータは除外
					xCnt = xCnt + 1
					redim preserve agstrHyojiTbl(8,xCnt)
					agstrHyojiTbl(0,xCnt) = xTempTbl(0,i)		'売掛伝票番号
					agstrHyojiTbl(1,xCnt) = xTempTbl(1,i)		'売上日
					agstrHyojiTbl(2,xCnt) = xTempTbl(2,i)		'売上時間
					agstrHyojiTbl(3,xCnt) = xTempTbl(3,i)		'客数
					agstrHyojiTbl(4,xCnt) = xTempTbl(4,i)		'売掛金額
					agstrHyojiTbl(5,xCnt) = xTempTbl2(3,j)		'入金済金額
					agstrHyojiTbl(6,xCnt) = xTempTbl(5,i)		'店舗CD
					agstrHyojiTbl(7,xCnt) = xTempTbl(6,i)		'店舗名称
					agstrHyojiTbl(8,xCnt) = xTempTbl(7,i)		'請求番号
				end if
				xFlg = true
				exit for
			end if
		next
		if xFlg = false and cstr(xTempTbl(4,i)) <> "0" then
		'入金済金額なしデータ登録
		'売掛金額 = 0のデータは除外
			xCnt = xCnt + 1
			redim preserve agstrHyojiTbl(8,xCnt)
			agstrHyojiTbl(0,xCnt) = xTempTbl(0,i)		'売掛伝票番号
			agstrHyojiTbl(1,xCnt) = xTempTbl(1,i)		'売上日
			agstrHyojiTbl(2,xCnt) = xTempTbl(2,i)		'売上時間
			agstrHyojiTbl(3,xCnt) = xTempTbl(3,i)		'客数
			agstrHyojiTbl(4,xCnt) = xTempTbl(4,i)		'売掛金額
			agstrHyojiTbl(5,xCnt) = 0					'入金済金額
			agstrHyojiTbl(6,xCnt) = xTempTbl(5,i)		'店舗CD
			agstrHyojiTbl(7,xCnt) = xTempTbl(6,i)		'店舗名称
			agstrHyojiTbl(8,xCnt) = xTempTbl(7,i)		'請求番号
		end if
	next
	
	if xCnt = -1 then
	'対象データ無し
		call asKoushinHTML(99)
		exit function
	end if
	'計算用入金額
	agstrNyukingaku = 0
	for i=0 to cint(ubound(agstrHyojiTbl,2))-1
		agstrNyukingaku = ccur(agstrNyukingaku) + ccur(agstrHyojiTbl(4,i)) - ccur(agstrHyojiTbl(5,i))
	next
	afGetData = true
End function
%>

<%
function afGetData_Torikeshi()
'************************************************************************
'*  関数名　　: function afGetData_Torikeshi() 
'*  版数　　　: 001
'*  機能概要　: 表示データを取得
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2001/10/19 Ver 001 版数を001とする  by 志藤
'************************************************************************
dim xTempTbl()
dim xTempTbl2()
dim xCnt
dim xFlg
dim xHonbuFlg
	
	xHonbuFlg = Request("hidHonbuFlg")	'店舗OR本部
	
	afGetData_Torikeshi = false
	'C_売掛Fより取得
	xStr = "SELECT C_売掛F.伝票番号,C_売掛F.売上日,C_売掛F.売上時間,C_売掛F.客数,C_売掛F.売掛金額,"
	xStr = xStr & "C_入金F.入金額,C_売掛F.店舗CD,M_店舗.店舗名称 "
	xStr = xStr & "FROM C_売掛F INNER JOIN C_入金F ON "
	xStr = xStr & "C_売掛F.企業CD = C_入金F.企業CD "
	xStr = xStr & "AND C_売掛F.伝票番号 = C_入金F.売掛伝票番号 "
	xStr = xStr & "AND C_売掛F.店舗CD = C_入金F.売掛店舗CD "
	xStr = xStr & "AND C_売掛F.売上日 = C_入金F.売上日 "
	xStr = xStr & "INNER JOIN M_店舗 ON "
	xStr = xStr & "C_入金F.企業CD = M_店舗.企業CD AND C_入金F.店舗CD = M_店舗.店舗CD "
	xStr = xStr & "WHERE C_入金F.得意先CD = " & agstrTokuisakiCd & " "
	xStr = xStr & "AND C_入金F.企業CD = " & agstrKigyoCd & " "
	xStr = xStr & "AND C_入金F.入金伝票番号 = " & agstrNyukinDenpyo & " "
	xStr = xStr & "AND C_入金F.入金日 = '" & agstrNyukinbi & "' "
	if xHonbuFlg = "0" then
		xStr = xStr & "AND C_入金F.店舗CD = " & agstrTenpoCd & " "
	end if
	xStr = xStr & "ORDER BY C_売掛F.売上日,C_売掛F.売上時間,C_売掛F.店舗CD,C_売掛F.伝票番号"
	select case cfMkArraySearchData(xStr,xTemp,xTempTbl,true)	
	case SQL_SUCCESS
		
	case SQL_DATA_NONE
		call asKoushinHTML(99)
		exit function
	case SQL_NG
	'エラー
		agintError = 99
		exit function
	end select
	
	'C_入金Fより取得
	erase xTempTbl2
	xStr = "SELECT C_入金F.売掛店舗CD,C_入金F.売上日,C_入金F.売掛伝票番号,Sum(C_入金F.入金額) "
	xStr = xStr & "FROM C_入金F INNER JOIN C_売掛F ON "
	xStr = xStr & "(C_入金F.売掛伝票番号 = C_売掛F.伝票番号) "
	xStr = xStr & "AND (C_入金F.企業CD = C_売掛F.企業CD) "
	xStr = xStr & "AND (C_入金F.売掛店舗CD = C_売掛F.店舗CD) "
	xStr = xStr & "AND (C_入金F.売上日 = C_売掛F.売上日) "
	xStr = xStr & "WHERE C_入金F.企業CD = " & agstrKigyoCd & " "
	xStr = xStr & "AND C_入金F.請求番号 = 0 "
	xStr = xStr & "GROUP BY C_入金F.企業CD,C_入金F.売掛店舗CD,C_入金F.売上日,C_入金F.売掛伝票番号 "
	xStr = xStr & "ORDER BY C_入金F.売掛店舗CD,C_入金F.売上日,C_入金F.売掛伝票番号"
	select case cfMkArraySearchData(xStr,xTemp,xTempTbl2,true)	
	case SQL_SUCCESS
		
	case SQL_DATA_NONE
		redim xTempTbl2(2,0)
	case SQL_NG
	'エラー
		agintError = 99
		exit function
	end select

	xCnt = -1
	for i=0 to ubound(xTempTbl,2)
		xFlg = false
		for j=0 to ubound(xTempTbl2,2)
			if cstr(xTempTbl(6,i)) = cstr(xTempTbl2(0,j)) and _
			   cstr(xTempTbl(1,i)) = cstr(xTempTbl2(1,j)) and _
			   cstr(xTempTbl(0,i)) = cstr(xTempTbl2(2,j)) then
			'入金済金額ありデータ登録
				xCnt = xCnt + 1
				redim preserve agstrHyojiTbl(8,xCnt)
				agstrHyojiTbl(0,xCnt) = xTempTbl(0,i)		'売掛伝票番号
				agstrHyojiTbl(1,xCnt) = xTempTbl(1,i)		'売上日
				agstrHyojiTbl(2,xCnt) = xTempTbl(2,i)		'売上時間
				agstrHyojiTbl(3,xCnt) = xTempTbl(3,i)		'客数
				agstrHyojiTbl(4,xCnt) = xTempTbl(4,i)		'売掛金額
				agstrHyojiTbl(5,xCnt) = xTempTbl2(3,j)		'入金済金額
				agstrHyojiTbl(6,xCnt) = xTempTbl(5,i)		'入金額
				agstrHyojiTbl(7,xCnt) = xTempTbl(6,i)		'店舗CD
				agstrHyojiTbl(8,xCnt) = xTempTbl(7,i)		'店舗名
				xFlg = true
				exit for
			end if
		next
		if xFlg = false then
		'入金済金額なしデータ登録(ありえない)
			xCnt = xCnt + 1
			redim preserve agstrHyojiTbl(8,xCnt)
			agstrHyojiTbl(0,xCnt) = xTempTbl(0,i)		'売掛伝票番号
			agstrHyojiTbl(1,xCnt) = xTempTbl(1,i)		'売上日
			agstrHyojiTbl(2,xCnt) = xTempTbl(2,i)		'売上時間
			agstrHyojiTbl(3,xCnt) = xTempTbl(3,i)		'客数
			agstrHyojiTbl(4,xCnt) = xTempTbl(4,i)		'売掛金額
			agstrHyojiTbl(5,xCnt) = 0					'入金済金額
			agstrHyojiTbl(6,xCnt) = xTempTbl(5,i)		'入金額
			agstrHyojiTbl(7,xCnt) = xTempTbl(6,i)		'店舗CD
			agstrHyojiTbl(8,xCnt) = xTempTbl(7,i)		'店舗名
		end if
	next
	
	if xCnt = -1 then
	'対象データ無し
		call asKoushinHTML(99)
		exit function
	end if

	afGetData_Torikeshi = true
End function
%>

<%
Sub asMakeHTML()
'************************************************************************
'*  関数名　　: Sub asMakeHTML() 
'*  版数　　　: 001
'*  機能概要　: 表示配列のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/19 Ver 001 版数を001とする  by 志藤
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GC_STYLESHEET %>">
<script Language="JavaScript">
<!--
history.forward();	//ブラウザの戻るボタンを無効化

var xGokei=0;						//入金額＋値引額＋振込手数料
var Nyukin=<%=agstrNyukingaku%>;	//最終行を除いた売掛金額-入金済み金額の合計
var xGokeiHyoji;					//入金額合計ｴﾗｰﾒｯｾｰｼﾞ用表示金額

//検索実行後のコマンド画面の変更処理(検索データ有り)
function CommandRedrawKoushinOK()
{
	parent.fraCommand.location.href="command.asp?hidCommandPhase=0";
	parent.fraMeisai_Top.frmKoushin.btnKeshikomi.disabled = false;
}
//入金額入力可変更
var xKingakuTbl = new Array();
<%for i=0 to cint(ubound(agstrHyojiTbl,2))-1%>
xKingakuTbl[<%=i%>]=<%=ccur(agstrHyojiTbl(4,i)) - ccur(agstrHyojiTbl(5,i))%>;
<%next%>
function txtOK(){
var i;
var xGokeiTemp=0;
var xKingaku;
var xGyoFlg;
	xGokeiTemp = xGokei;
	xGyoFlg = false;
	for (i=0; i<=<%=ubound(agstrHyojiTbl,2)%>; i++){
		frmKoushin.elements['txtNyukingaku' + i].disabled=false;
		if (xGyoFlg == false){
			if (eval(xGokeiTemp) - eval(xKingakuTbl[i]) >= 0){
				xKingaku = xKingakuTbl[i];
			}else{
				xKingaku = xGokeiTemp;
				xGyoFlg = true;}
		}else{xKingaku = 0;}
		frmKoushin.elements['txtNyukingaku' + i].value = xKingaku;
		frmKoushin.elements['hidNyukingaku' + i].value = xKingaku;
		cfFormatNumber(frmKoushin.elements['txtNyukingaku' + i],9,0,1,true)
		xGokeiTemp = eval(xGokeiTemp) - eval(xKingakuTbl[i]);
	}
	SetGokei(1);
	trColor.style.backgroundColor = '<% = GC_TABLE_TITLE %>';
	tdColor.style.backgroundColor = '<% = GC_TABLE_TITLE %>';
	frmKoushin.btnCancel.disabled = false;
	frmKoushin.txtNyukingaku0.focus();
}
//入金額変更
function ChkNyukingaku(txtBox,hidBox){
	if (cfIsNumeric(txtBox,hidBox)==false){return false;}
	hidBox.value = txtBox.value;
	cfFormatNumber(txtBox,9,0,1,true);
	return true;
}
//入金額合計計算
function SetGokei(xFirstFlg){
var i;
var Result=0;
var n="";
var cnt=0;
var Minus="";
	for (i=0; i<=<%=ubound(agstrHyojiTbl,2)%>; i++){
		if (frmKoushin.elements['hidNyukingaku' + i].value == ''){Kei.innerHTML = '　';return;}
		Result = eval(Result) + eval(frmKoushin.elements['hidNyukingaku' + i].value)}
	Result = Result + "";
	if (Result.charAt(0) == '-'){Minus = "-";Result=Result.replace("-","");}
	for (i=Result.length-1; i>=0; i--)
	{
		n = Result.charAt(i) + n;
		cnt++;
		if (((cnt % 3) == 0) && (i != 0)){n=","+n;}
	}
	if (xFirstFlg == 1){xGokeiHyoji = Minus + n;}
	Kei.innerHTML = Minus + n;
}
//消込キャンセル
function KeshikomiCancel(){
var i;
	for (i=0; i<=<%=ubound(agstrHyojiTbl,2)%>; i++){
		frmKoushin.elements['txtNyukingaku' + i].value = '';
		frmKoushin.elements['txtNyukingaku' + i].disabled = true;
		frmKoushin.elements['hidNyukingaku' + i].value = 0;}
	frmKoushin.btnCancel.disabled = true;
	Kei.innerHTML = '　';
	trColor.style.backgroundColor = 'DarkGray';
	tdColor.style.backgroundColor = 'DarkGray';
	parent.fraMeisai_Top.CancelBack();
}
//数値チェック
function cfIsNumeric(txtBox,hidBox)
{
	var xValue=txtBox.value;
	var xFugou="";
	var xDotChk=0;
	
	while(xValue.search("[ 　]")!=-1){
		xValue=xValue.replace(" ", "").replace("　", "");
	}
	if (xValue == ''){
		txtBox.value = 0;
		return true;}
	while(xValue.search("[,]")!=-1){
		xValue=xValue.replace(",", "");
	}
	if (xValue.charAt(0)=="+"||xValue.charAt(0)=="-"){
		xFugou = xValue.charAt(0);
		xValue = xValue.slice(1,99);
	}
	i=0;
	while (xValue.charAt(i)=="0"){
		xValue = xValue.slice(1,99)
	}
	if (xValue=="" && txtBox.value!=""){
		xValue = "0";
	}
	if (xValue.charAt(0)=="."){
		xValue = "0" + xValue;
	}
	if (xValue.charAt(xValue.length - 1)=="."){
		xValue = xValue.slice(0,eval(xValue.length) - 1);
	}
	if (xValue.search("[.]")!=-1){
		hidBox.value = txtBox.value;
		return false;}
	
	for (i=0; i<xValue.length; i++){
		if ("0123456789.".indexOf(xValue.charAt(i),0) < 0){
			hidBox.value = '';
			return false;
		}
		if (xValue.charAt(i)=="."){
			xDotChk = xDotChk + 1;
		}
		if (xDotChk==2){
			hidBox.value = '';
			return false;
		}
	}
	if (xValue.length > 9){
		alert("入力可能桁数を超えています");
		hidBox.value = txtBox.value;
		return false;
	}
	if (xFugou=="-"){
		txtBox.value = xFugou + xValue;
	}else{
		txtBox.value = xValue;
	}
	return true;
}

//更新
function Koushin()
{
var i;
var Result=0;;
	//合計チェック
	for (i=0; i<=<%=ubound(agstrHyojiTbl,2)%>; i++){
		if (frmKoushin.elements['hidNyukingaku' + i].value == ''){
			alert("正しい数値を入力してください");
			frmKoushin.elements['txtNyukingaku' + i].focus();
			return false;}
		if (frmKoushin.elements['hidNyukingaku' + i].value.search("[.]")!=-1){
			alert("小数は入力できません");
			frmKoushin.elements['txtNyukingaku' + i].focus();
			return false;}
		if (frmKoushin.elements['hidNyukingaku' + i].length > 9){
			alert("入力可能桁数を超えています");
			frmKoushin.elements['txtNyukingaku' + i].focus();
			return false;}
		Result = eval(Result) + eval(frmKoushin.elements['hidNyukingaku' + i].value)}
	if (xGokei==0){
		alert("合計入金額が0円の時は消込できません");
		return false;}
	if (Result != xGokei){
		alert("入金額合計が" + xGokeiHyoji + "円になるように入力してください");
		frmKoushin.txtNyukingaku<%=ubound(agstrHyojiTbl,2)%>.focus();
		return false;}
	if (confirm("消込を行います。よろしいですか？")==true){
		frmKoushin.submit();}
}
-->
</script>
<%cfFormatNumber()%>
</head>
<body OnLoad="CommandRedrawKoushinOK();">
<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai"><!--データ更新フォーム-->
<table  HEIGHT="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0"><tr><td NOWRAP align="center" valign="top">

<table BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = GC_TABLE_BORDERCOLOR %>" 
bordercolordark="<% = GC_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GC_TABLE_BORDERCOLORLIGHT %>">
<tr id="trColor" bgcolor="DarkGray" height="22px" align="center">
	<td width="180px" nowrap>
	<font color="white">店舗名</font></td>
	<td width="90px" nowrap>
	<font color="white">売掛伝票番号</font></td>
	<td width="80px" nowrap>
	<font color="white">売上日</font></td>
	<td width="60px" nowrap>
	<font color="white">売上時間</font></td>
	<td width="50px" nowrap>
	<font color="white">客数</font></td>
	<td width="85px" nowrap>
	<font color="white">売掛金額</font></td>
	<td width="85px" nowrap>
	<font color="white">入金済金額</font></td>
	<td width="85px" nowrap>
	<font color="white">入金額</font></td>
</tr><%
for i=0 to ubound(agstrHyojiTbl,2)%>
	<tr><td bgcolor="<% = GC_TABLE_FIELD %>">
	<%=agstrHyojiTbl(7,i)%></td>
	<td bgcolor="<% = GC_TABLE_FIELD %>" align="right">
	<%=agstrHyojiTbl(0,i)%></td>
	<td bgcolor="<% = GC_TABLE_FIELD %>" align="center">
	<%=agstrHyojiTbl(1,i)%></td>
	<td bgcolor="<% = GC_TABLE_FIELD %>" align="center">
	<%=agstrHyojiTbl(2,i)%></td>
	<td bgcolor="<% = GC_TABLE_FIELD %>" align="right">
	<%=agstrHyojiTbl(3,i)%></td>
	<td bgcolor="<% = GC_TABLE_FIELD %>" align="right">
	<%=afChgKingaku(agstrHyojiTbl(4,i))%></td>
	<td bgcolor="<% = GC_TABLE_FIELD %>" align="right">
	<%=afChgKingaku(agstrHyojiTbl(5,i))%></td>
	<td bgcolor="<% = GC_TABLE_FIELD %>">
	<INPUT type="text" name=txtNyukingaku<%=i%> style="WIDTH:85px;text-align:right" maxlength="11" disabled
	onChange="if(ChkNyukingaku(frmKoushin.txtNyukingaku<%=i%>,frmKoushin.hidNyukingaku<%=i%>)){SetGokei();}
	else{Kei.innerHTML=''}"></td></tr><%
next%>
<tr height="22px"><td bgcolor="<% = GC_TABLE_FIELD %>" align="center" colspan=5>　</td>
	<td bgcolor="<% = GC_TABLE_FIELD %>" align="center">
	<INPUT type="button" value="消込ｷｬﾝｾﾙ" name="btnCancel" style="HEIGHT: 23px; WIDTH: 85px" 
	onclick="KeshikomiCancel();" disabled></td>
	<td id="tdColor" bgcolor="DarkGray" align="center"><font color="white">入金額合計</font></td>
	<td bgcolor="<% = GC_TABLE_FIELD %>" align="right"><font id="Kei"></font></td>
</table>
</td></tr></table>
	<input type="hidden" name="hidPhase" value="1">
	<input type="hidden" name="hidTokuisakiCd" value="<% = agstrTokuisakiCd %>">
	<input type="hidden" name="hidDataCnt" value="<% = ubound(agstrHyojiTbl,2) %>">
	<input type="hidden" name="hidNyukinbi">
	<input type="hidden" name="hidNyukinhouhou">
	<input type="hidden" name="hidNyukingaku">
	<input type="hidden" name="hidNebikigaku">
	<input type="hidden" name="hidFurikomitesuryo">
	<input type="hidden" name="hidHonbuFlg" value="<%=Request("hidHonbuFlg")%>">
	<input type="hidden" name="hidMaxNyukinDenpyo" value="<% = agstrMaxNyukinDenpyo %>">
	<input type="hidden" name="hidSumNyukin" value="<% = agstrSumNyukin %>"><%
for i=0 to ubound(agstrHyojiTbl,2)%>
	<input type="hidden" name="hidUDenpyo<%=i%>" value="<%=agstrHyojiTbl(0,i)%>">
	<input type="hidden" name="hidUriagebi<%=i%>" value="<%=agstrHyojiTbl(1,i)%>">
	<input type="hidden" name="hidTenpoCd<%=i%>" value="<%=agstrHyojiTbl(6,i)%>">
	<input type="hidden" name="hidNyukingaku<%=i%>"><%
next%>
</form>
</body></html>
<%	
End sub
%>

<%
Sub asMakeHTML_Torikeshi()
'************************************************************************
'*  関数名　　: Sub asMakeHTML_Torikeshi() 
'*  版数　　　: 001
'*  機能概要　: 表示配列のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/19 Ver 001 版数を001とする  by 志藤
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GC_STYLESHEET %>">
<script Language="JavaScript">
<!--
history.forward();	//ブラウザの戻るボタンを無効化
//検索実行後のコマンド画面の変更処理(検索データ有り)
function CommandRedrawKoushinOK()
{
	parent.fraCommand.location.href="command.asp?hidCommandPhase=1";
}
//更新
function Koushin()
{
	if (confirm("取消を行います。よろしいですか？")==true){
	frmKoushin.submit();}
}
-->
</script>
</head>
<body OnLoad="CommandRedrawKoushinOK();">
<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai"><!--データ更新フォーム-->
<table  HEIGHT="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0"><tr><td NOWRAP align="center" valign="top">

<table BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = GC_TABLE_BORDERCOLOR %>" 
bordercolordark="<% = GC_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GC_TABLE_BORDERCOLORLIGHT %>">
<tr id="trColor" bgcolor="<% = GC_TABLE_TITLE %>" height="22px" align="center">
	<td width="180px" nowrap>
	<font color="white">店舗名</font></td>
	<td width="90px" nowrap>
	<font color="white">売掛伝票番号</font></td>
	<td width="80px" nowrap>
	<font color="white">売上日</font></td>
	<td width="60px" nowrap>
	<font color="white">売上時間</font></td>
	<td width="50px" nowrap>
	<font color="white">客数</font></td>
	<td width="85px" nowrap>
	<font color="white">売掛金額</font></td>
	<td width="85px" nowrap>
	<font color="white">入金済金額</font></td>
	<td width="85px" nowrap>
	<font color="white">入金額</font></td>
</tr><%
for i=0 to ubound(agstrHyojiTbl,2)%>
	<tr height="22px"><td bgcolor="<% = GC_TABLE_FIELD %>">
	<%=agstrHyojiTbl(8,i)%></td>
	<td bgcolor="<% = GC_TABLE_FIELD %>" align="right">
	<%=agstrHyojiTbl(0,i)%></td>
	<td bgcolor="<% = GC_TABLE_FIELD %>" align="center">
	<%=agstrHyojiTbl(1,i)%></td>
	<td bgcolor="<% = GC_TABLE_FIELD %>" align="center">
	<%=agstrHyojiTbl(2,i)%></td>
	<td bgcolor="<% = GC_TABLE_FIELD %>" align="right">
	<%=agstrHyojiTbl(3,i)%></td>
	<td bgcolor="<% = GC_TABLE_FIELD %>" align="right">
	<%=afChgKingaku(agstrHyojiTbl(4,i))%></td>
	<td bgcolor="<% = GC_TABLE_FIELD %>" align="right">
	<%=afChgKingaku(agstrHyojiTbl(5,i))%></td>
	<td bgcolor="<% = GC_TABLE_FIELD %>" align="right">
	<%=afChgKingaku(agstrHyojiTbl(6,i))%></td></tr><%
next%>
</table>
</td></tr></table>
	<input type="hidden" name="hidPhase" value="2">
	<input type="hidden" name="hidTokuisakiCd" value="<% = agstrTokuisakiCd %>">
	<input type="hidden" name="hidNyukinDenpyo" value="<% = agstrNyukinDenpyo %>">
	<input type="hidden" name="hidNyukinbi" value="<% = agstrNyukinbi %>">
</form>
</body></html>
<%	
End sub
%>

<%
function afChgKingaku(xNum)
'************************************************************************
'*  関数名　　: function afChgKingaku() 
'*  版数　　　: 001
'*  機能概要　: 金額表示文字列に変換(カンマをつける)
'*  引数　　　: 数値
'*  戻り値　　: 変換後文字列
'*  備考　　　:
'*  更新履歴　: 2001/10/19 Ver 001 版数を001とする  by 志藤
'************************************************************************
dim xInt
dim xCnt
dim xMinus
dim Result
	
	'マイナスチェック
	if left(xNum,1) = "-" then
		xMinus = "-"
		xNum = right(xNum,len(xNum)-1)
	else
		xMinus = ""
	end if
	xCnt = 0
	for xInt=len(xNum) to 1 step -1
		Result = mid(xNum,xInt,1) & Result
		xCnt = xCnt + 1
		if xInt <> 1 and xCnt mod 3 = 0 then
			Result = "," & Result
		end if
	next
	afChgKingaku = xMinus & Result
end function
%>


<%
function afDataKoushin()
'************************************************************************
'*  関数名　　: function afDataKoushin() 
'*  版数　　　: 001
'*  機能概要　: データ更新(消込)
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2001/10/19 Ver 001 版数を001とする  by 志藤
'************************************************************************
dim aplngRecCnt			'更新件数
dim apstrKoushinTime	'更新時間
dim xTempTbl()
dim xNDenpyo			'入金伝票番号

	afDataKoushin = false
	
	
	'データ登録
	if cfConnectDatabase = false then	'DB接続
		agintError = 99
		exit function
	end if
	
	on error resume next
	
	'入金伝票番号取得
	'データ無しの時(Max関数はデータなくてもデータ有りとなるので)
	xStr = "SELECT Max(入金伝票番号) FROM C_入金F "
	xStr = xStr & "WHERE 企業CD = " & agstrKigyoCd 
	select case cfMkArraySearchData(xStr,xTemp,xTempTbl,false)	
	case SQL_SUCCESS
		if Isnull(xTempTbl(0,0)) = false then
			xNDenpyo = clng(xTempTbl(0,0)) + 1
		else
			xNDenpyo = 1
			err.clear
		end if
	case SQL_DATA_NONE

	case SQL_NG
	'エラー
		agintError = 99
		exit function
	end select

	'データ正規性チェック対応
	'問題点：最大入金番号が取消後、すぐに新規消込で同番号同入金額で登録されたときは判別できない
	'消込がすでに行われているかチェック
	if clng(Request("hidMaxNyukinDenpyo")) + 1 <> clng(xNDenpyo) then
		call cfCloseDatabase	'DB接続解除
		call asKoushinHTML(6)
		exit function
	end if
	xStr = "SELECT Sum(入金額) FROM C_入金F "
	xStr = xStr & "WHERE 企業CD = " & agstrKigyoCd & " "
	xStr = xStr & "AND 得意先CD = " & agstrTokuisakiCd & " "
	if xHonbuFlg = "0" then
		xStr = xStr & "AND 店舗CD = " & agstrTenpoCd & " "
	end if
	select case cfMkArraySearchData(xStr,xTemp,xTempTbl,false)	
	case SQL_SUCCESS
		if Isnull(xTempTbl(0,0)) = false then
			agstrSumNyukin = xTempTbl(0,0)
		else
			agstrSumNyukin = 0
			err.clear
		end if
	case SQL_DATA_NONE
	case SQL_NG
	'エラー
		agintError = 99
		exit function
	end select
	'消込がすでに行われているかチェック
	if ccur(Request("hidSumNyukin")) <> ccur(agstrSumNyukin) then
		call cfCloseDatabase	'DB接続解除
		call asKoushinHTML(6)
		exit function
	end if
	
	'トランザクション開始
	objConn.BeginTrans
	
	'更新時間取得
	apstrKoushinTime = cfSetDatetime()
	
	for i=0 to cint(Request("hidDataCnt"))
		if cstr(Request("hidNyukingaku" & i)) <> "0" then 
		'入金額が０以外の時登録
			xStr = "INSERT INTO C_入金F(企業CD,入金日,入金伝票番号,売掛伝票番号,売上日,店舗CD,得意先CD,入金方法,"
			xStr = xStr & "入金額,値引額,振込手数料,売掛店舗CD,ﾕｰｻﾞID,更新日付) VALUES("
			xStr = xStr & agstrKigyoCd & ",'" & Request("hidNyukinbi") & "',"
			xStr = xStr & xNDenpyo & "," & Request("hidUDenpyo" & i) & ",'"
			xStr = xStr & Request("hidUriagebi" & i) & "'," & agstrTenpoCd & ","
			xStr = xStr & Request("hidTokuisakiCd") & "," & Request("hidNyukinhouhou") & ","
			xStr = xStr & Request("hidNyukingaku" & i) & "," & Request("hidNebikigaku") & ","
			xStr = xStr & Request("hidFurikomitesuryo") & "," & Request("hidTenpoCd" & i) & ",'"
			xStr = xStr & Session("LogonID") & "','" & apstrKoushinTime & "')"
			objConn.execute xStr,aplngRecCnt
			'エラーチェック
			if err <> 0 then
				objConn.RollbackTrans
				'ｴﾗｰﾛｸﾞ
				Call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				call cfCloseDatabase	'DB接続解除
				call asKoushinHTML(1)
				exit function
			else
				'ｴﾗｰﾛｸﾞ
				Call csInsLog(0,xStr,aplngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			end if
		end if
	next
	
	objConn.CommitTrans
	call cfCloseDatabase	'DB接続解除

	afDataKoushin = true
End function
%>

<%
function afDataKoushin_Torikeshi()
'************************************************************************
'*  関数名　　: function afDataKoushin_Torikeshi() 
'*  版数　　　: 001
'*  機能概要　: データ更新(取消)
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2001/10/19 Ver 001 版数を001とする  by 志藤
'************************************************************************
dim aplngRecCnt			'更新件数

	afDataKoushin_Torikeshi = false
	
	'データ登録
	if cfConnectDatabase = false then	'DB接続
		agintError = 99
		exit function
	end if
	
	on error resume next
	
	'トランザクション開始
	objConn.BeginTrans
	
	xStr = "DELETE FROM C_入金F "
	xStr = xStr & "WHERE 企業CD = " & agstrKigyoCd & " "
	xStr = xStr & "AND 入金日 = '" & agstrNyukinbi & "' "
	xStr = xStr & "AND 入金伝票番号 = " & agstrNyukinDenpyo 
	objConn.execute xStr,aplngRecCnt
	'エラーチェック
	if err <> 0 then
		objConn.RollbackTrans
		'ｴﾗｰﾛｸﾞ
		Call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call cfCloseDatabase	'DB接続解除
		call asKoushinHTML(5)
		exit function
	else
		'ｴﾗｰﾛｸﾞ
		Call csInsLog(0,xStr,aplngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end if
	
	objConn.CommitTrans
	call cfCloseDatabase	'DB接続解除

	afDataKoushin_Torikeshi = true
End function
%>

<%
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/04 Ver 001 版数を001とする  by 志藤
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
Sub asKoushinHTML(apintErr)
'************************************************************************
'*  関数名　　: Sub asKoushinHTML() 
'*  版数　　　: 001
'*  機能概要　: 更新不可HTML文作成
'*  引数　　　: apintErr HTML選択コード
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/04 Ver 001 版数を001とする  by 志藤
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GC_STYLESHEET %>">
<script Language="JavaScript">
<!--
//検索実行後のコマンド画面の変更処理(検索データ無し)
function CommandRedrawNone()
{
	parent.fraCommand.location.href="command.asp"
	parent.fraMeisai_Top.location.href="../null.asp";
}
//検索開始
function KensakuKaishi()
{
	parent.fraList.Kensaku();
}
history.forward();	//ブラウザの戻るボタンを無効化
-->
</script>
</head>
<%
select case apintErr 
case 1
'更新失敗
%>
	<body OnLoad="CommandRedrawNone();">
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center"><td NOWRAP align="center">
	<center>
	<font color="red" ><strong>消込に失敗しました<br></strong></font>
	</center>
	</td></tr></table>
	</body>
	</html>
<%
case 2
'更新正常終了
%>
	<body OnLoad="CommandRedrawNone();">
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center"><td NOWRAP align="center">
	<center>
	<font color="red" ><strong>消込が終了しました<br></strong></font>
	</center>
	</td></tr></table>
	</body>
	</html>
<%
case 4
%>
	<body OnLoad="CommandRedrawNone();KensakuKaishi();">
	</body>
	</html>
<%
case 5
%>
	<body OnLoad="CommandRedrawNone();">
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center"><td NOWRAP align="center">
	<center>
	<font color="red" ><strong>取消に失敗しました<br></strong></font>
	</center>
	</td></tr></table>
	</body>
	</html>
<%
case 6
%>
	<body OnLoad="CommandRedrawNone();">
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center"><td NOWRAP align="center">
	<center>
	<font color="red" ><strong>他ユーザによりデータが操作されたので更新できませんでした。<br>
	もう一度やり直してください</strong></font>
	</center>
	</td></tr></table>
	</body>
	</html>
<%
case 99
'表示データ無し
%>
	<body OnLoad="CommandRedrawNone();">
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="90%" width="100%">
	<tr align="center"><td NOWRAP align="center">
	<center>
	<font color="red"><strong>検索データはありませんでした<br></strong></font>
	</center>
	</td></tr></table>
	</body>
	</html>
<%
end select
End Sub
%>