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
Dim agstrHonbuFlg			'店舗OR本部
Dim agstrShimebi			'締日
Dim agstrHyojiTbl()			'表示用配列
Dim agstrHyojiTbl2()		'表示用配列2
Dim xTemp					'Temp変数
Dim i						'カウンタ
Dim j						'カウンタ
dim agintCnt_Sumi
dim agintCnt_Mae

'メイン
call asMain
%>

<%	
Sub asMain()
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	agstrKigyoCd = Session("wk_ComCD")					'企業CD
	agstrTenpoCd = Session("wk_BrcCD")
	agstrTokuisakiCd = Request("hidTokuisakiCd")		'得意先CD
	agstrShimebi = Request("hidShimebi")				'締日
	agstrHonbuFlg = Request("hidHonbuFlg")	
	agintError = 0										'エラーコード(初期化)
	
	select case Request("hidPhase")
	case "0"
	'検索
		if cstr(right(agstrShimebi,2)) = "00" then
		'随時検索
			'表示データ取得
			if afGetData_Zuiji = false then 
				'エラー
				call asErrorHTML
				exit sub
			end if
		else
		'日付検索
			'表示データ取得
			if afGetData_Date = false then 
				'エラー
				call asErrorHTML
				exit sub
			end if
		end if
		'HTML出力
		call asMakeHTML		
	case "1","2"
	'更新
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
	end select
End sub
%>

<%
function afGetData_Zuiji()
'************************************************************************
'*  関数名　　: function afGetData_Zuiji() 
'*  版数　　　: 001
'*  機能概要　: 表示データを取得(随時検索)
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2001/10/29 Ver 001 版数を001とする  by 志藤
'************************************************************************
dim xTempTbl()

	afGetData_Zuiji = false

	agintCnt_Sumi = -1
	agintCnt_Mae = -1
	
	'締済みデータを取得
	'C_請求締Fより取得
	xStr = "SELECT M_得意先.得意先CD,M_得意先.得意先名称,C_請求締F.締日,C_請求締F.請求件数,C_請求締F.請求番号,"
	xStr = xStr & "C_請求締F.前回残高,C_請求締F.入金額,C_請求締F.売掛金額,C_請求締F.発行回数 "
	xStr = xStr & "FROM C_請求締F INNER JOIN M_得意先 ON C_請求締F.得意先CD = M_得意先.得意先CD "
	xStr = xStr & "AND C_請求締F.企業CD = M_得意先.企業CD "
	xStr = xStr & "WHERE C_請求締F.企業CD = " & agstrKigyoCd & " "
	xStr = xStr & "AND LEFT(C_請求締F.締日,7) = '" & left(agstrShimebi,7) & "' "
	xStr = xStr & "AND M_得意先.締日 = 0 "
	if agstrTokuisakiCd <> "0" then
		xStr = xStr & "AND C_請求締F.得意先CD = " & agstrTokuisakiCd & " "
	end if
	xStr = xStr & "ORDER BY C_請求締F.得意先CD"
	select case cfMkArraySearchData(xStr,xTemp,xTempTbl,true)	
	case SQL_SUCCESS
	'表示配列に移送
		agintCnt_Sumi = ubound(xTempTbl,2)
		redim agstrHyojiTbl(8,ubound(xTempTbl,2))
		for i=0 to ubound(xTempTbl,2)
			agstrHyojiTbl(0,i) = xTempTbl(0,i)		'得意先CD
			agstrHyojiTbl(1,i) = xTempTbl(1,i)		'得意先名称
			agstrHyojiTbl(2,i) = xTempTbl(2,i)		'締日
			agstrHyojiTbl(3,i) = xTempTbl(3,i)		'請求件数
			agstrHyojiTbl(4,i) = ccur(xTempTbl(7,i)) 	'請求金額
			agstrHyojiTbl(5,i) = 0		'入金額
			agstrHyojiTbl(6,i) = ccur(agstrHyojiTbl(4,i))		'請求残高
'			agstrHyojiTbl(4,i) = ccur(xTempTbl(7,i)) + ccur(xTempTbl(5,i))		'請求金額
'			agstrHyojiTbl(5,i) = xTempTbl(6,i)		'入金額
'			agstrHyojiTbl(6,i) = ccur(agstrHyojiTbl(4,i))-ccur(xTempTbl(6,i))		'請求残高
			agstrHyojiTbl(7,i) = xTempTbl(4,i)		'請求番号
			agstrHyojiTbl(8,i) = xTempTbl(8,i)		'発行回数
		next	
	case SQL_DATA_NONE
		redim agstrHyojiTbl(0,0)
	case SQL_NG
	'エラー
		agintError = 99
		exit function
	end select

	'締前データを取得
	'C_売掛Fより取得
	xStr = "SELECT C_売掛F.得意先CD,M_得意先.得意先名称,Sum(C_売掛F.売掛金額),Count(*) "
	xStr = xStr & "FROM C_売掛F INNER JOIN M_得意先 ON (C_売掛F.得意先CD = M_得意先.得意先CD) "
	xStr = xStr & "AND (C_売掛F.企業CD = M_得意先.企業CD) "
	xStr = xStr & "WHERE C_売掛F.企業CD = " & agstrKigyoCd & " "
	xStr = xStr & "AND C_売掛F.請求番号 = 0 "
	xStr = xStr & "AND M_得意先.締日 = 0 "
	if agstrTokuisakiCd <> "0" then
		xStr = xStr & "AND C_売掛F.得意先CD = " & agstrTokuisakiCd & " "
	end if
'	if agstrHonbuFlg <> "0" then
'		xStr = xStr & "AND C_売掛F.店舗CD = " & agstrTenpoCd & " "
'	end if
	xStr = xStr & "GROUP BY C_売掛F.企業CD,C_売掛F.得意先CD,M_得意先.得意先名称 "
	xStr = xStr & "ORDER BY C_売掛F.得意先CD"
	select case cfMkArraySearchData(xStr,xTemp,xTempTbl,true)	
	case SQL_SUCCESS
		
	case SQL_DATA_NONE
		if ubound(agstrHyojiTbl,1) = 0 then
		'表示データなし
			call asKoushinHTML(99)
		else
			redim agstrHyojiTbl2(0,0)
			afGetData_Zuiji = true
		end if
		exit function
	case SQL_NG
	'エラー
		agintError = 99
		exit function
	end select
	'表示配列に移送
	agintCnt_Mae = ubound(xTempTbl,2)
	redim agstrHyojiTbl2(8,ubound(xTempTbl,2))
	for i=0 to ubound(xTempTbl,2)
		agstrHyojiTbl2(0,i) = xTempTbl(0,i)		'得意先CD
		agstrHyojiTbl2(1,i) = xTempTbl(1,i)		'得意先名称
		agstrHyojiTbl2(2,i) = left(cfSetDatetime(),10)	'締日
		agstrHyojiTbl2(3,i) = xTempTbl(3,i)		'請求件数
		agstrHyojiTbl2(4,i) = xTempTbl(2,i)		'請求金額
		agstrHyojiTbl2(5,i) = 0					'入金額
		agstrHyojiTbl2(6,i) = ""				'請求残高
		agstrHyojiTbl2(7,i) = 0					'前回残高
		agstrHyojiTbl2(8,i) = 0					'締め許可
	next	
		
	'C_入金Fより取得
	xStr = "SELECT C_入金F.得意先CD,Sum(C_入金F.入金額) "
	xStr = xStr & "FROM C_入金F "
	xStr = xStr & "WHERE C_入金F.企業CD = " & agstrKigyoCd & " "
	xStr = xStr & "AND C_入金F.請求番号 = 0 "
	if agstrTokuisakiCd <> "0" then
		xStr = xStr & "AND C_入金F.得意先CD = " & agstrTokuisakiCd & " "
	end if
'	if agstrHonbuFlg <> "0" then
'		xStr = xStr & "AND C_入金F.店舗CD = " & agstrTenpoCd & " "
'	end if
	xStr = xStr & "GROUP BY C_入金F.企業CD,C_入金F.得意先CD "
	xStr = xStr & "ORDER BY C_入金F.得意先CD"
	select case cfMkArraySearchData(xStr,xTemp,xTempTbl,true)	
	case SQL_SUCCESS
		for i=0 to ubound(agstrHyojiTbl2,2)
			for j=0 to ubound(xTempTbl,2)
				if cstr(agstrHyojiTbl2(0,i)) = cstr(xTempTbl(0,j)) then
					agstrHyojiTbl2(5,i) = xTempTbl(1,j)		'入金額
				end if
			next
		next		
	case SQL_DATA_NONE
		
	case SQL_NG
	'エラー
		agintError = 99
		exit function
	end select

	if cfConnectDatabase = false then	'DB接続
		agintError = 99
		exit function
	end if
	
	for i=0 to ubound(agstrHyojiTbl2,2)
		'C_請求締Fより取得
		xStr = "SELECT 前回残高-入金額+売掛金額 "
		xStr = xStr & "FROM C_請求締F "
		xStr = xStr & "WHERE 企業CD = " & agstrKigyoCd & " "
		xStr = xStr & "AND 得意先CD = " & agstrHyojiTbl2(0,i) & " "
		xStr = xStr & "ORDER BY 締日 DESC,請求番号 DESC"
		select case cfMkArraySearchData(xStr,xTemp,xTempTbl,false)	
		case SQL_SUCCESS
			agstrHyojiTbl2(4,i) = ccur(agstrHyojiTbl2(4,i)) + ccur(xTempTbl(0,0))		'請求金額
			agstrHyojiTbl2(6,i) = ccur(agstrHyojiTbl2(4,i)) - ccur(agstrHyojiTbl2(5,i))	'請求残高
			agstrHyojiTbl2(7,i) = xTempTbl(0,0)											'前回残高
		case SQL_DATA_NONE
			agstrHyojiTbl2(6,i) = ccur(agstrHyojiTbl2(4,i)) - ccur(agstrHyojiTbl2(5,i))	'請求残高
			agstrHyojiTbl2(7,i) = 0														'前回残高
		case SQL_NG
		'エラー
			agintError = 99
			exit function
		end select
	next
	call cfCloseDatabase	'DB接続解除
	
	afGetData_Zuiji = true
End function
%>

<%
function afGetData_Date()
'************************************************************************
'*  関数名　　: function afGetData_Date() 
'*  版数　　　: 001
'*  機能概要　: 表示データを取得(日付検索)
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2001/10/29 Ver 001 版数を001とする  by 志藤
'************************************************************************
dim xTempTbl()
dim xTokuisakiTbl()
dim xShimebiFrom
dim xShimebiTo

	afGetData_Date = false
	
	if right(agstrShimebi,2) = "99" then
		xShimebiTo = cfGetLastDate(agstrShimebi)	'実際の締日
	else
		xShimebiTo = agstrShimebi					'実際の締日
	end if
	xShimebiFrom =dateadd("m",-1,cdate(xShimebiTo))		'締日-1ヶ月
	
	if cfConnectDatabase = false then	'DB接続
		agintError = 99
		exit function
	end if
	
	'対象得意先を取得
	if agstrTokuisakiCd <> "0" then
	'得意先指定
		xStr = "SELECT 得意先CD,得意先名称 "
		xStr = xStr & "FROM M_得意先 "
		xStr = xStr & "WHERE 企業CD = " & agstrKigyoCd & " "
		xStr = xStr & "AND 締日 = " & right(agstrShimebi,2) & " "
		xStr = xStr & "AND 得意先CD = " & agstrTokuisakiCd & " "
	else
		xStr = "SELECT 得意先CD,得意先名称 "
		xStr = xStr & "FROM M_得意先 "
		xStr = xStr & "WHERE 企業CD = " & agstrKigyoCd & " "
		xStr = xStr & "AND 締日 = " & right(agstrShimebi,2) & " "
		xStr = xStr & "ORDER BY 得意先CD"
	end if
	select case cfMkArraySearchData(xStr,xTemp,xTokuisakiTbl,false)	
	case SQL_SUCCESS
			
	case SQL_DATA_NONE
		call cfCloseDatabase	'DB接続解除
		call asKoushinHTML(99)
		exit function
	case SQL_NG
	'エラー
		call cfCloseDatabase	'DB接続解除
		agintError = 99
		exit function
	end select
	
	agintCnt_Sumi = -1
	agintCnt_Mae = -1
	for i=0 to ubound(xTokuisakiTbl,2)
		'締済みデータを取得
		'C_請求締Fより取得
		xStr = "SELECT 請求件数,請求番号,前回残高,入金額,売掛金額,発行回数 "
		xStr = xStr & "FROM C_請求締F "
		xStr = xStr & "WHERE 企業CD = " & agstrKigyoCd & " "
		xStr = xStr & "AND 締日 = '" & agstrShimebi & "' "
		xStr = xStr & "AND 得意先CD = " & xTokuisakiTbl(0,i) & " "
		select case cfMkArraySearchData(xStr,xTemp,xTempTbl,false)	
		case SQL_SUCCESS
		'表示配列に移送
			agintCnt_Sumi = agintCnt_Sumi + 1
			redim preserve agstrHyojiTbl(8,agintCnt_Sumi)
			agstrHyojiTbl(0,agintCnt_Sumi) = xTokuisakiTbl(0,i)		'得意先CD
			agstrHyojiTbl(1,agintCnt_Sumi) = xTokuisakiTbl(1,i)		'得意先名称
			agstrHyojiTbl(2,agintCnt_Sumi) = agstrShimebi			'締日
			agstrHyojiTbl(3,agintCnt_Sumi) = xTempTbl(0,0)			'請求件数
			agstrHyojiTbl(4,agintCnt_Sumi) = ccur(xTempTbl(4,0)) + ccur(xTempTbl(2,0))			'請求金額
			agstrHyojiTbl(5,agintCnt_Sumi) = xTempTbl(3,0)			'入金額
			agstrHyojiTbl(6,agintCnt_Sumi) = ccur(agstrHyojiTbl(4,agintCnt_Sumi))-ccur(xTempTbl(3,0))		'請求残高
			agstrHyojiTbl(7,agintCnt_Sumi) = xTempTbl(1,0)			'請求番号
			agstrHyojiTbl(8,agintCnt_Sumi) = xTempTbl(5,0)			'発行回数	
		case SQL_DATA_NONE
		'締前データを取得
		'C_売掛Fより取得
			xStr = "SELECT Sum(売掛金額),Count(*) "
			xStr = xStr & "FROM C_売掛F "
			xStr = xStr & "WHERE 企業CD = " & agstrKigyoCd & " "
			xStr = xStr & "AND 得意先CD = " & xTokuisakiTbl(0,i) & " "
'			if agstrHonbuFlg <> "0" then
'				xStr = xStr & "AND 店舗CD = " & agstrTenpoCd & " "
'			end if
			xStr = xStr & "AND 請求番号 = 0 "
			xStr = xStr & "AND 売上日 >= '" & dateadd("d",1,xShimebiFrom) & "' "
			xStr = xStr & "AND 売上日 <= '" & xShimebiTo & "' "
			xStr = xStr & "GROUP BY 企業CD,得意先CD"
			select case cfMkArraySearchData(xStr,xTemp,xTempTbl,false)	
			case SQL_SUCCESS
				agintCnt_Mae = agintCnt_Mae + 1
				redim preserve agstrHyojiTbl2(8,agintCnt_Mae)
				agstrHyojiTbl2(0,agintCnt_Mae) = xTokuisakiTbl(0,i)			'得意先CD
				agstrHyojiTbl2(1,agintCnt_Mae) = xTokuisakiTbl(1,i)			'得意先名称
				agstrHyojiTbl2(2,agintCnt_Mae) = agstrShimebi				'締日
				agstrHyojiTbl2(3,agintCnt_Mae) = xTempTbl(1,0)				'請求件数
				agstrHyojiTbl2(4,agintCnt_Mae) = xTempTbl(0,0)				'請求金額
				agstrHyojiTbl2(5,agintCnt_Mae) = 0							'入金額
				agstrHyojiTbl2(6,agintCnt_Mae) = 0							'請求残高
				agstrHyojiTbl2(7,agintCnt_Mae) = 0							'前回残高
				agstrHyojiTbl2(8,agintCnt_Mae) = 0							'締め許可
				'C_入金Fより取得
				xStr = "SELECT Sum(入金額) "
				xStr = xStr & "FROM C_入金F "
				xStr = xStr & "WHERE 企業CD = " & agstrKigyoCd & " "
				xStr = xStr & "AND 請求番号 = 0 "
				xStr = xStr & "AND 得意先CD = " & xTokuisakiTbl(0,i) & " "
'				if agstrHonbuFlg <> "0" then
'					xStr = xStr & "AND 店舗CD = " & agstrTenpoCd & " "
'				end if
				xStr = xStr & "AND 入金日 >= '" & dateadd("d",1,xShimebiFrom) & "' "
				xStr = xStr & "AND 入金日 <= '" & xShimebiTo & "' "
				xStr = xStr & "GROUP BY 企業CD,得意先CD "
				select case cfMkArraySearchData(xStr,xTemp,xTempTbl,false)	
				case SQL_SUCCESS
					agstrHyojiTbl2(5,agintCnt_Mae) = xTempTbl(0,0)			'入金額
				case SQL_DATA_NONE
					agstrHyojiTbl2(5,agintCnt_Mae) = 0						'入金額
				case SQL_NG
				'エラー
					call cfCloseDatabase	'DB接続解除
					agintError = 99
					exit function
				end select
				
				'C_請求締Fより取得
				xStr = "SELECT 前回残高-入金額+売掛金額 "
				xStr = xStr & "FROM C_請求締F "
				xStr = xStr & "WHERE 企業CD = " & agstrKigyoCd & " "
				xStr = xStr & "AND 得意先CD = " & xTokuisakiTbl(0,i) & " "
				xStr = xStr & "AND 締日 = '" & xShimebiFrom & "' "
				select case cfMkArraySearchData(xStr,xTemp,xTempTbl,false)	
				case SQL_SUCCESS
					agstrHyojiTbl2(4,agintCnt_Mae) = ccur(agstrHyojiTbl2(4,agintCnt_Mae)) + ccur(xTempTbl(0,0))		'請求金額
					agstrHyojiTbl2(6,agintCnt_Mae) = ccur(agstrHyojiTbl2(4,agintCnt_Mae)) - ccur(agstrHyojiTbl2(5,agintCnt_Mae))	'請求残高
					agstrHyojiTbl2(7,agintCnt_Mae) = xTempTbl(0,0)											'前回残高
				case SQL_DATA_NONE
					agstrHyojiTbl2(6,agintCnt_Mae) = ccur(agstrHyojiTbl2(4,agintCnt_Mae)) - ccur(agstrHyojiTbl2(5,agintCnt_Mae))	'請求残高
				case SQL_NG
				'エラー
					call cfCloseDatabase	'DB接続解除
					agintError = 99
					exit function
				end select		
				
				'C_売掛Fから検索範囲より過去の締前データをチェック
				xStr = "SELECT 企業CD "
				xStr = xStr & "FROM C_売掛F "
				xStr = xStr & "WHERE 企業CD = " & agstrKigyoCd & " "
				xStr = xStr & "AND 得意先CD = " & xTokuisakiTbl(0,i) & " "
'				if agstrHonbuFlg <> "0" then
'					xStr = xStr & "AND 店舗CD = " & agstrTenpoCd & " "
'				end if
				xStr = xStr & "AND 請求番号 = 0 "
				xStr = xStr & "AND 売上日 < '" & dateadd("d",1,xShimebiFrom) & "' "
				select case cfMkArraySearchData(xStr,xTemp,xTempTbl,false)	
				case SQL_SUCCESS
				'締め禁止
					agstrHyojiTbl2(8,agintCnt_Mae) = 1		'締め許可
				case SQL_DATA_NONE	
				case SQL_NG
				'エラー
					call cfCloseDatabase	'DB接続解除
					agintError = 99
					exit function
				end select			
			case SQL_DATA_NONE
				
			case SQL_NG
			'エラー
				call cfCloseDatabase	'DB接続解除
				agintError = 99
				exit function
			end select
		case SQL_NG
		'エラー
			agintError = 99
			exit function
		end select
	next
	call cfCloseDatabase	'DB接続解除
	
	if agintCnt_Sumi = -1 and agintCnt_Mae = -1 then
		call asKoushinHTML(99)
		exit function
	end if
	afGetData_Date = true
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

//検索実行後のコマンド画面の変更処理(検索データ有り)
function CommandRedrawKoushinOK()
{
	parent.fraCommand.location.href="command.asp?hidCommandPhase=1";
}
function Koushin(){
var i;
var chkFlg=false;
	for (i=0; i<=<%=agintCnt_Mae%>; i++){
		if (window.frmKoushin.elements['chkShime' + i]){
			if (frmKoushin.elements['chkShime' + i].checked==true){
				frmKoushin.elements['hidKoushin' + i].value = 1;
				chkFlg=true;
			}else{
				frmKoushin.elements['hidKoushin' + i].value = 0;}
		}
	}
	if (chkFlg==false ){
		alert("締め対象が選択されていません");return false;}
	if (confirm("更新しますか？")==false){return false;}
	frmKoushin.submit();
}
function Hakko(){
var i;
var chkFlg=false;
	
	for (i=0; i<=<%=agintCnt_Sumi%>; i++){
		if (window.frmKoushin.elements['chkHakko' + i]){
			if (frmKoushin.elements['chkHakko' + i].disabled==false){
				if (frmKoushin.elements['chkHakko' + i].checked==true){
					frmKoushin.elements['hidHakko' + i].value = 1;
					chkFlg=true;
				}else{
					frmKoushin.elements['hidHakko' + i].value = 0;}
			}
			if (frmKoushin.elements['chkSaihakko' + i].disabled==false){
				if (frmKoushin.elements['chkSaihakko' + i].checked==true){
					frmKoushin.elements['hidHakko' + i].value = 1;
					chkFlg=true;
				}else{
					frmKoushin.elements['hidHakko' + i].value = 0;}
			}
		}
	}
	frmKoushin.hidHikae.value = parent.fraList.frmKensaku.hidHikae.value;
	if (chkFlg==false ){
		alert("発行対象が選択されていません");return false;}
	parent.fraCommand.location.href="command.asp"
	frmKoushin.action = "crw.asp?hidPage=0&hidDate=3&hidTime=0"
	frmKoushin.submit();
}
-->
</script>
</head>
<body OnLoad="CommandRedrawKoushinOK();">
<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai"><!--データ更新フォーム-->
<table  HEIGHT="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0"><tr><td NOWRAP align="center" valign="top">

<table BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = GC_TABLE_BORDERCOLOR %>" 
bordercolordark="<% = GC_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GC_TABLE_BORDERCOLORLIGHT %>">
<tr bgcolor="<% = GC_TABLE_TITLE %>" height="22px" align="center">
	<td width="200px" nowrap>
	<font color="white">得意先名</font></td>
	<td width="85px" nowrap>
	<font color="white">締日</font></td>
	<td width="60px" nowrap>
	<font color="white">請求件数</font></td>
	<td width="85px" nowrap>
	<font color="white">請求金額</font></td>
	<td width="85px" nowrap>
	<font color="white">入金額</font></td>
	<td width="85px" nowrap>
	<font color="white">請求残高</font></td>
	<td width="45px" nowrap>
	<font color="white">締め</font></td>
	<td width="45px" nowrap>
	<font color="white">発行</font></td>
	<td width="45px" nowrap>
	<font color="white">再発行</font></td>
</tr><%
if agintCnt_Sumi <> -1 then
'締済みデータ表示
	for i=0 to ubound(agstrHyojiTbl,2)%>
		<tr><td bgcolor="<% = GC_TABLE_FIELD %>">
		<%=agstrHyojiTbl(1,i)%></td>
		<td bgcolor="<% = GC_TABLE_FIELD %>" align="center">
		<%if right(agstrHyojiTbl(2,i),2)="99" then%>
			<%= cfGetLastDate(agstrHyojiTbl(2,i))%></td>
		<%else%>
			<%= agstrHyojiTbl(2,i)%></td>
		<%end if%>
		<td bgcolor="<% = GC_TABLE_FIELD %>" align="right">
		<%=agstrHyojiTbl(3,i)%></td>
		<td bgcolor="<% = GC_TABLE_FIELD %>" align="right">
		<%=afChgKingaku(agstrHyojiTbl(4,i))%></td>
		<td bgcolor="<% = GC_TABLE_FIELD %>" align="right">
		<%=afChgKingaku(agstrHyojiTbl(5,i))%></td>
		<td bgcolor="<% = GC_TABLE_FIELD %>" align="right">
		<%=afChgKingaku(agstrHyojiTbl(6,i))%></td>
		<td bgcolor="<% = GC_TABLE_FIELD %>" align="center">
		<INPUT type="checkbox" name="chkShime_dum<%=i%>" checked disabled></td>
		<td bgcolor="<% = GC_TABLE_FIELD %>" align="center"><%
		if cstr(agstrHyojiTbl(8,i)) = "0" then%>
			<INPUT type="checkbox" name="chkHakko<%=i%>"></td>
			<td bgcolor="<% = GC_TABLE_FIELD %>" align="center">
			<INPUT type="checkbox" name="chkSaihakko<%=i%>" disabled></td></tr><%
		else%>
			<INPUT type="checkbox" name="chkHakko<%=i%>" checked disabled></td>
			<td bgcolor="<% = GC_TABLE_FIELD %>" align="center">
			<INPUT type="checkbox" name="chkSaihakko<%=i%>"></td></tr><%
		end if
	next
end if
if agintCnt_Mae <> -1 then
'締前データ表示
	for i=0 to ubound(agstrHyojiTbl2,2)%>
		<tr><td bgcolor="<% = GC_TABLE_FIELD %>">
		<%=agstrHyojiTbl2(1,i)%></td>
		<td bgcolor="<% = GC_TABLE_FIELD %>" align="center">
		<%if right(agstrHyojiTbl2(2,i),2)="99" then%>
			<%= cfGetLastDate(agstrHyojiTbl2(2,i))%></td>
		<%else%>
			<%=agstrHyojiTbl2(2,i)%></td>
		<%end if%>
		<td bgcolor="<% = GC_TABLE_FIELD %>" align="right">
		<%=agstrHyojiTbl2(3,i)%></td>
		<td bgcolor="<% = GC_TABLE_FIELD %>" align="right">
		<%=afChgKingaku(agstrHyojiTbl2(4,i))%></td>
		<td bgcolor="<% = GC_TABLE_FIELD %>" align="right">
		<%=afChgKingaku(agstrHyojiTbl2(5,i))%></td>
		<td bgcolor="<% = GC_TABLE_FIELD %>" align="right">
		<%=afChgKingaku(agstrHyojiTbl2(6,i))%></td>
		<td bgcolor="<% = GC_TABLE_FIELD %>" align="center">
		<%if cstr(agstrHyojiTbl2(8,i)) = "1" then%>
			<INPUT type="checkbox" name="chkShime<%=i%>" disabled></td>
		<%else%>
			<INPUT type="checkbox" name="chkShime<%=i%>"></td>
		<%end if%>
		<td bgcolor="<% = GC_TABLE_FIELD %>" align="center">
		<INPUT type="checkbox" name="chkHakko_dum<%=i%>" disabled></td>
		<td bgcolor="<% = GC_TABLE_FIELD %>" align="center" disabled>
		<INPUT type="checkbox" name="chkSaihakko_dum<%=i%>"></td></tr><%
	next
end if%>
</table>
</td></tr></table><%
if cstr(right(agstrShimebi,2)) = "00" then%>
	<input type="hidden" name="hidPhase" value="1">
<%else%>
	<input type="hidden" name="hidPhase" value="2">
<%end if%>
	<input type="hidden" name="hidHikae" value="<%=Request("hidHikae")%>">
	<input type="hidden" name="hidHonbuFlg" value="<%=agstrHonbuFlg%>">
	<input type="hidden" name="hidShimebi" value="<%=agstrShimebi%>">
	<input type="hidden" name="hidKensaku" value="<%=Request("hidPhase")%>"><%
'締済みデータ
if agintCnt_Sumi <> -1 then%>
	<input type="hidden" name="hidDataCnt_Zumi" value="<% = ubound(agstrHyojiTbl,2) %>"><%
	for i=0 to ubound(agstrHyojiTbl,2)%>
		<input type="hidden" name="hidTokuisaki_Zumi<%=i%>" value="<% = agstrHyojiTbl(0,i) %>">
		<input type="hidden" name="hidSeikyuBango_Zumi<%=i%>" value="<% = agstrHyojiTbl(7,i) %>">
		<input type="hidden" name="hidShimebi_Zumi<%=i%>" value="<% = agstrHyojiTbl(2,i) %>">
		<input type="hidden" name="hidHakkoKaisu<%=i%>" value="<% = agstrHyojiTbl(8,i) %>">
		<input type="hidden" name="hidHakko<%=i%>"><%
	next
else%>
	<input type="hidden" name="hidDataCnt_Zumi" value="-1"><%
end if
'締前データ
if agintCnt_Mae <> -1 then%>
	<input type="hidden" name="hidDataCnt" value="<% = ubound(agstrHyojiTbl2,2) %>"><%
	for i=0 to ubound(agstrHyojiTbl2,2)%>
		<input type="hidden" name="hidTokuisakiCd<%=i%>" value="<% = agstrHyojiTbl2(0,i) %>">
		<input type="hidden" name="hidShimebi<%=i%>" value="<% = agstrHyojiTbl2(2,i) %>">
		<input type="hidden" name="hidZandaka<%=i%>" value="<% = agstrHyojiTbl2(7,i) %>">
		<input type="hidden" name="hidNyukingaku<%=i%>" value="<% = agstrHyojiTbl2(5,i) %>">
		<input type="hidden" name="hidUrikakekin<%=i%>" value="<% = ccur(agstrHyojiTbl2(4,i)) - ccur(agstrHyojiTbl2(7,i))%>">
		<input type="hidden" name="hidKensu<%=i%>" value="<% = agstrHyojiTbl2(3,i) %>">
		<input type="hidden" name="hidKoushin<%=i%>"><%
	next
else%>
	<input type="hidden" name="hidDataCnt" value="-1"><%
end if%>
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
'*  機能概要　: データ更新
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2001/10/19 Ver 001 版数を001とする  by 志藤
'************************************************************************
dim aplngRecCnt			'更新件数
dim apstrKoushinTime	'更新時間
dim xTempTbl()
dim xSBango				'請求番号
dim xShimebiFrom
dim xShimebiTo
dim xPhase

	afDataKoushin = false
	
	xPhase = Request("hidPhase")		'1=随時検索,2=日付検索
	
	if xPhase = "2" then
		if right(agstrShimebi,2) = "99" then
			xShimebiTo = cfGetLastDate(agstrShimebi)	'実際の締日
		else
			xShimebiTo = agstrShimebi					'実際の締日
		end if
		xShimebiFrom = dateadd("m",-1,cdate(xShimebiTo))		'締日-1ヶ月
		xShimebiFrom = dateadd("d",1,cdate(xShimebiFrom))			'締日-1ヶ月+1日
	end if
	
	'データ登録
	if cfConnectDatabase = false then	'DB接続
		agintError = 99
		exit function
	end if
	
	on error resume next
	
	'トランザクション開始
	objConn.BeginTrans
	
	'更新時間取得
	apstrKoushinTime = cfSetDatetime()
	
	'請求番号取得
	xStr = "SELECT Max(請求番号) FROM C_請求締F "
	xStr = xStr & "WHERE 企業CD = " & agstrKigyoCd 
	select case cfMkArraySearchData(xStr,xTemp,xTempTbl,false)	
	case SQL_SUCCESS
		if Isnull(xTempTbl(0,0)) = false then
			xSBango = xTempTbl(0,0)
		else
			xSBango = 0	
			err.clear
		end if
		err.clear
	case SQL_DATA_NONE
		xSBango = 0	
	case SQL_NG
	'エラー
		agintError = 99
		exit function
	end select
	for i=0 to cint(Request("hidDataCnt"))
		if Request("hidKoushin" & i) = "1" then
			xSBango = ccur(xSBango) + 1	'請求番号をひとつ進める
			'C_請求締Fの登録
			xStr = "INSERT INTO C_請求締F(企業CD,請求番号,得意先CD,締日,前回残高,入金額,"
			xStr = xStr & "売掛金額,発行回数,請求件数,ﾕｰｻﾞID,更新日付) VALUES("
			xStr = xStr & agstrKigyoCd & "," & xSBango & ","
			xStr = xStr & Request("hidTokuisakiCd" & i) & ",'" & Request("hidShimebi" & i) & "',"
			xStr = xStr & Request("hidZandaka" & i) & "," & Request("hidNyukingaku" & i) & ","
			xStr = xStr & Request("hidUrikakekin" & i) & ",0,"
			xStr = xStr & Request("hidKensu" & i) & ",'"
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
			
			'C_売掛Fの更新
			xStr = "UPDATE C_売掛F SET "
			xStr = xStr & "請求番号 = " & xSBango & ", "
			xStr = xStr & "ﾕｰｻﾞID = '" & Session("LogonID") & "', "
			xStr = xStr & "更新日付 = '" & apstrKoushinTime & "' "
			xStr = xStr & "WHERE 企業CD = " & agstrKigyoCd & " "
			xStr = xStr & "AND 得意先CD = " & Request("hidTokuisakiCd" & i) & " "
'			if agstrHonbuFlg <> "0" then
'				xStr = xStr & "AND 店舗CD = " & agstrTenpoCd & " "
'			end if
			xStr = xStr & "AND 請求番号 = 0 "
			if xPhase = "2" then
			'日付検索
				xStr = xStr & "AND 売上日 >= '" & xShimebiFrom & "' "
				xStr = xStr & "AND 売上日 <= '" & xShimebiTo & "' "
			end if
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
		
			'C_入金Fの更新
			xStr = "UPDATE C_入金F SET "
			xStr = xStr & "請求番号 = " & xSBango & ", "
			xStr = xStr & "ﾕｰｻﾞID = '" & Session("LogonID") & "', "
			xStr = xStr & "更新日付 = '" & apstrKoushinTime & "' "
			xStr = xStr & "WHERE 企業CD = " & agstrKigyoCd & " "
			xStr = xStr & "AND 得意先CD = " & Request("hidTokuisakiCd" & i) & " "
'			if agstrHonbuFlg <> "0" then
'				xStr = xStr & "AND 店舗CD = " & agstrTenpoCd & " "
'			end if
			xStr = xStr & "AND 請求番号 = 0 "
			if xPhase = "2" then
			'日付検索
				xStr = xStr & "AND 入金日 >= '" & xShimebiFrom & "' "
				xStr = xStr & "AND 入金日 <= '" & xShimebiTo & "' "
			end if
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
	<font color="red" ><strong>更新に失敗しました<br></strong></font>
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
	<font color="red" ><strong>更新が終了しました<br></strong></font>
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