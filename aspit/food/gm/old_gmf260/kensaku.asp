<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : kensaku.asp
'*  版数　　　　　: 002
'*  機能概要　　　: 検索画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/01/17 Ver 001 版数を001とする  by 大谷
'*				 : 2001/04/17 Ver 002 METAﾀｸﾞの位置変更　by 林田
'*  更新履歴　	 : 2001/11/16 Ver 002 仕入先起動対応＆検索条件変更  by 宮城
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();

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
	//システム日付以降はエラー
	if (afNengetuChk()){return true;}else{return false;};
	<%csChkDate "parent.fraKensaku.frmKensaku.Taisyo_Year","parent.fraKensaku.frmKensaku.Taisyo_Month","parent.fraKensaku.frmKensaku.Taisyo_Day"%>	 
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
-->


</script>

</head>

<%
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

	call asMain()

	call csOpenSiireSubWin()
	call csOpenTenpoSubWin()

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
'*  更新履歴　: 2000/12/01 Ver 001 版数を001とする  by 大谷
'*  更新履歴　: 2001/11/16 Ver 002 仕入先起動対応＆検索条件追加変更  by 宮城
'************************************************************************

	'セッションチェック
	if not cfSessionChk then exit sub
	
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
	end if
	
	'検索条件の発注データ取得
	if Not (afGetHacchu()) then
		call asErrorHTML
		exit sub
	end if
	
	'検索条件の大分類データ取得
	if Not (afGetDaibunrui()) then
		call asErrorHTML
		exit sub
	end if
	'☆☆☆☆☆☆☆☆☆☆☆  共通部分 END  ☆☆☆☆☆☆☆☆☆☆☆☆
	
	if  Session("wk_ComType") = 2 then '★★★★★★★★★★★★★★★★★★★   仕入先起動↓ ★★★ 
		agintKidouFlg = 1			'仕入先起動
		
		'企業仕入先マスタより企業データ取得
		if Not (afGetKigyo()) then
			call asErrorHTML
			exit sub
		end if
		
		'検索条件の店舗データ取得
		if Not (afGetTenpo()) then
			call asErrorHTML
			exit sub
		end if
		
		'-----店舗第１階層
		call csMoveArray(agstrKigyoDataTbl,cgintFirst)						'配列セット(企業)
		'-------------店舗第２階層
		cgstrSecondValueNm	= "valTenpo"									'名称リストボックスVALUE JAVA格納配列名
		cgstrSecondTextNm	= "txtTenpo"									'名称リストボックスTEXT JAVA格納配列名
		cgstrSecondCountNm	= "cntTenpo"									'名称リスト店舗毎カウント JAVA格納配列名
		call csMoveArray(agstrTenpoDataTbl,cgintSecond)						'配列セット(店舗)
		call csMakeSecondArray(agblnResultFlg_M,agintKigyoDataCnt,0,0,1,2)	'Java配列セット
		call csResetSel
		'----------------------店舗第３階層	
		cgstrThirdValueNm	= "valTenpoHacchu"								'発注分類リストボックスVALUE JAVA格納配列名
		cgstrThirdTextNm	= "txtTenpoHacchu"								'発注分類リストボックスTEXT JAVA格納配列名
		cgstrThirdCountNm	= "cntTenpoHacchu"								'発注分類リスト店舗毎カウント JAVA格納配列名
		call csMoveArray(agstrHacchuDataTbl,cgintThird)						'配列セット(店舗発注分類)
		call csMakeThirdArray(agblnResultFlg_H,agintKigyoDataCnt,0,0,1,0,1,2,3)	'Java配列セット
		call csResetSel
						
		'-----業態第１階層
		call csMoveArray(agstrKigyoDataTbl,cgintFirst)						'配列セット(企業)
		'-------------業態第２階層
		cgstrSecondValueNm	= "valGyotai"									'名称リストボックスVALUE JAVA格納配列名
		cgstrSecondTextNm	= "txtGyotai"									'名称リストボックスTEXT JAVA格納配列名
		cgstrSecondCountNm	= "cntGyotai"									'名称リスト店舗毎カウント JAVA格納配列名
		call csMoveArray(agstrGyotaiDataTbl,cgintSecond)					'配列セット(業態)
		call csMakeSecondArray(agblnResultFlg_GM,agintKigyoDataCnt,0,0,1,2)	'Java配列セット
		call csResetSel
		'----------------------業態第３階層	
		cgstrThirdValueNm	= "valGyotaiHacchu"								'発注分類リストボックスVALUE JAVA格納配列名
		cgstrThirdTextNm	= "txtGyotaiHacchu"								'発注分類リストボックスTEXT JAVA格納配列名
		cgstrThirdCountNm	= "cntGyotaiHacchu"								'発注分類リスト店舗毎カウント JAVA格納配列名
		call csMoveArray(agstrGyotaiHacchuDataTbl,cgintThird)				'配列セット(業態発注分類)
		call csMakeThirdArray(agblnResultFlg_GH,agintKigyoDataCnt,0,0,1,0,1,2,3)	'Java配列セット
		call csResetSel
		
		
			'-----店舗第１階層
		call csMoveArray(agstrKigyoDataTbl,cgintFirst)						'配列セット(大分類)
		'-------------店舗第２階層
		cgstrSecondValueNm	= "valBunrui"									'大分類リストボックスVALUE JAVA格納配列名
		cgstrSecondTextNm	= "txtBunrui"									'大分類リストボックスTEXT JAVA格納配列名
		cgstrSecondCountNm	= "cntBunrui"									'大分類リスト店舗毎カウント JAVA格納配列名
		call csMoveArray(agstrDaibunruiDataTbl,cgintSecond)						'配列セット(大分類)
		call csMakeSecondArray(agblnResultFlg_D,agintDaibunruiDataCnt,0,0,1,2)	'Java配列セット
		call csResetSel
		
		'関数呼出
		call csChgSecondListValue()
		call csChgThirdListValue()
		
		'HTML文作成
		call asGyosyaMakeHTML()
	else	'★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★    企業起動↓  ★★★ 
		agintKidouFlg = 0			'企業起動
		
		
		'検索条件の企業仕入先データ取得
		if Not (afGetKigyouShiire()) then
			call asErrorHTML
			exit sub
		end if
		'検索条件の仕入先データ取得
		if Not (afGetShiire()) then
			call asErrorHTML
			exit sub
		end if
		
		'本部起動時のみ３階層コンボ作成
		if (agintTenpoKbn = "1") then
			'検索条件の店舗データ取得
			if Not (afGetTenpo()) then
				call asErrorHTML
				exit sub
			end if
			
			REDIM PRESERVE agstrTopTbl(0,1)
			agstrTopTbl(0,0) = 0	'業態選択時
			agstrTopTbl(0,1) = 1	'店舗選択時
			
			'-----第１階層
			call csMoveArray(agstrTopTbl,cgintFirst)							'配列セット(業態or店舗)
			'-------------第２階層
			cgstrSecondValueNm	= "valMeisyo"									'名称リストボックスVALUE JAVA格納配列名
			cgstrSecondTextNm	= "txtMeisyo"									'名称リストボックスTEXT JAVA格納配列名
			cgstrSecondCountNm	= "cntMeisyo"									'名称リスト店舗毎カウント JAVA格納配列名
			call csMoveArray(agstrTenpoDataTbl,cgintSecond)						'配列セット(名称)
			call csMakeSecondArray(agblnResultFlg_M,2,0,0,1,2)					'Java配列セット
			call csResetSel
			'----------------------第３階層	
			cgstrThirdValueNm	= "valHacchu"									'発注分類リストボックスVALUE JAVA格納配列名
			cgstrThirdTextNm	= "txtHacchu"									'発注分類リストボックスTEXT JAVA格納配列名
			cgstrThirdCountNm	= "cntHacchu"									'発注分類リスト店舗毎カウント JAVA格納配列名
			call csMoveArray(agstrHacchuDataTbl,cgintThird)						'配列セット(発注分類)
			call csMakeThirdArray(agblnResultFlg_H,2,0,0,1,0,1,2,3)				'Java配列セット
			call csResetSel
					
			cgstrThirdValueNm	= "valShiiresaki"								'店舗仕入先リストボックスVALUE JAVA格納配列名
			cgstrThirdTextNm	= "txtShiiresaki"								'店舗仕入先リストボックスTEXT JAVA格納配列名
			cgstrThirdCountNm	= "cntShiiresaki"								'店舗仕入先リスト店舗毎カウント JAVA格納配列名		
			call csMoveArray(agstrShiireDataTbl,cgintThird)						'配列セット(店舗仕入先)
			call csMakeThirdArray(agblnResultFlg_S,2,0,0,1,0,1,2,3)				'Java配列セット
			call csResetSel
				
			'関数呼出
			call csChgSecondListValue()
			call csChgThirdListValue()
						
		end if
		'HTML作成
		call asMakeHTML
	
	end if	''★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★   END  ★★★ 

End Sub
%>

<%
function afGetTenpoKbn()
'************************************************************************
'*  関数名　　: function afGetTenpoKbn() 
'*  版数　　　: 001
'*  機能概要　: 引継ぎ情報の店舗区分取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/17 Ver 001 版数を001とする  by 大谷
'************************************************************************

	afGetTenpoKbn = false
	
	'店舗マスタからデータ取得
	agstrSql = "SELECT M_店舗.店舗区分 " _
			 & "FROM M_店舗 " _
			 & "WHERE M_店舗.企業CD = " & aglngKigyoCd & " " _
			 & "AND	  M_店舗.店舗CD = " & aglngTenpoCd & ""
			 
	select case cfGetSearchData(agstrSql,agintTenpoKbn,True)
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
	
End function
%>
<%
function afGetTenpo()
'************************************************************************
'*  関数名　　: function afGetTenpo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗データ&業態データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/04/23 Ver 001 版数を001とする  by 大谷
'*  更新履歴　: 2001/11/17 Ver 002 仕入先起動時対応版,業態も一緒に取得  by 宮城
'************************************************************************
Dim apstrSql

	afGetTenpo= false
	if (agintKidouFlg = "1") then
		'仕入先---店舗用
		agstrSql = "SELECT M_店舗.企業CD,M_店舗.店舗CD,M_店舗.店舗名称 " & _			
				   "FROM M_企業仕入先 " & _
				   "inner JOIN  M_店舗 ON  M_企業仕入先.企業CD = M_店舗.企業CD " & _
				   "WHERE M_企業仕入先.仕入先CD = " & aglngKigyoCd
		'仕入先---業態用
		apstrSql = "SELECT M_業態.企業CD,M_業態.業態CD,M_業態.業態名称 " & _			
				   "FROM M_企業仕入先 " & _
				   "inner JOIN  M_業態 ON  M_企業仕入先.企業CD = M_業態.企業CD " & _
				   "WHERE M_企業仕入先.仕入先CD = " & aglngKigyoCd
		agblnResultFlg_GM = cfMkArraySearchData(apstrSql,agintGyotaiDataCnt,agstrGyotaiDataTbl,True)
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
		agstrSql = "SELECT 0 AS 条件,M_店舗.店舗CD as CD,M_店舗.店舗名称,0 " _
				 & "FROM M_店舗 " _
				 & "WHERE M_店舗.企業CD = " & aglngKigyoCd & " " _
		         & "UNION " _
				 & "SELECT 1 AS 条件,業態CD as CD,業態名称,0 " _
				 & "FROM M_業態 " _
				 & "WHERE 企業CD = " & aglngKigyoCd & " " _
				 & "ORDER BY 条件,CD"
	end if

	agblnResultFlg_M = cfMkArraySearchData(agstrSql,agintTenpoDataCnt,agstrTenpoDataTbl,True)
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
function afGetHacchu()
'************************************************************************
'*  関数名　　: function afGetTenpo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗発注分類データ&業態発注分類データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/17 Ver 001 版数を001とする  by 大谷
'*  更新履歴　: 2001/11/15 Ver 002 仕入先起動時対応版,業態発注分類データ取得  by 宮城
'*  更新履歴　: 2003/03/03 Ver 003 M_発注分類・M_業態発注分類をM_企業・M_店舗と紐付け  by 不老
'************************************************************************
Dim apstrsql

	afGetHacchu = false
	
	if (agintKidouFlg = "1") then
		'仕入先---店舗用
'2003/03/03 EDIT_S		
'			agstrSql = "SELECT M_発注分類.企業CD,M_発注分類.店舗CD,発注分類CD,発注分類名称 " &  _ 
'					   "FROM M_企業仕入先 " & _
'					   "inner JOIN  M_発注分類 ON  M_企業仕入先.企業CD = M_発注分類.企業CD " & _
'					   "WHERE M_企業仕入先.仕入先CD = " & aglngKigyoCd 
			agstrSql = "SELECT  DISTINCT M_発注分類.企業CD,M_発注分類.店舗CD,発注分類CD,発注分類名称 " &  _ 
					   "FROM M_企業仕入先 " & _
					   "inner JOIN  M_発注分類 ON  M_企業仕入先.企業CD = M_発注分類.企業CD " & _
					   "inner JOIN  M_企業 ON  M_発注分類.企業CD = M_企業.企業CD " & _
					   "inner JOIN  M_店舗 ON  M_発注分類.企業CD = M_店舗.企業CD AND M_発注分類.店舗CD = M_店舗.店舗CD " & _
					   "WHERE M_企業仕入先.仕入先CD = " & aglngKigyoCd 
'2003/03/03 EDIT_E
		'仕入先---業態用
'2003/03/03 EDIT_S		
'			apstrsql = "SELECT M_業態発注分類.企業CD,M_業態発注分類.業態CD,発注分類CD,発注分類名称 " &  _ 
'					   "FROM M_企業仕入先 " & _
'					   "inner JOIN   M_業態発注分類 ON  M_企業仕入先.企業CD = M_業態発注分類.企業CD " & _
'					   "WHERE M_企業仕入先.仕入先CD = " & aglngKigyoCd 
			apstrsql = "SELECT  DISTINCT M_業態発注分類.企業CD,M_業態発注分類.業態CD,発注分類CD,発注分類名称 " &  _ 
					   "FROM M_企業仕入先 " & _
					   "inner JOIN   M_業態発注分類 ON  M_企業仕入先.企業CD = M_業態発注分類.企業CD " & _
					   "inner JOIN   M_企業 ON  M_業態発注分類.企業CD = M_企業.企業CD " & _
					   "inner JOIN   M_業態 ON  M_業態発注分類.企業CD = M_業態.企業CD AND M_業態発注分類.業態CD = M_業態.業態CD " & _
					   "WHERE M_企業仕入先.仕入先CD = " & aglngKigyoCd 
'2003/03/03 EDIT_E
		agblnResultFlg_GH = cfMkArraySearchData(apstrsql,agintGyotaiHacchuDataCnt,agstrGyotaiHacchuDataTbl,True)
		select case agblnResultFlg_GH
		case SQL_NG
		'エラー
			agintError = 99
			exit function
		case SQL_DATA_NONE
		'検索データ無し
			agintError = 6
		case SQL_SUCCESS

		end select
	else
		if (agintTenpoKbn = "1") then
		'本部
'2003/03/03 EDIT_S
'			agstrSql = "SELECT 0 as 条件,店舗CD,発注分類CD,発注分類名称 FROM M_発注分類 " &  _ 
'					   "WHERE 企業CD = " & aglngKigyoCd & " " & _
'					   "UNION " & _
'					   "SELECT 1 as 条件,業態CD,発注分類CD,発注分類名称 FROM M_業態発注分類 " &  _ 
'					   "WHERE 企業CD = " & aglngKigyoCd 
			agstrSql = "SELECT  DISTINCT 0 as 条件,M_発注分類.店舗CD,発注分類CD,発注分類名称 FROM M_発注分類 " &  _
					   "inner JOIN  M_企業 ON  M_発注分類.企業CD = M_企業.企業CD " & _			 
					   "inner JOIN  M_店舗 ON  M_発注分類.企業CD = M_店舗.企業CD AND M_発注分類.店舗CD = M_店舗.店舗CD " & _
					   "WHERE M_発注分類.企業CD = " & aglngKigyoCd & " " & _
					   "UNION " & _
					   "SELECT   DISTINCT 1 as 条件,M_業態発注分類.業態CD,発注分類CD,発注分類名称 FROM M_業態発注分類 " &  _ 
					   "inner JOIN  M_企業 ON  M_業態発注分類.企業CD = M_企業.企業CD " & _
					   "inner JOIN  M_業態 ON  M_業態発注分類.企業CD = M_業態.企業CD AND M_業態発注分類.業態CD = M_業態.業態CD " & _
					   "WHERE M_業態発注分類.企業CD = " & aglngKigyoCd 
'2003/03/03 EDIT_E					   
		else
		'店舗
'2003/03/03 EDIT_S		
'			agstrSql = "SELECT 店舗CD,発注分類CD,発注分類名称 FROM M_発注分類 " _
'					 & "WHERE 企業CD = " & aglngKigyoCd & " and 店舗CD = " & aglngTenpoCd & " ORDER BY 店舗CD,発注分類CD"
			agstrSql = "SELECT  DISTINCT M_発注分類.店舗CD,発注分類CD,発注分類名称 FROM M_発注分類 " & _
					   "inner JOIN  M_企業 ON  M_発注分類.企業CD = M_企業.企業CD " & _			
					   "inner JOIN  M_店舗 ON  M_発注分類.企業CD = M_店舗.企業CD AND M_発注分類.店舗CD = M_店舗.店舗CD " & _
					   "WHERE M_発注分類.企業CD = " & aglngKigyoCd & " and M_発注分類.店舗CD = " & aglngTenpoCd & " ORDER BY M_発注分類.店舗CD,発注分類CD"
'2003/03/03 EDIT_E					 
		end if
	end if
	
	agblnResultFlg_H = cfMkArraySearchData(agstrSql,agintHacchuDataCnt,agstrHacchuDataTbl,True)
	select case agblnResultFlg_H
	case SQL_NG
	'エラー
		agintError = 99
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		if (agintKidouFlg = "1") and agintError = 6 then
			agintError = 6
			exit function
		end if
	case SQL_SUCCESS
		agintError = SQL_SUCCESS
	end select
	
	afGetHacchu = true
	
End function
%>

<%
function afGetDaibunrui()
'************************************************************************
'*  関数名　　: function afGetDaibunrui() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の大分類データ取得(仕入先起動時対応)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/17 Ver 001 版数を001とする  by 大谷
'*  更新履歴　: 2001/11/15 Ver 002 仕入先起動時対応  by 宮城
'************************************************************************

	afGetDaibunrui = false
	
	if agintKidouFlg = 1 then	'仕入先起動時
		agstrSql = "SELECT M_大分類.企業CD,大分類CD,大分類名称 FROM M_企業仕入先 " & _
				   "inner JOIN M_大分類 ON  M_企業仕入先.企業CD = M_大分類.企業CD " & _
				   "WHERE M_企業仕入先.仕入先CD = " & aglngKigyoCd & " ORDER BY M_企業仕入先.企業CD "
	else						'企業起動時
		agstrSql = "SELECT 大分類CD,大分類名称 FROM M_大分類 WHERE 企業CD = " & aglngKigyoCd & " ORDER BY 大分類CD"
	end if
	
	agblnResultFlg_D = cfMkArraySearchData(agstrSql,agintDaibunruiDataCnt,agstrDaibunruiDataTbl,True)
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
End function
%>

<%
function afGetShiire()
'************************************************************************
'*  関数名　　: function afGetShiire() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗仕入先データ取得(企業・店舗選択時使用)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/17 Ver 001 版数を001とする  by 大谷
'*			 : 2001/04/02 Ver 002 仕入先名称⇒仕入先略称 by　山村
'************************************************************************

	afGetShiire = false
	
	'配送部門マスタからデータ取得
	if (agintTenpoKbn = "1") then
	'本部
		agstrSql = "SELECT 0,M_店舗仕入先選択.店舗CD,M_店舗仕入先選択.仕入先CD, VM_企業仕入先.仕入先略称 " _				
				 & "FROM M_店舗仕入先選択 INNER JOIN VM_企業仕入先 " _
				 & "ON (M_店舗仕入先選択.仕入先CD = VM_企業仕入先.仕入先CD) " _
				 & "AND (M_店舗仕入先選択.企業CD = VM_企業仕入先.企業CD) " _
				 & "INNER JOIN M_店舗 ON " _
				 & "(M_店舗仕入先選択.企業CD = M_店舗.企業CD) " _
				 & "AND (M_店舗仕入先選択.店舗CD = M_店舗.店舗CD) " _
				 & "WHERE M_店舗仕入先選択.企業CD = " & aglngKigyoCd & " " _
				 & "ORDER BY M_店舗仕入先選択.店舗CD, M_店舗仕入先選択.優先順位, M_店舗仕入先選択.仕入先CD " 
					
	else
	'店舗
		agstrSql = "SELECT M_店舗仕入先選択.店舗CD, M_店舗仕入先選択.優先順位, M_店舗仕入先選択.仕入先CD, VM_企業仕入先.仕入先略称 " _
				 & "FROM M_店舗仕入先選択 INNER JOIN VM_企業仕入先 " _
				 & "ON (M_店舗仕入先選択.仕入先CD = VM_企業仕入先.仕入先CD) " _
				 & "AND (M_店舗仕入先選択.企業CD = VM_企業仕入先.企業CD) " _
				 & "WHERE M_店舗仕入先選択.企業CD = " & aglngKigyoCd & " " _
				 & "AND M_店舗仕入先選択.店舗CD = " & aglngTenpoCd & " " _
				 & "ORDER BY M_店舗仕入先選択.店舗CD, M_店舗仕入先選択.優先順位, M_店舗仕入先選択.仕入先CD"
	end if

	agblnResultFlg_S = cfMkArraySearchData(agstrSql,agintShiireDataCnt,agstrShiireDataTbl,True)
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
End function
%>
<%
function afGetKigyouShiire()
'************************************************************************
'*  関数名　　: function afGetKigyouShiire() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の企業仕入先データ取得()
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/11/17 Ver 001 版数を001とする  by 宮城
'************************************************************************
Dim apblnResult
	afGetKigyouShiire = false
	

	agstrSql = "SELECT 仕入先CD,仕入先略称 " _
			 & "FROM M_企業仕入先 " _ 
			 & "WHERE 企業CD = " & aglngKigyoCd & " " _
			 & "ORDER BY 仕入先CD"
	
	agblnResultFlg_K = cfMkArraySearchData(agstrSql,agintKigyoShiireDataCnt,agstrKigyoShiireDataTbl,True)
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
End function
%>
<%
function afGetKigyo()
'************************************************************************
'*  関数名　　: function afGetKigyo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の企業データ取得(仕入先起動時)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/11/15 Ver 001 版数を001とする  by 宮城
'************************************************************************
Dim apblnResult

	afGetKigyo = false
	
	agstrSql = "SELECT M_企業.企業CD,M_企業.企業略称 FROM M_企業仕入先 INNER JOIN M_企業 ON M_企業仕入先.企業CD = M_企業.企業CD " & _
			   "WHERE M_企業仕入先.仕入先CD = " & aglngKigyoCd
	
	apblnResult = cfMkArraySearchData(agstrSql,agintKigyoDataCnt,agstrKigyoDataTbl,True)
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

sub asGyosyaMakeHTML
'************************************************************************
'*  関数名　　: Sub asGyosyaMakeHTML() 
'*  版数　　　: 001
'*  機能概要　: 仕入先起動時HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/11/19 Ver 001 版数を001とする 仕入先起動時版  by 宮城
'************************************************************************
Dim apintidx
%>
	<!--HTML本文開始-->
	<body onUnload="asWindowChk();" onload="afGetYoubi();afInnerHTML(1,0);
						Meisyo.innerHTML='<font color=white>業態名</font>';
						csChgSecondListValue(frmKensaku.selDaibunrui,
												frmKensaku.selKigyoList.selectedIndex,
												null,false,true,
												valBunrui,
												txtBunrui,
												cntBunrui);
						csChgSecondListValue(frmKensaku.selTenpoList,
												frmKensaku.selKigyoList.selectedIndex,
												null,false,false,
												valGyotai,
												txtGyotai,
												cntGyotai);
						csChgThirdListValue(frmKensaku.selHacchu,
												frmKensaku.selKigyoList.selectedIndex,
												frmKensaku.selTenpoList.selectedIndex,
												null,false,false,false,
												valGyotaiHacchu,
												txtGyotaiHacchu,
												cntGyotaiHacchu);
												">
	<form action="meisai.asp" method="POST" name="frmKensaku" target="fraMeisai" onsubmit="return false">
	
	<!--検索条件ヘッダ-->
	<table  height="100%" width="100%" align=center>
	<tr><td>

	<!--検索条件-->
	<table WIDTH="280px" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>" align=center>

	<!--表示件数-->
	<tr>
		<td NOWRAP WIDTH="60px" bgcolor="<% = MASTER_TABLE_TITLE %>" >
		<font color="white">表示件数</font>
		</td>
		<td NOWRAP WIDTH="220px" bgcolor="<% = MASTER_TABLE_FIELD %>" >
			<select name="selKensu" style="WIDTH:45px">
				<option value=5>5</option>
				<option value=10 selected>10</option>
				<option value=15>15</option>
				<option value=20>20</option>
				<option value=25>25</option>
			</select>
			件
		</td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" align=center>
	<input type="button" value="入力リセット" style="WIDTH: 90px" name="resClear" 
				onclick="reset();Meisyo.innerHTML='<font color=white>業態名</font>';
						afInnerHTML(1,0);
						csChgSecondListValue(frmKensaku.selDaibunrui,
												frmKensaku.selKigyoList.selectedIndex,
												null,false,true,
												valBunrui,
												txtBunrui,
												cntBunrui);
						csChgSecondListValue(frmKensaku.selTenpoList,
												frmKensaku.selKigyoList.selectedIndex,
												null,false,false,
												valGyotai,
												txtGyotai,
												cntGyotai);
						csChgThirdListValue(frmKensaku.selHacchu,
												frmKensaku.selKigyoList.selectedIndex,
												frmKensaku.selTenpoList.selectedIndex,
												null,false,false,false,
												valGyotaiHacchu,
												txtGyotaiHacchu,
												cntGyotaiHacchu);
												">
	
		</td>
	</tr>
	<!--企業名-->
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" height="10px" nowrap>
			<font color="white">企業名</font>
		</td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" height="10px" nowrap colspan=2>
			<div id="idKigyo"></div>
		</td>
	</tr>
	<!--店舗・業態ラジオボタン-->
	<tr>
		<td WIDTH="60px" bgcolor="<% = MASTER_TABLE_TITLE %>" rowspan="1" nowrap>
			<font color="white">検索条件</font>
		</td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
			<input type="radio" value="1" name="rdoJyoken"
				onclick="Meisyo.innerHTML='<font color=white>業態名</font>';
						afInnerHTML(1,frmKensaku.selKigyoList.selectedIndex);
						csChgSecondListValue(frmKensaku.selDaibunrui,
												frmKensaku.selKigyoList.selectedIndex,
												null,false,true,
												valBunrui,
												txtBunrui,
												cntBunrui);
						csChgSecondListValue(frmKensaku.selTenpoList,
												frmKensaku.selKigyoList.selectedIndex,
												null,false,false,
												valGyotai,
												txtGyotai,
												cntGyotai);
						csChgThirdListValue(frmKensaku.selHacchu,
												frmKensaku.selKigyoList.selectedIndex,
												frmKensaku.selTenpoList.selectedIndex,
												null,false,false,false,
												valGyotaiHacchu,
												txtGyotaiHacchu,
												cntGyotaiHacchu);"checked>業態
			<input type="radio" value="0" name="rdoJyoken" 
				onclick="Meisyo.innerHTML='<font color=white>店舗名</font>';
						 afInnerHTML(0,frmKensaku.selKigyoList.selectedIndex);
						csChgSecondListValue(frmKensaku.selDaibunrui,
												frmKensaku.selKigyoList.selectedIndex,
												null,false,true,
												valBunrui,
												txtBunrui,
												cntBunrui);
						csChgSecondListValue(frmKensaku.selTenpoList,
												frmKensaku.selKigyoList.selectedIndex,
												null,false,false,
												valTenpo,
												txtTenpo,
												cntTenpo);
						csChgThirdListValue(frmKensaku.selHacchu,
												frmKensaku.selKigyoList.selectedIndex,
												frmKensaku.selTenpoList.selectedIndex,
												null,false,false,false,
												valTenpoHacchu,
												txtTenpoHacchu,
												cntTenpoHacchu);"										
												>店舗
			
		</td>
	</tr>
	<!--名称-->
	<tr height="24px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" nowrap>
			<label id="Meisyo"></label>
		</td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>"  colspan=1>
			<div id="idMeisyo"></div></td>
			<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>"  colspan=1><%'検索ボタン（検索共通画面へ%>
			<div id="idTenpoKensaku"></div> 
		
		</td>
	</tr>
	<!--発注分類-->
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" nowrap>
			<font color="white">発注分類</font>
		</td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" nowrap colspan=2>
			<select name="selHacchu" style="WIDTH: 220px">
			</select>
		</td>
	</tr>
	<!--大分類名-->
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" height="10px" nowrap>
			<font color="white">大分類名</font>
		</td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" height="10px" nowrap colspan=2>
			<select name="selDaibunrui" style="WIDTH: 220px">
			</select>

		</td>
	</tr>
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="80px" height="10px" nowrap>
			<font color="white">更新登録日</font>
		</td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" width="230px" height="10px" nowrap>
		<select size='1' name='Taisyo_Year' style='HEIGHT: 15px; WIDTH: 55px' onclick='afGetYoubi();'>
			<option value='0'>　</option>
		<%for apintidx = cint(year(now)) - URIAGE_YEARRANGE to year(now)%>	
			<%if apintidx = year(now) then%>
			<option value='<% = apintIdx %>' selected><%=apintIdx%></option>
			<%else%>
			<option value='<% = apintIdx %>'><%=apintIdx%></option>
			<%end if%>
		<%next%>
		</select>年
		<select size='1' name='Taisyo_Month' style='HEIGHT: 15px; WIDTH: 40px' onclick='afGetYoubi();'>
			<option value='0'>　</option>
		<%for apintIdx = 1 to 12%>
			<%if apintidx = Month(now) then%>
			<option value='<% = apintIdx %>' selected><%=apintIdx%></option>
			<%else%>
			<option value='<% = apintIdx %>'><%=apintIdx%></option>
			<%end if%>
		<%next%>
		</select>月
		<select size='1' name='Taisyo_Day' style='HEIGHT: 15px; WIDTH: 40px' onclick='afGetYoubi();'>
			<option value='0'>　</option>
		<%for apintIdx = 1 to 31%>
			<%if apintidx = Day(now) then%>
			<option value='<% = apintIdx %>' selected><%=apintIdx%></option>
			<%else%>
			<option value='<% = apintIdx %>'><%=apintIdx%></option>
			<%end if%>
		<%next%>
		</select>日<font id='Youbi'></font>
		</td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" >
			<INPUT type="button" value="指定なし" name=btnSearchblank style="HEIGHT: 22px; WIDTH: 90px" 
				onclick="document.frmKensaku.Taisyo_Year.value=0;
						 document.frmKensaku.Taisyo_Month.value=0;
						 document.frmKensaku.Taisyo_Day.value=0;">
		</td>
	</tr>
	</table>	
	
	</td>
	</tr>
	</table>	
	<INPUT type="hidden" name="hidKigyoCd" value=<% = aglngKigyoCd %>>
	<INPUT type="hidden" name="hidUserId"  value=<% = agstrUserId %>>
	<INPUT type="hidden" name="hidPhase" value=3>
	<INPUT type="hidden" name="hidKensakuHoukou" value=0>
	<INPUT type="hidden" name="hidRcdNumber" value=0>
	<INPUT type="hidden" name="hidUpFlg" value=0>
	<INPUT type="hidden" name="hidBtnMode" value="">
	<INPUT type="hidden" name="hidSessionID" value="<%=agstrSessionID%>">
	<INPUT type="hidden" name="hidBtnAllFlg">
	<INPUT type="hidden" name="hidFirstFlg" value="0">
	<INPUT type="hidden" name="hidKidou" value="<%=agintKidouFlg%>">
	<input type="hidden" name="hidDate" value="<%=cstr(YEAR(NOW)) & CSTR(MONTH(NOW)) & CSTR(DAY(NOW))%>">
	</form>
	</body>
	</html>
<%
call afInnerHTMLS()

end sub
Sub asMakeHTML()
'************************************************************************
'*  関数名　　: Sub asMakeHTML() 
'*  版数　　　: 001
'*  機能概要　: 企業側起動時HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/17 Ver 001 版数を001とする  by 大谷
'*  更新履歴　: 2001/11/15 Ver 002 業態・店舗選択ボタン追加  by 宮城
'************************************************************************
Dim apintidx
%>
	<!--HTML本文開始-->
	<% if (agintTenpoKbn = "1") then '【本部】%>
		<body onUnload="asWindowChk();" onload="afGetYoubi();afInnerHTML(1);
						Meisyo.innerHTML='<font color=white>業態名</font>';
						csChgSecondListValue(frmKensaku.selTenpoList,
												1,null,false,false,valMeisyo,txtMeisyo,cntMeisyo);
						csChgThirdListValue(frmKensaku.selHacchu,
												1,
												frmKensaku.selTenpoList.selectedIndex,
												null,false,false,false,
												valHacchu,
												txtHacchu,
												cntHacchu);
												">

	<% else '【店舗】%>
		<body onUnload="asWindowChk();" onload="afGetYoubi();Meisyo.innerHTML='<font color=white>店舗名</font>';">
	<% end if %>


	<form action="meisai.asp" method="POST" name="frmKensaku" target="fraMeisai" onsubmit="return false">
	
	<!--検索条件ヘッダ-->
	<table  height="100%" width="100%" align=center>
	<tr><td>

	<!--検索条件-->
	<table WIDTH="280px" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>" align=center>

	<!--表示件数-->
	<tr>
		<td NOWRAP WIDTH="60px" bgcolor="<% = MASTER_TABLE_TITLE %>" >
		<font color="white">表示件数</font>
		</td>
		<td NOWRAP WIDTH="220px" bgcolor="<% = MASTER_TABLE_FIELD %>" >
			<select name="selKensu" style="WIDTH:45px">
				<option value=5>5</option>
				<option value=10 selected>10</option>
				<option value=15>15</option>
				<option value=20>20</option>
				<option value=25>25</option>
			</select>
			件
		</td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" align=center>
			<% if (agintTenpoKbn = "1") then '【本部】%>
				<input type="button" value="入力リセット" style="WIDTH: 90px" name="resClear" 
				onclick="reset();Meisyo.innerHTML='<font color=white>業態名</font>';
						afInnerHTML(1);
						csChgSecondListValue(frmKensaku.selTenpoList,
												1,null,false,false,valMeisyo,txtMeisyo,cntMeisyo);
						csChgThirdListValue(frmKensaku.selHacchu,
												1,
												frmKensaku.selTenpoList.selectedIndex,
												null,false,false,false,
												valHacchu,
												txtHacchu,
												cntHacchu);
												">
			
			<% else '【店舗】%>
				<INPUT type="reset" value="入力リセット" name=resClear style="WIDTH: 90px">
			<% end if %>

		</td>
	</tr>
	<% if (agintTenpoKbn = "1") then '【本部】%>
	<tr>
		<td WIDTH="60px" bgcolor="<% = MASTER_TABLE_TITLE %>" rowspan="1" nowrap>
			<font color="white">検索条件</font>
		</td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
			<input type="radio" value="1" name="rdoJyoken"
				onclick="Meisyo.innerHTML='<font color=white>業態名</font>';
						afInnerHTML(1);
						
						csChgSecondListValue(frmKensaku.selTenpoList,
												1,null,false,false,valMeisyo,txtMeisyo,cntMeisyo);
						csChgThirdListValue(frmKensaku.selHacchu,
												1,
												frmKensaku.selTenpoList.selectedIndex,
												null,false,false,false,
												valHacchu,
												txtHacchu,
												cntHacchu);"checked>業態
			<input type="radio" value="0" name="rdoJyoken" 
				onclick="Meisyo.innerHTML='<font color=white>店舗名</font>';
						 afInnerHTML(0);
						 csChgSecondListValue(frmKensaku.selTenpoList,
												0,null,false,false,
												valMeisyo,
												txtMeisyo,
												cntMeisyo);
						csChgThirdListValue(frmKensaku.selHacchu,
												0,
												frmKensaku.selTenpoList.selectedIndex,
												null,false,false,false,
												valHacchu,
												txtHacchu,
												cntHacchu);
						csChgThirdListValue(frmKensaku.selShiire,
												0,
												frmKensaku.selTenpoList.selectedIndex,
												null,false,false,true,
												valShiiresaki,
												txtShiiresaki,
												cntShiiresaki);"												
												>店舗
		</td>
	</tr>
	<% end if %>
	
	<!--名称-->
	<tr height="24px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" nowrap>
			<label id="Meisyo"></label>
		</td>
			<% if (agintTenpoKbn = "1") then '【本部】%>
				<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>"  colspan=1>
				<div id="idMeisyo"></div></td>
				<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>"  colspan=1>
				<div id="idTenpoKensaku"></div>  <%'検索ボタン（検索共通画面へ）%>
			<% else '【店舗】%>
				<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>"  colspan=2>
				&nbsp;<% = agstrTenpoNm %>
				<INPUT type="hidden" name="selTenpoList" value=<% = aglngTenpoCd %>>
				<INPUT TYPE="hidden" name="rdojyoken" value="0">
			<% end if %>
		</td>
	</tr>

	<!--発注分類-->
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" nowrap>
			<font color="white">発注分類</font>
		</td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" nowrap colspan=2>
			<select name="selHacchu" style="WIDTH: 220px">
			<%call csMakeList(agstrHacchuDataTbl,1,2,null,FALSE,agintHacchuDataCnt)%>
			</select>
		</td>
	</tr>

	<!--大分類名-->
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" height="10px" nowrap>
			<font color="white">大分類名</font>
		</td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" height="10px" nowrap colspan=2>
			<select name="selDaibunrui" style="WIDTH: 220px">
				<%call csMakeList(agstrDaibunruiDataTbl,0,1,null,TRUE,agintDaibunruiDataCnt)%>
			</select>

		</td>
	</tr>
	
	<!--仕入先名-->
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" height="10px" nowrap>
			<font color="white">仕入先名</font>
		</td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" height="10px"  colspan=1>
			<div id="idShiire"><select name="selShiire" style="WIDTH: 220px">
				<%call csMakeList(agstrShiireDataTbl,2,3,null,true,agintShiireDataCnt)%>
			</select></div></td>
		<td  NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" height="10px"  colspan=1>
			<% if (agintTenpoKbn = "1") then '【本部】%>
				<div id="idShiireKensaku"></div>
			<% else '【店舗】%>
				<INPUT type="button" value="仕入先検索" name=btnSearchShiiresaki style="HEIGHT: 22px; WIDTH: 90px" 
				onclick="csOpenSiireSubWin('frmKensaku.selShiire',<%=aglngTenpoCd%>)">
			<% end if %>
		</td>
	</tr>
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="80px" height="10px" nowrap>
			<font color="white">更新登録日</font>
		</td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" width="230px" height="10px" nowrap>
		<select size='1' name='Taisyo_Year' style='HEIGHT: 15px; WIDTH: 55px' onclick='afGetYoubi();'>
			<option value='0'>　</option>
		<%for apintidx = cint(year(now)) - URIAGE_YEARRANGE to year(now)%>	
			<%if apintidx = year(now) then%>
			<option value='<% = apintIdx %>' selected><%=apintIdx%></option>
			<%else%>
			<option value='<% = apintIdx %>'><%=apintIdx%></option>
			<%end if%>
		<%next%>
		</select>年
		<select size='1' name='Taisyo_Month' style='HEIGHT: 15px; WIDTH: 40px' onclick='afGetYoubi();'>
			<option value='0'>　</option>
		<%for apintIdx = 1 to 12%>
			<%if apintidx = Month(now) then%>
			<option value='<% = apintIdx %>' selected><%=apintIdx%></option>
			<%else%>
			<option value='<% = apintIdx %>'><%=apintIdx%></option>
			<%end if%>
		<%next%>
		</select>月
		<select size='1' name='Taisyo_Day' style='HEIGHT: 15px; WIDTH: 40px' onclick='afGetYoubi();'>
			<option value='0'>　</option>
		<%for apintIdx = 1 to 31%>
			<%if apintidx = Day(now) then%>
			<option value='<% = apintIdx %>' selected><%=apintIdx%></option>
			<%else%>
			<option value='<% = apintIdx %>'><%=apintIdx%></option>
			<%end if%>
		<%next%>
		</select>日<font id='Youbi'></font>
		</td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" >
			<INPUT type="button" value="指定なし" name=btnSearchblank style="HEIGHT: 22px; WIDTH: 90px" 
				onclick="document.frmKensaku.Taisyo_Year.value=0;
						 document.frmKensaku.Taisyo_Month.value=0;
						 document.frmKensaku.Taisyo_Day.value=0;">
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
	<input type="hidden" name="hidDate" value="<%=cstr(YEAR(NOW)) & CSTR(MONTH(NOW)) & CSTR(DAY(NOW))%>">
	</form>
	</body>
	</html>
<%
call afInnerHTMLV()

End Sub

function afInnerHTMLS()
'************************************************************************
'*  関数名　　: function afInnerHTML() 
'*  版数　　　: 001
'*  機能概要　: 仕入先起動時innerHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/11/19 Ver 001 版数を001とする  by 宮城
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
		//企業選択時イベント
		apstrHTML = "<select name='selKigyoList' style='WIDTH:220px' onchange='"
		apstrHTML = apstrHTML + "csChgSecondListValue(frmKensaku.selDaibunrui, "
		apstrHTML =	apstrHTML + "frmKensaku.selKigyoList.selectedIndex,"
		apstrHTML =	apstrHTML + "null,false,true,valBunrui,txtBunrui,cntBunrui);"
		apstrHTML = apstrHTML + "csChgSecondListValue(frmKensaku.selTenpoList, "
		apstrHTML =	apstrHTML + "frmKensaku.selKigyoList.selectedIndex,"
		apstrHTML =	apstrHTML + "null,false,false,valTenpo,txtTenpo,cntTenpo);"
		apstrHTML =	apstrHTML + "csChgThirdListValue(frmKensaku.selHacchu,frmKensaku.selKigyoList.selectedIndex,"
		apstrHTML =	apstrHTML + "frmKensaku.selTenpoList.selectedIndex,null,false,false,false,valTenpoHacchu,"
		apstrHTML =	apstrHTML + "txtTenpoHacchu,cntTenpoHacchu);'>"	
		<%	for apintIdx = 0 to ubound(agstrKigyoDataTbl,2) %>
			apstrHTML = apstrHTML + "<option value=<% = agstrKigyoDataTbl(0,apintIdx) %>><%=agstrKigyoDataTbl(1,apintIdx)%></option>"
		<%	next %>
		apstrHTML = apstrHTML + "</select>"
		idKigyo.innerHTML = apstrHTML
		//企業選択
		document.frmKensaku.selKigyoList.selectedIndex = apIndex;
		
		//店舗選択時イベント	
		apstrHTML = "<select name='selTenpoList' style='WIDTH:220px' "
		apstrHTML =	apstrHTML + "onchange='csChgThirdListValue(frmKensaku.selHacchu,frmKensaku.selKigyoList.selectedIndex,"
		apstrHTML =	apstrHTML + "frmKensaku.selTenpoList.selectedIndex,null,false,false,false,valTenpoHacchu,"
		apstrHTML =	apstrHTML + "txtTenpoHacchu,cntTenpoHacchu)';></select>"	
		idMeisyo.innerHTML = apstrHTML;
		
		//店舗検索
		apstrHTML = "<INPUT type='button' value='店舗検索' name='btnSearchTenpo' style='HEIGHT: 22px; WIDTH: 90px' "
		apstrHTML = apstrHTML + "onclick=csOpenTenpoSubWin('frmKensaku.selTenpoList',frmKensaku.selKigyoList.value) "
		apstrHTML = apstrHTML + "onblur='csChgThirdListValue(frmKensaku.selHacchu,frmKensaku.selKigyoList.selectedIndex,"
		apstrHTML =	apstrHTML + "frmKensaku.selTenpoList.selectedIndex,null,false,false,false,valTenpoHacchu,"
		apstrHTML =	apstrHTML + "txtTenpoHacchu,cntTenpoHacchu);'>"
		idTenpoKensaku.innerHTML = apstrHTML;
		}
	else{
		//企業選択時イベント
		apstrHTML = "<select name='selKigyoList' style='WIDTH:220px' onchange='"
		apstrHTML = apstrHTML + "csChgSecondListValue(frmKensaku.selDaibunrui, "
		apstrHTML =	apstrHTML + "frmKensaku.selKigyoList.selectedIndex,"
		apstrHTML =	apstrHTML + "null,false,true,valBunrui,txtBunrui,cntBunrui);"
		apstrHTML = apstrHTML + "csChgSecondListValue(frmKensaku.selTenpoList, "
		apstrHTML =	apstrHTML + "frmKensaku.selKigyoList.selectedIndex,"
		apstrHTML =	apstrHTML + "null,false,false,valGyotai,txtGyotai,cntGyotai);"
		apstrHTML =	apstrHTML + "csChgThirdListValue(frmKensaku.selHacchu,frmKensaku.selKigyoList.selectedIndex,"
		apstrHTML =	apstrHTML + "frmKensaku.selTenpoList.selectedIndex,null,false,false,false,valGyotaiHacchu,"
		apstrHTML =	apstrHTML + "txtGyotaiHacchu,cntGyotaiHacchu);'>"
		<%	for apintIdx = 0 to ubound(agstrKigyoDataTbl,2) %>
			apstrHTML = apstrHTML + "<option value=<% = agstrKigyoDataTbl(0,apintIdx) %>><%=agstrKigyoDataTbl(1,apintIdx)%></option>"
		<%	next %>
		apstrHTML = apstrHTML + "</select>"
		idKigyo.innerHTML = apstrHTML
		
		//企業選択
		document.frmKensaku.selKigyoList.selectedIndex = apIndex;
		
		//業態選択時イベント	
		apstrHTML = "<select name='selTenpoList' style='WIDTH:220px' "
		apstrHTML =	apstrHTML + "onchange='csChgThirdListValue(frmKensaku.selHacchu,frmKensaku.selKigyoList.selectedIndex,"
		apstrHTML =	apstrHTML + "frmKensaku.selTenpoList.selectedIndex,null,false,false,false,valGyotaiHacchu,"
		apstrHTML =	apstrHTML + "txtGyotaiHacchu,cntGyotaiHacchu)';></select>"
		idMeisyo.innerHTML = apstrHTML;
		
		//店舗検索削除
		apstrHTML = "　";
		idTenpoKensaku.innerHTML = apstrHTML;
		}
}
-->
</script>
<%
end function
function afInnerHTMLV()
'************************************************************************
'*  関数名　　: function afInnerHTML() 
'*  版数　　　: 001
'*  機能概要　: 企業側起動時innerHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/11/17 Ver 001 版数を001とする  by 宮城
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
		
		//店舗選択時イベント	
		apstrHTML = "<select name='selTenpoList' style='WIDTH:220px' "
		apstrHTML =	apstrHTML + "onchange='csChgThirdListValue(frmKensaku.selHacchu,0,"
		apstrHTML =	apstrHTML + "frmKensaku.selTenpoList.selectedIndex,null,false,false,false,valHacchu,"
		apstrHTML =	apstrHTML + "txtHacchu,cntHacchu);"
		apstrHTML =	apstrHTML + "csChgThirdListValue(frmKensaku.selShiire,0,"
		apstrHTML =	apstrHTML + "frmKensaku.selTenpoList.selectedIndex,null,false,false,true,valShiiresaki,"
		apstrHTML =	apstrHTML + "txtShiiresaki,cntShiiresaki);'></select>"
		idMeisyo.innerHTML = apstrHTML;
		
		//店舗検索
		apstrHTML = "<INPUT type='button' value='店舗検索' name='btnSearchTenpo' style='HEIGHT: 22px; WIDTH: 90px' "
		apstrHTML = apstrHTML + "onclick=csOpenTenpoSubWin('frmKensaku.selTenpoList',<%=aglngKigyoCd%>); "
		apstrHTML = apstrHTML + "onblur='csChgThirdListValue(frmKensaku.selHacchu,0,"
		apstrHTML =	apstrHTML + "frmKensaku.selTenpoList.selectedIndex,null,false,false,false,valHacchu,"
		apstrHTML =	apstrHTML + "txtHacchu,cntHacchu);"
		apstrHTML =	apstrHTML + "csChgThirdListValue(frmKensaku.selShiire,0,"
		apstrHTML =	apstrHTML + "frmKensaku.selTenpoList.selectedIndex,null,false,false,false,valShiiresaki,"
		apstrHTML =	apstrHTML + "txtShiiresaki,cntShiiresaki);'>"
		idTenpoKensaku.innerHTML = apstrHTML;
		
		
		//店舗仕入先検索
		apstrHTML = "<INPUT type='button' value='仕入先検索' "
		apstrHTML = apstrHTML + "name='btnSearchShiiresaki' style='HEIGHT: 22px; WIDTH: 90px' "
		apstrHTML = apstrHTML + "onclick=csOpenSiireSubWin('frmKensaku.selShiire',frmKensaku.selTenpoList.value);>"
		idShiireKensaku.innerHTML = apstrHTML;
		}	
		
	else{
		
		//仕入先
		apstrHTML = '<select name="selShiire" style="WIDTH: 220px">'
		apstrHTML = apstrHTML + "<option value='NOSELECT'>選択なし</option>";
		<%	for apintIdx = 0 to ubound(agstrKigyoShiireDataTbl,2) %>
			apstrHTML = apstrHTML + "<option value=<% = agstrKigyoShiireDataTbl(0,apintIdx) %>><%=agstrKigyoShiireDataTbl(1,apintIdx)%></option>";
		<%	next %>
		apstrHTML = apstrHTML + '</select>'
		idShiire.innerHTML  = apstrHTML;
		
		//店舗選択時イベント
		apstrHTML = "<select name='selTenpoList' style='WIDTH:220px' " 
		apstrHTML =	apstrHTML + "onchange='csChgThirdListValue(frmKensaku.selHacchu,1,"
		apstrHTML =	apstrHTML + "frmKensaku.selTenpoList.selectedIndex,null,false,false,false,valHacchu,"
		apstrHTML =	apstrHTML + "txtHacchu,cntHacchu);'></select>"
		idMeisyo.innerHTML = apstrHTML;
	
		//店舗検索削除
		apstrHTML = "　";
		idTenpoKensaku.innerHTML = apstrHTML;
		
		//企業仕入先検索
		apstrHTML = "<INPUT type='button' value='仕入先検索' name='btnSearchShiiresaki' style='HEIGHT: 22px; WIDTH: 90px' "
		apstrHTML = apstrHTML + "onclick=csOpenSiireSubWin('frmKensaku.selShiire','')>"
		idShiireKensaku.innerHTML = apstrHTML;
		}
	
}
-->
</script>
<%
end function

Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/17 Ver 001 版数を001とする  by 大谷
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