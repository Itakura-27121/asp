<%@ Language=VBScript %>
<% option explicit%>
<%
'************************************************************
'ファイル名	 ：meisai.asp
'版数		 ：001
'機能概要	 ：メイン処理
'戻り値		 ：無し
'備考　　　　 :
'更新履歴　	 : 2007/10/31 Ver 001 版数を001とする  by 弥富
'更新履歴　　: 2010/04/16 Rev 10.4.16 閉店店舗対応、帳票SVF化  by 田中
'*************************************************************
Response.Buffer = TRUE 
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp" -->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = GI_STYLESHEET %>">
	<script language="javascript">
	<!--
	//ブラウザの戻るボタンを無効化
		history.forward();
		
	-->
	</script>
<%		
Dim aglngKigyoCd
Dim aplngTenpoCd
Dim agstrTenpoDataTbl()
Dim agstrTenpoDataCnt
Dim agintKBN
Dim agintError
Dim agintHonbuCD
Dim agNengoTbl()
Dim agNengoTbl_B()

'20071031弥富Add_start
Dim agKigyoNameTbl()
Dim agKigyoNameCnt
Dim agKyakusoTbl()
Dim agKyakusoCnt
Dim agAreaTbl()
Dim agAreaCnt
Dim agTiikiTbl()
Dim agTiikiCnt
Dim agSetteiTbl()
Dim agSetteiCnt
Dim aplngIdx
Dim agstrSysDate

Dim agintResultFlg
Dim xKirikaeflag
'20071031弥富Add_end

Dim agintTenpoResultFlg
Dim agintKobetuResultFlg
Dim agintTiikiResultFlg
Dim agintAreaResultFlg
Dim agintKyakusoResultFlg

dim agAllKigyoCd
dim agAllKigyoTenpoCd
Dim apstrKitenbi


	xKirikaeflag = request("frmMeisai")
	call asMain

Sub asMain()
'************************************************************
'ファイル名	 ：sub asmain
'版数		 ：001
'機能概要	 ：メイン処理
'戻り値		 ：無し
'備考　　　　 :
'更新履歴　	 : 2002/01/07 Ver 001 版数を001とする  by 宮城
'*************************************************************
	aglngKigyoCd = Session("wk_ComCD") 
	agstrSysDate = cfSetDatetime

	'基点日取得
	if (afGetHiduke=false) then
		call asErrorHTML
		exit sub
	end if
	'検索条件のFCザー企業ﾃﾞｰﾀ取得
	if (afGetKigyo=false) then
		call asErrorHTML
		exit sub
	end if
	'検索条件の店舗ﾃﾞｰﾀ取得
	if (afGetTenpo=false) then
		call asErrorHTML
		exit sub
	end if
	'検索条件の元号データ取得
	if (afGetNengo()=false) then
		call asErrorHTML
		exit sub
	end if

'20071031弥富Add_start
	'検索条件の客層データ取得
	if (afGetKyakuso()=false) then
		call asErrorHTML
		exit sub
	end if
	
	'検索条件のエリアデータ取得
	if (afGetArea()=false) then
		call asErrorHTML
		exit sub
	end if

	'検索条件の地域データ取得
	if (afGetTiiki()=false) then
		call asErrorHTML
		exit sub
	end if

	'検索条件の設定データ取得
	if (afGetSettei()=false) then
		call asErrorHTML
		exit sub
	end if
'20071031弥富Add_end

	'企業-店舗
	cgstrSecondValueNm= "valTenpo"									'登録店舗リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtTenpo"									'登録店舗リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm= "cntTenpo"									'登録店舗リスト組織上位毎カウント JAVA格納配列名
	call csMoveArray(agKigyoNameTbl,cgintFirst)						'配列セット(企業)
	call csMoveArray(agstrTenpoDataTbl,cgintSecond)					'配列セット(登録店舗)
	call csMakeSecondArray(agintTenpoResultFlg,agKigyoNameCnt,2,3,1,2)	'Java配列セット

	'企業-店舗-個別設定	
	cgstrThirdValueNm = "valSettei"									'個別設定リストボックスVALUE JAVA格納配列名
	cgstrThirdTextNm  = "txtSettei"									'個別設定リストボックスTEXT JAVA格納配列名
	cgstrThirdCountNm = "cntSettei"									'個別設定リスト組織上位毎カウント JAVA格納配列名
	call csMoveArray(agSetteiTbl,cgintThird)						'配列セット(個別設定)
	call csMakeThirdArray(agintKobetuResultFlg,agKigyoNameCnt,2,3,1,0,1,2,3)	'Java配列セット
	
	'企業-店舗-ｴﾘｱ
	cgstrThirdValueNm= "valArea"									'エリアリストボックスVALUE JAVA格納配列名
	cgstrThirdTextNm = "txtArea"									'エリアリストボックスTEXT JAVA格納配列名
	cgstrThirdCountNm= "cntArea"									'エリアリスト組織上位毎カウント JAVA格納配列名
	call csMoveArray(agAreaTbl,cgintThird)							'配列セット(エリア)
	call csMakeThirdArray(agintAreaResultFlg,agKigyoNameCnt,2,3,1,0,1,2,3)	'Java配列セット

	'企業-店舗-地域
	cgstrThirdValueNm= "valTiiki"									'地域リストボックスVALUE JAVA格納配列名
	cgstrThirdTextNm = "txtTiiki"									'地域リストボックスTEXT JAVA格納配列名
	cgstrThirdCountNm= "cntTiiki"									'地域リスト組織上位毎カウント JAVA格納配列名
	call csMoveArray(agTiikiTbl,cgintThird)							'配列セット(地域)
	call csMakeThirdArray(agintTiikiResultFlg,agKigyoNameCnt,2,3,1,0,1,2,3)	'Java配列セット


	'企業-客層
	cgstrSecondValueNm= "valKyakuso"								'客層リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtKyakuso"								'客層リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm= "cntKyakuso"								'客層リスト組織上位毎カウント JAVA格納配列名名
	call csMoveArray(agKyakusoTbl,cgintSecond)						'配列セット(個別設定)
	call csMakeSecondArray(agintKyakusoResultFlg,agKigyoNameCnt,2,0,1,2)	'Java配列セット

	call csChgSecondListValue
	call csChgThirdListValue
	call asSetHTML
	call csOpenSyainSubWin()
	call csOpenJyusyoSubWin()
	call asJavaChk()

end sub

function afGetTenpo()
'************************************************************************
'*  関数名　　: function afGetTenpo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗ﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/11/15 版数を001とする  by 弥富
'************************************************************************
Dim apstrSql		'SQL文
Dim aplngIndex		'ﾙｰﾌﾟｶｳﾝﾀ
Dim xIdx
	afGetTenpo = false

	aplngTenpoCd = Session("wk_BrcCD")

	agintKBN=1


	'店舗ﾏｽﾀからﾃﾞｰﾀ取得	
	agintTenpoResultFlg = cfGetTenpoE252(aglngKigyoCd, apstrKitenbi, 0, agstrTenpoDataCnt, agstrTenpoDataTbl, true)

	select case agintTenpoResultFlg
	case SQL_NG
	'ｴﾗｰ
		agintError = SQL_NG
		call csOutputLogTxt(err.number, "afGetTenpo(meisai.asp):" & err.Description & "【SQL】" & apstrSql, "Error", SESSION("PROCID"))
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		agintError = 1
		exit function
	case SQL_SUCCESS
	end select

	'全企業を変数に格納
	agAllKigyoTenpoCd = ""
	for xIdx = 0 to agstrTenpoDataCnt-1
		if ccur(agstrTenpoDataTbl(1,xIdx)) <> 0 then
			if agAllKigyoTenpoCd = "" then
				agAllKigyoTenpoCd = "'" & agstrTenpoDataTbl(1,xIdx) & "'"
			else 
				agAllKigyoTenpoCd = agAllKigyoTenpoCd & ", " & "'" & agstrTenpoDataTbl(1,xIdx) & "'"
			end if
		end if
	next
	
	if agAllKigyoTenpoCd = "" then
		agintError = 1
		exit function
	end if
	
	afGetTenpo = true

End function

function afGetNengo()
'************************************************************************
'*  関数名　　: function afGetNengo() 
'*  版数　　　: 001
'*  機能概要　: 年号を取得する
'*  引数　　　: 無し
'*  戻り値　　: True:成功,False:失敗
'*  備考　　　:
'*  更新履歴　: 2001/07/12 Ver 1.0.0 版数を001とする  by 志藤
'************************************************************************
dim xTemp
dim apstrSql

on error resume next

	afGetNengo = false
	
	apstrSql = "SELECT 元号名称,開始年月日,終了年月日 FROM M_元号 ORDER BY 生年月日並び順"
	
	select case cfMkArraySearchData(apstrSql,xTemp,agNengoTbl_B,true)
	case SQL_DATA_NONE
		agintError = 11
		exit function
	case SQL_NG
	'エラー
		agintError = SQL_NG
		call csOutputLogTxt(err.number, "afGetNengo(meisai.asp):" & err.Description & "【SQL】" & apstrSql, "Error", SESSION("PROCID"))
		exit function	
	end select

	afGetNengo = true
	
End function

function afGetKigyo()
'************************************************************************
'*  関数名　　: function afGetKigyo() 
'*  版数　　　: 001
'*  機能概要　: FCｻﾞｰ企業名称を取得する
'*  引数　　　: 無し
'*  戻り値　　: True:成功,False:失敗
'*  備考　　　:
'*  更新履歴　: 2007/10/31 Ver 1.0.1  by 弥富
'************************************************************************
dim apstrSql
dim xIdx

on error resume next

	afGetKigyo = false

	agintResultFlg = cfGetKigyoE(aglngKigyoCd, apstrKitenbi, 0, agKigyoNameCnt, agKigyoNameTbl, true)

	select case agintResultFlg
	case SQL_DATA_NONE
		agintError = 10
		exit function
	case SQL_NG
	'エラー
		agintError = SQL_NG
		call csOutputLogTxt(err.number, "afGetKigyo(meisai.asp):" & err.Description & "【SQL】" & apstrSql, "Error", SESSION("PROCID"))
		exit function	
	end select
	'全企業を変数に格納
	agAllKigyoCd = Session("wk_ComCD")
	for xIdx = 0 to (agKigyoNameCnt - 1)
		if ccur(agKigyoNameTbl(2,xIdx)) <> -99 and ccur(agKigyoNameTbl(2,xIdx)) <>0 then
			agAllKigyoCd = agAllKigyoCd & ", " & agKigyoNameTbl(2,xIdx)
		end if
	next 
	afGetKigyo = true
	
End function

function afGetKyakuso()
'************************************************************************
'*  関数名　　: function afGetKyakuso() 
'*  版数　　　: 001
'*  機能概要　: 客層を取得する
'*  引数　　　: 無し
'*  戻り値　　: True:成功,False:失敗
'*  備考　　　:
'*  更新履歴　: 2007/10/31 Ver 1.0.1  by 弥富
'************************************************************************
dim apstrSql

on error resume next

	afGetKyakuso = false

	'apstrSql = "SELECT 企業CD,客層CD,客層名称 FROM M_客層 "
	'apstrSql = apstrSql & " WHERE 企業CD IN (SELECT 企業CD FROM M_店舗 WHERE FCｻﾞｰ企業CD=" & aglngKigyoCd & " OR 企業CD = " & aglngKigyoCd & ")"

	apstrSql = "SELECT 0,客層CD,客層名称 FROM M_客層 "
	apstrSql = apstrSql & " WHERE 企業CD = " & aglngKigyoCd
	apstrSql = apstrSql & " union "
	apstrSql = apstrSql & " SELECT 企業CD,客層CD,客層名称 FROM M_客層 "
	apstrSql = apstrSql & " WHERE 企業CD IN (" & agAllKigyoCd & ")"

	agintKyakusoResultFlg =cfMkArraySearchData(apstrSql,agKyakusoCnt,agKyakusoTbl,true)
	select case agintKyakusoResultFlg
	case SQL_DATA_NONE
		agintError = 12
		exit function
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetKyakuso(meisai.asp):" & err.Description & "【SQL】" & apstrSql, "Error", SESSION("PROCID"))
		agintError = SQL_NG
		exit function	
	end select
	
	afGetKyakuso = true
	
End function

function afGetArea()
'************************************************************************
'*  関数名　　: function afGetArea() 
'*  版数　　　: 001
'*  機能概要　: エリアを取得する
'*  引数　　　: 無し
'*  戻り値　　: True:成功,False:失敗
'*  備考　　　:
'*  更新履歴　: 2007/10/31 Ver 1.0.1  by 弥富
'************************************************************************
dim apstrSql

on error resume next

	afGetArea = false
	
	'apstrSql = "SELECT 企業CD,ｴﾘｱCD,ｴﾘｱ名称 FROM M_ｴﾘｱ "
	'apstrSql = apstrSql & " WHERE 企業CD IN (SELECT 企業CD FROM M_店舗 WHERE FCｻﾞｰ企業CD=" & aglngKigyoCd & " OR 企業CD = " & aglngKigyoCd & ")"
	
	apstrSql = " SELECT 0 as 企業CD,RIGHT('0000000' + CONVERT(Varchar, M_ｴﾘｱ.企業CD), 8)"
	apstrSql = apstrSql & "       + RIGHT('000' + CONVERT(Varchar, M_ｴﾘｱ.店舗CD), 4),ｴﾘｱCD,ｴﾘｱ名称 FROM M_ｴﾘｱ "
	apstrSql = apstrSql & " WHERE RIGHT('0000000' + CONVERT(Varchar, M_ｴﾘｱ.企業CD), 8)"
	apstrSql = apstrSql & "       + RIGHT('000' + CONVERT(Varchar, M_ｴﾘｱ.店舗CD), 4) IN (" & agAllKigyoTenpoCd & ")"
	apstrSql = apstrSql & " AND 企業CD=" & aglngKigyoCd 
	apstrSql = apstrSql & " union "
	apstrSql = apstrSql & " SELECT 企業CD,RIGHT('0000000' + CONVERT(Varchar, M_ｴﾘｱ.企業CD), 8)"
	apstrSql = apstrSql & "       + RIGHT('000' + CONVERT(Varchar, M_ｴﾘｱ.店舗CD), 4),ｴﾘｱCD,ｴﾘｱ名称 FROM M_ｴﾘｱ "
	apstrSql = apstrSql & " WHERE RIGHT('0000000' + CONVERT(Varchar, M_ｴﾘｱ.企業CD), 8)"
	apstrSql = apstrSql & "       + RIGHT('000' + CONVERT(Varchar, M_ｴﾘｱ.店舗CD), 4) IN (" & agAllKigyoTenpoCd & ")"
	apstrSql = apstrSql & " AND 企業CD<>" & aglngKigyoCd 

	agintAreaResultFlg=cfMkArraySearchData(apstrSql,agAreaCnt,agAreaTbl,true)
	select case agintAreaResultFlg
	case SQL_DATA_NONE
		agintError = 13
		exit function
	case SQL_NG
	'エラー
		agintError = SQL_NG
		call csOutputLogTxt(err.number, "afGetArea(meisai.asp):" & err.Description & "【SQL】" & apstrSql, "Error", SESSION("PROCID"))
		exit function
	end select
	
	afGetArea = true
	
End function

function afGetTiiki()
'************************************************************************
'*  関数名　　: function afGetTiiki() 
'*  版数　　　: 001
'*  機能概要　: 地域を取得する
'*  引数　　　: 無し
'*  戻り値　　: True:成功,False:失敗
'*  備考　　　:
'*  更新履歴　: 2007/10/31 Ver 1.0.1  by 弥富
'************************************************************************
dim apstrSql

on error resume next

	afGetTiiki = false
	
'	apstrSql = "SELECT 企業CD,地域CD,地域名称 FROM M_店舗住所 "
'	apstrSql = apstrSql & " WHERE 企業CD IN (SELECT 企業CD FROM M_店舗 WHERE FCｻﾞｰ企業CD=" & aglngKigyoCd & " OR 企業CD = " & aglngKigyoCd & ")"

	apstrSql = "SELECT 0 as 企業CD,RIGHT('0000000' + CONVERT(Varchar, M_店舗住所.企業CD), 8)"
	apstrSql = apstrSql & "       + RIGHT('000' + CONVERT(Varchar, M_店舗住所.店舗CD), 4),地域CD,地域名称 FROM M_店舗住所 "
	apstrSql = apstrSql & " WHERE RIGHT('0000000' + CONVERT(Varchar, M_店舗住所.企業CD), 8)"
	apstrSql = apstrSql & "       + RIGHT('000' + CONVERT(Varchar, M_店舗住所.店舗CD), 4) IN (" & agAllKigyoTenpoCd & ")"
	apstrSql = apstrSql & " AND   企業CD=" & aglngKigyoCd 
	apstrSql = apstrSql & " union "
	apstrSql = apstrSql & " SELECT 企業CD,RIGHT('0000000' + CONVERT(Varchar, M_店舗住所.企業CD), 8)"
	apstrSql = apstrSql & "       + RIGHT('000' + CONVERT(Varchar, M_店舗住所.店舗CD), 4),地域CD,地域名称 FROM M_店舗住所 "
	apstrSql = apstrSql & " WHERE RIGHT('0000000' + CONVERT(Varchar, M_店舗住所.企業CD), 8)"
	apstrSql = apstrSql & "       + RIGHT('000' + CONVERT(Varchar, M_店舗住所.店舗CD), 4) IN (" & agAllKigyoTenpoCd & ")"
	apstrSql = apstrSql & " AND   企業CD<>" & aglngKigyoCd 

	agintTiikiResultFlg = cfMkArraySearchData(apstrSql,agTiikiCnt,agTiikiTbl,true)
	select case agintTiikiResultFlg
	case SQL_DATA_NONE
		agintError = 14
		exit function
	case SQL_NG
	'エラー
		agintError = SQL_NG
		call csOutputLogTxt(err.number, "afGetTiiki(meisai.asp):" & err.Description & "【SQL】" & apstrSql, "Error", SESSION("PROCID"))
		exit function	
	end select
	
	afGetTiiki = true
	
End function

function afGetSettei()
'************************************************************************
'*  関数名　　: function afGetSettei() 
'*  版数　　　: 001
'*  機能概要　: 設定を取得する
'*  引数　　　: 無し
'*  戻り値　　: True:成功,False:失敗
'*  備考　　　:
'*  更新履歴　: 2007/10/31 Ver 1.0.1  by 弥富
'************************************************************************
dim xTemp
dim apstrSql

on error resume next

	afGetSettei = false
	
'	apstrSql = "SELECT M_顧客分析個別設定.企業CD,M_顧客分析個別設定.店舗CD,M_顧客分析個別設定.分析設定名称,M_顧客分析個別設定.設定番号, "
'	apstrSql = apstrSql & " CASE WHEN M_店舗.店舗区分 = 1 THEN '' ELSE M_店舗.店舗名称 END AS 店舗名称 "
'	apstrSql = apstrSql & " FROM M_顧客分析個別設定 LEFT JOIN M_店舗 ON "
'	apstrSql = apstrSql & " M_顧客分析個別設定.企業CD = M_店舗.企業CD AND "
'	apstrSql = apstrSql & " M_顧客分析個別設定.店舗CD = M_店舗.店舗CD "
'	apstrSql = apstrSql & " WHERE M_顧客分析個別設定.企業CD IN (SELECT 企業CD FROM M_店舗 WHERE FCｻﾞｰ企業CD=" & aglngKigyoCd & " OR 企業CD = " & aglngKigyoCd & ")"

	apstrSql = "SELECT case when M_顧客分析個別設定.企業CD=" & aglngKigyoCd & " then 0 else M_顧客分析個別設定.企業CD end as 企業CD,"
	apstrSql = apstrSql & " '0' as 店舗CD,M_顧客分析個別設定.設定番号,"
	apstrSql = apstrSql & " CASE WHEN M_店舗.店舗区分=1 THEN 分析設定名称 ELSE 分析設定名称 + '(' + M_店舗.店舗名称 + ')' END AS 設定名称,"
	apstrSql = apstrSql & " M_店舗.店舗CD as subOdr, "
	apstrSql = apstrSql & " case when M_顧客分析個別設定.企業CD=" & aglngKigyoCd & " then -99 else M_顧客分析個別設定.企業CD end AS 表示順"
	apstrSql = apstrSql & " FROM M_顧客分析個別設定  "
	apstrSql = apstrSql & " LEFT JOIN M_店舗 "
	apstrSql = apstrSql & "   ON  M_顧客分析個別設定.企業CD = M_店舗.企業CD "
	apstrSql = apstrSql & "   AND M_顧客分析個別設定.店舗CD = M_店舗.店舗CD "
	apstrSql = apstrSql & " WHERE M_顧客分析個別設定.企業CD=" & aglngKigyoCd
	apstrSql = apstrSql & "      or (M_顧客分析個別設定.企業CD in  "
	apstrSql = apstrSql & "        (" & agAllKigyoCd & ")"
	apstrSql = apstrSql & " and (   M_顧客分析個別設定.店舗CD=1"
	apstrSql = apstrSql & "      or RIGHT('0000000' + CONVERT(Varchar, M_顧客分析個別設定.企業CD), 8)"
	apstrSql = apstrSql & "       + RIGHT('000' + CONVERT(Varchar, M_顧客分析個別設定.店舗CD), 4) in "
	apstrSql = apstrSql & "        (" & agAllKigyoTenpoCd & ")))"
	apstrSql = apstrSql & " union "
	apstrSql = apstrSql & " SELECT case when M_店舗.企業CD=" & aglngKigyoCd & " then 0 else M_店舗.企業CD end as 企業CD,(RIGHT('0000000' + CONVERT(Varchar, M_店舗.企業CD), 8)"
	apstrSql = apstrSql & "       + RIGHT('000' + CONVERT(Varchar, M_店舗.店舗CD), 4)),"
	apstrSql = apstrSql & " isnull (個別設定_店舗.設定番号,個別設定_共通.設定番号) as 設定番号,"
	apstrSql = apstrSql & " isnull (個別設定_店舗.分析設定名称,個別設定_共通.分析設定名称),"
	apstrSql = apstrSql & " M_店舗.店舗CD as subOdr, "
	apstrSql = apstrSql & " case when M_店舗.企業CD=" & aglngKigyoCd & " then 0 else M_店舗.企業CD end AS 表示順"
	apstrSql = apstrSql & " FROM M_店舗 "
	apstrSql = apstrSql & " left join M_顧客分析個別設定 個別設定_店舗 "
	apstrSql = apstrSql & "   on  M_店舗.企業CD=個別設定_店舗.企業CD "
	apstrSql = apstrSql & "   AND M_店舗.店舗CD=個別設定_店舗.店舗CD "
	apstrSql = apstrSql & " left join M_顧客分析個別設定 個別設定_共通 "
	apstrSql = apstrSql & "  on  M_店舗.企業CD=個別設定_共通.企業CD "
	apstrSql = apstrSql & "  AND 個別設定_共通.店舗CD=1 "
	apstrSql = apstrSql & " WHERE (RIGHT('0000000' + CONVERT(Varchar, M_店舗.企業CD), 8)"
	apstrSql = apstrSql & "       + RIGHT('000' + CONVERT(Varchar, M_店舗.店舗CD), 4) IN "
	apstrSql = apstrSql & "        (" & agAllKigyoTenpoCd & ")"
	apstrSql = apstrSql & "   AND M_店舗.店舗区分=0 )" 
	apstrSql = apstrSql & " ORDER BY 表示順, 企業CD, 店舗CD, subOdr, 設定番号 "  

	agintKobetuResultFlg = cfMkArraySearchData(apstrSql,agSetteiCnt,agSetteiTbl,true)
	select case agintKobetuResultFlg
	case SQL_DATA_NONE
		agintError = 15
		exit function
	case SQL_NG
	'エラー
		agintError = SQL_NG
		call csOutputLogTxt(err.number, "afGetSettei(meisai.asp):" & err.Description & "【SQL】" & apstrSql, "Error", SESSION("PROCID"))
		exit function
	end select
	
	'agSetteiCnt = xTemp
	
	afGetSettei = true
	
End function
function afGetHiduke()
'************************************************************************
'*  関数名　　: function afGetHiduke() 
'*  版数　　　: 001
'*  機能概要　: 基点日取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/04/16 Ver 001 版数を001とする  by 田中
'************************************************************************
	
	Select Case cfGetKijunbi(aglngKigyoCd,apstrKitenbi,true)
	case SQL_NG
	'ｴﾗｰ
		agintError = SQL_NG
		call csOutputLogTxt(err.number, "afGetHiduke(meisai.asp):" & err.Description, "Error", SESSION("PROCID"))
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		agintError = 15
		exit function
	case SQL_SUCCESS
	end select

	afGetHiduke = true

End function

Function cfGetTenpoE252(vlngKigyoCd, vstrDateF, vTenpoKbn, rintTenpoDataCnt, rstrTenpoData, vblnSetsuzoku)
'************************************************************************
'*  関数名　　  : Function cfGetTenpoE252() 
'*  版数　　　  : 001
'*  機能概要　  : ジー店舗配列を取得 ※ザー機能(PGIDの末尾が"2")で使用
'*  引数　　　	: vlngKigyoCd         ：ログイン企業CD
'*      　　　	: vstrDateF           ：閉店店舗基準日
'*      　　　	: vTenpoKbn           ：0:店舗 1:店舗・本部 2:店舗・配送 3:本部・配送 引数無：全て 
'*      　　　	: (戻)rintTenpoDataCnt：店舗データ配列数
'*      　　　	: (戻)rstrTenpoData   ：店舗データ配列
'*              : vblnSetsuzoku       ：true(接続要),false(接続不要)
'*  戻り値　　	: SQL_SUCCESS:成功 、SQL_NG:失敗、SQL_DATA_NONE:データなし
'*  備考　　　	: 
'*  更新履歴　　: 2010/02/08 Rev 10.2.8 新規登録 by M.Iiduka
'************************************************************************
    Dim xSql				'SQL文

	xSql = ""
	'"選択なし"分
	xSql = xSql & "SELECT 0 AS 企業CD"
	xSql = xSql & "     , '0' AS 店舗CD"
	xSql = xSql & "     , '選択なし'"
	xSql = xSql & "     , -99 AS 表示順1"
	xSql = xSql & "     , 0 AS 表示順2"
	xSql = xSql & "     , '0' AS 店舗CD2"
	
	xSql = xSql & " UNION "
	xSql = xSql & " SELECT 0 AS 企業CD"
	xSql = xSql & "     , RIGHT('0000000' + CONVERT(VARCHAR,M_店舗.企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4) AS 店舗CD"
	xSql = xSql & "     , M_店舗.店舗名称"
	xSql = xSql & "     , -99 AS 表示順1"
	xSql = xSql & "     , 0 AS 表示順2"
	xSql = xSql & "     , CASE WHEN M_店舗.企業CD = " & vlngKigyoCd
	xSql = xSql & "	      THEN '0000000' + RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4)"
	xSql = xSql & "	      ELSE RIGHT('0000000' + CONVERT(VARCHAR,M_店舗.企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4) END AS 店舗CD2"
	xSql = xSql & "  FROM M_店舗"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_店舗詳細"
	xSql = xSql & "    ON M_店舗.企業CD = M_店舗詳細.企業CD"
	xSql = xSql & "   AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_企業修正"
	xSql = xSql & "    ON M_店舗.企業CD = M_企業修正.企業CD"
	xSql = xSql & " WHERE M_店舗.企業CD = " & vlngKigyoCd
	Select Case CStr(vTenpoKbn)
	Case "0" '店舗
		xSql = xSql & " AND M_店舗.店舗区分 = 0 "
	Case "1" '店舗+本部
		xSql = xSql & " AND ( M_店舗.店舗区分 = 0 OR M_店舗.店舗区分 = 1 ) "
	Case "2" '店舗+配送
		xSql = xSql & " AND ( M_店舗.店舗区分 = 0 OR M_店舗.店舗区分 = 2 ) "
	Case "3" '本部+配送
		xSql = xSql & " AND ( M_店舗.店舗区分 = 1 OR M_店舗.店舗区分 = 2 ) "
	End Select
	xSql = xSql & "   AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
	xSql = xSql & "             THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	xSql = xSql & "             ELSE '9999/99/99' END)>='" & vstrDateF & "'"
	xSql = xSql & " UNION "
	xSql = xSql & "SELECT 0 AS 企業CD"
	xSql = xSql & "     , RIGHT('0000000' + CONVERT(VARCHAR,M_店舗.企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4) AS 店舗CD"
	xSql = xSql & "     , M_店舗.店舗名称"
	xSql = xSql & "     , -99 AS 表示順1"
	xSql = xSql & "     , 1 AS 表示順2"
	xSql = xSql & "     , CASE WHEN M_店舗.企業CD = " & vlngKigyoCd
	xSql = xSql & "	      THEN '0000000' + RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4)"
	xSql = xSql & "	      ELSE RIGHT('0000000' + CONVERT(VARCHAR,M_店舗.企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4) END AS 店舗CD2"
	xSql = xSql & "  FROM M_店舗"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_店舗詳細"
	xSql = xSql & "    ON M_店舗.企業CD = M_店舗詳細.企業CD"
	xSql = xSql & "   AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_企業修正"
	xSql = xSql & "    ON M_店舗.企業CD = M_企業修正.企業CD"
	xSql = xSql & " WHERE FCｻﾞｰ企業CD=" & vlngKigyoCd
	Select Case CStr(vTenpoKbn)
	Case "0" '店舗
		xSql = xSql & " AND M_店舗.店舗区分 = 0 "
	Case "1" '店舗+本部
		xSql = xSql & " AND ( M_店舗.店舗区分 = 0 OR M_店舗.店舗区分 = 1 ) "
	Case "2" '店舗+配送
		xSql = xSql & " AND ( M_店舗.店舗区分 = 0 OR M_店舗.店舗区分 = 2 ) "
	Case "3" '本部+配送
		xSql = xSql & " AND ( M_店舗.店舗区分 = 1 OR M_店舗.店舗区分 = 2 ) "
	End Select
	xSql = xSql & "   AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
	xSql = xSql & "             THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	xSql = xSql & "             ELSE '9999/99/99' END)>='" & vstrDateF & "'"
	'通常分
	xSql = xSql & " UNION "
	xSql = xSql & "SELECT M_店舗.企業CD"
	xSql = xSql & "     , '0' AS 店舗CD"
	xSql = xSql & "     , '選択なし'"
	xSql = xSql & "     , 0 AS 表示順1"
	xSql = xSql & "     , 0 AS 表示順2"
	xSql = xSql & "     , '0' AS 店舗CD2"
	xSql = xSql & "  FROM M_店舗"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_店舗詳細"
	xSql = xSql & "    ON M_店舗.企業CD = M_店舗詳細.企業CD"
	xSql = xSql & "   AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_企業修正"
	xSql = xSql & "    ON M_店舗.企業CD = M_企業修正.企業CD"
	xSql = xSql & " WHERE M_店舗.企業CD = " & vlngKigyoCd
	Select Case CStr(vTenpoKbn)
	Case "0" '店舗
		xSql = xSql & " AND M_店舗.店舗区分 = 0 "
	Case "1" '店舗+本部
		xSql = xSql & " AND ( M_店舗.店舗区分 = 0 OR M_店舗.店舗区分 = 1 ) "
	Case "2" '店舗+配送
		xSql = xSql & " AND ( M_店舗.店舗区分 = 0 OR M_店舗.店舗区分 = 2 ) "
	Case "3" '本部+配送
		xSql = xSql & " AND ( M_店舗.店舗区分 = 1 OR M_店舗.店舗区分 = 2 ) "
	End Select
	xSql = xSql & " UNION "
	xSql = xSql & "SELECT M_店舗.企業CD"
	xSql = xSql & "     , RIGHT('0000000' + CONVERT(VARCHAR,M_店舗.企業CD),8) + RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4) AS 店舗CD"
	xSql = xSql & "     , M_店舗.店舗名称"
	xSql = xSql & "     , 0 AS 表示順1"
	xSql = xSql & "     , 0 AS 表示順2"
	xSql = xSql & "     , CASE WHEN M_店舗.企業CD = " & vlngKigyoCd
	xSql = xSql & "	      THEN '0000000' + RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4)"
	xSql = xSql & "	      ELSE RIGHT('0000000' + CONVERT(VARCHAR,M_店舗.企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4) END AS 店舗CD2"
	xSql = xSql & "  FROM M_店舗"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_店舗詳細"
	xSql = xSql & "    ON M_店舗.企業CD = M_店舗詳細.企業CD"
	xSql = xSql & "   AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_企業修正"
	xSql = xSql & "    ON M_店舗.企業CD = M_企業修正.企業CD"
	xSql = xSql & " WHERE M_店舗.企業CD = " & vlngKigyoCd
	Select Case CStr(vTenpoKbn)
	Case "0" '店舗
		xSql = xSql & " AND M_店舗.店舗区分 = 0 "
	Case "1" '店舗+本部
		xSql = xSql & " AND ( M_店舗.店舗区分 = 0 OR M_店舗.店舗区分 = 1 ) "
	Case "2" '店舗+配送
		xSql = xSql & " AND ( M_店舗.店舗区分 = 0 OR M_店舗.店舗区分 = 2 ) "
	Case "3" '本部+配送
		xSql = xSql & " AND ( M_店舗.店舗区分 = 1 OR M_店舗.店舗区分 = 2 ) "
	End Select
	xSql = xSql & "   AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
	xSql = xSql & "             THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	xSql = xSql & "             ELSE '9999/99/99' END)>='" & vstrDateF & "'"
	xSql = xSql & " UNION "
	xSql = xSql & "SELECT M_店舗.企業CD"
	xSql = xSql & "     , '0' AS 店舗CD"
	xSql = xSql & "     , '選択なし'"
	xSql = xSql & "     , M_店舗.企業CD AS 表示順1"
	xSql = xSql & "     , 1 AS 表示順2"
	xSql = xSql & "     , '0' AS 店舗CD2"
	xSql = xSql & "  FROM M_店舗"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_店舗詳細"
	xSql = xSql & "    ON M_店舗.企業CD = M_店舗詳細.企業CD"
	xSql = xSql & "   AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_企業修正"
	xSql = xSql & "    ON M_店舗.企業CD = M_企業修正.企業CD"
	xSql = xSql & " WHERE FCｻﾞｰ企業CD = " & vlngKigyoCd
	Select Case CStr(vTenpoKbn)
	Case "0" '店舗
		xSql = xSql & " AND M_店舗.店舗区分 = 0 "
	Case "1" '店舗+本部
		xSql = xSql & " AND ( M_店舗.店舗区分 = 0 OR M_店舗.店舗区分 = 1 ) "
	Case "2" '店舗+配送
		xSql = xSql & " AND ( M_店舗.店舗区分 = 0 OR M_店舗.店舗区分 = 2 ) "
	Case "3" '本部+配送
		xSql = xSql & " AND ( M_店舗.店舗区分 = 1 OR M_店舗.店舗区分 = 2 ) "
	End Select
	xSql = xSql & " UNION "
	xSql = xSql & "SELECT M_店舗.企業CD"
	xSql = xSql & "     , RIGHT('0000000' + CONVERT(VARCHAR,M_店舗.企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4) AS 店舗CD"
	xSql = xSql & "     , M_店舗.店舗名称"
	xSql = xSql & "     , M_店舗.企業CD AS 表示順1"
	xSql = xSql & "     , 1 AS 表示順2"
	xSql = xSql & "     , CASE WHEN M_店舗.企業CD = " & vlngKigyoCd
	xSql = xSql & "	      THEN '0000000' + RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4)"
	xSql = xSql & "	      ELSE RIGHT('0000000' + CONVERT(VARCHAR,M_店舗.企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4) END AS 店舗CD2"
	xSql = xSql & "  FROM M_店舗"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_店舗詳細"
	xSql = xSql & "    ON M_店舗.企業CD = M_店舗詳細.企業CD"
	xSql = xSql & "   AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_企業修正"
	xSql = xSql & "    ON M_店舗.企業CD = M_企業修正.企業CD"
	xSql = xSql & " WHERE FCｻﾞｰ企業CD = " & vlngKigyoCd
	Select Case CStr(vTenpoKbn)
	Case "0" '店舗
		xSql = xSql & " AND M_店舗.店舗区分 = 0 "
	Case "1" '店舗+本部
		xSql = xSql & " AND ( M_店舗.店舗区分 = 0 OR M_店舗.店舗区分 = 1 ) "
	Case "2" '店舗+配送
		xSql = xSql & " AND ( M_店舗.店舗区分 = 0 OR M_店舗.店舗区分 = 2 ) "
	Case "3" '本部+配送
		xSql = xSql & " AND ( M_店舗.店舗区分 = 1 OR M_店舗.店舗区分 = 2 ) "
	End Select
	xSql = xSql & "   AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
	xSql = xSql & "             THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	xSql = xSql & "             ELSE '9999/99/99' END)>='" & vstrDateF & "' "
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       表示順1"
	xSql = xSql & "     , 表示順2"
	xSql = xSql & "     , 企業CD"
	xSql = xSql & "     , 店舗CD"

	Select Case cfMkArraySearchData(xSql, rintTenpoDataCnt, rstrTenpoData, vblnSetsuzoku)
	Case SQL_NG
		Exit Function
	Case SQL_DATA_NONE
		cfGetTenpoE252 = SQL_DATA_NONE
		Exit Function
	End Select
	
	cfGetTenpoE252 = SQL_SUCCESS
End Function

sub asSetHTML
'************************************************************
'*ファイル名		：sub asSetHTML
'*版数			：001
'*機能概要		：検索結果HTML表示
'*戻り値			：無し
'*備考         　:
'*更新履歴       :2002/01/07 Ver 001 版数を001とする  by 宮城
'************************************************************
Dim i
Dim apintidx
%>
	<body onload="asjGetCookie();afChgKigyo();" >
	<form name="frmMeisai" method="post" target="fraMeisai" onsubmit="return false" action="crw.asp">
	<table><tr><td></td></tr></table>
	<table align="center" CELLSPACING="0" CELLPADDING="0">
	<tr>
	<td>
<!--20071031弥富Add_start-->
	<table WIDTH="800px" align="left" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = GI_TABLE_BORDERCOLOR %>" bordercolordark="<% = GI_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GI_TABLE_BORDERCOLORLIGHT %>">
		<tr>
		    <td align="left" rowspan=2 style="width:10%" bgcolor="<% = GI_TABLE_TITLE %>" nowrap height="23px">
				<font color="white">出力条件</font>
			</td>
			<td align="left" WIDTH="100px" bgcolor="<% = GI_TABLE_TITLE %>" nowrap height="23px">
				<font color="white">出力単位</font>
			</td>
			<td  WIDTH="250px" bgcolor="<% = GI_TABLE_FIELD %>">
				<input type="radio" name="rdoUnit" value="0" onclick="selUnit.value=this.value; frmMeisai.rdoPage[0].disabled=false; frmMeisai.rdoPage[1].disabled=true; frmMeisai.rdoPage[2].disabled=true; frmMeisai.rdoPage[0].checked=true;frmMeisai.selPage.value=0;" >店舗
				<input type="radio" name="rdoUnit" value="1" onclick="selUnit.value=this.value; frmMeisai.rdoPage[0].disabled=false; frmMeisai.rdoPage[1].disabled=false; frmMeisai.rdoPage[2].disabled=true; frmMeisai.rdoPage[0].checked=true;frmMeisai.selPage.value=0;" >エリア
				<input type="radio" name="rdoUnit" value="2" onclick="selUnit.value=this.value; frmMeisai.rdoPage[0].disabled=false; frmMeisai.rdoPage[1].disabled=false; frmMeisai.rdoPage[2].disabled=false; frmMeisai.rdoPage[0].checked=true;frmMeisai.selPage.value=0;">地域
				<input type="hidden" name="selUnit" value="0">
			</td>
			<td align="left" WIDTH="100px" bgcolor="<% = GI_TABLE_TITLE %>" nowrap>
				<font color="white">改頁</font>
			</td>
			<td WIDTH="200px" bgcolor="<% = GI_TABLE_FIELD %>">
				<input type="radio" name="rdoPage" value="0" onclick="selPage.value=this.value;" checked>店舗
				<input type="radio" name="rdoPage" value="1" onclick="selPage.value=this.value;">エリア
				<input type="radio" name="rdoPage" value="2" onclick="selPage.value=this.value;">地域
				<input type="hidden" name="selPage" value="0">
			</td>	
		</tr>
	    <tr>
			<td align="left" WIDTH="100px" bgcolor="<% = GI_TABLE_TITLE %>" nowrap>
				<font color="white">出力順</font>
			</td>
			<td nowrap WIDTH="*" bgcolor="<% = GI_TABLE_FIELD %>" >
				<input type="radio" name="rdoSort" value="0" onclick="selSort.value=this.value;" checked>氏名順
				<input type="radio" name="rdoSort" value="1" onclick="selSort.value=this.value;">Ｒ順
				<input type="radio" name="rdoSort" value="2" onclick="selSort.value=this.value;">Ｆ順
				<input type="radio" name="rdoSort" value="3" onclick="selSort.value=this.value;">Ｍ順
				<input type="radio" name="rdoSort" value="4" onclick="selSort.value=this.value;">総合順
				<input type="hidden" name="selSort" value="0">
			</td>
			<td align="left" WIDTH="100px" bgcolor="<% = GI_TABLE_TITLE %>" nowrap height="23px">
				<font color="white">昇順降順</font>
			</td>
			<td bgcolor="<% = GI_TABLE_FIELD %>"  nowrap>
				<input type="radio" name="rdoAsort" value="0" onclick="selAsort.value=this.value;" checked>昇順
				<input type="radio" name="rdoAsort" value="1" onclick="selAsort.value=this.value;">降順
				<input type="hidden" name="selAsort" value="0">
			</td>
	
		</tr>
	</table>
	</td>
	</tr>
<!--20071031弥富Add_end-->
	<tr>
	<td>
	<table WIDTH="800px" align="left" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = GI_TABLE_BORDERCOLOR %>" bordercolordark="<% = GI_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GI_TABLE_BORDERCOLORLIGHT %>">
		<tr>
<!--20071031弥富Add_start-->
			<td style="width:10%" rowspan=17 bgcolor="<% = GI_TABLE_TITLE %>" align="left">
				<font color="white">絞込検索</font>
			</td>
<!--20071031弥富Add_end-->
		<!--<table WIDTH="700px" align="left" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = GI_TABLE_BORDERCOLOR %>" bordercolordark="<% = GI_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GI_TABLE_BORDERCOLORLIGHT %>">-->
			<td width="*" colspan="4" align="center" bgcolor="<% = GI_TABLE_TITLE %>" nowrap><font color="white"><strong>顧客情報</strong></font></td>		
			</td>
		</tr>
<!--20071031弥富Add_start-->
		<tr height="20px">
			<td width="*" align="left" bgcolor="<% = GI_TABLE_TITLE %>" nowrap>
				<font color="white">企業名(E)</font>
			</td>
			<td width="*" bgcolor="<% = GI_TABLE_FIELD %>" height="21px" colspan="3">
				<select name="selKigyo" onchange="afChgKigyo();" style="width:40%;">

<%
	call csMakeList(agKigyoNameTbl,2,1,NULL,false,agKigyoNameCnt)
%>

				</select>
				<input type="hidden" name="hidKigyoName" value="">
			</td>
<!--20071031弥富Add_end-->
		</tr>
		<tr height="20px">
			<td width="80px" align="left" bgcolor="<% = GI_TABLE_TITLE %>" nowrap><font color="white">顧客コード</font></td>
			<td width="250px" bgcolor="<% = GI_TABLE_FIELD %>">
				<input type="text" name="txtKokyakuCD" maxlength="4" style="text-align:right;WIDTH: 70px">
			</td>
			<td WIDTH="80px" align="left" bgcolor="<% = GI_TABLE_TITLE %>" nowrap>
				<font color="white">登録店舗</font>
			</td>
			<td WIDTH="250px" bgcolor="<% = GI_TABLE_FIELD %>" height="21px">
				<select name="selKokyakuTenpo"onchange="afChgTenpo();" style="width:100%">
				</select>
			</td>
		</tr>	
		<tr>
			<td width=* align="left" bgcolor="<% = GI_TABLE_TITLE %>"><font color="white">生年月日</font></td>
			<td bgcolor="<% = GI_TABLE_FIELD %>" colspan="3">
				<table>
				<tr>
				<td width="250px">
				<select name="selFromNengo" onchange="afGetYoubiBirthFrom();">
					<option value=""></option>
					<%for i=0 to ubound(agNengoTbl_B,2)%>
						<OPTION value="<%=agNengoTbl_B(1,i) & agNengoTbl_B(2,i)%>"><%=agNengoTbl_B(0,i)%></OPTION>
					<%next%>
				</select>
				<input type="hidden" name="hidBirthYearFrom" value="">
				<input type="text" name="txtBirthYearFrom" maxlength="2" style="text-align:right;WIDTH: 22px" value="" onchange="afGetYoubiBirthFrom();">年
				<select name="selBirthMonthFrom" onchange="afGetYoubiBirthFrom();">
					<option value="0"></option>
				<%for apintIdx = 1 to 12%>
					<option value=<% = right("00" & cstr(apintIdx),2) %>><%=apintIdx%></option>
				<%next%>
				</select>月
				<select name="selBirthDayFrom" onchange="afGetYoubiBirthFrom();">
					<option value="0"></option>
				<%	for apintIdx = 1 to 31%>
					<option value=<% = right("00" & cstr(apintIdx),2) %>><%=apintIdx%></option>
				<%next%>	
				</select>日<label id="BirthFrom"> 　 </label>
				</td>
				<td  width="50px">
				<label>　～　</label>
				</td>
				<td width="250px">
				<select name="selToNengo" onchange="afGetYoubiBirthTo();">
					<option value=""></option>
					<%for i=0 to ubound(agNengoTbl_B,2)%>
						<OPTION value="<%=agNengoTbl_B(1,i) & agNengoTbl_B(2,i)%>"><%=agNengoTbl_B(0,i)%></OPTION>
					<%next%>
				</select>
				<input type="hidden" name="hidBirthYearTo" value="">
				<input type="text" name="txtBirthYearTo" maxlength="2" style="text-align:right;WIDTH: 22px" value="" onchange="afGetYoubiBirthTo();">年
				<select name="selBirthMonthTo" onchange="afGetYoubiBirthTo();">
					<option value="0"></option>
				<%for apintIdx = 1 to 12%>
					<option value=<% = right("00" & cstr(apintIdx),2) %>><%=apintIdx%></option>
				<%next%>
				</select>月
				<select name="selBirthDayTo" onchange="afGetYoubiBirthTo();">
					<option value="0"></option>
				<%	for apintIdx = 1 to 31%>
					<option value=<% = right("00" & cstr(apintIdx),2) %>><%=apintIdx%></option>
				<%next%>	
				</select>日<label id="BirthTo"></label>
				</td>
				</tr>
				</table>
			</td>
		</tr>
		<tr height="20px">
			<td width=* align="left" bgcolor="<% = GI_TABLE_TITLE %>" nowrap><font color="white">誕生月</font></td>
			<td bgcolor="<% = GI_TABLE_FIELD %>">
				<select name="selTanjyoMonth">
					<option value="0"></option>
				<%for apintIdx = 1 to 12%>
					<option value=<% = right("00" & cstr(apintIdx),2) %>><%=apintIdx%></option>
				<%next%>
				</select>月
			</td>
			<td width=* align="left" bgcolor="<% = GI_TABLE_TITLE %>" nowrap><font color="white">性別</font></td>
			<td bgcolor="<% = GI_TABLE_FIELD %>" >
				<select name="selSeibetu">
					<option value="NOSELECT"></option>
					<option value="0">男性</option>
					<option value="1">女性</option>
				</select>
			</td>
		</tr>
		
		<tr height="20px">
			<td width=* align="left" bgcolor="<% = GI_TABLE_TITLE %>" nowrap><font color="white">住所</font></td>
			<td bgcolor="<% = GI_TABLE_FIELD %>">
				*<input type="text" name="txtJyusyo" maxlength="30" style="WIDTH: 150px">*
			</td>
			<td width=* align="left" bgcolor="<% = GI_TABLE_TITLE %>" nowrap><font color="white">世帯主区分</font></td>
			<td bgcolor="<% = GI_TABLE_FIELD %>" >
				<select name="selSetai">
					<option value="0"></option>
					<option value="1">世帯主</option>
				</select>
			</td>
		</tr>
		<tr>
			<td width=* align="left" bgcolor="<% = GI_TABLE_TITLE %>" nowrap><font color="white">記念日</font></td>
			<td bgcolor="<% = GI_TABLE_FIELD %>" colspan="3">
				<select name="selKinenMonthFrom" onchange="">
					<option value="0"></option>
				<%for apintIdx = 1 to 12%>
					<option value=<% = right("00" & cstr(apintIdx),2) %>><%=apintIdx%></option>
				<%next%>
				</select>月
				<select name="selKinenDayFrom" onchange="">
					<option value="0"></option>
				<%	for apintIdx = 1 to 31%>
					<option value=<% = right("00" & cstr(apintIdx),2) %>><%=apintIdx%></option>
				<%next%>	
				</select>日<label id="KinenFrom"> </label>～
				<select name="selKinenMonthTo" onchange="">
					<option value="0"></option>
				<%for apintIdx = 1 to 12%>
					<option value=<% = right("00" & cstr(apintIdx),2) %>><%=apintIdx%></option>
				<%next%>
				</select>月
				<select name="selKinenDayTo" onchange="">
					<option value="0"></option>
				<%	for apintIdx = 1 to 31%>
					<option value=<% = right("00" & cstr(apintIdx),2) %>><%=apintIdx%></option>
				<%next%>	
				</select>日<label id="KinenTo"></label>
			</td>
		</tr>
			<tr>
				<td width=* align="left" bgcolor="<% = GI_TABLE_TITLE %>" nowrap><font color="white">顧客種別</font>
				</td>
				<td bgcolor="<% = GI_TABLE_FIELD %>">
					<select name="selHoujinKojin">
						<option value="NOSELECT"></option>
						<option value="0">法人</option>
						<option value="1">個人</option>
					</select>
				</td>
				<td align="left" width="80px" rowspan="2" nowrap bgcolor=<% = GI_TABLE_TITLE %>><font color=white>客層</font></td> 
				<td nowrap rowspan="2" bgcolor="<% = GI_TABLE_FIELD %>">
					<select style="width:100%" name="selKyakuso"  multiple size="3">
					</select>
					<input type="hidden" name="hidKyakusoName" value="">
				</td>
			</tr>
			<tr>
				<td align="left" bgcolor="<% = GI_TABLE_TITLE %>" nowrap><font color="white">担当者CD</font></td>
				<td>
				<table cellpadding=0 cellspacing=0>
					<td width="70%" bgcolor="<% = GI_TABLE_FIELD %>">
						<input type="text" name="txtTantosyaCD" maxlength="8" style="text-align:right;WIDTH: 60px">
						<label id="idSyainNm"></label>
					</td>
					<td align="right" width="30%" bgcolor="<% = GI_TABLE_FIELD %>" nowrap>
						<input type="button" value="担当者検索" style="HEIGHT: 25px; WIDTH: 90px" name="Kensaku"onclick="afSearchSyain();">
					</td>
				</table>
				</td>
			</tr>

<!--20071031弥富Del_start
	</table>
	20071031弥富Del_end
	</td>
	</tr>
	<tr>
	<td valign="top">
	<table WIDTH="700px" align="right" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = GI_TABLE_BORDERCOLOR %>" bordercolordark="<% = GI_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GI_TABLE_BORDERCOLORLIGHT %>">
	20071031弥富Del_end-->
		<tr><td width="*" colspan="4" align="center" bgcolor="<% = GI_TABLE_TITLE %>" nowrap><font color="white"><strong>ＲＦＭ情報</strong></font></td>
		</td></tr>
		<tr>
			<td WIDTH="100px" align="left" bgcolor="<% = GI_TABLE_TITLE %>" nowrap>
				<font size="2" color="white">最新来店(購買)店舗</font>
			</td>
			<td WIDTH="260px"  bgcolor=<% = GI_TABLE_FIELD %> height="21px">
				<select name="selTenpo" style="width:100%">
				</select>
			</td>
			<td width="80px" align="left" bgcolor="<% = GI_TABLE_TITLE %>"><font color="white">最新来店(購買)日</font></td>
			<td bgcolor="<% = GI_TABLE_FIELD %>">
				<select name="selSaishinYear" onchange="afGetYoubiSaishin();">
					<option value=""></option>
				<%for apintIdx = datepart("yyyy",now) - 4 to datepart("yyyy",now)  %>
					<option value=<% = right("0000" & cstr(apintIdx),4) %>><%=apintIdx%></option>
				<%next%>
				</select>年
				<select name="selSaishinMonth" onchange="afGetYoubiSaishin();">
					<option value="0"></option>
				<%for apintIdx = 1 to 12%>
					<option value=<% = right("00" & cstr(apintIdx),2) %>><%=apintIdx%></option>
				<%next%>
				</select>月
				<select name="selSaishinDay" onchange="afGetYoubiSaishin();">
					<option value="0"></option>
				<%	for apintIdx = 1 to 31%>
					<option value=<% = right("00" & cstr(apintIdx),2) %>><%=apintIdx%></option>
				<%next%>	
				</select>日<label id="Saishin"></label>&nbsp;
				<select name="selDaisyo">
					<option value="0">以前</option>
					<option value="1">以降</option>
				</select>
			</td>
		</tr>
		<tr height="20px">
			<td align="left" bgcolor="<% = GI_TABLE_TITLE %>" nowrap><font color="white">来店(購買)回数</font></td>
			<td bgcolor="<% = GI_TABLE_FIELD %>">
				<input type="text" name="txtKaisu" maxlength="8" style="text-align:right;WIDTH: 70px">回以上
			</td>
			<td align="left" bgcolor="<% = GI_TABLE_TITLE %>" nowrap><font color="white">金額</font></td>
			<td bgcolor="<% = GI_TABLE_FIELD %>" >
				<input type="text" name="txtKingaku" maxlength="8" style="text-align:right;WIDTH: 70px">円以上
			</td>
		</tr>
		<tr height="20px">
			<td align="left" bgcolor="<% = GI_TABLE_TITLE %>" nowrap><font color="white">来店最大人数</font></td>
			<td bgcolor="<% = GI_TABLE_FIELD %>">
				<input type="text" name="txtNinzu" maxlength="8" style="text-align:right;WIDTH: 70px">人以上
			</td>
			<td align="left" bgcolor="<% = GI_TABLE_TITLE %>"><font color="white">ＲＦＭ総合</font></td>
			<td bgcolor="<% = GI_TABLE_FIELD %>">
				<select name="selRFMrank">
					<option value="0"></option>
					<option value="1">1</option>
					<option value="2">2</option>
					<option value="3">3</option>
					<option value="4">4</option>
					<option value="5">5</option>
				</select>点以上
			</td>
			
		</tr>
	<!--</table>-->
	</td>
	</tr>
	<tr>
	<td colspan="4">
<!--20071031弥富Del_start-->
		<table style="width:100%" align="left" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = GI_TABLE_BORDERCOLOR %>" bordercolordark="<% = GI_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GI_TABLE_BORDERCOLORLIGHT %>">
<!--20071031弥富Del_start-->
		<tr>
			<td width="100px"  align="left" bgcolor="<% = GI_TABLE_TITLE %>" nowrap><font color="white">Ｒランク</font></td>
			<td width="130px"  bgcolor="<% = GI_TABLE_FIELD %>">
				<select name="selRrank">
					<option value="0"></option>
					<option value="1">1</option>
					<option value="2">2</option>
					<option value="3">3</option>
					<option value="4">4</option>
					<option value="5">5</option>
				</select>点以上
			</td>
			<td width="100px"  align="left" bgcolor="<% = GI_TABLE_TITLE %>" nowrap><font color="white">Ｆランク</font></td>
			<td width="130px" bgcolor="<% = GI_TABLE_FIELD %>" >
				<select name="selFrank">
					<option value="0"></option>
					<option value="1">1</option>
					<option value="2">2</option>
					<option value="3">3</option>
					<option value="4">4</option>
					<option value="5">5</option>
				</select>点以上
			</td>
			<td width="100px" align="left" bgcolor="<% = GI_TABLE_TITLE %>" nowrap><font color="white">Ｍランク</font></td>
			<td width="130px" bgcolor="<% = GI_TABLE_FIELD %>">
				<select name="selMrank">
					<option value="0"></option>
					<option value="1">1</option>
					<option value="2">2</option>
					<option value="3">3</option>
					<option value="4">4</option>
					<option value="5">5</option>
				</select>点以上
			</td>
		</tr>
		</table>
<!--20071031弥富Add_start-->
		<tr>
			<td align="left" bgcolor="<% = GI_TABLE_TITLE %>" nowrap height="23px">
				<font color="white">エリア</font>
			</td>
			<td nowrap bgcolor="<% = GI_TABLE_FIELD %>">
				<select style="width:100%" name="selArea" multiple size="4">
				</select>
			</td>
			<td align="left" bgcolor="<% = GI_TABLE_TITLE %>" nowrap height="23px">
				<font color="white">地域</font>
			</td>
			<td nowrap bgcolor="<% = GI_TABLE_FIELD %>" >
				<select style="width:100%" name="selTiiki" multiple size="4">
				</select>
				<input type="hidden" name="hidTiikiName" value="">
			</td>
		</tr>
	
		<tr>
		<td colspan="4" align="center" bgcolor="<% = GI_TABLE_TITLE %>" nowrap>
			<font color="white">
				<strong>個別設定</strong>
			</font>
		</td>
		</tr>
		
		<tr>
			<td align="left" width="65px" bgcolor="<% = GI_TABLE_TITLE %>" nowrap height="23px">
				<font color="white">設定名</font>
			</td>
			<td WIDTH="*" nowrap bgcolor="<% = GI_TABLE_FIELD %>" colspan="3">
				<select name="selSettei" multiple size="4" style="width:100%">
				</select>
			</td>
		</tr>
	</td>
	</tr>
	</table>
	<input type="hidden" name="kirikaeflag">
	</td>
	</tr>
<!--20071031弥富Add_end-->
	</table>
	</td>
	</tr>
	</table>
	<input type="hidden" name="hidSysdate" value="<%=format(now,"yyyy/mm/dd")%>">
	<input type="hidden" name="hidSysHiduke" value="<%=format(now,"yyyymmdd")%>">
	<input type="hidden" name="hidSysYear" value="<%=cint(Datepart("yyyy",agstrSysDate))%>">
	<input type="hidden" name="hidAllKigyoCd" value="<%=agAllKigyoCd%>">
	</form>
	</body>
	<script Language="JavaScript">
	<!--
	//社員検索
	function afSearchSyain()
	{
	var xDate;
		xDate = frmMeisai.hidSysdate.value;
		csOpenSyainSubWin('idSyainNm','frmMeisai.txtTantosyaCD',<%=Session("wk_ComCd")%>,<%=Session("wk_BrcCd")%>,xDate,<%=agintKbn%>);
		}
	-->
</script>
	</html>
<%
end sub

Sub asJavaChk()
'************************************************************************
'*  関数名　　: Sub asJavaChk() 
'*  版数　　　: 001
'*  機能概要　: JAVA文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/01/11 Ver 001 版数を001とする  by 宮城
'************************************************************************
%>
<script language="javascript">
<!--
function afChkData(){
	var xDate
	var yDate
	var xYear
	var xMonth
	var xDay
	
	//生年月日
	if (frmMeisai.hidBirthYearFrom.value!=""&&frmMeisai.selBirthMonthFrom.value!=0&&frmMeisai.selBirthDayFrom.value!=0){	
		xYear=document.frmMeisai.hidBirthYearFrom.value;
		xMonth=document.frmMeisai.selBirthMonthFrom.value;
		xDay=document.frmMeisai.selBirthDayFrom.value;
		xDate=xYear + xMonth + xDay;
		if (ChkDate(xDate,document.frmMeisai.selFromNengo,true)==false){return false};
		if (afSysDateCompare(document.frmMeisai.hidBirthYearFrom,document.frmMeisai.selBirthMonthFrom,document.frmMeisai.selBirthDayFrom)==false){return false};
	}else{
		if (frmMeisai.selFromNengo.value==""&&frmMeisai.txtBirthYearFrom.value==""&&frmMeisai.hidBirthYearFrom.value==""&&frmMeisai.selBirthMonthFrom.value==0&&frmMeisai.selBirthDayFrom.value==0){
			
		}else{
			//入力が未完了
			alert("生年月日の入力に誤りがあります。");
			return false	
		};	
	}
	if (frmMeisai.hidBirthYearTo.value!=""&&frmMeisai.selBirthMonthTo.value!=0&&frmMeisai.selBirthDayTo.value!=0){
		xYear=frmMeisai.hidBirthYearTo.value;
		xMonth=frmMeisai.selBirthMonthTo.value;
		xDay=frmMeisai.selBirthDayTo.value;
		xDate=xYear + xMonth + xDay;
		if (ChkDate(xDate,document.frmMeisai.selToNengo, true)==false){return false};
		if (afSysDateCompare(document.frmMeisai.hidBirthYearTo,document.frmMeisai.selBirthMonthTo,document.frmMeisai.selBirthDayTo)==false){return false};
	}else{
		if (frmMeisai.selToNengo.value==""&&frmMeisai.txtBirthYearTo.value==""&&frmMeisai.hidBirthYearTo.value==""&&frmMeisai.selBirthMonthTo.value==0&&frmMeisai.selBirthDayTo.value==0){
			
		}else{
			//入力が未完了
			alert("生年月日の入力に誤りがあります。");
			return false	
		};	
	}
	if (frmMeisai.hidBirthYearFrom.value!=""&&frmMeisai.selBirthMonthFrom.value!=0&&frmMeisai.selBirthDayFrom.value!=0&&frmMeisai.hidBirthYearTo.value!=""&&frmMeisai.selBirthMonthTo.value!=0&&frmMeisai.selBirthDayTo.value!=0){
		<% csDatecompare "frmMeisai.hidBirthYearFrom", "frmMeisai.selBirthMonthFrom", "frmMeisai.selBirthDayFrom","frmMeisai.hidBirthYearTo","frmMeisai.selBirthMonthTo","frmMeisai.selBirthDayTo" %>
	}
	//記念日
	if ((frmMeisai.selKinenMonthFrom.value==0&&frmMeisai.selKinenDayFrom.value!=0)||(frmMeisai.selKinenMonthFrom.value!=0&&frmMeisai.selKinenDayFrom.value==0))
	{	
		alert("記念日の設定に誤りがあります");
		return false
	}
	if ((frmMeisai.selKinenMonthTo.value==0&&frmMeisai.selKinenDayTo.value!=0)||(frmMeisai.selKinenMonthTo.value!=0&&frmMeisai.selKinenDayTo.value==0))
	{	
		alert("記念日の設定に誤りがあります");
		return false	
	}

	//記念日妥当性
	if (frmMeisai.selKinenMonthFrom.value!=0&&frmMeisai.selKinenDayFrom.value!=0){
		xYear=frmMeisai.hidSysYear.value;
		xMonth=frmMeisai.selKinenMonthFrom.value;
		xDay=frmMeisai.selKinenDayFrom.value;
		xDate=xYear + xMonth + xDay;
		if (ChkKinenDate(xDate,document.frmMeisai.selKinenDayFrom, true)==false){return false};
	}

	if (frmMeisai.selKinenMonthTo.value!=0&&frmMeisai.selKinenDayTo.value!=0){
		xYear=frmMeisai.hidSysYear.value;
		xMonth=frmMeisai.selKinenMonthTo.value;
		xDay=frmMeisai.selKinenDayTo.value;
		xDate=xYear + xMonth + xDay;
		if (ChkKinenDate(xDate,document.frmMeisai.selKinenDayTo, true)==false){return false};
	}
	
	//記念日大小チェック
	if ((frmMeisai.selKinenMonthFrom.value!=0&&frmMeisai.selKinenDayFrom.value!=0) && (frmMeisai.selKinenMonthTo.value!=0&&frmMeisai.selKinenDayTo.value!=0)){

		var FromMonth=frmMeisai.selKinenMonthFrom.value;
		var FromDay=frmMeisai.selKinenDayFrom.value;
		var FromDate;
		var ToMonth=frmMeisai.selKinenMonthTo.value;
		var ToDay=frmMeisai.selKinenDayTo.value;
		var ToDate;
		var chkstr;
		var i;
		FromDate = "";
		//From月のフォーマット
		if (FromMonth.length == 1){
			FromDate = FromDate + "0" + FromMonth;
		}else{
			FromDate = "" + FromDate + FromMonth;
		}
		//From日のフォーマット
		if (FromDay.length == 1){
			FromDate = FromDate + "0" + FromDay;
		}else{
			FromDate = "" + FromDate + FromDay;
		}
		ToDate = "";
		//To月のフォーマット
		if (ToMonth.length == 1){
			ToDate = ToDate + "0" + ToMonth;
		}else{
			ToDate = "" + ToDate + ToMonth;
		}
		//To日のフォーマット
		if (ToDay.length == 1){
			ToDate = ToDate + "0" + ToDay;
		}else{
			ToDate = "" + ToDate + ToDay;
		}
		if (eval(FromDate) > eval(ToDate)){
			alert("日付の範囲指定が誤っています");
			return false;
		}
	}

	//最新来店日
	if (frmMeisai.selSaishinYear.value!=""&&frmMeisai.selSaishinMonth.value!=0&&frmMeisai.selSaishinDay.value!=0){	
		<% csChkDate "frmMeisai.selSaishinYear", "frmMeisai.selSaishinMonth", "frmMeisai.selSaishinDay" %>
		if (afSysDateCompare(document.frmMeisai.selSaishinYear,document.frmMeisai.selSaishinMonth,document.frmMeisai.selSaishinDay)==false){return false};
		
	}else{
		if  (frmMeisai.selSaishinYear.value==""&&frmMeisai.selSaishinMonth.value==0&&frmMeisai.selSaishinDay.value==0){
				
		}else{
			//入力が未完了
			alert("最新来店(購買)日の入力に誤りがあります。");
			return false	
		};
	
	}
		
	<% call csFuncIsNumeric %>
	<% call csFuncToHankaku %>
	if (csFuncToHankaku(document.frmMeisai.txtKokyakuCD)==false){return false;}
	if (csFuncIsNumeric(document.frmMeisai.txtKokyakuCD)==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtTantosyaCD)==false){return false;}
	if (csFuncIsNumeric(document.frmMeisai.txtTantosyaCD)==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtKaisu)==false){return false;}
	if (csFuncIsNumeric(document.frmMeisai.txtKaisu)==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtKingaku)==false){return false;}
	if (csFuncIsNumeric(document.frmMeisai.txtKingaku)==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtNinzu)==false){return false;}
	if (csFuncIsNumeric(document.frmMeisai.txtNinzu)==false){return false;}
	
	//店舗未選択警告
	if (document.frmMeisai.selKokyakuTenpo.value == 0) {
		if (confirm("店舗が未選択です。データ量が多いと正しく表示されない場合があります。処理を続行しますか？")==false){
			return false;
		}
	}

	return true;
}
//曜日名表示
function afGetYoubiBirthFrom()
{	<% csToHankaku "frmMeisai.txtBirthYearFrom" %>
	frmMeisai.hidBirthYearFrom.value=SetDate(frmMeisai.selFromNengo.value,frmMeisai.txtBirthYearFrom.value);
	<% csGetDayname "document.frmMeisai.hidBirthYearFrom", _
					"document.frmMeisai.selBirthMonthFrom", _
					"document.frmMeisai.selBirthDayFrom","BirthFrom" %>
	return true;
}
//曜日名表示
function afGetYoubiBirthTo()
{	<% csToHankaku "frmMeisai.txtBirthYearTo" %>
	frmMeisai.hidBirthYearTo.value=SetDate(frmMeisai.selToNengo.value,frmMeisai.txtBirthYearTo.value);
	<% csGetDayname "document.frmMeisai.hidBirthYearTo", _
					"document.frmMeisai.selBirthMonthTo", _
					"document.frmMeisai.selBirthDayTo","BirthTo" %>
	return true;
}
//曜日名表示
function afGetYoubiSaishin()
{
	<% csGetDayname "document.frmMeisai.selSaishinYear", _
					"document.frmMeisai.selSaishinMonth", _
					"document.frmMeisai.selSaishinDay","Saishin" %>
	return true;
}
//システム日付大小比較チェック
function afSysDateCompare(xYear,xMonth,xDay)
{
	var xSysDate = document.frmMeisai.hidSysHiduke.value;
	var xTaisyoTo;
	
	//対象月TOのフォーマット
	xTaisyoTo = xYear.value;
	if (xMonth.value.length == 1){
		xTaisyoTo = xTaisyoTo + "0" + xMonth.value;
	}else{
		xTaisyoTo = xTaisyoTo + xMonth.value;
	}
	//対象日TOのフォーマット
	if (xDay.value.length == 1){
		xTaisyoTo = xTaisyoTo + "0" + xDay.value;
	}else{
		xTaisyoTo = xTaisyoTo + xDay.value;
	}
	//大小比較
	if (eval(xTaisyoTo) > eval(xSysDate)){
		alert("システム日付以降は入力できません");
		return false;
	}
	return true;
}
//日付をセットする
function SetDate(xChkDate,xYear)
{
	var varYear
	if (xChkDate.length == 0 || xYear.length == 0){return('');}
	
	var xAddYear=eval(xChkDate.slice(0,4)) - 1;
	varYear = eval(xYear) + eval(xAddYear);
	
	return(varYear);
}
//日付チェック
function ChkDate(xDate,xChkDate,xFlg)
{
	if (xDate.length == 0){return(0);}
	
	var xNumDate=xDate.replace('/','').replace('/','');
	var xChkFrom=xChkDate.value.slice(0,10).replace('/','').replace('/','');
	var xChkTo=xChkDate.value.slice(10,21).replace('/','').replace('/','');
	
	//妥当性チェック
	var xYear=xNumDate.slice(0,4);
	var xMonth=xNumDate.slice(4,6);
	var xDay=xNumDate.slice(6,8);
	var xDate = new Date(xYear,xMonth - 1,xDay);
	var chkMonth
	if (xYear==''){
		if (xFlg==true){
			alert("日付の設定が誤っています");
			if(xChkDate.disabled == false){
				xChkDate.focus();
			}}
		return false;
	}
	chkMonth = xDate.getMonth();
	if (xMonth - 1 != chkMonth){
		if (xFlg==true){
			alert("日付の設定が誤っています");
			if(xChkDate.disabled == false){
				xChkDate.focus();
			}}
		return false;
	}
	//年号チェック
	if ((eval(xNumDate) >= eval(xChkFrom)) && (eval(xNumDate) <= eval(xChkTo))){
		return true;
	}else{
		if (xFlg==true){
			alert("年号が誤っています");
			if(xChkDate.disabled == false){
				xChkDate.focus();
			}}
		return false;
	}
}

//記念日付チェック
function ChkKinenDate(xDate,xChkDate,xFlg)
{

	if (xDate.length == 0){return(0);}
	
	var xNumDate=xDate.replace('/','').replace('/','');
	var xChkFrom=xChkDate.value.slice(0,10).replace('/','').replace('/','');
	var xChkTo=xChkDate.value.slice(10,21).replace('/','').replace('/','');
	
	//妥当性チェック
	var xYear=xNumDate.slice(0,4);
	var xMonth=xNumDate.slice(4,6);
	var xDay=xNumDate.slice(6,8);
	var xDate = new Date(xYear,xMonth - 1,xDay);
	var chkMonth
	if (xYear==''){
		if (xFlg==true){
			alert("記念日の設定が誤っています");
			xChkDate.focus();
		}
		return false;
	}
	chkMonth = xDate.getMonth();
	if (xMonth - 1 != chkMonth){
		if (xFlg==true){
			alert("記念日の設定が誤っています");
			xChkDate.focus();
			}
		return false;
	}
}

//クッキー取得、ラジオボタンセット
function asjGetCookie()
{
	var xrdoSort = csGetCookie("RdoSort");
	if (xrdoSort==""|| xrdoSort=="undefined"){xrdoSort=0}
	frmMeisai.rdoSort[xrdoSort].checked = true
	frmMeisai.selSort.value = xrdoSort

	var xrdoAsort = csGetCookie("RdoAsort");
	if (xrdoAsort==""|| xrdoAsort=="undefined" ){xrdoAsort=0}
	frmMeisai.rdoAsort[xrdoAsort].checked = true
	frmMeisai.selAsort.value = xrdoAsort

	var xrdoUnit = csGetCookie("RdoUnit");
	if (xrdoUnit==""||xrdoUnit=="undefined"){xrdoUnit=0}
	frmMeisai.rdoUnit[xrdoUnit].checked = true
	frmMeisai.selUnit.value = xrdoUnit

	var xrdoPage = csGetCookie("RdoPage");
	if (xrdoPage==""||xrdoPage=="undefined"){xrdoPage=0}
	frmMeisai.rdoPage[xrdoPage].checked = true
	frmMeisai.selPage.value = xrdoPage
// ラジオボタン制御
	if (xrdoUnit==0){
	frmMeisai.rdoPage[1].disabled = true;
	frmMeisai.rdoPage[2].disabled = true;
	}
	else if(xrdoUnit==1){
	frmMeisai.rdoPage[1].disabled = false;
	frmMeisai.rdoPage[2].disabled = true;
	}else{
	frmMeisai.rdoPage[1].disabled = false;
	frmMeisai.rdoPage[2].disabled = false;
	}
}

-->
</script>

<%
	call csGetCookie	'クッキー取得関数の呼び出し
	call csSetCookie	'クッキー取得関数の呼び出し
%>

<%end sub


Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: ｴﾗｰHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/22 Ver 001 版数を001とする  by 宮城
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

<script Language="JavaScript">
<!--
function asjSetKigyo()
{
	frmMeisai.kirikaeflag.value=1;
	frmMeisai.action = "fraMeisai.asp";
	frmPassWd.submit();
}

function afChgKigyo()
{
	csChgSecondListValue(frmMeisai.selKokyakuTenpo,frmMeisai.selKigyo.selectedIndex,frmMeisai.selKokyakuTenpo.value,false,false,valTenpo,txtTenpo,cntTenpo);
	csChgSecondListValue(frmMeisai.selTenpo,frmMeisai.selKigyo.selectedIndex,frmMeisai.selTenpo.value,false,false,valTenpo,txtTenpo,cntTenpo);
	csChgSecondListValue(frmMeisai.selKyakuso,frmMeisai.selKigyo.selectedIndex,frmMeisai.selKyakuso.value,false,true,valKyakuso,txtKyakuso,cntKyakuso);
	afChgTenpo()
}

function afChgTenpo()
{
	csChgThirdListValue(frmMeisai.selTiiki,frmMeisai.selKigyo.selectedIndex,frmMeisai.selKokyakuTenpo.selectedIndex,null,false,false,true,valTiiki,txtTiiki,cntTiiki)
	csChgThirdListValue(frmMeisai.selArea,frmMeisai.selKigyo.selectedIndex,frmMeisai.selKokyakuTenpo.selectedIndex,null,false,false,true,valArea,txtArea,cntArea)
	csChgThirdListValue(frmMeisai.selSettei,frmMeisai.selKigyo.selectedIndex,frmMeisai.selKokyakuTenpo.selectedIndex,null,false,false,true,valSettei,txtSettei,cntSettei)
}

-->

-->
</script>
