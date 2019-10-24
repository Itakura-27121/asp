<%@ Language=VBScript %>
<% option explicit%>
<%
Response.Buffer = TRUE 

Dim rptServer
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
Dim iWhichRpt
%>

<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#include FILE="../../common/CfxIE.inc"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">

<script language="javascript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
-->
</script>
<%
dim Fnm
Dim aglngKigyoCd				'所属企業コード
Dim aglngTenpoCd				'店舗コード

Dim agintJyoken					'検索条件
Dim agstrJikantaiData			'時間帯ﾃﾞｰﾀ
Dim agstrJikantaiCount			'時間ｶｳﾝﾄ
Dim agstrTenponm				'店舗名
Dim agstrTenpoData				'店舗選択ﾃﾞｰﾀ(一次元配列)
Dim agstrDateF					'対象日FROM
Dim agstrDateT					'対象日TO
Dim agstrHeader					'対象日ﾍｯﾀﾞ
Dim agstrMeisaiTenpo			'店舗ｺｰﾄﾞｽﾄｱﾄﾞ用
Dim agintSort					'ｿｰﾄ順
Dim agstrSql					'SQL文
Dim agstrKessanD				'決算日
Dim agstrKessanM				'決算月

Dim agintEditFlg				'検索結果表示方法

Dim agstrSearch					'検索条件(グラフタイトル表示)

Const agHYOJI_GRAPH   = "0"		'検索結果表示：グラフ（金額・数量）
Const agHYOJI_PREVIEW = "1"		'検索結果表示：プレビュー
Const agHYOJI_GRAPH_HI= "2"		'検索結果表示：グラフ（構成比）


Dim agstrTblData()				'日別客層検索結果データ
Dim aglngTotalData				'日別客層検索データ総数

'---ins-sta Rev 1.2.2 by にしむら
dim agstrGrfTitle				'グラフタイトル
'---ins-end Rev 1.2.2

	call asMain


Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/07/26 Ver 001 版数を001とする  by 林田
'************************************************************************
	Dim apintError		'ｴﾗｰｺｰﾄﾞ
	Dim apintIndex		'ﾙｰﾌﾟｶｳﾝﾀ

	'ｾｯｼｮﾝﾁｪｯｸ
	if not cfSessionChk then exit sub
	
	'企業CD
	aglngKigyoCd	= Request("hidKigyoCd")
	'ｿｰﾄ順
	agintSort       = Request("rdoSort")
	'検索条件
	agintJyoken     = Request("rdoJyoken")

	'検索結果表示方法	
	agintEditFlg    = Request("hidEditFlg")	
		
	'清算時間：ｵｰﾀﾞｰ時間判定
	'agintJikanKbn   = Request("rdoJikan")

	if (agintEditFlg = agHYOJI_PREVIEW) then 
		'帳票作成処理開始ﾒｯｾｰｼﾞ制御関数
		'call csClrRPTSTATUS()
		'帳票作成処理開始ﾒｯｾｰｼﾞ表示
		'call csSetRPTSTATUS()
	end if

	for apintIndex = 1 to 3
		Select Case apintIndex
		'日付ﾃﾞｰﾀｹﾞｯﾄ
		Case 1
			apintError = afGetHiduke
		'明細存在ﾁｪｯｸ
		Case 2
			apintError = afGetMeisai
		'ｽﾄｱﾄﾞ作成・ﾚﾎﾟｰﾄ表示
		Case 3
			if (agintEditFlg = agHYOJI_PREVIEW) then 
			'プレビュー
				apintError = afOpenRpt
			else
			'グラフ
				apintError = afOpenGrf
			end if
			
		End Select
		
		if apintError <> SQL_SUCCESS then
			call asErrorHTML(apintError)
			Exit Sub
		end if	
	next

end sub
%>


<%
Function afGetHiduke
'************************************************************************
'*  関数名　　: Function afGetHiduke() 
'*  版数　　　: 001
'*  機能概要　: 対象日付・累積日付ｹﾞｯﾄ
'*  引数　　　: 
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2001/07/30 Ver 001 版数を001とする  by 林田
'************************************************************************
	Dim apstrDay				'WK
	Dim apstrHikakuF		'累計対象日FROM
	Dim apstrHikakuT		'累計対象日TO
	Dim apintCount				'対象日FROM～TOの間
	Dim apintYearF				'年
	Dim apintMonthF				'月
	Dim apintDateF				'日
	Dim apintYearT				'年
	Dim apintMonthT				'月
	Dim apintDateT				'日
	Dim apstrSql
	Dim apintKensu				'件数
	Dim apstrData()				'決算ﾃﾞｰﾀ
	Dim apintNendoFlg
	Dim apintGetudoFlg
	Dim apstrDateFF
	Dim apstrDateTF
	Dim apstrDateFT
	Dim apstrDateTT
	Dim apintF	
	Dim apintT	
	
	apstrSql = "select 月度ﾌﾗｸﾞ,年度ﾌﾗｸﾞ from M_企業 where 企業CD = " & aglngKigyoCd
	Select Case cfMkArraySearchData(apstrSql,apintKensu,apstrData,true)
	case SQL_NG
	'ｴﾗｰ
		agintError = SQL_NG
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		agintError = 1
		exit function
	case SQL_SUCCESS
	end select
	apintNendoFlg  = apstrData(1,0)
	apintGetudoFlg = apstrData(0,0)
		
	apintYearF  = Request("TaisyoFrom_Year")
	apintMonthF = right("00" & Request("TaisyoFrom_Month"),2)
	apintDateF  = right("00" & Request("TaisyoFrom_Day"),2)
	apintYearT  = Request("TaisyoTo_Year")
	apintMonthT = right("00" & Request("TaisyoTo_Month"),2)
	apintDateT  = right("00" & Request("TaisyoTo_Day"),2)

	'決算月・決算日を抽出
	agstrKessanD = Request("hidKessanD")
	agstrKessanM = Request("hidKessanM")
	

	Select Case agintJyoken
	'年度指定
	Case "1"
		call csChangeNendo(apintYearF,agstrKessanM,agstrKessanD,apintNendoFlg,apintGetudoFlg,apstrDateFF,apstrDateTF)
		call csChangeNendo(apintYearT,agstrKessanM,agstrKessanD,apintNendoFlg,apintGetudoFlg,apstrDateFT,apstrDateTT)
		
		
		'対象期間FROM
		agstrDateF = apintYearF ' apintYearF
			
		'対象期間TO
		agstrDateT = apintYearT ' apintYearT 
			
		'ﾍｯﾀﾞ
		agstrHeader = left(apintYearF,4) & "年度" & _
					  " ～ " & left(apintYearT,4) & "年度" & _
					  "　　" & _
					  left(apstrDateFF,4) & "年" & _
					  mid(apstrDateFF,6,2) & "月" & _
					  right(apstrDateFF,2) & "日" & _
					  " ～ " & _
					  left(apstrDateTT,4) & "年" & _
					  mid(apstrDateTT,6,2) & "月" & _
					  right(apstrDateTT,2) & "日" 
		
	'月度指定
	Case "2"
		apstrHikakuF = apintyearF & "/" & apintMonthF
		apstrHikakuT = apintYearT & "/" & apintMonthT
		call csChangeGetudo(apstrHikakuF,agstrKessanM,agstrKessanD,apintNendoFlg,apintGetudoFlg,apstrDateFF,apstrDateTF)
		call csChangeGetudo(apstrHikakuT,agstrKessanM,agstrKessanD,apintNendoFlg,apintGetudoFlg,apstrDateFT,apstrDateTT)
		
		'対象期間FROM
		agstrDateF = apintyearF & "/" & apintMonthF
		'対象期間TO
		agstrDateT = apintyearT & "/" & apintMonthT

		'ﾍｯﾀﾞ
		agstrHeader = apintYearF & "年" & apintMonthF & "月度" & _
					  " ～ " & _ 
					  apintYearT & "年" & apintMonthT & "月度"
		
		'年をまたぐとき			  
		if agstrKessanD <> "99" and mid(apstrDateFF,6,2) = "12" then	
			'開始年のとき
			if apintNendoFlg = "0" then
				apintF = 0
				apintT = 1
			else
			'終了年のとき
				apintF = -1
				apintT = 0
			end if	
		else
			'またがないときは何も足さない
			apintF = 0
			apintT = 0
		end if		
		agstrHeader = agstrHeader & _
					  "　　" & _
					  left(apintYearF + apintF,4) & "年" & _
				 	  mid(apstrDateFF,6,2) & "月" & _
					  right("00" & apstrDateFF,2) & "日" & _
					  " ～ " & _
					  left(apintYearT + apintT,4) & "年" & _
					  mid(apstrDateTT,6,2) & "月" & _
					  right(apstrDateTT,2) & "日"
	'日指定
	Case "3"
		'対象日FROM
		agstrDateF = apintYearF & "/" & apintMonthF & "/" & apintDateF
		'対象日TO
		agstrDateT = apintYearT & "/" & apintMonthT & "/" & apintDateT

		'ﾍｯﾀﾞ
		'FROM～TOが同じ日は、天候も表示する
		if agstrDateF = agstrDateT then
			agstrHeader = left(agstrDateF,4) & "年" & _
						  mid(agstrDateF,6,2) & "月" & _
						  right(agstrDateF,2) & "日"
		else
			agstrHeader = left(agstrDateF,4) & "年" & _
						  mid(agstrDateF,6,2) & "月" & _
						  right(agstrDateF,2) & "日" & _
						  " ～ " & _
						  left(agstrDateT,4) & "年" & _
						  mid(agstrDateT,6,2) & "月" & _
						  right(agstrDateT,2) & "日"
		end if

	End Select

	afGetHiduke = SQL_SUCCESS

end Function
%>

<%
Function afGetMeisai
'************************************************************************
'*  関数名　　: Function afGetMeisai() 
'*  版数　　　: 001
'*  機能概要　: 明細存在ﾁｪｯｸ
'*  引数　　　: 
'*  戻り値　　: SQL_SUCCESS:成功		SQL_NG/SQL_DATA_NONE:失敗
'*  備考　　　:
'*  更新履歴　: 2001/07/30 Ver 001 版数を001とする  by 林田
'************************************************************************
Dim apintIndex			'ﾙｰﾌﾟｶｳﾝﾀ
Dim apintCounter		'ﾙｰﾌﾟｶｳﾝﾀ
Dim apstrSql			'ﾃﾞｰﾀﾁｪｯｸ用SQL
Dim apintCD				'ﾃﾞｰﾀ存在ﾁｪｯｸ時取得ﾃﾞｰﾀ
Dim apintFLG			'ﾃﾞｰﾀ存在ﾁｪｯｸ時戻り値
Dim apStrFileNM			'ﾃﾞｰﾀ存在ﾁｪｯｸ時ﾌｧｲﾙ名
Dim apintTenpoData		'店舗選択ﾃﾞｰﾀ(ｶﾝﾏ区切り)
Dim apStrNM				'日別or月別
Dim apintJokenCnt		'ﾙｰﾌﾟｶｳﾝﾀ
		
	'明細ｾｯﾄ
	apintTenpoData	= replace(Request("selTenpo")," ","")
	agstrTenpoData  = split(cstr(apintTenpoData),",",-1,1)

	if apintTenpoData="" then
		redim agstrTenpoData(0)
		agstrTenpoData(0)=Request("hidTenpoData")
	end if

	agstrMeisaiTenpo = ""
	for apintIndex = 0 to ubound(agstrTenpoData)
		agstrMeisaiTenpo = agstrMeisaiTenpo & right("0000" & agstrTenpoData(apintIndex),4)
	next

	'検索条件によって使用ﾌｧｲﾙを変更する
	if agintJyoken = "3" then
		apStrNM = "日"
		apintJokenCnt = 2
	else
		apStrNM = "月"
		Fnm = "A_" & apStrNM & "別ﾒﾆｭｰF"
		apintJokenCnt = 1
		afGetMeisai=SQL_SUCCESS
		exit function
	end if	

	'****対象ﾃﾞｰﾀ存在ﾁｪｯｸ****
	apintFLG = SQL_SUCCESS
	
	'★日別売上ﾌｧｲﾙ★
	
	apStrFileNM = "A_" & apStrNM & "別売上F"
	Fnm = "A_" & apStrNM & "別ﾒﾆｭｰF"
	
	if agstrDateF <> agstrDateT then
		exit function
	end if		
	
	apstrSql = " SELECT " & Fnm & ".企業CD FROM " & Fnm & " "
	
	if agintJyoken = 3 then
		apstrSql = apstrSql & " Inner Join M_店舗 " & _
				"On " & Fnm & ".企業CD=M_店舗.企業CD " & _
				"And " & Fnm & ".店舗CD=M_店舗.店舗CD " 
				'"AND " & apStrFileNM & ".売上日 >= case when M_店舗.開店日 is null then '9999/99/99' else M_店舗.開店日 end " & _
				'"AND " & apStrFileNM & ".売上日 <= case when M_店舗.閉店日 is null then '9999/99/99' else M_店舗.閉店日 end "
	end if
	
	apstrSql = apstrSql & " WHERE " & Fnm & ".企業CD=" & aglngKigyoCd
	
	select case agintJyoken
	case 1
	'年
		apstrSql = apstrSql & " AND" & _
							  " 売上年度>=" & agstrDateF & " AND" & _
							  " 売上年度<=" & agstrDateT & ""
	
	case 2
	'月
		apstrSql = apstrSql & " AND" & _
							  " 売上年月>='" & left(agstrDateF,7) & "' AND" & _
							  " 売上年月<='" & left(agstrDateT,7) & "'"
	
	case 3
	'日
		apstrSql = apstrSql & " AND" & _
							  " 売上日>='" & agstrDateF & "' AND" & _
							  " 売上日<='" & agstrDateT & "'"
	
	end select
			   
	if agstrTenpoData(0)<>"0" then
		for apintIndex = 0 to ubound(agstrTenpoData)
			if ubound(agstrTenpoData) = "0" then
				apstrSql = apstrSql & _
					   " AND " & Fnm & ".店舗CD=" & agstrTenpoData(apintIndex)
			else
				if apintindex = 0 then
					apstrSql = apstrSql & _
						   " AND (" & Fnm & ".店舗CD=" & agstrTenpoData(apintIndex)				
				else
					apstrSql = apstrSql & _
						   " or " & Fnm & ".店舗CD=" & agstrTenpoData(apintIndex)				
				end if
			end if
		next
		if ubound(agstrTenpoData) <> "0" then apstrSql = apstrSql & ")"
	end if
	
	Select Case cfGetSearchData(apstrSql,apintCD,true)
	case SQL_NG
	'ｴﾗｰ
		afGetMeisai = SQL_NG
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		apintFLG = clng(apintFLG) + clng(SQL_DATA_NONE)
	case SQL_SUCCESS
		apintFLG = clng(apintFLG) + clng(SQL_SUCCESS)
	end select

	'全てのﾌｧｲﾙにﾃﾞｰﾀがなかったときは、ﾚﾎﾟｰﾄを表示しない
	if apintFLG = SQL_DATA_NONE then
		afGetMeisai = SQL_DATA_NONE
		exit function
	end if

	afGetMeisai=SQL_SUCCESS

end function
%>

<%
function afOpenRpt()
'************************************************************************
'*  関数名　　: function afOpenRpt() 
'*  版数　　　: 001
'*  機能概要　: ﾚﾎﾟｰﾄ表示
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/07/25 Ver 001 版数を001とする  by miyagi
'************************************************************************
Dim apintErr			'ｴﾗｰｺｰﾄﾞ
Dim apobjCommand		'ｺﾏﾝﾄﾞ
Dim apstrSysDate		'ｼｽﾃﾑ日付

Dim apintGokei
Dim apintSuryo
Dim apintGenka

Dim apintGokeiS
Dim apintSuryoS
Dim apintGenkaS

Dim kingakuS
Dim suryoS
Dim genkaS

Dim apintGoukeiFLG			'合計ﾌﾗｸﾞ

Dim apintTenpoCnt		'店舗ｶｳﾝﾄ
Dim suryo
Dim tenpocnt
Dim n
Dim i
Dim tenpo
Dim tenponm
Dim tenki
Dim you
Dim ystr
Dim tenpoH

Dim apstrMeisaiSQL

Dim apintTenkiFlg	'天気ﾌﾗｸﾞ（0：天気表示なし 1：天気表示あり） 2001/11/09 Add

	apintTenkiFlg = 0

	'「選択無し」が選択されたときのみ合計を表示する
	if agstrTenpoData(0) = "0" then
		apintGoukeiFLG = 1
		apintTenpoCnt = Request("hidTenpoCnt")
		agstrMeisaiTenpo = Request("hidTenpoData")
	else
		apintGoukeiFLG = 0
		apintTenpoCnt = clng(ubound(agstrTenpoData)) + 1
	end if

	'作成日時ｾｯﾄ
	apstrSysDate = cfSetDatetime()

	

'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
On Error Resume Next

	'DB接続
	call cfConnectDatabase
	
	if agintJyoken = "3" then 
	'【日】
		if agstrDateF = agstrDateT then
			apintTenkiFlg = 1 '2001/11/09 Add
			
		'≪1日指定≫
			xstr = "select 0 as 明細," & Fnm & ".ﾒﾆｭｰｸﾞﾙｰﾌﾟCD," & Fnm & ".ﾒﾆｭｰ部門CD," & Fnm & ".ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称" _
				 & "," & Fnm & ".ﾒﾆｭｰ部門名称,A_日別売上F.曜日区分,A_日別売上F.天候,M_店舗.店舗CD,M_店舗.店舗名称 " _
				 & ",sum(" & Fnm & ".数量) as 数量の合計,sum(" & Fnm & ".売価金額) as 売価金額の合計" _
				 & ",sum(" & Fnm & ".原価金額) as 原価金額の合計 " _
				 & "from " & Fnm & " " _
				 & "Inner Join M_店舗 " _
				 & "On " & Fnm & ".企業CD=M_店舗.企業CD " _
				 & "And " & Fnm & ".店舗CD=M_店舗.店舗CD " 
				' & "AND " & Fnm & ".売上日 >= case when M_店舗.開店日 is null then '9999/99/99' else M_店舗.開店日 end " _
				 '& "AND " & Fnm & ".売上日 <= case when M_店舗.閉店日 is null then '9999/99/99' else M_店舗.閉店日 end " _
			xstr = xstr & "LEFT join A_日別売上F " _
				 & "ON A_日別売上F.企業CD = " & Fnm & ".企業CD " _
				 & "AND A_日別売上F.店舗CD = " & Fnm & ".店舗CD " _
				 & "AND A_日別売上F.売上日 = " & Fnm & ".売上日 " 			
			'Where
			xstr = xstr & " where " & Fnm & ".企業CD = " & aglngKigyoCd & " and "_
					    & "" & Fnm & ".売上日 = '" & agstrDateF & "' "
		else
		'≪複数日指定≫
			xstr = "select 0 as 明細," & Fnm & ".ﾒﾆｭｰｸﾞﾙｰﾌﾟCD," & Fnm & ".ﾒﾆｭｰ部門CD," & Fnm & ".ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称" _
				 & "," & Fnm & ".ﾒﾆｭｰ部門名称,M_店舗.店舗CD,M_店舗.店舗名称 " _
				 & ",sum(" & Fnm & ".数量) as 数量の合計,sum(" & Fnm & ".売価金額) as 売価金額の合計 " _
				 & ",sum(" & Fnm & ".原価金額) as 原価金額の合計 " _
				 & "from " & Fnm & " " _ 
				 & "Inner Join M_店舗 " _
				 & "On " & Fnm & ".企業CD=M_店舗.企業CD " _
				 & "And " & Fnm & ".店舗CD=M_店舗.店舗CD " 
				' & "AND " & Fnm & ".売上日 >= case when M_店舗.開店日 is null then '9999/99/99' else M_店舗.開店日 end " _
				' & "AND " & Fnm & ".売上日 <= case when M_店舗.閉店日 is null then '9999/99/99' else M_店舗.閉店日 end "
			
			'Where
			xstr = xstr & " where " & Fnm & ".企業CD = " & aglngKigyoCd & " and "_
			 & "" & Fnm & ".売上日 >= '" & agstrDateF & "' and " & Fnm & ".売上日 <= '" & agstrDateT & "' " _
			 & "and " & Fnm & ".数量 <>0 "
		end if
	else
	'【月・年】
		xstr = "select 0 as 明細," & Fnm & ".ﾒﾆｭｰｸﾞﾙｰﾌﾟCD," & Fnm & ".ﾒﾆｭｰ部門CD," & Fnm & ".ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称" _
			 & "," & Fnm & ".ﾒﾆｭｰ部門名称,M_店舗.店舗CD,M_店舗.店舗名称 " _
			 & ",sum(" & Fnm & ".数量) as 数量の合計,sum(" & Fnm & ".売価金額) as 売価金額の合計 " _
			 & ",sum(" & Fnm & ".原価金額) as 原価金額の合計 " _
			 & "from " & Fnm & ",M_店舗 " 
		'Where
'		xstr = xstr & " where " & Fnm & ".企業CD = " & aglngKigyoCd & " and "_
'			 & "" & Fnm & ".売上年月 >= '" & agstrDateF & "' and " & Fnm & ".売上年月 <= '" & agstrDateT & "' " _
'			 & "and " & Fnm & ".数量 <>0 "

		xstr = xstr & " where " & Fnm & ".企業CD = " & aglngKigyoCd & " and " & Fnm & ".数量 <>0 and "
			 
		if (agintJyoken = "1") then
		'年
			xstr = xstr & "" & Fnm & ".売上年度 >= " & agstrDateF & " and " & Fnm & ".売上年度 <= " & agstrDateT & " "
		
		else
		'月
			xstr = xstr & "" & Fnm & ".売上年月 >= '" & agstrDateF & "' and " & Fnm & ".売上年月 <= '" & agstrDateT & "' "
		
		end if 
	
	end if	

		
	tenpo = 0
	if len(agstrMeisaiTenpo) <> "0" then
		n = cint(len(agstrMeisaiTenpo))
		i = 0
		xstr = xstr & " and ("
		do until i = n
			i = i + 4
			tenpo = left(agstrMeisaiTenpo,i)
			if i <> 4 then
				xstr = xstr & " or "
				tenpo = right(tenpo,4)
			end if
			
			xstr = xstr & " " & Fnm & ".店舗CD = " & tenpo  
		loop
		xstr = xstr & ") and " & Fnm & ".企業CD = M_店舗.企業CD and " & Fnm & ".店舗CD = M_店舗.店舗CD"
	end if
	
	'◎◎◎◎GROUP句◎◎◎◎
	if agstrDateF = agstrDateT and agintJyoken = "3" then	'【一日指定】
		xstr = xstr & " GROUP BY A_日別売上F.曜日区分,A_日別売上F.天候,M_店舗.店舗CD,M_店舗.店舗名称, " _
						& "" & Fnm & ".ﾒﾆｭｰｸﾞﾙｰﾌﾟCD," & Fnm & ".ﾒﾆｭｰ部門CD," & Fnm & ".ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称, " & Fnm & ".ﾒﾆｭｰ部門名称 "
	else	'【月・年】【日】
		xstr = xstr & " GROUP BY " _
					& "" & Fnm & ".ﾒﾆｭｰｸﾞﾙｰﾌﾟCD," & Fnm & ".ﾒﾆｭｰ部門CD," & Fnm & ".ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称, " _
					& "" & Fnm & ".ﾒﾆｭｰ部門名称,M_店舗.店舗CD,M_店舗.店舗名称 " 
	end if
	
	apstrMeisaiSQL = xstr
	
	'◎◎◎◎OREDER句◎◎◎◎
    if apintGoukeiFLG = 0 then
		xstr = xstr & " order by M_店舗.店舗CD asc, "
		select case agintsort 
		case 1 'コード
					
		case 2 '数量
			xstr = xstr & "sum(" & Fnm & ".数量) desc,"
		case 3 '金額
			xstr = xstr & "sum(" & Fnm & ".売価金額) desc,"
		case 4 '粗利
			xstr = xstr & "sum(" & Fnm & ".売価金額) - sum(" & Fnm & ".原価金額) desc,"
		end select	
		xstr = xstr & "" & Fnm & ".ﾒﾆｭｰｸﾞﾙｰﾌﾟCD asc," & Fnm & ".ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称 asc, " _
					& "" & Fnm & ".ﾒﾆｭｰ部門CD asc," & Fnm & ".ﾒﾆｭｰ部門名称 asc"
	end if
	
	apstrMeisaiSQL = apstrMeisaiSQL & " order by M_店舗.店舗CD asc, "
	select case agintsort 
	case 1 'コード
					
	case 2 '数量
		apstrMeisaiSQL = apstrMeisaiSQL & "sum(" & Fnm & ".数量) desc,"
	case 3 '金額
		apstrMeisaiSQL = apstrMeisaiSQL & "sum(" & Fnm & ".売価金額) desc,"
	case 4 '粗利
		apstrMeisaiSQL = apstrMeisaiSQL & "sum(" & Fnm & ".売価金額) - sum(" & Fnm & ".原価金額) desc,"
	end select	
	apstrMeisaiSQL = apstrMeisaiSQL & "" & Fnm & ".ﾒﾆｭｰｸﾞﾙｰﾌﾟCD asc," & Fnm & ".ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称 asc, " _
								    & "" & Fnm & ".ﾒﾆｭｰ部門CD asc," & Fnm & ".ﾒﾆｭｰ部門名称 asc"
								    

    objRS.Open apstrMeisaiSQL,objConn
    if objRS.eof or objRS.bof then
		objRs.close			  '該当データ無し
		call cfCloseDatabase  '接続解除
		call asErrorHTML(SQL_DATA_NONE)
		exit function
	else

		i = 0
		if agintJyoken = "3" then
			if agstrDateF = agstrDateT then
				you = weekdayname(weekday(agstrDateF),true)
				agstrHeader = agstrHeader & " (" & you & ")" 

			end if
		end if
		i = 0
		
		apintGokei = ""
		apintGenka = ""
		apintSuryo = ""
		
		tenpocnt = objrs("店舗CD")
		do until objrs.eof = true
			tenpoH = objrs("店舗CD")
			if cint(tenpocnt) <> cint(tenpoH) then
				tenpocnt = tenpoH
'①売価-----------------------------------------------------------------------
				if ccur(kingakuS) = 0 then
					apintGokei = cstr(apintGokei) & "9999999999"
				else
					kingakuS = right("0000000000" & cstr(kingakuS),10)
					apintGokei = cstr(apintGokei) & cstr(kingakuS)  '10桁
				end if
				kingakuS = 0
'-------------------------------------------------------------------------売価
'②原価-----------------------------------------------------------------------
				if ccur(genkaS) = 0 then
					apintGenka = cstr(apintGenka) & "9999999999"
				else
					genkaS = right("0000000000" & genkaS,10)
					apintGenka = cstr(apintGenka) & cstr(genkaS)  '10桁
				end if
				genkaS = 0
'-------------------------------------------------------------------------原価
'③数量-----------------------------------------------------------------------
				if ccur(suryoS) = 0 then
					apintSuryo = cstr(apintSuryo) & "9999999999"
				else
					suryoS = right("0000000000" & suryoS,10)
					apintSuryo = cstr(apintSuryo) & cstr(suryoS)  '10桁
				end if
				suryoS = 0
'-------------------------------------------------------------------------数量
				
			end if
			kingakuS = ccur(kingakuS) + ccur(objrs("売価金額の合計"))
			genkaS = ccur(genkaS) + ccur(objrs("原価金額の合計"))
			suryoS = ccur(suryoS) + ccur(objrs("数量の合計"))
			objrs.movenext		
		loop
	end if
	
'①売価-----------------------------------------------------------------------
	if ccur(kingakuS) = 0 then
		apintGokei = cstr(apintGokei) & "9999999999"
	else
		kingakuS = right("0000000000" & cstr(kingakuS),10)
		apintGokei = cstr(apintGokei) & cstr(kingakuS)  '10K
	end if
'-------------------------------------------------------------------------売価
'②原価-----------------------------------------------------------------------
	if ccur(genkaS) = 0 then
		apintGenka = cstr(apintGenka) & "9999999999"
	else
		genkaS = right("0000000000" & genkaS,10)
		apintGenka = cstr(apintGenka) & cstr(genkaS)  '10K
	end if
'-------------------------------------------------------------------------原価
'③数量-----------------------------------------------------------------------
	if ccur(suryoS) = 0 then
		apintSuryo = cstr(apintSuryo) & "9999999999"
	else
		suryoS = right("0000000000" & suryoS,10)
		apintSuryo = cstr(apintSuryo) & cstr(suryoS)  '10K
	end if
'-------------------------------------------------------------------------数量
	objRs.close

	'ﾃﾞｰﾀﾍﾞｰｽｸﾛｰｽﾞ
	call cfCloseDatabase
	
'************************************************************************************総合計

'2001/11/09 集計項目に天候が入っていたので削除 Otani

	ystr = ""
if  apintGoukeiFLG = 1 then
	'DB接続
	call cfConnectDatabase
	
	if agintJyoken = "3" then
		ystr = "select 1 as 明細," & Fnm & ".ﾒﾆｭｰｸﾞﾙｰﾌﾟCD," & Fnm & ".ﾒﾆｭｰ部門CD," & Fnm & ".ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称"
		if agstrDateF = agstrDateT then
			ystr = ystr & "," & Fnm & ".ﾒﾆｭｰ部門名称,A_日別売上F.曜日区分,0 as 天候 "
		else
			ystr = ystr & "," & Fnm & ".ﾒﾆｭｰ部門名称 "
		end if
		ystr = ystr & ",99999 as 店舗CD,'総合計' as 店舗名称,sum(" & Fnm & ".数量) as 数量の合計,sum(" & Fnm & ".売価金額) as 売価金額の合計,sum(" & Fnm & ".原価金額) as 原価金額の合計 " _
			 & "from " & Fnm & " " _
			 & "Inner Join M_店舗 " _
			 & "On " & Fnm & ".企業CD=M_店舗.企業CD " _
			 & "And " & Fnm & ".店舗CD=M_店舗.店舗CD " 
			' & "AND " & Fnm & ".売上日 >= case when M_店舗.開店日 is null then '9999/99/99' else M_店舗.開店日 end " _
			' & "AND " & Fnm & ".売上日 <= case when M_店舗.閉店日 is null then '9999/99/99' else M_店舗.閉店日 end " _
		ystr = ystr & "LEFT join A_日別売上F " _
			 & "ON A_日別売上F.企業CD = " & Fnm & ".企業CD " _
			 & "AND A_日別売上F.店舗CD = " & Fnm & ".店舗CD " _
			 & "AND A_日別売上F.売上日 = " & Fnm & ".売上日 " 			
	else
		ystr = "select 1 as 明細," & Fnm & ".ﾒﾆｭｰｸﾞﾙｰﾌﾟCD," & Fnm & ".ﾒﾆｭｰ部門CD," & Fnm & ".ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称" _
			 & "," & Fnm & ".ﾒﾆｭｰ部門名称,99999 as 店舗CD,'総合計' as 店舗名称,sum(" & Fnm & ".数量) as 数量の合計 " _
			 & ",sum(" & Fnm & ".売価金額) as 売価金額の合計,sum(" & Fnm & ".原価金額) as 原価金額の合計 " _
			 & "from " & Fnm & " "
			 
	end if	
	
	if agintJyoken = "3" then
		ystr = ystr & " where " & Fnm & ".企業CD = " & aglngKigyoCd & " and "_
					& "" & Fnm & ".売上日 >= '" & agstrDateF & "' and " & Fnm & ".売上日 <= '" & agstrDateT & "' and " & Fnm & ".数量 <>0 "
	else
		ystr = ystr & " where " & Fnm & ".企業CD = " & aglngKigyoCd & " and " & Fnm & ".数量 <>0 and "

		if (agintJyoken = "1") then
		'年
			ystr = ystr & "" & Fnm & ".売上年度 >= " & agstrDateF & " and " & Fnm & ".売上年度 <= " & agstrDateT & " "
		
		else
		'月
			ystr = ystr & "" & Fnm & ".売上年月 >= '" & agstrDateF & "' and " & Fnm & ".売上年月 <= '" & agstrDateT & "' "
		
		end if 
	end if
		
	tenpo = 0
	if len(agstrMeisaiTenpo) = "4" then
		tenpo = agstrMeisaiTenpo	
		ystr = ystr & " and " & Fnm & ".店舗CD = " & tenpo  
	end if
	
	'◎◎◎◎GROUP句◎◎◎◎
	if agintJyoken = "3" and agstrDateF = agstrDateT then
		ystr = ystr & " GROUP BY A_日別売上F.曜日区分, " _
						& "" & Fnm & ".ﾒﾆｭｰｸﾞﾙｰﾌﾟCD," & Fnm & ".ﾒﾆｭｰ部門CD," & Fnm & ".ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称, " _
						& "" & Fnm & ".ﾒﾆｭｰ部門名称 " 
	else
		ystr = ystr & " GROUP BY " _
					& "" & Fnm & ".ﾒﾆｭｰｸﾞﾙｰﾌﾟCD," & Fnm & ".ﾒﾆｭｰ部門CD," & Fnm & ".ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称, " _
					& "" & Fnm & ".ﾒﾆｭｰ部門名称 " 
	end if
	
	'◎◎◎◎OREDER句◎◎◎◎
	ystr = ystr & " order by 明細,M_店舗.店舗CD"
	select case agintsort 
	case 1 'コード

	case 2 '数量
		ystr = ystr & ",sum(" & Fnm & ".数量) desc"
	case 3 '金額
		ystr = ystr & ",sum(" & Fnm & ".売価金額) desc"
	case 4 '粗利
		ystr = ystr & ",sum(" & Fnm & ".売価金額) - sum(" & Fnm & ".原価金額) desc"
	end select			
	ystr = ystr & "," & Fnm & ".ﾒﾆｭｰｸﾞﾙｰﾌﾟCD asc," & Fnm & ".ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称 asc, " _
				& "" & Fnm & ".ﾒﾆｭｰ部門CD asc," & Fnm & ".ﾒﾆｭｰ部門名称 asc "
						

    objRS.Open ystr,objConn
    if objRS.eof or objRS.bof then
		objRs.close			  '該当データ無し
		call cfCloseDatabase  '接続解除
		call asErrorHTML(SQL_DATA_NONE)
		exit function
	else
		apintGokeiS = 0
		do until objrs.eof = true
			apintGokeiS = ccur(apintGokeiS) + ccur(objrs("売価金額の合計"))
			apintGenkaS = ccur(apintGenkaS) + ccur(objrs("原価金額の合計"))
			apintSuryoS = ccur(apintSuryoS) + ccur(objrs("数量の合計"))
			objrs.movenext
		loop
	end if
	objRs.close
	
	call cfCloseDatabase
end if

	'ｱｸﾃｨﾌﾞﾚﾎﾟｰﾄ作成
	'★★★★ここから★★★★★

		Set rptServer = CreateObject(AR_GAR040 & ".ReportServer")
		rptServer.rptConnectString = DB_CONNECTSTRING_ARPT
		rptServer.SQL = ""
		iWhichRpt = CInt(Request.QueryString("cboReport"))


		rptServer.Report = cint(RPT_GAR040)
		'rptServer.EnhancedLogging=False
		rptServer.EnhancedLogging=False
		rptServer.RptPath = RPT_OUTPUT_PATH

		'ﾊﾟﾗﾒｰﾀ指定(ﾍﾟｰｼﾞ・日付・時間・企業名・対象年月日)
		rptServer.PagePtn             = Request("hidPage")
		rptServer.DatePtn             = Request("hidDate")
		rptServer.timePtn             = Request("hidTime")
		rptServer.SessionId           = SESSION.SessionID
		rptServer.RecordTime		  = apstrSysDate
		
		rptServer.gar040_KigyoCD      = aglngKigyoCd
		rptServer.gar040_KigyoNM      = Session("wk_ComName")
		
		rptServer.gar040_Taisyobi     = agstrHeader
		rptServer.gar040_GoukinS      = apintGokeiS '売価金額
		rptServer.gar040_Goukin		  = apintGokei		
		rptServer.gar040_GenkaS       = apintGenkaS	'原価金額
		rptServer.gar040_Genka		  = apintGenka		
		rptServer.gar040_SuryoS	      = apintSuryoS	'数量
		rptServer.gar040_Suryo		  = apintSuryo		
		rptServer.gar040_Sort         = agintsort
		rptServer.gar040_TenkiFlg     = apintTenkiFlg	'天気表示ﾌﾗｸﾞ（0：表示なし、1：表示あり）2001/11/09 Add
		
		'rptServer.gar040_TenpoNm  = ystr
		if ystr <> "" then xstr = xstr & " union " & ystr
		rptServer.SQL                 = xstr
		
		'レポートを作成します。
		bRunSuccess = rptServer.RunReport()

		fName = rptServer.FileName
				
		If  bRunSuccess  Then ' 成功
			
			'ActiveX Controlのコードを作成します。
			Call SendActiveXHTML(false,"parent.fraCommand.afPreview(1);")
			
		Else '<!-- rptServer.RunReport() 失敗 -->
			
			Call SendRunReportError()
		End If
			
		Set rptServer = Nothing

		Call CloseAndCleanup()

	'★★★★ここまで★★★★★

	afOpenRpt = SQL_SUCCESS

end function
%>

<%
function afOpenGrf()
'************************************************************************
'*  関数名　　: function afOpenGrf() 
'*  版数　　　: 001
'*  機能概要　: A_日別ﾒﾆｭｰFよりデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/09/21 Ver 001 版数を001とする  by 大谷
'************************************************************************
Dim apstrResultFlg
Dim apstrSql	'検索SQL文
Dim apstrLastDateF
Dim apstrLastDateT
Dim apintCnt
Dim apintTbl()
Dim apintShuCdF
Dim apintShuCdT
Dim apintYobiKbnF
Dim apintYobiKbnT

Dim apstrWhereTenpo		'店舗Where条件 2001/11/29 Add


	aglngTenpoCd = Request("selTenpo")

	'検索条件によって使用ﾌｧｲﾙを変更する
	if agintJyoken = "3" then
	
		'複数店舗選択  2001/11/29 Otani Add
		if (aglngTenpoCd = "0") then
		'【ナシ】
			apstrWhereTenpo = ""
		else
		'【アリ】
			apstrWhereTenpo = "AND A_日別売上F.店舗CD In (" & aglngTenpoCd & ") "
		end if


		'最小の週CDと曜日区分を取得
		agstrSql = "SELECT A_日別売上F.週CD, A_日別売上F.曜日区分 " _
				 & "FROM A_日別売上F " _ 
				 & "Inner Join M_店舗 " _
				 & "On A_日別売上F.企業CD=M_店舗.企業CD " _
				 & "And A_日別売上F.店舗CD=M_店舗.店舗CD " 
		'agstrSql = agstrSql & "AND A_日別売上F.売上日 >= case when M_店舗.開店日 is null then '9999/99/99' else M_店舗.開店日 end " _
				' & "AND A_日別売上F.売上日 <= case when M_店舗.閉店日 is null then '9999/99/99' else M_店舗.閉店日 end " _
		agstrSql = agstrSql & "WHERE A_日別売上F.企業CD = " & aglngKigyoCd & " " _
				 & "" & apstrWhereTenpo & " " _
				 & "AND	  A_日別売上F.売上日 >= '" & agstrDateF & "' " _
				 & "AND	  A_日別売上F.売上日 <= '" & agstrDateT & "' " _
				 & "GROUP BY A_日別売上F.週CD, A_日別売上F.曜日区分 " _
				 & "ORDER BY A_日別売上F.週CD, A_日別売上F.曜日区分" 
				 
		apstrResultFlg = cfMkArraySearchData(agstrSql,apintCnt,apintTbl,True)
		
		select case apstrResultFlg
		case SQL_NG
		'エラー
			call asErrorHTML(apstrResultFlg)
			exit function	
		case SQL_DATA_NONE
		'検索データ無し
			call asErrorHTML(apstrResultFlg)
			exit function
		end select
		
		'最小値
		apintShuCdF = apintTbl(0,0)
		apintShuCdF = left(apintShuCdF,4) - 1 & right(apintShuCdF,2)
		apintYobiKbnF = apintTbl(1,0)
		
		
		'最大値
		apintShuCdT = apintTbl(0,apintCnt-1)
		apintShuCdT = left(apintShuCdT,4) - 1 & right(apintShuCdT,2)
		apintYobiKbnT = apintTbl(1,apintCnt-1)		

	
		'SQL文作成
		apstrSql = "SELECT 今年.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,今年.ﾒﾆｭｰ部門CD,今年.ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称,今年.ﾒﾆｭｰ部門名称," _
				 & "今年.合計数量," _
				 & "case when 前年.前年合計数量 is null then 0 else 前年.前年合計数量 end," _
				 & "今年.合計売価金額," _
				 & "case when 前年.前年合計売価金額 is null then 0 else 前年.前年合計売価金額 end," _
				 & "今年.合計原価金額," _
				 & "case when 前年.前年合計原価金額 is null then 0 else 前年.前年合計原価金額 end "

		apstrSql = apstrSql & "FROM " _
				 & "(SELECT A_日別ﾒﾆｭｰF.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,A_日別ﾒﾆｭｰF.ﾒﾆｭｰ部門CD," _
				 & "A_日別ﾒﾆｭｰF.ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称,A_日別ﾒﾆｭｰF.ﾒﾆｭｰ部門名称," _
				 & "sum(A_日別ﾒﾆｭｰF.数量) as 合計数量," _
				 & "sum(A_日別ﾒﾆｭｰF.売価金額) as 合計売価金額," _
				 & "sum(A_日別ﾒﾆｭｰF.原価金額) as 合計原価金額 " _
				 & "FROM A_日別売上F " _
				 & "Inner Join M_店舗 " _
				 & "On A_日別売上F.企業CD=M_店舗.企業CD " _
				 & "And A_日別売上F.店舗CD=M_店舗.店舗CD " 
		'apstrSql = apstrSql & "AND A_日別売上F.売上日 >= case when M_店舗.開店日 is null then '9999/99/99' else M_店舗.開店日 end " _
				 '& "AND A_日別売上F.売上日 <= case when M_店舗.閉店日 is null then '9999/99/99' else M_店舗.閉店日 end " _
		apstrSql = apstrSql & "INNER JOIN A_日別ﾒﾆｭｰF ON " _
				 & "A_日別売上F.企業CD = A_日別ﾒﾆｭｰF.企業CD " _
				 & "AND A_日別売上F.店舗CD = A_日別ﾒﾆｭｰF.店舗CD " _
				 & "AND A_日別売上F.売上日 = A_日別ﾒﾆｭｰF.売上日 " _
				 & "Where A_日別売上F.企業CD = " & aglngKigyoCd & " " _
				 & "" & apstrWhereTenpo & " " _
				 & "and A_日別売上F.売上日 >= '" & agstrDateF & "' " _
				 & "and A_日別売上F.売上日 <= '" & agstrDateT & "' " _
				 & "and A_日別ﾒﾆｭｰF.数量 <>0 " _
				 & "GROUP BY A_日別ﾒﾆｭｰF.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,A_日別ﾒﾆｭｰF.ﾒﾆｭｰ部門CD," _
				 & "A_日別ﾒﾆｭｰF.ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称,A_日別ﾒﾆｭｰF.ﾒﾆｭｰ部門名称 " _
				 & ") AS 今年 "

		apstrSql = apstrSql & "LEFT JOIN " _
				 & "(SELECT A_日別ﾒﾆｭｰF.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,A_日別ﾒﾆｭｰF.ﾒﾆｭｰ部門CD," _
				 & "A_日別ﾒﾆｭｰF.ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称,A_日別ﾒﾆｭｰF.ﾒﾆｭｰ部門名称," _
				 & "sum(A_日別ﾒﾆｭｰF.数量) as 前年合計数量," _
				 & "sum(A_日別ﾒﾆｭｰF.売価金額) as 前年合計売価金額," _
				 & "sum(A_日別ﾒﾆｭｰF.原価金額) as 前年合計原価金額 " _
				 & "FROM A_日別売上F " _
				 & "Inner Join M_店舗 " _
				 & "On A_日別売上F.企業CD=M_店舗.企業CD " _
				 & "And A_日別売上F.店舗CD=M_店舗.店舗CD " 
		'apstrSql = apstrSql & "AND A_日別売上F.売上日 >= case when M_店舗.開店日 is null then '9999/99/99' else M_店舗.開店日 end " _
		'		 & "AND A_日別売上F.売上日 <= case when M_店舗.閉店日 is null then '9999/99/99' else M_店舗.閉店日 end " _
		apstrSql = apstrSql & "INNER JOIN A_日別ﾒﾆｭｰF ON " _
				 & "A_日別売上F.企業CD = A_日別ﾒﾆｭｰF.企業CD " _
				 & "AND A_日別売上F.店舗CD = A_日別ﾒﾆｭｰF.店舗CD " _
				 & "AND A_日別売上F.売上日 = A_日別ﾒﾆｭｰF.売上日 " _
				 & "Where A_日別売上F.企業CD = " & aglngKigyoCd & " " _
				 & "" & apstrWhereTenpo & " " _
				 & "and A_日別ﾒﾆｭｰF.数量 <>0 " _
				 & "and (CONVERT(varchar,A_日別売上F.週CD) + CONVERT(varchar,A_日別売上F.曜日区分) >= '" & apintShuCdF & apintYobiKbnF & "') " _
				 & "and (CONVERT(varchar,A_日別売上F.週CD) + CONVERT(varchar,A_日別売上F.曜日区分) <= '" & apintShuCdT & apintYobiKbnT & "') " _
				 & "GROUP BY A_日別ﾒﾆｭｰF.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,A_日別ﾒﾆｭｰF.ﾒﾆｭｰ部門CD," _
				 & "A_日別ﾒﾆｭｰF.ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称,A_日別ﾒﾆｭｰF.ﾒﾆｭｰ部門名称 " _
				 & ") AS 前年 " 


		apstrSql = apstrSql & "ON " _
				 & "今年.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD 	 =  前年.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD " _
				 & "AND	今年.ﾒﾆｭｰ部門CD 	 =  前年.ﾒﾆｭｰ部門CD " _
				 & "AND	今年.ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称 =  前年.ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称 " _
				 & "AND	今年.ﾒﾆｭｰ部門名称 =  前年.ﾒﾆｭｰ部門名称 "
		
		
	else


		'店舗選択
		if (aglngTenpoCd = "0") then
		'【ナシ】
			apstrWhereTenpo = ""
		else
		'【アリ】
			apstrWhereTenpo = "AND A_月別ﾒﾆｭｰF.店舗CD In (" & aglngTenpoCd & ") "
		end if

		'SQL文作成
		apstrSql = "SELECT 今年.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,今年.ﾒﾆｭｰ部門CD,今年.ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称,今年.ﾒﾆｭｰ部門名称," _
				 & "今年.合計数量," _
				 & "case when 前年.前年合計数量 is null then 0 else 前年.前年合計数量 end," _
				 & "今年.合計売価金額," _
				 & "case when 前年.前年合計売価金額 is null then 0 else 前年.前年合計売価金額 end," _
				 & "今年.合計原価金額," _
				 & "case when 前年.前年合計原価金額 is null then 0 else 前年.前年合計原価金額 end "

		apstrSql = apstrSql & "FROM " _
				 & "(SELECT A_月別ﾒﾆｭｰF.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,A_月別ﾒﾆｭｰF.ﾒﾆｭｰ部門CD," _
				 & "A_月別ﾒﾆｭｰF.ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称,A_月別ﾒﾆｭｰF.ﾒﾆｭｰ部門名称," _
				 & "sum(A_月別ﾒﾆｭｰF.数量) as 合計数量," _
				 & "sum(A_月別ﾒﾆｭｰF.売価金額) as 合計売価金額," _
				 & "sum(A_月別ﾒﾆｭｰF.原価金額) as 合計原価金額 " _
				 & "FROM A_月別ﾒﾆｭｰF " _
				 & "Where A_月別ﾒﾆｭｰF.企業CD = " & aglngKigyoCd & " " _
				 & "" & apstrWhereTenpo & " "
				 
		if (agintJyoken = "2") then
		'年月
			apstrSql = apstrSql & "and A_月別ﾒﾆｭｰF.売上年月 >= '" & agstrDateF & "' " _
								& "and A_月別ﾒﾆｭｰF.売上年月 <= '" & agstrDateT & "' "
		
		else
		'年
			
			apstrSql = apstrSql & "and A_月別ﾒﾆｭｰF.売上年度 >= " & agstrDateF & " " _
								& "and A_月別ﾒﾆｭｰF.売上年度 <= " & agstrDateT & " "
		
		end if
				 
		apstrSql = apstrSql	 & "and A_月別ﾒﾆｭｰF.数量 <>0 " _
				 & "GROUP BY A_月別ﾒﾆｭｰF.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,A_月別ﾒﾆｭｰF.ﾒﾆｭｰ部門CD," _
				 & "A_月別ﾒﾆｭｰF.ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称,A_月別ﾒﾆｭｰF.ﾒﾆｭｰ部門名称 " _
				 & ") AS 今年 "
				 
		apstrSql = apstrSql & "LEFT JOIN " _
				 & "(SELECT A_月別ﾒﾆｭｰF.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,A_月別ﾒﾆｭｰF.ﾒﾆｭｰ部門CD," _
				 & "A_月別ﾒﾆｭｰF.ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称,A_月別ﾒﾆｭｰF.ﾒﾆｭｰ部門名称," _
				 & "sum(A_月別ﾒﾆｭｰF.数量) as 前年合計数量," _
				 & "sum(A_月別ﾒﾆｭｰF.売価金額) as 前年合計売価金額," _
				 & "sum(A_月別ﾒﾆｭｰF.原価金額) as 前年合計原価金額 " _
				 & "FROM A_月別ﾒﾆｭｰF " _
				 & "Where A_月別ﾒﾆｭｰF.企業CD = " & aglngKigyoCd & " " _
				 & "" & apstrWhereTenpo & " "
				 
		if (agintJyoken = "2") then
		'年月

			apstrLastDateF = Format(DateAdd("yyyy",-1,agstrDateF),"yyyy/mm")
			apstrLastDateT = Format(DateAdd("yyyy",-1,agstrDateT),"yyyy/mm")

			apstrSql = apstrSql & "and A_月別ﾒﾆｭｰF.売上年月 >= '" & apstrLastDateF & "' " _
								& "and A_月別ﾒﾆｭｰF.売上年月 <= '" & apstrLastDateT & "' "
		
		else
		'年
			apstrLastDateF = agstrDateF - 1
			apstrLastDateT = agstrDateT - 1
			

			apstrSql = apstrSql & "and A_月別ﾒﾆｭｰF.売上年度 >= " & apstrLastDateF & " " _
								& "and A_月別ﾒﾆｭｰF.売上年度 <= " & apstrLastDateT & " "
		
		end if
				 
		apstrSql = apstrSql & "and A_月別ﾒﾆｭｰF.数量 <>0 " _
				 & "GROUP BY A_月別ﾒﾆｭｰF.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,A_月別ﾒﾆｭｰF.ﾒﾆｭｰ部門CD," _
				 & "A_月別ﾒﾆｭｰF.ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称,A_月別ﾒﾆｭｰF.ﾒﾆｭｰ部門名称 " _
				 & ") AS 前年 " 

		apstrSql = apstrSql & "ON " _
				 & "今年.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD 	 =  前年.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD " _
				 & "AND	今年.ﾒﾆｭｰ部門CD 	 =  前年.ﾒﾆｭｰ部門CD " _
				 & "AND	今年.ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称 =  前年.ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称 " _
				 & "AND	今年.ﾒﾆｭｰ部門名称 =  前年.ﾒﾆｭｰ部門名称 "
		
	end if



	select case agintsort 
	case 1 'コード
		apstrSql = apstrSql	& " order by 今年.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,今年.ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称, " _
					& "今年.ﾒﾆｭｰ部門CD,今年.ﾒﾆｭｰ部門名称 "

	case 2 '数量
		apstrSql = apstrSql & " order by 今年.合計数量 desc, " _
					& "今年.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,今年.ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称, " _
					& "今年.ﾒﾆｭｰ部門CD,今年.ﾒﾆｭｰ部門名称 "
	case 3 '金額
		apstrSql = apstrSql & " order by 今年.合計売価金額 desc, " _
					& "今年.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,今年.ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称, " _
					& "今年.ﾒﾆｭｰ部門CD,今年.ﾒﾆｭｰ部門名称 "
	case 4 '粗利
		apstrSql = apstrSql & " order by (今年.合計売価金額 - 今年.合計原価金額) desc, " _
					& "今年.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,今年.ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称, " _
					& "今年.ﾒﾆｭｰ部門CD,今年.ﾒﾆｭｰ部門名称"
	end select


	'検索データの取得
	apstrResultFlg = cfMkArraySearchData(apstrSql,aglngTotalData,agstrTblData,True)
	
	select case apstrResultFlg	
	case SQL_DATA_NONE
	'該当データ無し時の処理
		call asErrorHTML(apstrResultFlg)
		exit function
	case SQL_DATA_DEL
	'他ユーザからのデータ削除時の処理
		call asErrorHTML(apstrResultFlg)
		exit function
	case SQL_NG
	'エラー時
		call asErrorHTML(apstrResultFlg)
		exit function	
	case else
	'HTML文作成
		call csChartColorChange
		call asEditHTML_Graph
	end select

	afOpenGrf = SQL_SUCCESS
	
end function
%>


<%
Sub asEditHTML_Graph()
'************************************************************************
'*  関数名　　: Sub asEditHTML_Graph() 
'*  版数　　　: 001
'*  機能概要　: 明細表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/09/21  Ver 001 版数を001とする  by 大谷
'*  更新履歴　: 2003/04/04  Ver 002 グラフへの検索条件表示  by 山村(非コメント：toho大森 2003/06/18)
'************************************************************************
Dim apintIdx			'ループカウンタ
	
Dim aplngSuryoGokei		'合計数量
Dim aplngSuryoGokei_Z	'合計数量・前年
Dim aplngBaikaGokei		'合計売価
Dim aplngBaikaGokei_Z	'合計売価・前年

Dim aplngMaxCnt			'メニュー部門数
Dim Chart
Dim Font
Dim aplngMaxValueY		'最大値（Y軸）
Dim aplngMaxValueY2		'最大値（Y2軸）
Dim Toolbar

	'2003/04/04 Rev 1.4.4 by yamamura
	Select Case agintJyoken
	Case "1"	'年度指定
		if agstrDateF = agstrDateT then
			agstrSearch = agstrDateT & "年度　"
		else
			agstrSearch = agstrDateF & "年度～" & agstrDateT & "年度　"
		end if
	Case "2"
		if agstrDateF = agstrDateT then
			agstrSearch = agstrDateT & "月度　"
		else
			agstrSearch = agstrDateF & "月度～" & agstrDateT & "月度　"
		end if
	Case "3"
		if agstrDateF = agstrDateT then
			agstrSearch = agstrDateT & "　"
		else
			agstrSearch = agstrDateF & "～" & agstrDateT & "　"
		end if
	end select
	
	Select case agintSort
	Case "1"
		agstrSearch = agstrSearch & "(コード順)"
	Case "2"
		agstrSearch = agstrSearch & "(数量順)"
	Case "3"
		agstrSearch = agstrSearch & "(金額順)"
	Case "4"
		agstrSearch = agstrSearch & "(粗利順)"
	End select	
	'-------------------- ins-sta Rev 1.2.2 by にしむら --------------------
	'グラフタイトル(店舗名称)設定
	'(全店舗選択)
	if Request("selTenpo").item = "0" or left(Request("selTenpo").item,2) = "0," then
		agstrGrfTitle = " 【全店舗合計】 " 
	'(複数店舗選択)
	elseif ubound(agstrTenpoData) > 0 then
		agstrGrfTitle = " 【合計】 "
	else
		'店舗名称取得
		if (afGetTenpo=false) then
			exit sub
		end if
		if agstrGrfTitle <> "" and isnull(agstrGrfTitle) = false then
			agstrGrfTitle = " 【" + agstrGrfTitle + "】 "
		end if 
	end if 
	'-------------------------- ins-end Rev 1.2.2 -------------------------

	agstrGrfTitle = agstrGrfTitle & agstrSearch
	
	aplngMaxCnt = ubound(agstrTblData,2)
	apintIdx = 0

	aplngMaxValueY  = 0
	aplngMaxValueY2 = 0
	
	'①合計 -------------------------*
	if (agintEditFlg = agHYOJI_GRAPH_HI) then 
	'■構成比	
		aplngSuryoGokei = 0
		aplngBaikaGokei = 0
		aplngSuryoGokei_Z = 0
		aplngBaikaGokei_Z = 0
		
		'数量・売上金額の合計
		do until apintIdx > aplngMaxCnt
			aplngSuryoGokei = aplngSuryoGokei + ccur(cfsetzero(agstrTblData(4,apintIdx)))		
			aplngBaikaGokei = aplngBaikaGokei + ccur(cfsetzero(agstrTblData(6,apintIdx)))
			
			aplngSuryoGokei_Z = aplngSuryoGokei_Z + ccur(cfsetzero(agstrTblData(5,apintIdx))) 
			aplngBaikaGokei_Z = aplngBaikaGokei_Z + ccur(cfsetzero(agstrTblData(7,apintIdx))) 
			
			apintIdx = apintIdx + 1
			
		loop
		
	end if

	
	'HTML文作成
	%>
	<body>
	<center>

	<table width="90%">	
	<tr><td align="left">
	<font color="black">Ｘ軸：</font><font color="brown">メニュー部門</font>
<%	if (agintEditFlg = agHYOJI_GRAPH) then %>
		<font color="black">　　Ｙ軸：</font><font color="blue">金額</font>
		<font color="black">　　Ｙ２軸：</font><font color="green">数量</font>
	</td>
	<td  align=right>	
		<input type=button name=viewbtn value="モノクロ"  style="HEIGHT: 22px; WIDTH: 70px" 
			onclick="csChartColorChange(0,3)">
<%	else%>
		<font color="black">　　Ｙ軸：</font><font color="blue">構成比（％）</font>
	</td>
	<td  align=right>	
		<input type=button name=viewbtn value="モノクロ"  style="HEIGHT: 22px; WIDTH: 70px" 
			onclick="csChartColorChange(0,1)">
<%  end if%>
	</td></tr>
	</table>	
	
	<%

	Set Chart = Server.CreateObject("ChartFX.WebServer")

	'②プロパティ -------------------------*
	'チャートの背景色を設定
	chart.RgbBk = RGB(255,255,255)
	chart.Rgb2DBk = RGB(255,255,255)
	
	'3Dモード=False
	Chart.Chart3D = False
	
	'グラフの種類を設定
	Chart.AxesStyle = CAS_FLATFRAME

	'Y2軸セット
	if (agintEditFlg = agHYOJI_GRAPH) then 
	'★金額・数量
		Chart.Axis(1).Style = &H3828&
	end if
	
	'データの編集禁止
	chart.AllowDrag = False
	chart.AllowEdit = False

	'右クリックのメニュー【True：表示 False：非表示】
	chart.ContextMenus = false
	'Propertiesﾀﾞｲｱﾛｸﾞを表示しない
	chart.DblClk 2,0
	'表示ｴﾘｱのResizeを禁止
	chart.AllowResize = false
	'ﾁｬｰﾄﾃﾞｰﾀの編集を禁止
	Chart.AllowDrag = False
	'ﾏｰｶのﾄﾞﾗｯｸﾞ機能を無効に設定
	Chart.AllowEdit = False	
	'General Settings
	Chart.CylSides = 32
	
	'ToolBar表示（Copy to clipboard,Zoom,Print Preview,Print機能）
	Chart.ToolBar = true
	Set Toolbar = Chart.ToolbarObj
	Toolbar.RemoveItems 2,0	
	Toolbar.RemoveItems 14,1	
	Toolbar.RemoveItems 2,4	
	
	'スクロール（True:スクロール有り）
	chart.Scrollable = True

	'③通信チャネルOPEN ダイナミックデータを転送 -------------------------*
	if (agintEditFlg = agHYOJI_GRAPH) then 
	'★金額・数量
		Chart.OpenDataEx COD_VALUES,6,aplngMaxCnt + 1	'項目数=ﾒﾆｭｰ部門数、系列数=6
	else
	'■構成比
		Chart.OpenDataEx COD_VALUES,4,aplngMaxCnt + 1	'項目数=ﾒﾆｭｰ部門数、系列数=4
	end if


	'④Y軸、Y2軸を設定 -------------------------*
	'※データの転送まえに行う
	if (agintEditFlg = agHYOJI_GRAPH) then 
	'★金額・数量
		Chart.Series(0).YAxis = AXIS_Y
		Chart.Series(1).YAxis = AXIS_Y
		Chart.Series(2).YAxis = AXIS_Y
		Chart.Series(3).YAxis = AXIS_Y
		Chart.Series(4).YAxis = AXIS_Y2
		Chart.Series(5).YAxis = AXIS_Y2
	end if

	'⑤データセット -------------------------*
	if (agintEditFlg = agHYOJI_GRAPH) then 
	'★金額・数量
		for apintIdx = 0 to aplngMaxCnt
	
			'第1データ系列（粗利）
			Chart.ValueEx(0,apintIdx) = ccur(agstrTblData(6,apintIdx)) - ccur(agstrTblData(8,apintIdx))
			'第2データ系列（原価）
			Chart.ValueEx(1,apintIdx) = cfsetzero(agstrTblData(8,apintIdx))
			
			'第3データ系列（粗利・前年）
			Chart.ValueEx(2,apintIdx) = ccur(agstrTblData(7,apintIdx)) - ccur(agstrTblData(9,apintIdx))
			'第4データ系列（原価・前年）
			Chart.ValueEx(3,apintIdx) = cfsetzero(agstrTblData(9,apintIdx))

			'第5データ系列（数量）
			Chart.ValueEx(4,apintIdx) = cfsetzero(agstrTblData(4,apintIdx))
			'第6データ系列（数量・前年）
			Chart.ValueEx(5,apintIdx) = cfsetzero(agstrTblData(5,apintIdx))

			
			'Y軸（売上金額）の最大値
			if (aplngMaxValueY < ccur(agstrTblData(6,apintIdx))) then
				aplngMaxValueY = ccur(agstrTblData(6,apintIdx))
			end if
			
			if (aplngMaxValueY < ccur(agstrTblData(7,apintIdx))) then
				aplngMaxValueY = ccur(agstrTblData(7,apintIdx))
			end if
			
			
			'Y2軸（数量）の最大値
			if (aplngMaxValueY2 < clng(agstrTblData(4,apintIdx))) then
				aplngMaxValueY2 = clng(agstrTblData(4,apintIdx))
			end if
			
			if (aplngMaxValueY2 < clng(agstrTblData(5,apintIdx))) then
				aplngMaxValueY2 = clng(agstrTblData(5,apintIdx))
			end if

		next
	else
	'■構成比
		for apintIdx = 0 to aplngMaxCnt
	
			'第1データ系列（売上金額）
			if (aplngBaikaGokei = 0) then
				Chart.ValueEx(0,apintIdx) = 0
			else
				Chart.ValueEx(0,apintIdx) = ccur(agstrTblData(6,apintIdx)) / ccur(aplngBaikaGokei) * 100
			end if
			
			
			'第2データ系列（売上金額・前年）
			if (aplngBaikaGokei_Z = 0) then
				Chart.ValueEx(1,apintIdx) = 0
			else
				Chart.ValueEx(1,apintIdx) = ccur(agstrTblData(7,apintIdx)) / ccur(aplngBaikaGokei_Z) * 100
			end if
			
			'第5データ系列（数量）
			if (aplngSuryoGokei = 0) then
				Chart.ValueEx(2,apintIdx) = 0
			else
				Chart.ValueEx(2,apintIdx) = ccur(agstrTblData(4,apintIdx))/ ccur(aplngSuryoGokei) * 100			
			end if
			
			'第6データ系列（数量・前年）
			if (aplngSuryoGokei_Z = 0) then
				Chart.ValueEx(3,apintIdx) = 0
			else
				Chart.ValueEx(3,apintIdx) = ccur(agstrTblData(5,apintIdx))/ ccur(aplngSuryoGokei_Z) * 100
			end if

		next
	
	end if
	
	'⑥通信チャネルCLOSE -------------------------*
	Chart.CloseData COD_VALUES

	'⑦グラフ -------------------------*
	if (agintEditFlg = agHYOJI_GRAPH) then 
	'★金額・数量
		Chart.Series(0).Gallery = BAR
		Chart.Series(1).Gallery = BAR
		Chart.Series(2).Gallery = BAR
		Chart.Series(3).Gallery = BAR
		Chart.Series(4).Gallery = LINES
		Chart.Series(5).Gallery = LINES
	
		Chart.Series(0).Stacked = False
		Chart.Series(1).Stacked = True
		Chart.Series(2).Stacked = False
		Chart.Series(3).Stacked = True
		Chart.Series(4).Stacked = False
		Chart.Series(5).Stacked = False

		Chart.Series(4).Border = True
		Chart.Series(5).Border = True
	
		'マーカの形状の設定
		Chart.Series(4).MarkerShape = MK_CIRCLE		'●
		Chart.Series(5).MarkerShape = MK_TRIANGLE	'▲
	
	else
	'■構成比
		Chart.Series(0).Gallery = BAR
		Chart.Series(1).Gallery = BAR
		Chart.Series(2).Gallery = LINES
		Chart.Series(3).Gallery = LINES
	
		Chart.Series(2).Border = True
		Chart.Series(3).Border = True
	
		'マーカの形状の設定
		Chart.Series(2).MarkerShape = MK_CIRCLE		'●
		Chart.Series(3).MarkerShape = MK_TRIANGLE	'▲
	
	end if

	'⑧X軸 -------------------------*
	'X軸ラベルを設定
	for apintIdx = 0 to aplngMaxCnt
		Chart.Legend(apintIdx) = cfSetSpace(agstrTblData(3,apintIdx))
	next
	
	'X軸、Y軸のﾌｫﾝﾄを変更
	call asSetFont(Chart.Axis(AXIS_X).Font,8,false)
	call asSetFont(Chart.Axis(AXIS_Y).Font,10,false)
	
	'X軸のラベルを「90度」回転
	Chart.Axis(AXIS_X).LabelAngle = 90	
	
	'X軸、Y軸の文字色設定
	Chart.Axis(AXIS_X).TextColor = &H00000080&
	Chart.Axis(AXIS_Y).TextColor = &H00800000&
	
	'⑨Y軸 -------------------------*
	'Y軸のFormat設定
	if (agintEditFlg = agHYOJI_GRAPH) then
	'★金額・数量
		Chart.Axis(AXIS_Y).Format = "#,##0"
	else
	'■構成比
		Chart.Axis(AXIS_Y).Format = "#,##0.0"
	end if
	
	'Y軸の最小値設定 
	Chart.Axis(AXIS_Y).min = 0

	'Y軸の最大値設定 
	if (agintEditFlg = agHYOJI_GRAPH) then 
	'★金額・数量
		Chart.Axis(AXIS_Y).Max = aplngMaxValueY
	end if
	
	'⑩Y2軸 -------------------------*
	'Y2軸の設定（ﾌｫﾝﾄ、文字色、Format、最小値設定）
	if (agintEditFlg = agHYOJI_GRAPH) then 
	'★金額・数量
		call asSetFont(Chart.Axis(AXIS_Y2).Font,10,false)
		Chart.Axis(AXIS_Y2).min = 0
		Chart.Axis(AXIS_Y2).Max = aplngMaxValueY2
		
		Chart.Axis(AXIS_Y2).Format = "#,##0"
		Chart.Axis(AXIS_Y2).TextColor = &H00008000&
	end if
		
	'⑪凡例ボックス -------------------------*
	'データ系列の凡例ボックスを表示
	Chart.SerLegBox = TRUE
	'凡例ボックスを下に表示
	Chart.SerLegBoxObj.Docked = TGFP_BOTTOM
	
	if (agintEditFlg = agHYOJI_GRAPH) then 
	'★金額・数量	
		'データ系列のラベル
		Chart.SerLeg(0) = "粗利" 
		Chart.SerLeg(1) = "原価" 
		Chart.SerLeg(2) = "前年粗利" 
		Chart.SerLeg(3) = "前年原価" 
		Chart.SerLeg(4) = "売上数量" 
		Chart.SerLeg(5) = "前年売上数量" 
	
		'ｸﾞﾗﾌの色
		chart.OpenDataEx COD_COLORS,6,0
		chart.Color(0) = &H100002C&
		chart.Color(1) = &H1000016&
		chart.Color(2) = &H1000008&
		chart.Color(3) = &H100000E&
		chart.Color(4) = &H1000016&
		chart.Color(5) = &H100000B&
		chart.CloseData COD_COLORS	
	
	else
	'■構成比
		'データ系列のラベル
		Chart.SerLeg(0) = "売上金額" 
		Chart.SerLeg(1) = "前年売上金額" 
		Chart.SerLeg(2) = "売上数量" 
		Chart.SerLeg(3) = "前年売上数量" 
	
		'ｸﾞﾗﾌの色
		chart.OpenDataEx COD_COLORS,4,0
		chart.Color(0) = &H100002C&
		chart.Color(1) = &H1000008&
		chart.Color(2) = &H100000E&
		chart.Color(3) = &H100000B&
		chart.CloseData COD_COLORS	
	
	end if
	
	
	'データ系列ラベルのフォントを変更
	call asSetFont(Chart.SerLegBoxObj.Font,10,True)

	'⑫タイトル -------------------------*
	'グラフタイトルを設定
	if (agintEditFlg = agHYOJI_GRAPH) then 
	'★金額・数量	
		'-------------------- ins-sta Rev 1.2.2 by にしむら --------------------
		Chart.Title(CHART_TOPTIT) = "メニュー部門別売上（金額・数量）" + agstrGrfTitle
		'Chart.Title(CHART_TOPTIT) = "メニュー部門別売上（金額・数量）"
		'-------------------------- ins-end Rev 1.2.2 -------------------------
	else
	'■構成比
		'-------------------- ins-sta Rev 1.2.2 by にしむら --------------------
		Chart.Title(CHART_TOPTIT) = "メニュー部門別売上（構成比）" + agstrGrfTitle
		'Chart.Title(CHART_TOPTIT) = "メニュー部門別売上（構成比）"
		'-------------------------- ins-end Rev 1.2.2 -------------------------
	end if
	
	
	
	'グラフタイトルのフォントを変更
	call asSetFont(Chart.TopFont,12,True)

%>

<%= chart.GetHtmlTag("90%","80%")  %>

<br>

	<form action="廃止crw.asp" method="POST" name="frmcrw" onsubmit="return false" target="fraPreview">

		<% if (agintEditFlg = agHYOJI_GRAPH) then %>
			<input type="button" value="構成比" style="HEIGHT: 22px; WIDTH: 70px" name="btnTouroku" 
				onclick="frmcrw.submit()">
			<input type="hidden" name="hidEditFlg" value="2">
		<% else %>
			<input type="button" value="金額・数量" style="HEIGHT: 22px; WIDTH: 70px" name="btnTouroku" 
				onclick="frmcrw.submit()">
			<input type="hidden" name="hidEditFlg" value="0">
		<% end if %>

		<input type="hidden" name="hidKigyoCd"			value="<% = aglngKigyoCd %>">
		<input type="hidden" name="rdoSort"				value="<% = agintSort %>">
		<input type="hidden" name="rdoJyoken"			value="<% = agintJyoken %>">
		<input type="hidden" name="TaisyoFrom_Year"		value="<% = left(agstrDateF,4) %>">
		<input type="hidden" name="TaisyoFrom_Month"	value="<% = mid(agstrDateF,6,2) %>">
		<input type="hidden" name="TaisyoFrom_Day"		value="<% = right(agstrDateF,2) %>">
		<input type="hidden" name="TaisyoTo_Year"		value="<% = left(agstrDateT,4) %>">
		<input type="hidden" name="TaisyoTo_Month"		value="<% = mid(agstrDateT,6,2) %>">
		<input type="hidden" name="TaisyoTo_Day"		value="<% = right(agstrDateT,2) %>">
		<input type="hidden" name="hidKessanD"			value="<% = agstrKessanD %>">
		<input type="hidden" name="hidKessanM"			value="<% = agstrKessanM %>">
		<input type="hidden" name="selTenpo"			value="<% = aglngTenpoCd %>">

	</form>

	</center>
	</body>
	</html>
	
<%
end sub
%>

<%
sub asSetFont(apstrNm,apintSize,apblnBold)
'************************************************************************
'*  関数名　　: sub asSetFont()
'*  版数　　　: 001
'*  機能概要　: グラフのフォントの設定
'*  引数　　　: 
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2001/09/26 Ver 001 版数を001とする  by 大谷
'************************************************************************
	Dim Font

	Set Font = apstrNm 
	Font.Name = "ＭＳ Ｐゴシック"
	Font.Charset = 128 '日本語を設定
	Font.Size = apintSize
	Font.Bold = apblnBold

end sub
%>

<%
Sub asErrorHTML(apintError)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: apintError(IN):SQL_DATA_NONE･･･ﾃﾞｰﾀ無し・SQL_NG･･･ﾃﾞｰﾀﾍﾞｰｽｴﾗｰ
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/07/30 Ver 001 版数を001とする  by 林田
'************************************************************************
	Dim apstrMsg  'エラーメッセージ
	
	'エラー分別
	select case apintError
		case SQL_DATA_NONE
			apstrMsg = "検索データはありませんでした"
		case SQL_NG
			apstrMsg = "データベースエラー(管理者に問い合わせてください)"
		case SQL_DATA_DEL
			apstrMsg = "他のユーザーによりデータが削除されています"			
		case ELSE
			apstrMsg = "エラーが発生しました"
	end select
	
	'HTML作成
%>
<%	if (agintEditFlg = agHYOJI_PREVIEW) then %>
		<!--<body onload="setTimeout('csClrRPTSTATUS()',3000)">-->
		<body>
<%	else%>
		<body>
<%	end if%>
	<center>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td nowrap align="center"><font color="red" size="4"><strong><% = apstrMsg%><strong></font>
	</td></tr>
	</table>
	</center>

	</body>
	</html>
	
<%
end sub
%>

<%
function afGetTenpo()
'************************************************************************
'*  関数名　　: function afGetTenpo() 
'*  版数　　　: 001
'*  機能概要　: 選択店舗ﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/01/07 Ver 001 版数を001とする  by にしむら
'************************************************************************
Dim apstrSql		'SQL文

	afGetTenpo = false

	apstrSql = "SELECT 店舗名称 FROM M_店舗" & _
			   " WHERE 店舗CD=" & Request("selTenpo").item & " and 企業CD = " & aglngKigyoCd 
 
	Select Case cfGetSearchData(apstrSql,agstrGrfTitle,true)
	case SQL_NG
	'ｴﾗｰ
		call asErrorHTML(SQL_NG)
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		call asErrorHTML(SQL_DATA_NONE)
		exit function
	case SQL_SUCCESS
	end select
	
	afGetTenpo = true

End function
%>
