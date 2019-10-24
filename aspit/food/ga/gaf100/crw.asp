<%@ Language=VBScript %>
<% option explicit%>
<%
Response.Buffer = TRUE 

%>

<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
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
Dim apintError
Dim aglngKigyoCd				'所属企業コード
Dim agintJyoken					'検索条件
Dim agstrDate					'対象日
Dim agstrDateF					'対象日FROM
Dim agstrDateT					'対象日TO
Dim agstrSessionID
Dim agstrSystemDate
Dim agstrYoubi
Dim agstrTenpoData				'店舗選択ﾃﾞｰﾀ
Dim agintTenpoCnt
Dim agstrSql

Dim agintNendoFlg
Dim agintGetudoFlg
Dim agstrKessanM
Dim agstrKessanD

Dim agvalTblData()				'検索結果データ
Dim apvalTblCnt					'検索結果データ
Dim agvalNotData()				'検索結果データ
Dim apvalNotCnt					'検索結果データ

Dim agstrMeisaiTenpo
Dim agintTenpoCD
Dim agstrOX(4)
Dim agstrYYYYMM                  '引継ぎ年月
Dim YosanKyaku
Dim JissekiKyaku
Dim YosanKin
Dim JissekiKin
Dim Hiritu

call asMain


Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/09/17 Ver 001 版数を001とする  by 宮城
'************************************************************************
	Dim apintIdx
	
	'ｾｯｼｮﾝﾁｪｯｸ
	if not cfSessionChk then exit sub
	
	for apintIdx = 0 to 3
		select case apintIdx
		case 0
			'引継データの格納
			 apintError = Getdate
		case 1
			'ファイルの検索
			 apintError =  Kensaku
		case 2
			'合計の計算
			call Goukei
		case 3
			apintError =  SetHTML
		end select
		if apintError <> SQL_SUCCESS then
			call asErrorHTML(apintError)
			Exit Sub
		end if	
	next
end sub
%>
<%
function Getdate
'************************************************************************
'*  関数名　　: Sub Getdate() 
'*  版数　　　: 001
'*  機能概要　: 検索条件格納処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/09/17 Ver 001 版数を001とする  by 宮城
'************************************************************************
	Dim apstrDateY
	Dim apstrDateM
	Dim apstrDateD
	Dim Sysdate
	Sysdate = format(now,"yyyy/mm/dd")
	
	aglngKigyoCd = Request("hidKigyoCd")
	agintJyoken = Request("rdoJyoken")
	agintNendoFlg = Request("hidNendoFlg")
	agintGetudoFlg = request("hidGetudoFlg")
	agstrKessanM = request("hidKessanM")
	agstrKessanD = request("hidKessanD")
	'agintTenpoCnt = request("selTenpo")
	'agstrTenpoData = request("hidTenpoData")
	
	
	if agintJyoken = 2 then '売上日
		apstrDateY = request("Taisyo_Year")
		apstrDateM = request("Taisyo_Month")
		apstrDateD = request("Taisyo_Day")
		agstrDate = apstrDateY & "/" & apstrDateM & "/" & apstrDateD
	else					'店舗(3)
		apstrDateY = request("Taisyo_Year")
		apstrDateM = request("Taisyo_Month")
		
		'明細対象期間
		agstrDate = apstrDateY & "/" & apstrDateM
		agstrYYYYMM = agstrDate & "/" & "01"
'		call csChangeGetudo(agstrDate,right("00" & agstrKessanM,2),right("00" & agstrKessanD,2),agintNendoFlg,agintGetudoFlg,agstrDateF,agstrDateT)
		call csGetGetudoDate(agstrDate,agstrKessanD,agintGetudoFlg,agstrDateF,agstrDateT)
		
		
		
'		if left(agstrDateF,4) = left(agstrDateT,4) then
'			agstrDateT = apstrDateY & "/" & right(agstrDateT,5)
'		else
'			agstrDateT = (apstrDateY + 1) & "/" & right(agstrDateT,5)
'		end if
		'システム日付との比較
		if Sysdate <= agstrDateT then
			agstrDateT = Sysdate
		end if
'		agstrDateF = apstrDateY & "/" & right(agstrDateF,5)
		agstrDate = apstrDateY & "/" & right(agstrDateF,5)
	end if
	Getdate  = SQL_SUCCESS
end function

function Kensaku
'************************************************************************
'*  関数名　　: function Kensaku() 
'*  版数　　　: 001
'*  機能概要　: 検索＆格納処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/09/17 Ver 001 版数を001とする  by 宮城
'*  更新履歴　: 2009/10/06 Rev 9.10.06 閉店非表示対応  by 大庭
'************************************************************************
	Dim apintUbound
	Dim apintidx
	Dim apintindex
	Dim apintidx2
	Dim apintYosan
	Dim apintJiseki
	Dim apintBound
	Dim apstrDate
	Dim apintTenpocd
	Dim apintlen
	
	if agintJyoken = 2 then  '検索条件"売上日"-----------------9/27追加
		agstrsql ="SELECT '" & agstrDate & "' AS 売上日, M_店舗.店舗CD, M_店舗.店舗名称, "
		agstrsql = agstrsql & "" & 0 & "," & 0 & "," & 0 & ", " & 0 & ",'" & 0.00 & "' "
		agstrsql = agstrsql & " FROM M_店舗" 
		agstrsql = agstrsql & " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
		agstrsql = agstrsql & " LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD"
		agstrsql = agstrsql & " WHERE M_店舗.企業CD=" & aglngKigyoCd 
		agstrsql = agstrsql & " AND 店舗区分=0"  '店舗区分が「店舗」のみ
		agstrsql = agstrsql & " AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
		agstrsql = agstrsql & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
		agstrsql = agstrsql & " ELSE '9999/99/99' END)>='" & trim(request("hidDateG_F")) & "'"			   
		agstrsql = agstrsql & " ORDER BY M_店舗.店舗CD" 	
	
	else					 '検索条件"店舗"	
		 agstrsql ="SELECT " & agstrDate & " AS 売上日, M_店舗.店舗CD, M_店舗.店舗名称, " _
					& "" & 0 & "," & 0 & "," & 0 & "," & 0 & ",'" & 0.00 & "' " _
					& "FROM M_店舗 " _
					& "WHERE M_店舗.店舗区分=0 AND M_店舗.企業CD=" & aglngKigyoCd & " " _
					 & "AND M_店舗.店舗CD=" & Request("selTenpo")
	end if
	'検索データの取得
	select case cfMkArraySearchData(agstrSql,apvalNotCnt,agvalNotData,True)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "Kensaku(crw.asp):" & err.Description & "【SQL】" & agstrsql, "Error","gaf100")
		Kensaku = SQL_NG
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		Kensaku = SQL_DATA_NONE
		exit function
	case SQL_SUCCESS
	'検索データあり
		Kensaku = SQL_SUCCESS
		apintUbound = ubound(agvalNotData,2)
	end select	
			'----------------------------------ここまで
	
	
	'SQL文作成
	call asMakeSQL()	
	
	'検索データの取得
	select case cfMkArraySearchData(agstrSql,apvalTblCnt,agvalTblData,True)
	case SQL_NG
	'エラー
		'call asErrorHTML(99)
		Kensaku = SQL_NG
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asTuika
		
		if agintJyoken = 2 then  '検索条件"売上日"
			redim preserve agvalTblData(7,apintUbound)
			for apintidx = 0 to apintUbound
				for apintindex = 0 to 7
					agvalTblData(apintindex,apintidx) = agvalNotData(apintindex,apintidx)
				next 
			next
		else					 '検索条件"店舗"
			redim preserve agvalTblData(7,1)
			for apintindex = 0 to 7
				agvalTblData(apintindex,0) = agvalNotData(apintindex,0)
			next			
		end if
		Kensaku = SQL_SUCCESS
	case SQL_SUCCESS
	'検索データあり
		if agintJyoken = 2 then  '検索条件"売上日"-------------------------------
			for apintindex = 0 to ubound(agvalNotData,2)
				for apintidx = 0 to ubound(agvalTblData,2)
					if clng(agvalTblData(1,apintidx)) = clng(agvalNotData(1,apintindex)) then '店舗CDで判断
						if agvalTblData(2,apintidx) = 1 then
							for apintidx2 = 5 to 6		'日別売上格納
								agvalNotData(apintidx2,apintindex) = agvalTblData(apintidx2,apintidx)
							next
						else
							for apintidx2 = 3 to 4		'日別売上予算格納
								agvalNotData(apintidx2,apintindex) = agvalTblData(apintidx2,apintidx)
							next
						end if
						apintYosan = agvalNotData(4,apintindex)
						apintJiseki = agvalNotData(6,apintindex)
						if clng(apintYosan) <> 0 and clng(apintJiseki) <> 0 then
							agvalNotData(7,apintindex) =  formatpercent(clng(apintJiseki) / clng(apintYosan),2) '予算比
							apintlen = len(agvalNotData(7,apintindex)) - 1
							agvalNotData(7,apintindex) = left(agvalNotData(7,apintindex),apintlen)
						else
							agvalNotData(7,apintindex) = "0.00"
						end if
					end if
				next
			next
			redim preserve agvalTblData(7,apintUbound)
			for apintidx = 0 to apintUbound
				for apintindex = 0 to 7
					agvalTblData(apintindex,apintidx) = agvalNotData(apintindex,apintidx)
				next		
			next
		else					'検索条件"店舗"----------------------------------
			apintTenpocd = Request("selTenpo")
			apstrDate = agvalTblData(0,0)
			for apintidx = 0 to ubound(agvalTblData,2)
				if apstrDate <> agvalTblData(0,apintidx) then
					apintBound = apintBound + 1
					apstrDate = agvalTblData(0,apintidx)
				end if
			next
			redim preserve agvalNotData(7,apintBound)
			agvalNotData(0,0) = agvalTblData(0,0)
			for apintidx = 0 to ubound(agvalNotData,2)
				for apintindex = 0 to 6
					agvalNotData(apintindex,apintidx) = 0
				next
				agvalNotData(7,apintidx) = "0.00"
			next
			apintidx = 0
			for apintindex = 0 to ubound(agvalNotData,2)
				agvalNotData(0,apintindex) = agvalTblData(0,apintidx)
				do until agvalTblData(0,apintidx) <> agvalNotData(0,apintindex)  '売上日で判断
					if agvalTblData(2,apintidx) = 1 then
						for apintidx2 = 5 to 6		'日別売上格納
							agvalNotData(apintidx2,apintindex) = agvalTblData(apintidx2,apintidx)
						next
					else
						for apintidx2 = 3 to 4		'日別売上予算格納
							agvalNotData(apintidx2,apintindex) = agvalTblData(apintidx2,apintidx)
						next
					end if
					apintYosan = agvalNotData(4,apintindex)
					apintJiseki = agvalNotData(6,apintindex)
					if clng(apintYosan) <> 0 and clng(apintJiseki) <> 0 then
						agvalNotData(7,apintindex) =  formatpercent(clng(apintJiseki) / clng(apintYosan),2)  '予算比
						apintlen = len(agvalNotData(7,apintindex)) - 1
						agvalNotData(7,apintindex) = left(agvalNotData(7,apintindex),apintlen)
					else
						agvalNotData(7,apintindex) = "0.00"
					end if
					agvalNotData(1,apintindex) = apintTenpocd
					apintidx = apintidx + 1
					if apintidx > ubound(agvalTblData,2) then exit do
				loop
				'apintidx = 0
			next
			apintUbound = ubound(agvalNotData,2)
			redim preserve agvalTblData(7,apintUbound)
			for apintidx = 0 to apintUbound
				for apintindex = 0 to 7
					agvalTblData(apintindex,apintidx) = agvalNotData(apintindex,apintidx)
				next		
			next
		end if
		Kensaku = SQL_SUCCESS
	end select	
	
	
end function

function asTuika
'************************************************************************
'*  関数名　　: function asTuika() 
'*  版数　　　: 001
'*  機能概要　: 日別売上Fもしくは日別売上予算Fの どちらか一方のみ存在する場合
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/09/28 Ver 001 版数を001とする  by 宮城
'************************************************************************
	
end function
sub asMakeSQL
'************************************************************************
'*  関数名　　: Sub asMakeSQL() 
'*  版数　　　: 001
'*  機能概要　: SQL文作成処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/09/17 Ver 001 版数を001とする  by 宮城
'************************************************************************
	Dim apintIndex
	Dim apintZero
	Dim apintOne
	
	apintZero = 0
	apintOne = 1
	
	'明細ｾｯﾄ
	agintTenpoCnt	= replace(Request("selTenpo")," ","")
	agstrTenpoData  = split(cstr(agintTenpoCnt),",",-1,1)
	
	if agintTenpoCnt="" then
		'redim agstrTenpoData(0)
		agintTenpoCnt	= replace(Request("hidTenpoData")," ","")
		agstrTenpoData  = split(cstr(agintTenpoCnt),",",-1,1)
	end if

	agstrMeisaiTenpo = ""
	for apintIndex = 0 to ubound(agstrTenpoData)
		agstrMeisaiTenpo = agstrMeisaiTenpo & right("0000" & agstrTenpoData(apintIndex),4)
	next
	
	if agintJyoken = 2 then  '検索条件"売上日"
	agstrsql = "select A_日別売上F.売上日,M_店舗.店舗CD," & apintOne & " as flg," & apintZero & " as aaa, " & apintZero & " as bbb,A_日別売上F.客数," _
				 & "A_日別売上F.純売上," & apintZero & " as ccc from A_日別売上F,M_店舗 where A_日別売上F.企業CD = " & aglngKigyoCd & " " _
				 & "AND M_店舗.店舗CD = A_日別売上F.店舗CD AND A_日別売上F.売上日 = '" & agstrDate & "' AND M_店舗.店舗区分 = 0 "_   
				 & "union " _ 
				 & "select A_日別売上予算F.売上日,M_店舗.店舗CD," & apintZero & ",A_日別売上予算F.客数,A_日別売上予算F.金額," _
				 & "" & apintZero & "," & apintZero & "," & apintZero & " from A_日別売上予算F,M_店舗 where A_日別売上予算F.企業CD = " & aglngKigyoCd & " " _
				 & "AND M_店舗.店舗区分 = 0 AND M_店舗.店舗CD = A_日別売上予算F.店舗CD AND A_日別売上予算F.売上日 = '" & agstrDate & "' "  
				 
	else			 		 '検索条件"店舗"
	agstrsql = "select A_日別売上F.売上日,M_店舗.店舗CD," & apintOne & " as flg," & apintZero & ", " & apintZero & ",A_日別売上F.客数," _
				 & "A_日別売上F.純売上," & apintZero & " from A_日別売上F,M_店舗 where A_日別売上F.企業CD = " & aglngKigyoCd & " " _
				 & "AND A_日別売上F.売上日 >= '" & agstrDateF & "' " _
				 & "AND M_店舗.店舗区分 = 0 AND A_日別売上F.売上日 <= '" & agstrDateT & "'  "_
				 & "AND M_店舗.店舗CD = A_日別売上F.店舗CD AND M_店舗.店舗CD = " & Request("selTenpo") & " " _   
				 & "union " _ 
				 & "select A_日別売上予算F.売上日,M_店舗.店舗CD," & apintZero & ",A_日別売上予算F.客数,A_日別売上予算F.金額," _
				 & "" & apintZero & "," & apintZero & "," & apintZero & " from A_日別売上予算F,M_店舗 where A_日別売上予算F.企業CD = " & aglngKigyoCd & " " _
				 & "AND A_日別売上予算F.売上日 >= '" & agstrDateF & "' " _
				 & "AND M_店舗.店舗区分 = 0 AND M_店舗.店舗CD = A_日別売上予算F.店舗CD AND A_日別売上予算F.売上日 <= '" & agstrDateT & "'  " _   
				 & "AND M_店舗.店舗CD = " & Request("selTenpo")
	end if			 
				 
	'agstrSql = "SELECT A_日別売上F.売上日,A_日別売上F.店舗CD, M_店舗.店舗名称, " _
	'		 & "A_日別売上予算F.客数 AS 予算客数, " _
	'		 & "A_日別売上予算F.金額 AS 予算金額, " _
	'		 & "A_日別売上F.客数 AS 実績客数, " _
	'		 & "A_日別売上F.純売上 AS 実績金額, " _
	'		 & "A_日別売上F.総売上/A_日別売上予算F.金額*100 AS 予算比 " _
	'		 & "FROM M_店舗 " _
	'		 & "INNER JOIN (A_日別売上F INNER JOIN A_日別売上予算F ON " _
	'		 & "(A_日別売上F.売上日 = A_日別売上予算F.売上日) " _
	'		 & "AND (A_日別売上F.店舗CD = A_日別売上予算F.店舗CD) " _
	'		 & "AND (A_日別売上F.企業CD = A_日別売上予算F.企業CD)) " _
	'		 & "ON (M_店舗.企業CD = A_日別売上F.企業CD) " _
	'		 & "AND (M_店舗.店舗CD = A_日別売上F.店舗CD) " 
			 
	'if agintJyoken = 2 then  '検索条件"売上日"
	'	agstrSql = agstrSql & "WHERE (((A_日別売上F.売上日)='" & agstrDate & "')) "
	'else					 '検索条件"店舗"
	'	agstrSql = agstrSql & "Where(((A_日別売上F.売上日)>='" & agstrDateF & "') " _
	'			 & "and (A_日別売上F.売上日)<='" & agstrDateT & "') "
	'end if
	'agstrSql = agstrSql & "GROUP BY A_日別売上F.売上日,A_日別売上F.店舗CD, M_店舗.店舗名称, " _
	'		 & "A_日別売上予算F.客数, A_日別売上予算F.金額, " _
	'		 & "A_日別売上F.客数, A_日別売上F.純売上, " _
	'		 & "A_日別売上F.企業CD, A_日別売上F.店舗CD, A_日別売上F.総売上, A_日別売上予算F.金額 " _
	'		 & "HAVING (((A_日別売上F.企業CD)=" & aglngKigyoCd & ")) "
	
	'if agstrTenpoData(0)=0 then	'選択なし時
	'	agstrSql = agstrSql & "ORDER BY A_日別売上F.店舗CD;"
	'else									'店舗選択時
	'	agstrSql = agstrSql & "AND ("
	'	for apintIndex = 0 to ubound(agstrTenpoData)
	'		if apintIndex <> 0 then agstrSql = agstrSql & "OR "
	'		agstrSql = agstrSql & "(((A_日別売上F.店舗CD)=" & agstrTenpoData(apintIndex) & ")) "
	'	next
	'	agstrSql = agstrSql & ") " _
	'			 & "ORDER BY A_日別売上F.店舗CD;"
	'end if
	
end sub
sub Goukei
'************************************************************************
'*  関数名　　: sub Goukei() 
'*  版数　　　: 001
'*  機能概要　: 合計計算
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/09/17 Ver 001 版数を001とする  by 宮城
'************************************************************************
Dim apintidx
Dim apintlen

	for apintidx = 0 to ubound(agvaltbldata,2)
		Yosankin = cdbl(Yosankin + ccur(agvaltbldata(4,apintIdx)))
		Jissekikin = Jissekikin + ccur(agvaltbldata(6,apintIdx))
		Yosankyaku = Yosankyaku + ccur(agvaltbldata(3,apintIdx))
		Jissekikyaku = Jissekikyaku + ccur(agvaltbldata(5,apintIdx))
	next
	if Yosankin = 0 then
		Hiritu = "0.00"
	else
		Hiritu = FormatPercent((JissekiKin/YosanKin),2)
		apintlen = len(Hiritu) - 1
		Hiritu = left(Hiritu,apintlen)
	end if
end sub

Function afGetExist(tenpocd,hiduke)
'************************************************************************
'*  関数名　　: Function afGetExist() 
'*  版数　　　: 001
'*  機能概要　: 存在ﾁｪｯｸ
'*  引数　　　: 店舗CD,売上日
'*  戻り値　　: agstrOX(0 to 3) ○か×
'*  備考　　　:
'*  更新履歴　: 2001/09/17 Ver 001 版数を001とする  by 宮城
'************************************************************************
Dim apintIdx			'ﾙｰﾌﾟｶｳﾝﾀ
Dim apstrSql			'ﾃﾞｰﾀﾁｪｯｸ用SQL
Dim apintCD				'ﾃﾞｰﾀ存在ﾁｪｯｸ時取得ﾃﾞｰﾀ
Dim apStrFileNM			'ﾃﾞｰﾀ存在ﾁｪｯｸ時ﾌｧｲﾙ名
Dim apintTenpoData		'店舗ﾃﾞｰﾀ

	
	'検索条件によって使用ﾌｧｲﾙを変更する
	for apintIdx = 0 to 3
		select case apintIdx
		case 0
			apStrFileNM = "A_日別売上F"
		case 1
			apStrFileNM = "A_日別時間売上F"
		case 2
			apStrFileNM = "A_日別ﾒﾆｭｰF"
		case 3
			apStrFileNM = "A_日別客層F"
		end select
		'****対象ﾃﾞｰﾀ存在ﾁｪｯｸ****
				
		apstrSql = " SELECT 企業CD FROM " & apStrFileNM & _
				   " WHERE 企業CD=" & aglngKigyoCd
				   
		select case agintJyoken
		case 3
			apstrSql = apstrSql & " AND" & _
								  " 売上日='" & hiduke & "'"
		case 2
			apstrSql = apstrSql & " AND" & _
								  " 売上日='" & agstrDate & "'"
		end select
	
		apstrSql = apstrSql & _
			   " AND 店舗CD=" & tenpocd
			
	
		Select Case cfGetSearchData(apstrSql,apintCD,true)
		case SQL_NG
		'ｴﾗｰ
			call csOutputLogTxt(err.number, "afGetExist(crw.asp):" & err.Description & "【SQL】" & apstrSql, "Error","gaf100")
			exit function
		case SQL_DATA_NONE
		'検索ﾃﾞｰﾀ無し
			agstrOX(apintIdx) = "×" 
		case SQL_SUCCESS
			agstrOX(apintIdx) = "○" 
		end select
	next
	
end function

function SetHTML
'************************************************************************
'*  関数名　　: function SetHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/09/17 Ver 001 版数を001とする  by 宮城
'************************************************************************
	dim apintIdx
	dim dateF
	dim apintIndex
	%>
	<body>
	<%
	if agintJyoken = 2 then%>
	<table ALIGN="center"  VALIGN="top" WIDTH="*" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = BUYING_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
		<%
		for apintidx = 0 to ubound(agvaltbldata,2)%>
		<tr>
			<td width="50px" align="right" bgcolor="<% = SELL_TABLE_FIELD %>"nowrap><%=agvalTblData(1,apintIdx)%></td>
			<td width="200px" align="left" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap><%=agvalTblData(2,apintIdx)%></td>
			<td width="60px"  align="right" bgcolor="<% = SELL_TABLE_FIELD %>"nowrap><%=cfKanmaformat(agvalTblData(3,apintIdx))%></td>
			<td width="80px"  align="right" bgcolor="<% = SELL_TABLE_FIELD %>"nowrap><%=cfKanmaformat(agvalTblData(4,apintIdx))%></td>
			<td width="60px"  align="right" bgcolor="<% = SELL_TABLE_FIELD %>"nowrap><%=cfKanmaformat(agvalTblData(5,apintIdx))%></td>
			<td width="80px"  align="right" bgcolor="<% = SELL_TABLE_FIELD %>"nowrap><%=cfKanmaformat(agvalTblData(6,apintIdx))%></td>
			<%if clng(agvalTblData(4,apintIdx)) <> 0 then%>
			<td width="60px"  align="right" bgcolor="<% = SELL_TABLE_FIELD %>"nowrap><%=cstr(agvalTblData(7,apintIdx))%></td>
			<%else%>
			<td width="60px"  align="right" bgcolor="<% = SELL_TABLE_FIELD %>"nowrap>0.00</td>
			<%end if%>
			<%
			call afGetExist(agvalTblData(1,apintIdx),"")
			'ファイルの存在チェック
			%>
			<td width="40px"  align="center" bgcolor="<% = SELL_TABLE_FIELD %>"nowrap><A HREF="../gaf110/default.asp?hidstr=0&hidTenpocd=<%=agvalTblData(1,apintIdx)%>&hidstart=1&hidDate=<%=format(agstrDate,"yyyy/mm/dd")%>&hidjyoken=<%=agintJyoken%>&nextjyoken=<%= agintJyoken & agstrDate & request("selTenpo")%>" target="_parent"><%=agstrOX(0)%></A></td>
			<td width="40px"  align="center" bgcolor="<% = SELL_TABLE_FIELD %>"nowrap><A HREF="../gaf120/default.asp?hidstr=0&hidTenpocd=<%=agvalTblData(1,apintIdx)%>&hidstart=1&hidDate=<%=format(agstrDate,"yyyy/mm/dd")%>&hidjyoken=<%=agintJyoken%>&nextjyoken=<%= agintJyoken & agstrDate & request("selTenpo")%>" target="_parent"><%=agstrOX(1)%></A></td>
			<td width="40px"  align="center" bgcolor="<% = SELL_TABLE_FIELD %>"nowrap><A HREF="../gaf130/default.asp?hidstr=0&hidTenpocd=<%=agvalTblData(1,apintIdx)%>&hidstart=1&hidDate=<%=format(agstrDate,"yyyy/mm/dd")%>&hidjyoken=<%=agintJyoken%>&nextjyoken=<%= agintJyoken & agstrDate & request("selTenpo")%>" target="_parent"><%=agstrOX(2)%></A></td>
			<td width="40px"  align="center" bgcolor="<% = SELL_TABLE_FIELD %>"nowrap><A HREF="../gaf140/default.asp?hidstr=0&hidTenpocd=<%=agvalTblData(1,apintIdx)%>&hidstart=1&hidDate=<%=format(agstrDate,"yyyy/mm/dd")%>&hidjyoken=<%=agintJyoken%>&nextjyoken=<%= agintJyoken & agstrDate & request("selTenpo")%>" target="_parent"><%=agstrOX(3)%></A></td>
		</tr>
		<%
		next%>
	</table>
	<%
	else
	%>
	<table ALIGN="center" VALIGN="top" WIDTH="*" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = BUYING_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
		<%
		'日付のセット
		DateF = format(agstrDateF,"yyyy/mm/dd")
		do until DateF > agstrDateT
			apintIdx = 0
			apintIndex = 0
			do until apintIdx > ubound(agvaltbldata,2)
				if agvalTblData(0,apintIdx) = DateF then
					apintIndex = apintIdx
					exit do
				else
					apintIndex = ""
				end if
				apintIdx = apintIdx + 1
			loop
			if apintIndex = "" then
			%>
				<tr>
					<td width="140px" align="left"bgcolor="<% = SELL_TABLE_FIELD %>"nowrap><%=DateF & " " & "(" & format(DateF,"aaa") & ")"%></td>
					<td width="75px"align="right" bgcolor="<% = SELL_TABLE_FIELD %>"nowrap>0</td>
					<td width="115px" align="right"bgcolor="<% = SELL_TABLE_FIELD %>"nowrap>0</td>
					<td width="75px" align="right"bgcolor="<% = SELL_TABLE_FIELD %>"nowrap>0</td>
					<td width="115px" align="right"bgcolor="<% = SELL_TABLE_FIELD %>"nowrap>0</td>
					<td width="70px" align="right"bgcolor="<% = SELL_TABLE_FIELD %>"nowrap>0.00</td>
			<%
			else
			%>
				<tr>
					<td width="140px" align="left"bgcolor="<% = SELL_TABLE_FIELD %>"nowrap><%=agvalTblData(0,apintIndex) & " " & "(" & format(agvalTblData(0,apintIndex),"aaa") & ")"%></td>
					<td width="75px"align="right" bgcolor="<% = SELL_TABLE_FIELD %>"nowrap><%=cfKanmaformat(agvalTblData(3,apintIndex))%></td>
					<td width="115px" align="right"bgcolor="<% = SELL_TABLE_FIELD %>"nowrap><%=cfKanmaformat(agvalTblData(4,apintIndex))%></td>
					<td width="75px" align="right"bgcolor="<% = SELL_TABLE_FIELD %>"nowrap><%=cfKanmaformat(agvalTblData(5,apintIndex))%></td>
					<td width="115px" align="right"bgcolor="<% = SELL_TABLE_FIELD %>"nowrap><%=cfKanmaformat(agvalTblData(6,apintIndex))%></td>
					<td width="70px" align="right"bgcolor="<% = SELL_TABLE_FIELD %>"nowrap><%=cstr(agvalTblData(7,apintIndex))%></td>				
			<%
			end if
			call afGetExist(agvalTblData(1,0),DateF)
			'ハイパーリンク
				%>
				<td width="40px" align="center"bgcolor="<% = SELL_TABLE_FIELD %>"nowrap><A HREF="../gaf110/default.asp?hidstr=0&hidTenpocd=<%=agvalTblData(1,0)%>&hidstart=1&hidDate=<%=format(DateF,"yyyy/mm/dd")%>&nextjyoken=<%= agintJyoken & agstrYYYYMM & request("selTenpo")%>" target="_parent"><%=agstrOX(0)%></A></td>
				<td width="40px" align="center"bgcolor="<% = SELL_TABLE_FIELD %>"nowrap><A HREF="../gaf120/default.asp?hidstr=0&hidTenpocd=<%=agvalTblData(1,0)%>&hidstart=1&hidDate=<%=format(DateF,"yyyy/mm/dd")%>&nextjyoken=<%= agintJyoken & agstrYYYYMM & request("selTenpo")%>" target="_parent"><%=agstrOX(1)%></A></td>
				<td width="40px" align="center"bgcolor="<% = SELL_TABLE_FIELD %>" nowrap><A HREF="../gaf130/default.asp?hidstr=0&hidTenpocd=<%=agvalTblData(1,0)%>&hidstart=1&hidDate=<%=format(DateF,"yyyy/mm/dd")%>&nextjyoken=<%= agintJyoken & agstrYYYYMM & request("selTenpo")%>" target="_parent"><%=agstrOX(2)%></A></td>
				<td width="40px" align="center"bgcolor="<% = SELL_TABLE_FIELD %>" nowrap><A HREF="../gaf140/default.asp?hidstr=0&hidTenpocd=<%=agvalTblData(1,0)%>&hidstart=1&hidDate=<%=format(DateF,"yyyy/mm/dd")%>&nextjyoken=<%= agintJyoken & agstrYYYYMM & request("selTenpo")%>" target="_parent"><%=agstrOX(3)%></A></td>
			</tr>
		<%	DateF = format(dateadd("d",1,DateF),"yyyy/mm/dd")
		loop
		%>
	</table>
	<%
	end if
	%>
	<!--<frameset rows="150px,*" frameborder="YES" border="1" framespacing="1" cols="*">
		<frame name="fraMidashi" src="../null.asp" scrolling="no" marginheight="5px" marginwidth="5px">
		<frame name="fraKekka2" src="../null.asp" scrolling="yes" marginheight="5px" marginwidth="5px">
	</frameset>
	-->
	<form action="midashi.asp" method="POST" name="fraMidashi" onsubmit="return false" target="fraMidashi">
	<input type="hidden" name="hidKigyoCd" value="<% = aglngKigyoCd %>">
	<input type="hidden" name="hidYosankin" value="<% = Yosankin %>">
	<input type="hidden" name="hidJissekikin" value="<% = Jissekikin %>">
	<input type="hidden" name="hidYosankyaku" value="<% = Yosankyaku %>">
	<input type="hidden" name="hidJissekikyaku" value="<% = Jissekikyaku %>">
	<input type="hidden" name="hidagintJyoken" value="<% = agintJyoken %>">
	<input type="hidden" name="hidhiritu" value="<% = hiritu %>">
	</form>
	<!--
	<form action="meisai.asp" method="POST" name="fraMeisai" onsubmit="return false" target="fraKekka2">
	<input type="hidden" name="hidagvaltbldata" value="<% = agstrSql%>">
	<input type="hidden" name="hidagstrDateT" value="<% = agstrDateT %>">
	<input type="hidden" name="hidagstrDateF" value="<% = agstrDateF %>">
	<input type="hidden" name="hidagstrDate" value="<% = agstrDate %>">
	<input type="hidden" name="hidagintJyoken" value="<% = agintJyoken %>">
		<input type="hidden" name="hidKigyoCd" value="<% = aglngKigyoCd %>">
	</form>-->
	<script language="javascript">
	<!--
		parent.fraList.fraMidashi.submit();
		//parent.fraList.fraMeisai.submit();
	-->
	</script>
	<noframes>
	<body>
	<p>このページにはフレームが使用されていますが、お使いのブラウザではサポートされていません。
	</body>
	</noframes>
	</body>
	</html>
<%	
	SetHTML = SQL_SUCCESS
end function
function cfKanmaformat(xNum)
'************************************************************************
'*  関数名　　: function cfKanmaformat()
'*  版数　　　: 001
'*  機能概要　: カンマ編集(整数12桁まで)
'*  引数　　　: xNum（編集対象変数)
'*  戻り値　　: 変換後文字列
'*  備考　　　:
'*  更新履歴　: 2001/09/19 Ver 001 版数を001とする  by 宮城
'************************************************************************
Dim apintNum
Dim apintKekka
Dim apintLen
	
	apintNum = xNum
	select case len(apintNum)
	case 1,2,3
		apintKekka = apintNum
	case 6,5,4
		if clng(apintNum) < 0 and len(apintNum) = 4 then     '-対応
			apintKekka = xNum   
		else
		apintLen = len(apintNum) - 3
		apintKekka = left(apintNum,apintLen) & "," & right(apintNum,3)		
		end if		
	case 7,8,9
		if clng(apintNum) < 0 and len(apintNum) = 7 then		'-対応
			apintKekka = left(apintNum,4) & "," & right(apintNum,3)
		else
		apintLen = len(apintNum) - 6
		apintKekka = left(apintNum,apintLen) & "," & mid(apintNum,apintLen + 1,3) & "," & right(apintNum,3)
		end if
	case 10,11,12
		if clng(apintNum) < 0 and len(apintNum) = 10 then		'-対応
			apintLen = len(apintNum) - 6
			apintKekka = left(apintNum,apintLen) & "," & mid(apintNum,apintLen + 1,3) & "," & right(apintNum,3)
		else
		apintLen = len(apintNum) - 9
		apintKekka = left(apintNum,4) & "," & mid(apintNum,apintLen + 1,3) & "," & mid(apintNum,apintLen + 4,3) & "," & right(apintNum,3)
		end if
	end select 
	cfKanmaformat = apintKekka
end function
function cfRoundNumber(apcurNumber,apintKeta)
'************************************************************************
'*  関数名　　: function cfRoundNumber()
'*  版数　　　: 001
'*  機能概要　: 四捨五入をする
'*  引数　　　: apcurNumber(in) 変換対象数値
'*  　　　　　: apintKeta(in) 変換桁数	 1:1の桁　	2:10の桁		3:100の桁		
'*  戻り値　　: 変換後文字列
'*  備考　　　:
'*  更新履歴　: 2001/04/26 Ver 001 版数を001とする  by 志藤
'************************************************************************
Dim aplngRate		'桁数
Dim apResult		'変換後数値
Dim apResultInt

	'桁判定
	select case cint(apintKeta)
	case 1
		aplngRate = 0.01
	case 2		'10の桁
		aplngRate = 10
	case 3		'100の桁
		aplngRate = 100
	case else	'1の桁
		aplngRate = 1
	end select
	apResult = Round(ccur(apcurNumber) * 10)
	apResultInt = (ccur(apResult) / 10) / ccur(aplngRate)
	
	'数値丸め
	if InStr(1,cstr(apResultInt),".")<>0 and right(apResultInt,1)="5" then
		apResult = Round(ccur(apResultInt)) + 1
	else
		apResult = Round(ccur(apResultInt))
	end if
	
	'数値設定
	cfRoundNumber = ccur(apResult) * ccur(aplngRate)
end function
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
'*  更新履歴　: 2001/09/19 Ver 001 版数を001とする  by 宮城
'************************************************************************
	Dim apstrMsg  'エラーメッセージ
	
	'エラー分別
	select case apintError
		case SQL_DATA_NONE
			apstrMsg = "検索データはありませんでした"
		case SQL_NG
			apstrMsg = "データベースエラー(管理者に問い合わせてください)"
		case ELSE
			apstrMsg = "WKテーブルの作成に失敗しました"
	end select
	'HTML作成
	%>	
	<body>
	<form action="../null.asp" target="fraMidashi" method="post" name="error" onsubmit="return false">
	<input type="hidden" name="null" value=""></form><center>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center"><td nowrap align="center"><font color="red" size="4"><strong><% = apstrMsg%><strong></font>
	</td></tr></table></center>
	</body></html>
	<script language="javascript">
	<!--
		parent.fraList.error.submit();
	-->
	</script>
<%
end sub
%>