<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************	
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 明細表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/12/20 Ver 001 版数を001とする  by 志藤
'************************************************************************	

	Const HYOUJI_KENSU = 10			'表示件数			 
	
	Dim agintPhase				'フェイズ
	Dim aglngRecNum				'レコードナンバー
	Dim aglngTotalData			'検索データ総数
	Dim agstrResultFlg			'検索結果フラグ
	Dim agstrKigyoCd			'企業コード
	Dim agstrTenpoCd			'店舗CD
	Dim agstrYoyakuDate			'予約日付
	Dim agstrYoyakuNum			'予約番号
	Dim agstrTableYoyakuFlg		'テーブル予約済チェックフラグ
	Dim agstrHyojiTbl()
	Dim agstrWkID
	Dim agstrWkDate
	
	Dim xTemp
	
	'メイン
	call asMain
	
sub asMain()
dim xTempTbl()
dim xTemp
dim i
dim j

	'セッションチェック
	if not cfSessionChk then exit sub

	agintPhase = Request("hidPhase")				'フェイズ
	agstrKigyoCd = Session("wk_ComCD")				'企業コード
	agstrTenpoCd = Request("selTenpoList")			'店舗CD
	agstrYoyakuDate = Request("hidYoyakuDate")		'予約日付
	agstrYoyakuNum = Request("txtYoyakuNum")		'予約番号
	if cstr(agstrYoyakuNum) = "" then
		agstrYoyakuNum = "NONE"
	end if
	agstrWkID = SESSION.SessionID 
	agstrWkDate = Request("hidWkDate")

	if cstr(agintPhase) = "999" then
	'起動時のnull画面表示%>
		<HTML><HEAD>
		<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
		<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
		<LINK rel="StyleSheet" type="text/css" href="../../common/ss_gi.css">
		<SCRIPT Language="JavaScript">
		<!--
		history.forward();
		-->
		</SCRIPT></HEAD><BODY></BODY></HTML><%
		exit sub
	end if
	
	if Request("hidKensakuHoukou") = "" then
	'検索初回時
		if afGetData()=false then exit sub
	else
	'改ページ時
		'ワークテーブルにデータ更新
		if afWkKoushin()=false then exit sub
	end if

	select case cstr(agintPhase)
	case "1"
	'登録
		if afDataTouroku()=false then exit sub
		call asDisplayMsg(3)
		exit sub
	case "2"
	'更新
		if afDataKoushin()=false then exit sub
		call asDisplayMsg(5)
		exit sub
	case "3"
	'削除
		if afDataSakujo()=false then exit sub
		call asDisplayMsg(6)
		exit sub
	end select
	
	'ワークテーブルからデータを取得
	if afWkGetData()=false then exit sub
	
	'テーブル指定済かチェック
	agstrTableYoyakuFlg = 0		'テーブル予約済フラグ
	xStr = "SELECT 部屋CD "
	xStr = xStr & "FROM WI_予約入力 "
	xStr = xStr & "WHERE SESSIONID = '" & agstrWkID & "' "
	xStr = xStr & "AND 作成日時 = '" & agstrWkDate & "' "
	xStr = xStr & "AND 企業CD = " & agstrKigyoCd & " "
	xStr = xStr & "AND 店舗CD = " & agstrTenpoCd & " "
	xStr = xStr & "AND 来店日 = '" & agstrYoyakuDate & "' "
	xStr = xStr & "AND 検索対象 = 1"
	select case cfMkArraySearchData(xStr,xTemp,xTempTbl,true)
	case SQL_SUCCESS
	'今回表示外のデータでテーブル指定済があるか調べる
		for i=0 to ubound(xTempTbl,2)
			for j=0 to ubound(agstrHyojiTbl,2)
				if cstr(xTempTbl(0,i)) = cstr(agstrHyojiTbl(0,j)) then
					xTempTbl(0,i) = 0
					exit for
				end if
			next
		next
		for i=0 to ubound(xTempTbl,2)
			if cstr(xTempTbl(0,i)) <> "0" then
				agstrTableYoyakuFlg = 1
				exit for
			end if
		next
	case SQL_DATA_NONE
	case SQL_NG
	'エラー
		call asDisplayMsg(99)
		call cfCloseDatabase
		exit sub
	end select
	
	call MakeHTML_left()
	call MakeHTML_right()
	
End sub
%>

<%
Function afGetData
'************************************************************************
'*  関数名　　: afGetData
'*  版数　　　: 001
'*  機能概要　: 表示データを取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功, False:失敗
'*  備考　　　:
'*  更新履歴　: 2001/12/20 Ver 001 版数を001とする  by 志藤
'************************************************************************
Dim apstrTableTbl()
Dim xTempTbl()
Dim xKensakuError
Dim i
dim j

on error resume next

	afGetData = false
	xKensakuError = false
	
	'データベース接続
	if cfConnectDatabase=false then
		call asDisplayMsg(99)
		exit function
	end if
	
	xStr = "SELECT M_ﾃｰﾌﾞﾙ.部屋CD,M_部屋.部屋名称,M_ﾃｰﾌﾞﾙ.[ﾃｰﾌﾞﾙ№],M_ﾃｰﾌﾞﾙ.定員,"
	xStr = xStr & "予約.予約番号0900,予約.予約番号0930,予約.予約番号1000,"
	xStr = xStr & "予約.予約番号1030,予約.予約番号1100,予約.予約番号1130,"
	xStr = xStr & "予約.予約番号1200,予約.予約番号1230,予約.予約番号1300,"
	xStr = xStr & "予約.予約番号1330,予約.予約番号1400,予約.予約番号1430,"
	xStr = xStr & "予約.予約番号1500,予約.予約番号1530,予約.予約番号1600,"
	xStr = xStr & "予約.予約番号1630,予約.予約番号1700,予約.予約番号1730,"
	xStr = xStr & "予約.予約番号1800,予約.予約番号1830,予約.予約番号1900,"
	xStr = xStr & "予約.予約番号1930,予約.予約番号2000,予約.予約番号2030,"
	xStr = xStr & "予約.予約番号2100,予約.予約番号2130,予約.予約番号2200,"
	xStr = xStr & "予約.予約番号2230,予約.予約番号2300,予約.予約番号2330 "
	xStr = xStr & "FROM M_ﾃｰﾌﾞﾙ LEFT JOIN "
	xStr = xStr & "(SELECT * FROM I_ﾃｰﾌﾞﾙ予約 "
	xStr = xStr & "WHERE I_ﾃｰﾌﾞﾙ予約.企業CD = " & agstrKigyoCd & " "
	xStr = xStr & "AND I_ﾃｰﾌﾞﾙ予約.店舗CD = " & agstrTenpoCd & " "
	xStr = xStr & "AND I_ﾃｰﾌﾞﾙ予約.来店日 = '" & agstrYoyakuDate & "') AS 予約 "
	xStr = xStr & "ON (M_ﾃｰﾌﾞﾙ.[ﾃｰﾌﾞﾙ№] = 予約.[ﾃｰﾌﾞﾙ№]) AND (M_ﾃｰﾌﾞﾙ.部屋CD = 予約.部屋CD) "
	xStr = xStr & "AND (M_ﾃｰﾌﾞﾙ.店舗CD = 予約.店舗CD) AND (M_ﾃｰﾌﾞﾙ.企業CD = 予約.企業CD) "
	xStr = xStr & "INNER JOIN M_部屋 ON "
	xStr = xStr & "M_ﾃｰﾌﾞﾙ.企業CD = M_部屋.企業CD AND M_ﾃｰﾌﾞﾙ.店舗CD = M_部屋.店舗CD "
	xStr = xStr & "AND M_ﾃｰﾌﾞﾙ.部屋CD = M_部屋.部屋CD "
	xStr = xStr & "WHERE M_ﾃｰﾌﾞﾙ.企業CD = " & agstrKigyoCd & " "
	xStr = xStr & "AND M_ﾃｰﾌﾞﾙ.店舗CD = " & agstrTenpoCd & " "
	xStr = xStr & "ORDER BY M_ﾃｰﾌﾞﾙ.部屋CD,M_ﾃｰﾌﾞﾙ.[ﾃｰﾌﾞﾙ№]"
	select case cfMkArraySearchData(xStr,xTemp,apstrTableTbl,false)
	case SQL_DATA_NONE
		call asDisplayMsg(1)
		call cfCloseDatabase
		exit function
	case SQL_NG
	'エラー
		call asDisplayMsg(99)
		call cfCloseDatabase
		exit function
	end select
						
	
	redim agstrHyojiTbl(64,ubound(apstrTableTbl,2))

	for i=0 to ubound(apstrTableTbl,2)
		agstrHyojiTbl(64,i) = 0			'検索対象フラグ
		for j=0 to 33
			select case j
			case 0,1,2,3
				agstrHyojiTbl(j,i) = apstrTableTbl(j,i)
			case else
				'予約番号が入ってる時間帯の人数を取得する
				if isnull(apstrTableTbl(j,i))=true then
				'NULLのときは０をいれる
					apstrTableTbl(j,i) = "0"
				end if
				if cstr(apstrTableTbl(j,i)) <> "0" then
					agstrHyojiTbl(j,i) = apstrTableTbl(j,i)
				
					xStr = "SELECT 人数 FROM I_予約 "
					xStr = xStr & "WHERE 企業CD = " & agstrKigyoCd & " "
					xStr = xStr & "AND 店舗CD = " & agstrTenpoCd & " "
					xStr = xStr & "AND 来店日 = '" & agstrYoyakuDate & "' "
					xStr = xStr & "AND 予約番号 = " & apstrTableTbl(j,i) & " "
					xStr = xStr & "AND 予約実績区分 = 0 "
					select case cfMkArraySearchData(xStr,xTemp,xTempTbl,false)
					case SQL_SUCCESS
						if j <> 3 and cstr(apstrTableTbl(j-1,i)) <> "0" and _
								cstr(apstrTableTbl(j,i)) = cstr(apstrTableTbl(j-1,i)) then
							agstrHyojiTbl(j + 30,i) = "99999999"		'予約継続中
						else
							agstrHyojiTbl(j + 30,i) = xTempTbl(0,0)		'人数の取得
						end if
					case SQL_DATA_NONE
						agstrHyojiTbl(j + 30,i) = "-1"		'予約が入ってない場合の人数は-1
					case SQL_NG
					'エラー
						call asDisplayMsg(99)
						call cfCloseDatabase
						exit function
					end select
						
					'検索対象予約番号かチェック
					if cstr(agstrYoyakuNum) = cstr(apstrTableTbl(j,i)) then
						agstrHyojiTbl(64,i) = 1
						xKensakuError = true
					end if
				else
					agstrHyojiTbl(j,i) = apstrTableTbl(j,i)
					agstrHyojiTbl(j + 30,i) = "-1"		'予約が入ってない場合の人数は-1
				end if
			end select
		next
	next	
	
	'予約番号検索時、検索対象データが無い場合はエラー処理
	if cstr(agstrYoyakuNum) <> "NONE" and xKensakuError = false then
		call asDisplayMsg(98)
		call cfCloseDatabase
		exit function
	end if
	
	'トランザクション開始
	objConn.BeginTrans
	
	agstrWkDate = cfSetDatetime()
	for i=0 to ubound(agstrHyojiTbl,2)
		'ワークテーブルに登録
		xStr = "INSERT INTO WI_予約入力 (SESSIONID,作成日時,"
		xStr = xStr & "企業CD,店舗CD,来店日,部屋CD,部屋名称,[ﾃｰﾌﾞﾙ№],定員,"
		xStr = xStr & "予約番号0900,予約番号0930,予約番号1000,予約番号1030,予約番号1100,予約番号1130,"
		xStr = xStr & "予約番号1200,予約番号1230,予約番号1300,予約番号1330,予約番号1400,予約番号1430,"
		xStr = xStr & "予約番号1500,予約番号1530,予約番号1600,予約番号1630,予約番号1700,予約番号1730,"
		xStr = xStr & "予約番号1800,予約番号1830,予約番号1900,予約番号1930,予約番号2000,予約番号2030,"
		xStr = xStr & "予約番号2100,予約番号2130,予約番号2200,予約番号2230,予約番号2300,予約番号2330,"
		xStr = xStr & "予約人数0900,予約人数0930,予約人数1000,予約人数1030,予約人数1100,予約人数1130,"
		xStr = xStr & "予約人数1200,予約人数1230,予約人数1300,予約人数1330,予約人数1400,予約人数1430,"
		xStr = xStr & "予約人数1500,予約人数1530,予約人数1600,予約人数1630,予約人数1700,予約人数1730,"
		xStr = xStr & "予約人数1800,予約人数1830,予約人数1900,予約人数1930,予約人数2000,予約人数2030,"
		xStr = xStr & "予約人数2100,予約人数2130,予約人数2200,予約人数2230,予約人数2300,予約人数2330,"
		xStr = xStr & "検索対象) VALUES ("
		xStr = xStr & "'" & agstrWkID & "','" & agstrWkDate & "'," & agstrKigyoCd & ","
		xStr = xStr & agstrTenpoCd & ",'" & agstrYoyakuDate & "'," & agstrHyojiTbl(0,i) & ","
		xStr = xStr & "'" & agstrHyojiTbl(1,i) & "'," & agstrHyojiTbl(2,i) & "," & agstrHyojiTbl(3,i) & ","
		for j=4 to 63
			xStr = xStr & agstrHyojiTbl(j,i) & "," 
		next
		xStr = xStr & agstrHyojiTbl(64,i) & ")" 

		'SQL実行
		objConn.execute(xStr)
		if err<>0 then
		'ﾒｯｾｰｼﾞ表示
			objConn.RollbackTrans
			call asDisplayMsg(99)
			exit function
		end if
	next
	objConn.CommitTrans
	'データベース接続解除
	call cfCloseDatabase

	afGetData = true
End Function
%>

<%
Function afWkGetData
'************************************************************************
'*  関数名　　: afWkGetData
'*  版数　　　: 001
'*  機能概要　: 表示データを取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功, False:失敗
'*  備考　　　:
'*  更新履歴　: 2001/12/20 Ver 001 版数を001とする  by 志藤
'************************************************************************
dim i
dim j
dim xKensakuHoukou

	afWkGetData = false
	
	xStr = "SELECT 部屋CD,部屋名称,[ﾃｰﾌﾞﾙ№],定員,"
	xStr = xStr & "予約番号0900,予約番号0930,予約番号1000,"
	xStr = xStr & "予約番号1030,予約番号1100,予約番号1130,"
	xStr = xStr & "予約番号1200,予約番号1230,予約番号1300,"
	xStr = xStr & "予約番号1330,予約番号1400,予約番号1430,"
	xStr = xStr & "予約番号1500,予約番号1530,予約番号1600,"
	xStr = xStr & "予約番号1630,予約番号1700,予約番号1730,"
	xStr = xStr & "予約番号1800,予約番号1830,予約番号1900,"
	xStr = xStr & "予約番号1930,予約番号2000,予約番号2030,"
	xStr = xStr & "予約番号2100,予約番号2130,予約番号2200,"
	xStr = xStr & "予約番号2230,予約番号2300,予約番号2330,"
	xStr = xStr & "予約人数0900,予約人数0930,予約人数1000,"
	xStr = xStr & "予約人数1030,予約人数1100,予約人数1130,"
	xStr = xStr & "予約人数1200,予約人数1230,予約人数1300,"
	xStr = xStr & "予約人数1330,予約人数1400,予約人数1430,"
	xStr = xStr & "予約人数1500,予約人数1530,予約人数1600,"
	xStr = xStr & "予約人数1630,予約人数1700,予約人数1730,"
	xStr = xStr & "予約人数1800,予約人数1830,予約人数1900,"
	xStr = xStr & "予約人数1930,予約人数2000,予約人数2030,"
	xStr = xStr & "予約人数2100,予約人数2130,予約人数2200,"
	xStr = xStr & "予約人数2230,予約人数2300,予約人数2330,"
	xStr = xStr & "検索対象 "
	xStr = xStr & "FROM WI_予約入力 "
	xStr = xStr & "WHERE SESSIONID = '" & agstrWkID & "' "
	xStr = xStr & "AND 作成日時 = '" & agstrWkDate & "' "
	xStr = xStr & "AND 企業CD = " & agstrKigyoCd & " "
	xStr = xStr & "AND 店舗CD = " & agstrTenpoCd & " "
	xStr = xStr & "AND 来店日 = '" & agstrYoyakuDate & "' "
	xStr = xStr & "ORDER BY 部屋CD,[ﾃｰﾌﾞﾙ№]"

	aglngRecNum = Request("hidRecNum")
	xKensakuHoukou = Request("hidKensakuHoukou")
	
	Do 
		agstrResultFlg = cfMkSearchTbl(xStr,xKensakuHoukou,HYOUJI_KENSU,aglngRecNum,aglngTotalData,agstrHyojiTbl,true)
		select case agstrResultFlg
		case SQL_DATA_NONE,SQL_DATA_DEL
			call asDisplayMsg(1)
			exit function
		case SQL_NG
			'エラー
			call asDisplayMsg(99)
			exit function
		end select

		if agstrYoyakuNum <> "NONE" then
		'予約番号指定検索の場合は指定番号の予約時間をチェックする(時間帯指定重複チェックに必要)
			for i=0 to ubound(agstrHyojiTbl,2)
				for j= 4 to 33
					if cstr(agstrYoyakuNum) = cstr(agstrHyojiTbl(j,i)) then
						agstrHyojiTbl(j,i) = "C" & agstrHyojiTbl(j,i)
					end if
				next
			next
		end if
	
		'予約番号指定検索＆初回検索時は指定テーブルが含まれるページを開く
		if Request("hidKensakuHoukou") = "" and cstr(agstrYoyakuNum) <> "NONE" then
			for i=0 to ubound(agstrHyojiTbl,2)
				if cstr(agstrHyojiTbl(64,i)) = "1" then
					afWkGetData = true
					exit function
				end if
			next
			'次ページで検索再開
			xKensakuHoukou = 1
		else
			afWkGetData = true
			exit function
		end if
	Loop Until (aglngRecNum / HYOUJI_KENSU+1) = ((aglngTotalData+HYOUJI_KENSU-1) \ HYOUJI_KENSU)
	
	'ここに来る事はありえないが、念のため。
	call asDisplayMsg(7)
End Function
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
'*  更新履歴　: 2001/12/25 Ver 001 版数を001とする  by 志藤
'************************************************************************
dim apintKensu			'更新データ数
dim apstrChk			'部屋予約
dim i

	afWkKoushin = false
	
on error resume next
	
	apintKensu = Request("hidKensu")		'更新データ数

	if apintKensu = "" then
	'更新するデータが無い場合 
		afWkKoushin = true
		exit function
	end if
	if cfConnectDatabase=false then
		call asDisplayMsg(99)
		exit function
	end if

	'トランザクション開始
	objConn.BeginTrans
	for i=0 to cint(apintKensu)	
		if Request("chkYoyaku" & i) = "on" then
			apstrChk = 1			
		else
			apstrChk = 0
		end if
		xStr = "UPDATE WI_予約入力 SET 検索対象 = " & apstrChk & " "
		xStr = xStr & "WHERE SESSIONID = '" & agstrWkID & "' AND 作成日時 = '" & agstrWkDate & "' "
		xStr = xStr & "AND 企業CD = " & agstrKigyoCd & " "
		xStr = xStr & "AND 店舗CD = " & agstrTenpoCd & " "
		xStr = xStr & "AND 来店日 = '" & agstrYoyakuDate & "' "
		xStr = xStr & "AND 部屋CD = " & Request("hidHeyaCd" & i) & " "
		xStr = xStr & "AND [ﾃｰﾌﾞﾙ№] = " & Request("hidTableNo" & i)
		objConn.execute(xStr)
		'エラーチェック
		if err <> 0 then
			objConn.RollbackTrans
			call cfCloseDatabase	'DB接続解除
			call asDisplayMsg(99)
			exit function
		end if
	next
	objConn.CommitTrans
	call cfCloseDatabase		'DB接続解除
	
	afWkKoushin = true
End function
%>

<%
function afDataTouroku()
'************************************************************************
'*  関数名　　: function afDataTouroku() 
'*  版数　　　: 001
'*  機能概要　: データ登録
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2001/12/25 Ver 001 版数を001とする  by 志藤
'************************************************************************
dim xTableTbl()
dim xStartTime
dim xTime
dim xID
dim xNow
dim xShinkiFlg
dim apintRecCont
dim i
dim j

	afDataTouroku = false
	
on error resume next
	
	xID = Session("LogonID")
	xNow = cfSetDatetime()
	
	if cfConnectDatabase=false then
		call asDisplayMsg(99)
		exit function
	end if
	
	'ワークテーブルデータの取得
	xStr = "SELECT 部屋CD,[ﾃｰﾌﾞﾙ№] "
	xStr = xStr & "FROM WI_予約入力 "
	xStr = xStr & "WHERE SESSIONID = '" & agstrWkID & "' "
	xStr = xStr & "AND 作成日時 = '" & agstrWkDate & "' "
	xStr = xStr & "AND 企業CD = " & agstrKigyoCd & " "
	xStr = xStr & "AND 店舗CD = " & agstrTenpoCd & " "
	xStr = xStr & "AND 来店日 = '" & agstrYoyakuDate & "' "
	xStr = xStr & "AND 検索対象 = 1 "
	xStr = xStr & "ORDER BY 部屋CD,[ﾃｰﾌﾞﾙ№]"
	select case cfMkArraySearchData(xStr,xTemp,xTableTbl,false)
	case SQL_DATA_NONE
		call asDisplayMsg(2)
		call cfCloseDatabase
		exit function
	case SQL_NG
	'エラー
		call asDisplayMsg(99)
		call cfCloseDatabase
		exit function
	end select
	
	'予約番号の取得
	xStr = "SELECT MAX(予約番号) FROM I_予約 "
	xStr = xStr & "WHERE 企業CD = " & agstrKigyoCd & " "
	xStr = xStr & "AND 店舗CD = " & agstrTenpoCd & " "
	xStr = xStr & "AND 来店日 = '" & agstrYoyakuDate & "' "
	select case cfGetSearchData(xStr,agstrYoyakuNum,false)
	case SQL_DATA_NONE
		agstrYoyakuNum = 1
	case SQL_NG
	'エラー
		call asDisplayMsg(99)
		call cfCloseDatabase
		exit function
	end select
	if isnull(agstrYoyakuNum) then
		agstrYoyakuNum = 1
		err.clear
	else
		agstrYoyakuNum = clng(agstrYoyakuNum) + 1
	end if
	
	'トランザクション開始
	objConn.BeginTrans
	
	xStartTime = Request("hidStart")
	xTime = Request("hidTime")
	
	'I_予約の登録
	xStr = "INSERT INTO I_予約 (企業CD,店舗CD,来店日,予約番号,予約実績区分,来店時間,利用時間,部屋CD,[ﾃｰﾌﾞﾙ№]," 
	xStr = xStr & "氏名,電話番号,顧客CD,担当者CD,ｺﾒﾝﾄ,人数,予算,予算確定,ﾕｰｻﾞID,更新日付) VALUES ("
	xStr = xStr & agstrKigyoCd & ","
	xStr = xStr & agstrTenpoCd & ","
	xStr = xStr & "'" & agstrYoyakuDate & "',"
	xStr = xStr & agstrYoyakuNum & ","
	xStr = xStr & "0,"
	xStr = xStr & "'" & xStartTime & "',"
	xStr = xStr & "'" & xTime & "',"
	xStr = xStr & xTableTbl(0,0) & ","
	xStr = xStr & xTableTbl(1,0) & ","
	xStr = xStr & "'" & Request("hidName") & "',"
	xStr = xStr & "'" & Request("hidTel") & "',"
	xStr = xStr & "0,"
	xStr = xStr & Request("hidTantou") & ","
	xStr = xStr & "'" & Request("hidComment") & "',"
	xStr = xStr & Request("hidNinzu") & ","
	xStr = xStr & Request("hidKingaku") & ","
	xStr = xStr & Request("hidKingakuKubun") & ","
	xStr = xStr & "'" & xID & "',"
	xStr = xStr & "'" & xNow & "')"
	objConn.EXECUTE xStr,apintRecCont
	
	if err<>0 then
	'ﾒｯｾｰｼﾞ表示
		CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(99)
		objConn.RollbackTrans
		call cfCloseDatabase
		exit function
	else
		CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end if
	
	'予約番号登録前処理
	xTemp = ccur(left(xStartTime,2)) * 2
	if cstr(right(xStartTime,2)) = "30" then
		xTemp = ccur(xTemp) + 1
	end if
	xStartTime = ccur(xTemp) - 13	'フィールド指数を合わせる
	xTime = ccur(xTime) * 2 - 1
		
	for i=0 to ubound(xTableTbl,2)
		'I_ﾃｰﾌﾞﾙ予約の登録
		xStr = "SELECT * FROM I_ﾃｰﾌﾞﾙ予約 "
		xStr = xStr & "WHERE 企業CD = " & agstrKigyoCd & " "
		xStr = xStr & "AND 店舗CD = " & agstrTenpoCd & " "
		xStr = xStr & "AND 来店日 = '" & agstrYoyakuDate & "' "
		xStr = xStr & "AND 部屋CD = " & xTableTbl(0,i) & " "
		xStr = xStr & "AND [ﾃｰﾌﾞﾙ№] = " & xTableTbl(1,i) & " "
	
		objRS.Open xStr,objConn,3,3
		
		xShinkiFlg = false
		if objRS.EOF then
			xShinkiFlg = true
			objRS.AddNew
			objRS("企業CD") = agstrKigyoCd
			objRS("店舗CD") = agstrTenpoCd
			objRS("来店日") = agstrYoyakuDate
			objRS("部屋CD") = xTableTbl(0,i)
			objRS("ﾃｰﾌﾞﾙ№") = xTableTbl(1,i)
		end if
		for j=0 to xTime
			xTemp = ccur(xStartTime) + j
			'指定時間がすでに予約済みでないかチェック
			if xShinkiFlg = false then
				if cstr(objRS(cint(xTemp))) <> "0" then
					call asDisplayMsg(4)
					objConn.RollbackTrans
					call cfCloseDatabase
					exit function
				end if
			end if
			objRS(cint(xTemp)) = agstrYoyakuNum
		next
		objRS("ﾕｰｻﾞID") = xID
		objRS("更新日付") = xNow
		objRS.Update
		objRS.Close
		
		if err<>0 then
			call asDisplayMsg(99)
			objConn.RollbackTrans
			call cfCloseDatabase
			exit function
		end if
	next
	
	objConn.CommitTrans
	set objRS = nothing
	call cfCloseDatabase		'DB接続解除
	
	afDataTouroku = true
End function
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
'*  更新履歴　: 2001/12/25 Ver 001 版数を001とする  by 志藤
'************************************************************************
dim xTableTbl()
dim xStartTime
dim xTime
dim xID
dim xNow
dim xShinkiFlg
dim apintRecCont
dim i
dim j

	afDataKoushin = false
	
on error resume next
	
	xID = Session("LogonID")
	xNow = cfSetDatetime()
	
	if cfConnectDatabase=false then
		call asDisplayMsg(99)
		exit function
	end if	
		
	'ワークテーブルデータの取得
	xStr = "SELECT 部屋CD,[ﾃｰﾌﾞﾙ№] "
	xStr = xStr & "FROM WI_予約入力 "
	xStr = xStr & "WHERE SESSIONID = '" & agstrWkID & "' "
	xStr = xStr & "AND 作成日時 = '" & agstrWkDate & "' "
	xStr = xStr & "AND 企業CD = " & agstrKigyoCd & " "
	xStr = xStr & "AND 店舗CD = " & agstrTenpoCd & " "
	xStr = xStr & "AND 来店日 = '" & agstrYoyakuDate & "' "
	xStr = xStr & "AND 検索対象 = 1 "
	xStr = xStr & "ORDER BY 部屋CD,[ﾃｰﾌﾞﾙ№]"
	select case cfMkArraySearchData(xStr,xTemp,xTableTbl,false)
	case SQL_DATA_NONE
		call asDisplayMsg(2)
		call cfCloseDatabase
		exit function
	case SQL_NG
	'エラー
		call asDisplayMsg(99)
		call cfCloseDatabase
		exit function
	end select
	
	'トランザクション開始
	objConn.BeginTrans
	
	xStartTime = Request("hidStart")
	xTime = Request("hidTime")
	
	'I_予約の更新
	xStr = "UPDATE I_予約 SET "
	xStr = xStr & "予約実績区分 = 0 ,"
	xStr = xStr & "来店時間 = '" & xStartTime & "' ,"
	xStr = xStr & "利用時間 = '" & xTime & "' ,"
	xStr = xStr & "部屋CD = " & xTableTbl(0,0) & " ,"
	xStr = xStr & "[ﾃｰﾌﾞﾙ№] = " & xTableTbl(1,0) & " ,"
	xStr = xStr & "氏名 = '" & Request("hidName") & "' ,"
	xStr = xStr & "電話番号 = '" & Request("hidTel") & "' ,"
	xStr = xStr & "担当者CD = " & Request("hidTantou") & " ,"
	xStr = xStr & "ｺﾒﾝﾄ = '" & Request("hidComment") & "' ,"
	xStr = xStr & "人数 = " & Request("hidNinzu") & " ,"
	xStr = xStr & "予算 = " & Request("hidKingaku") & " ,"
	xStr = xStr & "予算確定 = " & Request("hidKingakuKubun") & " ,"
	xStr = xStr & "ﾕｰｻﾞID = '" & xID & "' ,"
	xStr = xStr & "更新日付 = '" & xNow & "' "
	xStr = xStr & "WHERE 企業CD = " & agstrKigyoCd & " "
	xStr = xStr & "AND 店舗CD = " & agstrTenpoCd & " "
	xStr = xStr & "AND 来店日 = '" & agstrYoyakuDate & "' "
	xStr = xStr & "AND 予約番号 = " & agstrYoyakuNum
	objConn.EXECUTE xStr,apintRecCont
	
	if err<>0 then
	'ﾒｯｾｰｼﾞ表示
		CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(99)
		objConn.RollbackTrans
		call cfCloseDatabase
		exit function
	else
		CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end if
	
	'予約番号登録前処理
	xTemp = ccur(left(xStartTime,2)) * 2
	if cstr(right(xStartTime,2)) = "30" then
		xTemp = ccur(xTemp) + 1
	end if
	xStartTime = ccur(xTemp) - 13	'フィールド指数を合わせる
	xTime = ccur(xTime) * 2 - 1
	
	'対象予約番号の消去
	xStr = "SELECT * FROM I_ﾃｰﾌﾞﾙ予約 "
	xStr = xStr & "WHERE 企業CD = " & agstrKigyoCd & " "
	xStr = xStr & "AND 店舗CD = " & agstrTenpoCd & " "
	xStr = xStr & "AND 来店日 = '" & agstrYoyakuDate & "' "
	objRS.Open xStr,objConn,3,3
	do until objRS.EOF
		for i=5 to 34
		'対象予約番号を取り消し
			if cstr(objRS(i)) = cstr(agstrYoyakuNum) then
				objRS(i) = 0
			end if
		next
		objRS.MoveNext
	loop
	objRS.Close
	
	for i=0 to ubound(xTableTbl,2)
		'I_ﾃｰﾌﾞﾙ予約の登録
		xStr = "SELECT * FROM I_ﾃｰﾌﾞﾙ予約 "
		xStr = xStr & "WHERE 企業CD = " & agstrKigyoCd & " "
		xStr = xStr & "AND 店舗CD = " & agstrTenpoCd & " "
		xStr = xStr & "AND 来店日 = '" & agstrYoyakuDate & "' "
		xStr = xStr & "AND 部屋CD = " & xTableTbl(0,i) & " "
		xStr = xStr & "AND [ﾃｰﾌﾞﾙ№] = " & xTableTbl(1,i) & " "
	
		objRS.Open xStr,objConn,3,3

		xShinkiFlg = false
		if objRS.EOF then
			xShinkiFlg = true
			objRS.AddNew
			objRS("企業CD") = agstrKigyoCd
			objRS("店舗CD") = agstrTenpoCd
			objRS("来店日") = agstrYoyakuDate
			objRS("部屋CD") = xTableTbl(0,i)
			objRS("ﾃｰﾌﾞﾙ№") = xTableTbl(1,i)
		end if
		for j=0 to xTime
			xTemp = ccur(xStartTime) + j
			'指定時間がすでに予約済みでないかチェック
			if xShinkiFlg = false then
				if cstr(objRS(cint(xTemp))) <> "0" then
					call asDisplayMsg(4)
					objConn.RollbackTrans
					call cfCloseDatabase
					exit function
				end if
			end if
			objRS(cint(xTemp)) = agstrYoyakuNum
		next
		objRS("ﾕｰｻﾞID") = xID
		objRS("更新日付") = xNow
		objRS.Update
		objRS.Close
		
		if err<>0 then
			call asDisplayMsg(99)
			objConn.RollbackTrans
			call cfCloseDatabase
			exit function
		end if
	next
	
	objConn.CommitTrans
	set objRS = nothing
	call cfCloseDatabase		'DB接続解除
	
	afDataKoushin = true
End function
%>

<%
function afDataSakujo()
'************************************************************************
'*  関数名　　: function afDataSakujo() 
'*  版数　　　: 001
'*  機能概要　: データを削除
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2001/12/25 Ver 001 版数を001とする  by 志藤
'************************************************************************
dim xDelFlg
dim i

	afDataSakujo = false
	
on error resume next
	
	if cfConnectDatabase=false then
		call asDisplayMsg(99)
		exit function
	end if
	
	'トランザクション開始
	objConn.BeginTrans

	'I_予約の削除
	xStr = "DELETE FROM I_予約 "
	xStr = xStr & "WHERE 企業CD = " & agstrKigyoCd & " "
	xStr = xStr & "AND 店舗CD = " & agstrTenpoCd & " "
	xStr = xStr & "AND 来店日 = '" & agstrYoyakuDate & "' "
	xStr = xStr & "AND 予約番号 = " & agstrYoyakuNum & " "
	objConn.execute xStr
	
	'I_ﾃｰﾌﾞﾙ予約の削除
	xStr = "SELECT * FROM I_ﾃｰﾌﾞﾙ予約 "
	xStr = xStr & "WHERE 企業CD = " & agstrKigyoCd & " "
	xStr = xStr & "AND 店舗CD = " & agstrTenpoCd & " "
	xStr = xStr & "AND 来店日 = '" & agstrYoyakuDate & "' "
	
	objRS.Open xStr,objConn,3,3
	do until objRS.EOF
		xDelFlg = true
		for i=5 to 31
			if cstr(objRS(i)) = cstr(agstrYoyakuNum) then
				objRS(i) = 0
			end if
			'削除対象かチェック
			if cstr(objRS(i)) <> "0" then
				xDelFlg = false
			end if
		next
		if xDelFlg = true then
		'削除
			objRS.Delete
		end if
		objRS.MoveNext
	loop
	
	if err<>0 then
	'ﾒｯｾｰｼﾞ表示
		call asDisplayMsg(99)
		objConn.RollbackTrans
		call cfCloseDatabase
		exit function
	end if
	
	objConn.CommitTrans
	set objRS = nothing
	call cfCloseDatabase		'DB接続解除
	afDataSakujo = true
End function
%>

<%
Sub MakeHTML_left()
'************************************************************************
'*  関数名　　: MakeHTML_left
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/20 Ver 001 版数を001とする  by 志藤
'************************************************************************
Dim apblnNextBtn	'ﾎﾞﾀﾝ制御用
Dim apblnBackBtn	'ﾎﾞﾀﾝ制御用
Dim apintColCnt
Dim apintRowCnt
Dim i
Dim j

	apintColCnt = 30
	apintRowCnt = ubound(agstrHyojiTbl,2)+1
	
	'ページ判定処理
	select case agstrResultFlg
	case BUTTON_NONE
	'初回検索時,残りデータ無しの処理
	case BUTTON_BACK
	'最後のページのときの処理
		apblnNextBtn = ""
		apblnBackBtn = "<input type=button value='前のデータ' style='HEIGHT:24px; WIDTH:65px' name=btnBack onclick='if(ChkJyufukuTime()){frmChgPage.hidKensakuHoukou.value=2;frmChgPage.submit();}'>"
	case BUTTON_BOTH
	'途中のページのときの処理
		apblnNextBtn = "<input type=button value='次のデータ' style='HEIGHT:24px; WIDTH:65px' name=btnNext onclick='if(ChkJyufukuTime()){frmChgPage.hidKensakuHoukou.value=1;frmChgPage.submit();}'>"
		apblnBackBtn = "<input type=button value='前のデータ' style='HEIGHT:24px; WIDTH:65px' name=btnBack onclick='if(ChkJyufukuTime()){frmChgPage.hidKensakuHoukou.value=2;frmChgPage.submit();}'>"
	case BUTTON_NEXT
	'最初のページのときの処理
		apblnNextBtn = "<input type=button value='次のデータ' style='HEIGHT:24px; WIDTH:65px' name=btnNext onclick='if(ChkJyufukuTime()){frmChgPage.hidKensakuHoukou.value=1;frmChgPage.submit();}'>"
		apblnBackBtn = ""
	end select
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GI_STYLESHEET %>">
<script Language="JavaScript">
<!--
//ブラウザの戻るﾎﾞﾀﾝの無効化
history.forward(); 

//詳細画面呼出
function LoadSyosai(){
	parent.fraSyosai.location.href="syosai.asp?selTenpoList=<%=agstrTenpoCd%>&hidYoyakuDate=<%=agstrYoyakuDate%>&txtYoyakuNum=<%=agstrYoyakuNum%>&gif090=<%=Request("gif090")%>";
}
//予約番号指定再検索
function CallSyosai(xYoyakuNum){
	parent.fraKensaku.frmKensaku.txtYoyakuNum.value = xYoyakuNum;
	parent.fraKensaku.frmKensaku.submit();
}

var xBaseColor='<% = GI_TABLE_FIELD %>';			//表背景色
var xColColor='powderblue';			//列選択色
var xRowColor='khaki';			//行選択色
var xCrossColor='tomato';	//行列選択色
var i;
var xChkYoyakuFlg;

//HTML表示時処理
function LoadHTML(){
	<%for i=0 to ubound(agstrHyojiTbl,2)
		if cstr(agstrHyojiTbl(64,i)) = "1" then%>
			ChgRowColor(<%=i%>,true);
		<%end if
	next%>
}

//予約チェックボックス確認処理
function ChkYoyakuBox(){
var xChk='<%=agstrTableYoyakuFlg%>';
	if(xChk == '1'){return true;}
	for(i=0; i<<%=apintRowCnt%>; i++){
		if (frmChgPage.elements['chkYoyaku' + i].checked == true){return true;}
	}
	alert("テーブルが選択されていません");
	return false;
}

//重複時間帯チェック
function ChkJyufukuTime(){
	for(i=0; i < <%=apintColCnt * apintRowCnt%>; i++){
		if (tdData[i].style.backgroundColor == xCrossColor){
			if(hidChkJyufuku[i].value != ''){
				alert("すでに予約済の時間帯があります");return false;}
		}
	}
	return true;
}
//重複時間帯チェック
function SetteiJyufukuTime(){
	for(i=0; i < <%=apintColCnt * apintRowCnt%>; i++){
		if (tdData[i].style.backgroundColor == xCrossColor){
			hidChkJyufuku[i].value = ''}
	}
}

//行選択処理
function ChgRowColor_pre(xChkbox,xRow){
	if (xChkbox.checked == true){
		ChgRowColor(xRow);
	}else{
		RetRowColor(xRow);}
}
function RetRowColor(xRow)
{
	//選択行を元に戻す
	for(i = xRow * <%=apintColCnt%>; i < xRow * <%=apintColCnt%> + <%=apintColCnt%>; i++){
		if (tdData[i].style.backgroundColor == xCrossColor){
			tdData[i].style.backgroundColor = xColColor;
		}else{
			tdData[i].style.backgroundColor = xBaseColor;}
	}
}
function ChgRowColor(xRow)
{
	for(i = xRow * <%=apintColCnt%>; i < xRow * <%=apintColCnt%> + <%=apintColCnt%>; i++){
		if (tdData[i].style.backgroundColor == xColColor){
			tdData[i].style.backgroundColor = xCrossColor;
		}else{
			tdData[i].style.backgroundColor = xRowColor;}
	}
}
//列選択処理
function ChgColColor_pre(xCol,xTime){
var i;
	ClearColor();
	for (i=0; i<xTime; i++){
		if (eval(xCol) + i >= 30){return;}
		ChgColColor(eval(xCol) + i);}
}
//列選択処理
function ChgColColor(xCol)
{
	for(i = xCol; i < <%=apintColCnt * apintRowCnt%>; i=i+<%=apintColCnt%>){
		if (tdData[i].style.backgroundColor == xRowColor){
			tdData[i].style.backgroundColor = xCrossColor;
		}else{
			tdData[i].style.backgroundColor = xColColor;}
	}
}
//クリア処理
function ClearColor(){
	for (i=0; i < <%=apintColCnt * apintRowCnt%>; i++){
		if (tdData[i].style.backgroundColor == xColColor){
			tdData[i].style.backgroundColor = xBaseColor;}
		if (tdData[i].style.backgroundColor == xCrossColor){
			tdData[i].style.backgroundColor = xRowColor;}
	}
}
//-->
</script>
</head>
<%if Request("hidKensakuHoukou") = "" then
'検索初回時%>
	<body Onload="LoadHTML();LoadSyosai();">
<%else
'改ページ時%>
	<body Onload="LoadHTML();parent.fraSyosai.DrawLine();">
<%end if%>
<%'時間帯重複チェック用の値設定
for i=0 to ubound(agstrHyojiTbl,2)%>
	<%for j=34 to 63
		if cstr(left(agstrHyojiTbl(j-30,i),1)="C") then%>
			<input type="hidden" name="hidChkJyufuku" value=""><%
			agstrHyojiTbl(j-30,i) = right(agstrHyojiTbl(j-30,i),len(agstrHyojiTbl(j-30,i))-1)
		else
			if cstr(agstrHyojiTbl(j,i)) = "-1" then%>
				<input type="hidden" name="hidChkJyufuku" value="">
			<%else%>
				<input type="hidden" name="hidChkJyufuku" value="<%=agstrHyojiTbl(j,i)%>">
			<%end if
		end if
	next
next%>
<form action="meisai.asp" method="post" name="frmChgPage" target="fraMeisai" onsubmit="return false">
<table WIDTH=100% ALIGN=center BORDER=0 CELLSPACING=1 CELLPADDING=2>
	<tr>
		<td NOWRAP align=right height=20px valign=middle width="37%">
		<%=apblnBackBtn%></td>
		<td width=26% align=center>
		<table WIDTH=190px ALIGN=center BORDER=1 CELLSPACING=1 CELLPADDING=2>
		<tr>
			<td width=100% height=20px align=center bgcolor=<%=GI_TABLE_TITLE%>>
			<font color=white>件数：</font>
			<font color=white><STRONG><% = aglngTotalData %></STRONG></font>
			<font color=white>件（<% = aglngRecNum/HYOUJI_KENSU+1%> / <% = (aglngTotalData+HYOUJI_KENSU-1)\HYOUJI_KENSU %>ページ）</FONT></td></tr></table></td>
		<td NOWRAP align=left height=20px valign=middle width="37%">
		<%=apblnNextBtn%></td>
</tr></table>
<table width=100% height=91.5% align=center BORDER="0">
<tr><td width=255px>
<div id="Layer_Left" style="position:absolute; width:100%; height:100%; z-index:1; left: 5px; top: 29px;">
<table WIDTH="255px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = GI_TABLE_BORDERCOLOR %>" bordercolordark="<% = GI_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GI_TABLE_BORDERCOLORLIGHT %>">
<tr HEIGHT="24px" bgcolor="<% = GI_TABLE_TITLE %>" ALIGN="center">
	<td noWrap width="135px">
	<font color="white">部屋</font></td>
	<td noWrap width="50px">
	<font color="white">ﾃｰﾌﾞﾙ№</font></td>
	<td noWrap width="40px">
	<font color="white">定員</font></td>
	<td noWrap width="30px">
	<font color="white">予約</font></td>
</tr>
<%for i=0 to ubound(agstrHyojiTbl,2)%>
	<tr HEIGHT="23px" bgcolor="<% = GI_TABLE_FIELD %>">
		<td noWrap ALIGN="left"><%= left(agstrHyojiTbl(1,i),12) %></td>
		<td noWrap ALIGN="right"><%= agstrHyojiTbl(2,i) %></td>
		<td noWrap ALIGN="right"><%= agstrHyojiTbl(3,i) %></td>
		<td noWrap ALIGN="center">
	<%if cstr(agstrHyojiTbl(64,i)) = "1" then%>
		<INPUT type="checkbox" name="chkYoyaku<%=i%>" checked onclick="ChgRowColor_pre(chkYoyaku<%=i%>,<%=i%>);parent.fraTitle.KakuninFlg=true;"></td>
	<%else%>
		<INPUT type="checkbox" name="chkYoyaku<%=i%>" onclick="ChgRowColor_pre(chkYoyaku<%=i%>,<%=i%>);parent.fraTitle.KakuninFlg=true;"></td>
	<%end if
next%>		
</tr></table>
<%for i=0 to ubound(agstrHyojiTbl,2)%>
<input type="hidden" name="hidHeyaCd<%=i%>" value="<% = agstrHyojiTbl(0,i) %>">
<input type="hidden" name="hidTableNo<%=i%>" value="<% = agstrHyojiTbl(2,i) %>">
<%next%>
<input type="hidden" name="hidKensu" value="<% = ubound(agstrHyojiTbl,2) %>">
<input type="hidden" name="hidKensakuHoukou">
<input type="hidden" name="hidWkDate" value="<% = agstrWkDate %>">
<input type="hidden" name="hidRecNum" value="<% = aglngRecNum %>">
<input type="hidden" name="hidPhase" value="">
<input type="hidden" name="selTenpoList" value="<% = agstrTenpoCd %>">
<input type="hidden" name="hidYoyakuDate" value="<% = agstrYoyakuDate %>">
<input type="hidden" name="txtYoyakuNum" value="<% = agstrYoyakuNum %>">
<input type="hidden" name="hidTantou">
<input type="hidden" name="hidNinzu">
<input type="hidden" name="hidStart">
<input type="hidden" name="hidTime">
<input type="hidden" name="hidYosanKubun">
<input type="hidden" name="hidKingaku">
<input type="hidden" name="hidKingakuKubun">
<input type="hidden" name="hidComment">
<input type="hidden" name="hidName">
<input type="hidden" name="hidTel"></form>
</div></td>
<%
End Sub
%>

<%
Sub MakeHTML_right()
'************************************************************************
'*  関数名　　: MakeHTML_right
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/20 Ver 001 版数を001とする  by 志藤
'************************************************************************
Dim i
Dim j
%>
<td>
<div id="Layer_Right" style="position:absolute; width:99%; height:100%; overflow: auto;z-index:1; left: 267px; top: 29px;">
<%'<table><tr height=25px><td></td></tr></table>%>
<table ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = GI_TABLE_BORDERCOLOR %>" bordercolordark="<% = GI_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GI_TABLE_BORDERCOLORLIGHT %>">
<tr HEIGHT="24px" bgcolor="<% = GI_TABLE_TITLE %>" ALIGN="center">
<td noWrap width="30px" colspan="2">
<a name="09"><font color="white">9</font></a></td>
<td noWrap width="30px" colspan="2">
<a name="10"><font color="white">10</font></a></td>
<td noWrap width="30px" colspan="2">
<a name="11"><font color="white">11</font></a></td>
<td noWrap width="30px" colspan="2">
<a name="12"><font color="white">12</font></a></td>
<td noWrap width="30px" colspan="2">
<a name="13"><font color="white">13</font></a></td>
<td noWrap width="30px" colspan="2">
<a name="14"><font color="white">14</font></a></td>
<td noWrap width="30px" colspan="2">
<a name="15"><font color="white">15</font></a></td>
<td noWrap width="30px" colspan="2">
<a name="16"><font color="white">16</font></a></td>
<td noWrap width="30px" colspan="2">
<a name="17"><font color="white">17</font></a></td>
<td noWrap width="30px" colspan="2">
<a name="18"><font color="white">18</font></a></td>
<td noWrap width="30px" colspan="2">
<a name="19"><font color="white">19</font></a></td>
<td noWrap width="30px" colspan="2">
<a name="20"><font color="white">20</font></a></td>
<td noWrap width="30px" colspan="2">
<a name="21"><font color="white">21</font></a></td>
<td noWrap width="30px" colspan="2">
<a name="22"><font color="white">22</font></a></td>
<td noWrap width="30px" colspan="2">
<a name="23"><font color="white">23</font></a></td></tr>
<%for i=0 to ubound(agstrHyojiTbl,2)%>
	<tr HEIGHT="23px" bgcolor="<% = GI_TABLE_FIELD %>" ALIGN="center">
	<%for j=34 to 63
		if cstr(agstrHyojiTbl(j,i)) <> "" then%>
			<%if cstr(agstrHyojiTbl(j,i)) = "-1" then	'予約が入ってない場合の人数は-1
				agstrHyojiTbl(j,i) = ""%>
				<td noWrap width="15px" id="tdData">&nbsp;</td>
			<%else%>
				<%if cstr(agstrHyojiTbl(j,i)) = "99999999" then
					agstrHyojiTbl(j,i) = "-"
				end if%>
				<td noWrap width="15px" id="tdData">
				<a href="javascript:CallSyosai(<%=agstrHyojiTbl(j-30,i)%>);parent.fraTitle.KakuninFlg=false;">
				<font id="tdFont" color="blue"><%=agstrHyojiTbl(j,i)%></font></a></td>
			<%end if%>
		<%else%>
			<td noWrap width="15px" id="tdData">&nbsp;</td>
		<%end if
	next%>
<%next%></tr>
</table></div>
</td></tr></table>
</body></html>
<%
End Sub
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
'*  更新履歴　: 2001/12/20 Ver 001 版数を001とする  by 志藤
'************************************************************************
Dim apstrMsg
Dim apFuncFlg

	apFuncFlg = 0
	
	select case apintMsgCd
	case 1
		apstrMsg = "部屋、またはテーブルが登録されていません"
	case 2
		apstrMsg = "テーブルがひとつも選択されていません"
	case 3
	'新規登録成功%>
		<html><head>
		<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
		<script Language="JavaScript">
		<!--
		function CallSyosai(){
			parent.fraKensaku.frmKensaku.txtYoyakuNum.value = <%=agstrYoyakuNum%>;
			parent.fraKensaku.frmKensaku.submit();}
		</script></head><body onload="CallSyosai();"></body></html>
		<%exit sub
	case 4
		apstrMsg = "すでに予約済の時間帯があります。登録をやり直してください"
	case 5
		apstrMsg = "予約番号「" & agstrYoyakuNum & "」の更新が終了しました"
		apFuncFlg = 1
	case 6
		apstrMsg = "予約番号「" & agstrYoyakuNum & "」の削除が終了しました"
		apFuncFlg = 1
	case 7
		apstrMsg = "他ユーザによりデータが削除されています。もう一度やり直してください"
	case 98
		apstrMsg = "検索予約番号「" & agstrYoyakuNum & "」はありませんでした"
	case 99
		apstrMsg = "処理がタイムアウトになりました。時間をおいて再度実行してください"
	end select	
	
	%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = GI_StyleSheet %>">
	<script Language="JavaScript">
	<!--
	//ブラウザの戻るﾎﾞﾀﾝの無効化
	history.forward(); 
	function LoadSyosai(){
		parent.fraSyosai.location.href="../null.asp";
	}
	function KensakuClear(){
		parent.fraKensaku.frmKensaku.txtYoyakuNum.value = '';
	}
	//--></script></head>
	<%select case apFuncFlg
	case 0
		%><body onload="LoadSyosai();"><%
	case 1
		%><body onload="LoadSyosai();KensakuClear();"><%
	end select%>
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

