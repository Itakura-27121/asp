<% 
Option Explicit




'************************************************************************
'*  ファイル名　  : sousin1.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 受信画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/03/13 Ver 001 版数を001とする  by 白石
'*                : Rev 21.10.20 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No6 by 吉村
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
<link rel="StyleSheet" type="text/css" href="<% = SELLING_STYLESHEET %>">
<body>
<br>
<%
	call main
%>
</body>
</html>

<%

Sub Main
	Dim TextData		'読み込みファイル取得情報
	Dim DlFileNm
	Dim agstrSql 
	Dim	KigyoCode	
	DIm DateYear
	Dim DateMonth
	DIm Simebi
	Dim	UserID			'ユーザーＩＤ
	Dim SiireCD			'仕入コード
	Dim nDate	        '日時[YYYY/MM/DD HH:MM:SS]	
	Dim DateFrom
	DIm DateTo
	Dim wMonth
	DIm wSImeMae
	Dim wHugo
	Dim wZkomi
	Dim wKin
	Dim wZei
	Dim wMes
	Dim agintRcdNum		'レコードナンバー
	Dim agstrTblData()	'検索結果データ
	Dim agintCounter	'ループカウンタ
	Dim aglngRecCnt		'更新件数

	On Error Resume Next
	KigyoCode = Request("DataBunrui")
	DateYear = Request("Data_Year")
	DateMonth = Request("Data_Month")
	SiireCD = Session("wk_ComCD")
	UserID = Session("LogonID")
	nDate = Now
	
	
	'データベース接続
	call cfConnectDatabase
	xStr = "select 締日 from M_企業仕入先  WHERE 企業CD = " & KigyoCode & " and 仕入先CD = " & Session("wk_ComCD")
	objRS.Open xStr,objConn
	
	if objRS.EOF then
		print("M_企業仕入先が読み込めません")
		call OutLog(UserId,SiireCD,nDate,0,ERR.NUMBER,"M_企業仕入先が読み込めません",03)
		EXIT SUB
	else
		Simebi = cint(objRS("締日"))
	end if
	call cfCloseDatabase
'	ログ出力	2001/3/23 白石
	call csInsLog(0,xStr,1,ERR.NUMBER,ERR.DESCRIPTION,True)
	if Simebi = 99	then
		DateFrom = DateYear & "/" & right("00" & DateMonth,2) & "/01" 
		DateTo = DateYear & "/" & right("00" & DateMonth,2) & "/99" 
	else
		if DateMonth = 1 then
			wMonth = 12
		else
			wMonth = DateMonth - 1
		end if
		wSImeMae = Simebi + 1
		DateFrom = DateYear & "/" & right("00" & wMonth ,2) & "/" & right("00" & wSImeMae,2) 
		DateTo	= DateYear & "/" & right("00" & DateMonth ,2) & "/" & right("00" & Simebi,2)
	end if
	
	
	'SQL作成
	agstrSql = "select 企業伝票番号,店舗CD,精算仕入日,伝票合計金額,伝票外税消費税金額,伝票区分 from S_仕入伝票HF"
	agstrSql = agstrSql & " where 企業CD = " & KigyoCode 
	agstrSql = agstrSql & " and 仕入先CD = '" & SiireCD & "'"
	agstrSql = agstrSql & " and 精算仕入日 >= '" & DateFrom & "'"
	agstrSql = agstrSql & " and 精算仕入日 <= '" & DateTo & "'"
	agstrSql = agstrSql & " order by 精算仕入日,店舗CD,企業伝票番号"
	
	'検索結果を配列に格納
	agblnResultFlg = cfMkArraySearchData(agstrSql,agintRcdNum,agstrTblData,True)

	select case agblnResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		print("対象となるデータが存在しません。")
		call OutLog(UserId,SiireCD,nDate,0,ERR.NUMBER,"対象となるデータが存在しません。",03)
		EXIT SUB
	case SQL_NG
	'エラー
		print("S_仕入伝票HFが読み込めません")
		call OutLog(UserId,SiireCD,nDate,0,ERR.NUMBER,"S_仕入伝票HFが読み込めません",03)
		EXIT SUB
	end select
	if 	agintRcdNum = 0 then
		print("対象となるデータが存在しません。")
		call OutLog(UserId,SiireCD,nDate,0,ERR.NUMBER,"対象となるデータが存在しません。",03)
		EXIT SUB
	end if
	wMes = "正常に送信されました"
	call OutLog(UserId,SiireCD,nDate,agintRcdNum,0,wMes,03)
	'ここよりダウンロード処理
	'ダウンロードファイル名の設定 （現在は、jyutyu.datに固定）
	DlFileNm = "Nyukin.dat"
    Response.Expires = 0
    Response.Buffer = TRUE
    Response.Clear
	Response.AddHeader "Content-disposition", "attachment; filename=""" & DlFileNm & """"
	Response.AddHeader "Content-Type", "text/http; charset=iso-8859-1"
	Response.ContentType = "application/x-download"
	
'追加 2001/09/14 by yamamura----s
	TextData = "F"																	'レコード区分
	TextData = TextData & "00"														'データ種別
	TextData = TextData & FORMAT(nDate,"yyyymmdd")									'処理年月日
	TextData = TextData & FORMAT(nDate,"hhnnss")									'処理時間
	TextData = TextData & "000000"													'レコード件数
	TextData = TextData & "                                         " & chr(10)		'備考
	Response.Write TextData
'追加 2001/09/14 by yamamura-----e

	for agintCounter = 0 to ubound(agstrTblData,2)
		TextData = "N"																	'レコード区分
		TextData = TextData & "01"														'データ種別
		TextData = TextData & right(("00000000" & KigyoCode),8)							'企業CD
		TextData = TextData & right(("00000000" & agstrTblData(0,agintCounter)),8)		'伝票番号
		TextData = TextData & right(("00000000" & agstrTblData(1,agintCounter)),4)		'店舗CD
		TextData = TextData & left(agstrTblData(2,agintCounter),4)						'仕入日（年）
		TextData = TextData & mid(agstrTblData(2,agintCounter),6,2)						'仕入日（月）
		TextData = TextData & right(agstrTblData(2,agintCounter),2)						'仕入日（日）
		if clng(agstrTblData(3,agintCounter)) < 0 then
			if clng(agstrTblData(5,agintCounter)) = 1 then 
				wHugo = " "
			else
				wHugo = "-"
			end if 
		else
			if clng(agstrTblData(5,agintCounter)) = 1 then 
				wHugo = "-"
			else
				wHugo = " "
			end if 
		end if
		TextData = TextData & wHugo														'仕入金額符号
		wKin = abs(clng(agstrTblData(3,agintCounter)))
		wZei = abs(clng(agstrTblData(4,agintCounter)))	
		TextData = TextData & right(("0000000000" & wKin),10)							'仕入金額
		TextData = TextData & right(("0000000000" & wZei),10)							'仕入金額消費税
		wZkomi	 = clng(wKin) + clng(wZei)
		TextData = TextData & right(("0000000000" & wZkomi),10)							'仕入税込金額
		TextData = TextData & "  " & chr(10)											'備考	
		Response.Write TextData
	next
	
'追加 2001/09/14 by yamamura----s
	TextData = "E"																	'レコード区分
	TextData = TextData & "00"														'データ種別
	TextData = TextData & FORMAT(nDate,"yyyymmdd")									'処理年月日
	TextData = TextData & FORMAT(nDate,"hhnnss")									'処理時間
	TextData = TextData & right("000000" & (cint(ubound(agstrTblData,2)) + 1),6)	'レコード件数
	TextData = TextData & "                                         " & chr(10)		'備考
	Response.Write TextData
'追加 2001/09/14 by yamamura-----e

	Response.End
	

End Sub

SUB Print(x)
%>
	<center>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%"><tr align="center"><td NOWRAP align="center">
	<center><font color="red" size="4"><strong><% Response.Write x %></strong></font>
	<p>
	</center>
<%
END SUB
sub OutLog(pUserId,pSiireCD,pDate,pCount,pErr,pMes,pSyoriNo)

	On Error Resume Next
	'データベース接続
	call cfConnectDatabase

' 2001/04/19 更新文をSQLに変更  by 林田
'************* 変更 -S- Hayashida **************

	'xStr = "select 仕入先CD,ﾕｰｻﾞID,処理区分,処理時間,処理ｽﾃｰﾀｽ,処理MSG,ﾚｺｰﾄﾞ件数 from L_ﾃﾞｰﾀ送受信 "
	'objRS.Open xStr,objConn,3,3

	'objRS.AddNew 
	'objRS("仕入先CD") = pSiireCD
	'objRS("ﾕｰｻﾞID") = pUserId
	'objRS("処理区分") = pSyoriNo
	'objRS("処理時間") = pDate
	'objRS("処理ｽﾃｰﾀｽ") = pErr
	'objRS("処理MSG") = pMes
	'objRS("ﾚｺｰﾄﾞ件数") = pCount
	'objRS.Update

	xStr = " INSERT INTO L_ﾃﾞｰﾀ送受信 (" & _
		   " 仕入先CD" & _
		   ",ﾕｰｻﾞID" & _
		   ",処理区分" & _
		   ",処理時間" & _
		   ",処理ｽﾃｰﾀｽ" & _
		   ",処理MSG" & _
		   ",ﾚｺｰﾄﾞ件数" & _
		   ") VALUES (" & _
		   "" & pSiireCD & _
		   ",'" & pUserId & "'" & _
		   "," & pSyoriNo & _
		   ",'" & pDate & "'" & _
		   "," & pErr & _
		   ",'" & pMes & "'" & _
		   "," & pCount & ")"

			objConn.execute xStr,aglngRecCnt

			If ERR.NUMBER = 0 Then
				'ｴﾗｰﾛｸﾞ
				Call csInsLog(0,xStr,aglngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			Else
				'ｴﾗｰﾛｸﾞ
				Call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			End If

'************* 変更 -E- Hayashida **************

	'データベース接続解除
	call cfCloseDatabase
END sub
%>
<SCRIPT Language="JavaScript">
<!--
	history.forward();		//ブラウザの戻るボタンを無効化
-->
</SCRIPT>
