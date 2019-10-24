
<!-- Revision 8.5.9 vbscript -->
<%
'************************************************************************
'*  モジュール名　: vbScript汎用関数
'*  版数　　　　　: 001
'*  機能概要　　　: 
'*  備考　　　　　: PDA専用 
'*  更新履歴　　　: 2008/05/09 Ver 001 新規作成 by tamura

'************************************************************************

function cfSessionChk()
'************************************************************************
'*  関数名　　: function cfSessionChk()
'*  版数　　　: 001
'*  機能概要　: セッションチェック
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2000/12/06 Ver 001 版数を001とする  by 志藤
'************************************************************************
Dim cpstrChk
	
	cpstrChk = Session("ComType")
	
	if (cpstrChk="") then
		Response.Redirect ("../../common/errorselect.asp?errorCd=0")
		cfSessionChk = false
	else
		cfSessionChk = true
	end if
End function

function cfSessionSetM()
'************************************************************************
'*  関数名　　: function cfSessionSetM()
'*  版数　　　: 002
'*  機能概要　: セッションの値設定&ログインチェック(メニュー用)
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　: メニューとプログラムでは階層が違うため別途準備
'*  更新履歴　: 2001/07/16 Ver 001 版数を001とする  by 山村
'************************************************************************

	cfSessionSetM = false
	
	'ログインチェック
	if cfLoginChk = false then
		Response.Redirect ("../common/errorselect.asp?errorCd=1")
		exit function
	end if
	
	cfSessionSetM = true
End function

function cfSessionSet()
'************************************************************************
'*  関数名　　: function cfSessionSet()
'*  版数　　　: 002
'*  機能概要　: セッションの値設定&ログインチェック
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2000/12/06 Ver 001 版数を001とする  by 志藤
'*  　　　　　: 2001/02/10 Ver 002 DB_CONNECTSTRING_MSSQL は常にSESSION変数で持つ
'*  　　　　　:						ブラウザで情報を表示させない為
'************************************************************************

	cfSessionSet = false
	
	'ログインチェック
	if cfLoginChk = false then
		Response.Redirect ("../../common/errorselect.asp?errorCd=1")
		exit function
	end if
	
	cfSessionSet = true
End function

function cfLoginChk()
'************************************************************************
'*  関数名　　: function cfLoginChk()
'*  版数　　　: 001
'*  機能概要　: ログインチェック(各プログラムのdefault.aspで使用)
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　: cfSessionSet内で実行されます
'*  更新履歴　: 2000/12/06 Ver 001 版数を001とする  by 志藤
'*			  : 2001/03/21 Ver 002 存在ﾁｪｯｸの修正 by 山村
'************************************************************************
	dim xTemp

	cfLoginChk = true
	
	on error resume next
	
	'データベース接続
	if cfConnectDatabase = false then 
		cfLoginChk = false
		exit function
	end if

	SELECT CASE cstr(SESSION("COMTYPE"))
	CASE CON_ASPIT
	CASE CON_SIIRE
		xStr="select 仕入先略称 from M_仕入先 where 仕入先CD = " & Session("ComCD")
		if cfGetSearchData(xStr,xTemp,false) <> SQL_SUCCESS then
			cfLoginChk = false
			call cfCloseDatabase
			EXIT FUNCTION
		end if
		'営業所CD存在チェック
		if Session("BrcCD") <> "0" then
			xStr="select 営業所略称 from M_仕入先営業所 where 仕入先CD = " & Session("ComCD") & " and 営業所CD = " & Session("BrcCD")
			if cfGetSearchData(xStr,xTemp,false) <> SQL_SUCCESS then
				cfLoginChk = false
				call cfCloseDatabase
				EXIT FUNCTION
			end if
		end if
	CASE CON_HONBU,CON_TENPO
		'企業CD存在チェック
		if Session("wk_ComCD") <> "0" then
			xStr = "select 企業CD from M_企業 where 企業CD = " & Session("ComCD")
			if cfGetSearchData(xStr,xTemp,false) <> SQL_SUCCESS then
				cfLoginChk = false
				call cfCloseDatabase
				EXIT FUNCTION
			end if
		end if
		'店舗CD存在チェック
		if Session("BrcCD") <> "0" then
			xStr = "select 店舗CD from M_店舗 where 店舗CD = " & Session("BrcCD")
			if cfGetSearchData(xStr,xTemp,false) <> SQL_SUCCESS then
				cfLoginChk = false
				call cfCloseDatabase
				EXIT FUNCTION
			end if
		end if
	END SELECT


	if err <> 0 then
		cfLoginChk = false
	end if
	'データベース接続解除
	call cfCloseDatabase
End function

function cfConnectDatabase()
'************************************************************************
'*  関数名　　: function cfConnectDatabase()
'*  版数　　　: 002
'*  機能概要　: データベースに接続
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2000/12/05 Ver 001 版数を001とする  by 志藤
'*  　　　　　: 2001/02/10 Ver 002 DSNを使用しないように変更 By 山口
'************************************************************************

	on error resume next
	
	Set objConn = CreateObject("ADODB.Connection")

'$$$$$ Rev.002 BEGIN 2001/02/10 By Yamaguchi.
	objConn.Provider = "SQLOLEDB"		'ADD
'$$$$$ Rev.002 END 
	

	objConn.ConnectionString = Session("DB_CONNECTSTRING_MSSQL")
	objConn.Open 
	Set objRS=server.CreateObject ("ADODB.Recordset")
	
	if err = 0 then
		cfConnectDatabase=true
	else
		cfConnectDatabase=false
	end if
End function

function cfCloseDatabase()
'************************************************************************
'*  関数名　　: function cfCloseDatabase()
'*  版数　　　: 001
'*  機能概要　: データベースに接続解除
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2000/12/18 Ver 001 版数を001とする  by 志藤
'************************************************************************
	'objRS.Close
	Set objRS = Nothing
	objConn.Close
	Set objConn = Nothing
End function

Function cfExecSql(pSQL)
'************************************************************************
'*  関数名　　: Function cfExecSql()
'*  版数　　　: 001
'*  機能概要　: SQL実行処理
'*  引数　　　: pSQL(IN) SQL文
'*  　　　　　: 
'*  戻り値　　: True : 成功 ,False : 異常終了
'*  備考　　　: cfConnectDatabase実行後のこと
'*  更新履歴　: 2001/09/06 Ver 001 版数を001とする  by 志藤
'************************************************************************
	cfExecSql = false
	
    on error resume next
    
   	objConn.CommandTimeout = SQL_TIMEOUT

    objConn.execute(pSQL)
    
    if err = 0 then
		cfExecSql = True
	end if
End Function

function cfFormatDate(xYear,xMonth,xDay)
'************************************************************************
'*  関数名　　: function cfFormatDate()
'*  版数　　　: 001
'*  機能概要　: 年、月、日をYYYY/MM/DDに変換
'*  引数　　　: 無し
'*  戻り値　　: YYYY/MM/DD
'*  備考　　　:	
'*  更新履歴　: 2001/01/19 Ver 001 版数を001とする  by 志藤
'*  更新履歴　: 2002/03/07 Ver 002 日付のFormatを追加(短形式(yy/mm/dd)に対応)  by 宮城------3/14対応無し。
'************************************************************************
	
	xMonth = "0" & xMonth
	xMonth = right(xMonth,2)
	xDay = "0" & xDay
	xDay = right(xDay,2)

	cfFormatDate = xYear & "/" & xMonth & "/" & xDay
	
End function
	
function cfSetDatetime()
'************************************************************************
'*  関数名　　: function cfSetDatetime()
'*  版数　　　: 001
'*  機能概要　: 更新日付登録などに使えるNow関数
'*  引数　　　: 無し
'*  戻り値　　: 文字列"YYYY/MM/DD HH:MM:SS"
'*  備考　　　:	コンピュータの日付の設定に依存しません
'*  更新履歴　: 2000/12/06 Ver 001 版数を001とする  by 志藤
'************************************************************************
	Dim xYear
	Dim xMonth
	Dim xDay
	Dim xHour
	Dim xMin
	Dim xSec
	Dim xNow
	
	xNow = now
	xYear = DatePart("yyyy",xNow)
	xMonth = DatePart("m",xNow)
	xMonth = "0" & xMonth
	xMonth = right(xMonth,2)
	xDay = DatePart("d",xNow)
	xDay = "0" & xDay
	xDay = right(xDay,2)
	xHour = DatePart("h",xNow)
	xHour = "0" & xHour
	xHour = right(xHour,2)
	xMin = DatePart("n",xNow)
	xMin = "0" & xMin
	xMin = right(xMin,2)
	xSec = DatePart("s",xNow)
	xSec = "0" & xSec
	xSec = right(xSec,2)

	cfSetDatetime = xYear & "/" & xMonth & "/" & xDay & " " & xHour & ":" & xMin & ":" & xSec
	
End function

function cfMkSearchTbl(xSQL,xPageHoukou,xMax,ByRef xRcdNumber,ByRef xRcdCount,ByRef xResultTbl(),xDBcon)
'*******************************************************************************************************************
'*  関数名　　: function cfMkSearchTbl()
'*  版数　　　: 002
'*  機能概要　: 検索結果を配列に格納(検索用(ページ付き))
'*  引数　　　: xSQL SQL文
'*      　　　: xPageHoukou 初回(=0),次ページ処理(=1),前ページ処理(=0,1以外)
'*      　　　: xMax 1ページ最大表示件数
'*      　　　: ByRef xRcdNumber 検索開始レコード位置(IN/OUT)
'*      　　　: ByRef xRcdCount 検索結果レコード数(OUT)
'*      　　　: ByRef xResultTbl() 結果が格納される配列(OUT)
'*      　　　: xDBcon True=データベース接続解除あり, False=なし(IN)
'*  戻り値　　: SQL_DATA_NONE ﾃﾞｰﾀ無し,SQL_NG 異常終了
'*      　　　: SQL_DATA_DEL ﾃﾞｰﾀ無し(他ユーザにより削除等)
'*      　　　: BUTTON_NONE 成功(ボタン表示無し), BUTTON_NEXT 成功(次ページボタン要)
'*      　　　: BUTTON_BACK 成功(戻ページボタン要), BUTTON_BOTH 成功(次戻ページボタン要)
'*  備考　　　:
'*  更新履歴　: 2000/12/06 Ver 001 版数を001とする  by 志藤
'*  更新履歴　: 2001/02/20 Ver 002 プロシージャ対応、レコード件数の取得方法変更 By Yama
'*  更新履歴　: 2001/03/15 Ver 003 次ボタンで検索した時にデータが1件もなかった場合は前ページのデータを表示するように変更  by 志藤
'*  更新履歴　: 2006/12/26 Ver 004　ｴﾗｰ時は即関数を抜けるように変更	by 山村
'*******************************************************************************************************************
	Dim xCol
	Dim i
	Dim j
	
	on error resume next
	xCol = 0
	i = 0
	j = 0
	Erase xResultTbl
	
	if xDBcon = true then 
		'データベース接続
		if cfConnectDatabase = false then
			cfMkSearchTbl = SQL_NG
			exit function
		end if
		objConn.CommandTimeout = 200
	end if
	
	objRS.Open xSQL,objConn,3
	'ｴﾗｰ時は即関数を抜けるように変更
	if err<>0 then
		cfMkSearchTbl = SQL_NG
		if xDBcon = true then 
			'データベース接続解除
			call cfCloseDatabase
		end if
		exit function
	end if

'	If ERR.NUMBER = 0 Then
'		CALL csInsLog(0,xSQL,objRS.RecordCount,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
'	Else
'		CALL csInsLog(0,xSQL,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
'	End If

	if objRS.EOF = true then
		'検索データ無し
		cfMkSearchTbl = SQL_DATA_NONE
		xRcdCount = 0
	else
	
		xRcdCount = objRS.RecordCount  '検索結果のトータルレコード数
	
		'プロシージャ使用時
		if xRcdCount = -1 then
			xRcdCount = 0
			Do UNTIL objRS.EOF
				xRcdCount = xRcdCount + 1			
				objRS.MoveNext			
			Loop
			objRS.MoveFirst
		'	objRS.Move 0
		end if
	
		'現在のレコードナンバー設定
		Select case xPageHoukou
		case 0
		'検索初回時
			xRcdNumber = 0
		case 1
		'次ページボタン押下検索
			xRcdNumber = cint(xRcdNumber) + cint(xMax)
		case else
		'戻ページ押下検索
			xRcdNumber = cint(xRcdNumber) - cint(xMax)
		end select
		
		'指定レコードまで移動
		objRS.Move xRcdNumber
		
		'他ユーザからの削除チェック
		if (objRS.EOF = true) or (objRS.BOF = true) then
			if cint(xPageHoukou) = 1 then
			'次ページボタン押下時にデータが1件も無い時
				if xDBcon = true then 
					'データベース接続解除
					call cfCloseDatabase
				else
					objRS.Close
				end if
				'一つ前のレコードナンバーでデータ取得
				cfMkSearchTbl = cfMkSearchTbl(xSQL,2,xMax,xRcdNumber,xRcdCount,xResultTbl,xDBcon)
				exit function
			else
				cfMkSearchTbl = SQL_DATA_DEL
			end if
		else
			if xRcdNumber = 0 then
			'検索初回時の設定
				cfMkSearchTbl = BUTTON_NEXT
			else
				cfMkSearchTbl = BUTTON_BOTH
			end if
			'配列にデータを格納
			xCol = objRS.Fields.Count - 1  '結果格納配列の列数設定
			
			For j = 0 to xMax - 1
				Redim preserve xResultTbl(xCol,j)
				For i = 0 to xCol
					xResultTbl(i,j) = objRS(i)
				Next
				objRS.MoveNext 
				if objRS.EOF  then				
					if cint(xRcdNumber) = 0 then
						cfMkSearchTbl = BUTTON_NONE
					else
						cfMkSearchTbl = BUTTON_BACK
					end if
					exit for
				end if
			Next
		end if
	end if
	
	if err <> 0 then
		cfMkSearchTbl = SQL_NG
	end if
	if xDBcon = true then 
		'データベース接続解除
		call cfCloseDatabase
	else
		objRS.Close
	end if
End function 

function cfMkArraySearchData(xSQL,ByRef xRcdCount,ByRef xResultTbl(),xDBcon)
'*******************************************************************************************************************
'*  関数名　　: function cfMkArraySearchData()
'*  版数　　　: 003
'*  機能概要　: 検索結果を配列に格納
'*  引数　　　: xSQL SQL文(IN)
'*      　　　: ByRef xRcdCount 検索結果レコード数(OUT)
'*      　　　: ByRef xResultTbl() 結果が格納される配列(OUT)
'*      　　　: xDBcon True=データベース接続解除あり, False=なし(IN)
'*  戻り値　　: SQL_DATA_NONE ﾃﾞｰﾀ無し,SQL_NG 異常終了
'*      　　　: SQL_SUCCESS 成功
'*  備考　　　:
'*  更新履歴　: 2000/12/14 Ver 001 版数を001とする  by 中本
'*  更新履歴　: 2000/12/15 Ver 002 版数を002とする  by 志藤
'*  更新履歴　: 2001/02/20 Ver 003　ストアド対応	by 山＊
'*  更新履歴　: 2006/12/26 Ver 004　ｴﾗｰ時は即関数を抜けるように変更	by 山村
'*******************************************************************************************************************
	Dim xCol
	Dim i
	Dim j
	
	on error resume next
	xCol = 0
	i = 0
	j = 0
	Erase xResultTbl
	
	if xDBcon = true then 
		'データベース接続
		if cfConnectDatabase = false then
			cfMkArraySearchData = SQL_NG
			exit function
		end if
	end if
	
	objConn.CommandTimeout = SQL_TIMEOUT
	objRS.Open xSQL,objConn,3

	'ｴﾗｰ時は即関数を抜けるように変更
	if err<>0 then
		cfMkArraySearchData = SQL_NG
		if xDBcon = true then 
			'データベース接続解除
			call cfCloseDatabase
		end if
		exit function
	end if
	
'	If ERR.NUMBER = 0 Then
'		CALL csInsLog(0,xSQL,objRS.RecordCount,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
'	Else
'		CALL csInsLog(0,xSQL,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
'	End If

	if objRS.EOF = true then
		'検索データ無し
		cfMkArraySearchData = SQL_DATA_NONE
		xRcdCount = 0
	else
		xRcdCount = objRS.RecordCount  '検索結果のトータルレコード数
		
		'プロシージャ使用時
		if xRcdCount = -1 then
			xRcdCount = 0
			Do UNTIL objRS.EOF
				xRcdCount = xRcdCount + 1			
				objRS.MoveNext			
			Loop
			objRS.MoveFirst
		'	objRS.Move 0
		end if

		'配列にデータを格納
		xCol = objRS.Fields.Count - 1  '結果格納配列の列数設定
		j= 0	
		do until objRS.eof
'		For j = 0 to xRcdCount
			Redim preserve xResultTbl(xCol,j)
			For i = 0 to xCol
				xResultTbl(i,j) = objRS(i)
			Next
			objRS.MoveNext 
'			if objRS.EOF  then 	
'				exit for
'			end if
'		Next
			j= j + 1
		loop
		cfMkArraySearchData = SQL_SUCCESS
	end if
	
	if err <> 0 then
		cfMkArraySearchData = SQL_NG
	end if
	if xDBcon = true then 
		'データベース接続解除
		call cfCloseDatabase
	else
		objRS.Close
	end if
End function 
%>

<%
function cfGetSearchData(xSQL,ByRef xResult,xDBcon)
'*******************************************************************************************************************
'*  関数名　　: function cfGetSearchData()
'*  版数　　　: 001
'*  機能概要　: 検索結果を変数に格納
'*  引数　　　: xSQL SQL文(IN)
'*      　　　: ByRef xResult 結果が格納される変数(OUT)
'*      　　　: xDBcon True=データベース接続解除あり, False=なし(IN)
'*  戻り値　　: SQL_DATA_NONE ﾃﾞｰﾀ無し,SQL_NG 異常終了
'*      　　　: SQL_SUCCESS 成功
'*  備考　　　:
'*  更新履歴　: 2000/12/15 Ver 001 版数を001とする  by 中本
'*  更新履歴　: 2007/07/04 Ver 7.7.4 ｴﾗｰ時は即関数を抜けるように変更  by 飯塚
'*******************************************************************************************************************
	
	on error resume next
	
	if xDBcon = true then 
		'データベース接続
		if cfConnectDatabase = false then
			cfGetSearchData = SQL_NG
			exit function
		end if
	end if
	
	objRS.Open xSQL,objConn,3
	
	'ｴﾗｰ時は即関数を抜けるように変更
	if err<>0 then
		cfGetSearchData = SQL_NG
		if xDBcon = true then 
			'データベース接続解除
			call cfCloseDatabase
		end if
		exit function
	end if
	
'	If ERR.NUMBER = 0 Then
'		CALL csInsLog(0,xSQL,objRS.RecordCount,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
'	Else
'		CALL csInsLog(0,xSQL,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
'	End If

	if objRS.EOF = true then
		'検索データ無し
		cfGetSearchData = SQL_DATA_NONE
	else
		'変数にデータを格納
		xResult = objRS(0)
		cfGetSearchData = SQL_SUCCESS
	end if
	
	if err <> 0 then
		cfGetSearchData = SQL_NG
	end if
	
	if xDBcon = true then 
		'データベース接続解除
		call cfCloseDatabase
	else
		objRS.Close
	end if
End function 
%>

<%
Function cfSetSpace(ByVal apstrString)
'************************************************************************
'*  関数名　　: function cfSetSpace()
'*  版数　　　: 001
'*  機能概要　: <TD>にNULLを表示するとき、見た目が悪いので全角スペースに変換する。
'*  引数　　　: ByVal apstrString 比較文字列
'*  戻り値　　: 文字列
'*  備考　　　:
'*  更新履歴　: 2001/01/18 Ver 001 版数を001とする  by 山口
'************************************************************************
	if isnull(apstrString) or apstrString="" then
		cfSetSpace = "　"
	else
		cfSetSpace = apstrString
	end if
End function

%>
<%
Function cfSetZero(ByVal aplngNum)
'************************************************************************
'*  関数名　　: function cfSetZero()
'*  版数　　　: 001
'*  機能概要　: NULLの場合にゼロに変換。
'*  引数　　　: ByVal aplngNum 比較文字列
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2001/01/24 Ver 001 版数を001とする  by 大谷
'************************************************************************
	if isnull(aplngNum) or aplngNum="" then
		cfSetZero = 0
	else
		cfSetZero = aplngNum
	end if
End function

%>
<%
Sub csMakeList(ByVal apvalTblData(), _
				ByVal apintValIdx,ByVal apintDispIdx, _
				ByVal apstrSelValue,ByVal apbolNoSelect, _
				ByVal apintRecCnt)
'************************************************************************
'*  関数名　　: Sub csMakeList()
'*  版数　　　: 002
'*  機能概要　: リストボックス作成関数
'*  引数　　　: ByVal apvalTblData()	リストボックス格納配列名	
'*  　　　　　: ByVal apintValIdx		リストボックスVALUE値テーブル指定添え字
'*  　　　　　: ByVal apintDispIdx		リストボックス表示項目テーブル添え字
'*  　　　　　: ByVal apstrSelValue		リストボックス初期選択行VALUE値
'*  　　　　　: ByVal apbolNoSelect		TRUE=「選択無し」表示あり,FALSE=「選択無し」表示無し
'*  　　　　　: ByVal apintRecCnt		取得レコード件数
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/22 Ver 001 版数を001とする  by 山口
'*  更新履歴　: 2001/01/24 Ver 002 取得レコード件数が0の時処理を行わない By 山口
'************************************************************************
DIM apintIdx	'繰り返し処理用添え字
Dim apstrHTML	'HTML文格納変数


	'「選択無し」表示あり
	If apbolNoSelect Then
		if apstrSelValue="NOSELECT" then
			Response.Write "<OPTION VALUE=NOSELECT selected>選択なし</OPTION>"
		else
			Response.Write "<OPTION VALUE=NOSELECT>選択なし</OPTION>"
		end if
	End If

'★Ver.002 ADD-S  2001/01/24 By Yama 取得レコード件数が0(配列にデータが無い)の時処理を行わない
	If apintRecCnt = 0 Then
		Exit Sub
	End If
'★Ver.002 ADD-E  2001/01/24 By Yama 取得レコード件数が0(配列にデータが無い)の時処理を行わない
	
	apintIdx = 0
	
	Do until apintIdx > ubound(apvalTblData,2)

		apstrHTML =  "<OPTION VALUE=" & apvalTblData(apintValIdx,apintIdx)
		
		'選択行のVALUE値が設定してある場合、その行を選択行にする。
		'NULL値の場合は選択行は先頭行となる。
		If IsNull(apstrSelValue) Then
			apstrHTML = apstrHTML &  ">"
		ELSEIf Cstr(apstrSelValue) = Cstr(apvalTblData(apintValIdx,apintIdx)) Then
			apstrHTML = apstrHTML &  " SELECTED>"
		Else
			apstrHTML = apstrHTML &  ">"
		End If
		apstrHTML = apstrHTML & apvalTblData(apintDispIdx,apintIdx) & "</OPTION>" & Chr(13)
		Response.Write apstrHTML
		apintIdx = apintIdx + 1
	loop


End sub

%>

<%
Sub csMultiList(ByVal pvalTblData(), _
				ByVal pValIdx,ByVal pDispIdx, _
				ByVal pstrSelValue,ByVal pbolNoSelect, _
				ByVal pintRecCnt)
'************************************************************************
'*  関数名　　: Sub csMultiList()
'*  版数　　　: 002
'*  機能概要　: リストボックス作成関数
'*  引数　　　: ByVal pvalTblData()	リストボックス格納配列名	
'*  　　　　　: ByVal pintValIdx		リストボックスVALUE値テーブル指定添え字
'*  　　　　　: ByVal pintDispIdx		リストボックス表示項目テーブル添え字
'*  　　　　　: ByVal pstrSelValue		リストボックス初期選択行VALUE値(カンマ編集にて引渡し)
'*  　　　　　: ByVal pbolNoSelect		VALUE値"NOSELECT"に対する表示名 (空文字時はNOSELECTなし）
'*  　　　　　: ByVal pintRecCnt		取得レコード件数
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/07/12 Ver 001 版数を001とする  by 山村
'************************************************************************
DIM xRow	'繰り返し処理用添え字
Dim xHTML	'HTML文格納変数
Dim xIdx
Dim xSelectIdx

	xSelectIdx = Split("DUMMY," & pstrSelValue,",")

	'「選択無し」表示あり
	If pbolNoSelect<>"" Then
		for xIdx=1 to ubound(xSelectIdx)
			if Cstr(Trim(xSelectIdx(xIdx)))="NOSELECT" then
				Response.Write "<OPTION VALUE=NOSELECT selected>" & pbolNoSelect & "</OPTION>"
				Exit for
			end if
		next
		if xIdx>ubound(xSelectIdx) then
			Response.Write "<OPTION VALUE=NOSELECT>" & pbolNoSelect & "</OPTION>"
		end if
	End If

	If pintRecCnt = 0 Then
		Exit Sub
	End If
	
	xRow = 0
	
	for xRow=0 to ubound(pvalTblData,2)

		xHTML =  "<OPTION VALUE=" & pvalTblData(pValIdx,xRow)
		
		'選択行のVALUE値が設定してある場合、その行を選択行にする。
		'NULL値の場合は選択行は先頭行となる。
		for xIdx=1  to ubound(xSelectIdx)
			If Cstr(Trim(xSelectIdx(xIdx))) = Cstr(pvalTblData(pValIdx,xRow)) Then
				xHTML = xHTML &  " SELECTED>"
				exit for
			end if	
		next
		if xIdx>ubound(xSelectIdx) then
			xHTML = xHTML &  " >"
		end if
		xHTML = xHTML & pvalTblData(pDispIdx,xRow) & "</OPTION>" & Chr(13)
		Response.Write xHTML
	next


End sub

%>

<%
Sub csSetComboData(apstrRec(),apintCnt,apintColNo,apStrId,apstrInSelCtlNm,apstrOutCtlNm)
'************************************************************************
'*関数名		: csSetComboData
'*版数		: 001
'*機能概要	: コンボ表示HTML文作成
'*引数		: apstrRec()		:データが格納された配列 (IN) 
'*			: apintCnt			:配列のデータ件数 (IN)
'*			: apintColNo		:配列の添え字(列)_表示したいデータ (IN)
'*			: apStrId			:名称を表示するタグのID
'*			: apstrInSelCtlNm	:名称を選択するタグの名称
'*			: apstrOutCtlNm	:名称を格納するタグの名称
'*戻り値　	: 無し
'*備考　　	: cfSetComboData(agstrEigyoData,1,"divEigyoNm","frmSyusei.selEigyoCd","frmSyusei.hidEigyoNm") 使用例
'*更新履歴	: 2001/01/22 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apintIndx
%>
	<SCRIPT LANGUAGE="JavaScript">
	<!--
	
	//一次元配列宣言
	apArray = new Array				
<%
	'配列の作成（JavaScript)
	apintIndx=0
	Do until apintIndx > apintCnt-1
%>
		apArray[<%=apintIndx%>]="<%=apstrRec(apintColNo,apintIndx)%>"
<%
	apintIndx=apintIndx+1
	loop		
%>
		//選択したセルのINDEX取得
		function afGetSelNo() {
			//選択なし項目有無判断
			if (document.<%= apstrInSelCtlNm %>.options[0].value=="NOSELECT"){
				cChgChildList(document.<%= apstrInSelCtlNm %>.selectedIndex-1);}
			else {
				cChgChildList(document.<%= apstrInSelCtlNm %>.selectedIndex);}
		}

		//値のセット
		function cChgChildList(code) {
			if (code<0){
				document.<%= apstrOutCtlNm %>.value = "";
				<%= apStrId %>.innerText=" ";}
			else {
				document.<%= apstrOutCtlNm %>.value = apArray[code];
				<%= apStrId %>.innerText=' ' + apArray[code];}
		}

	//-->	
	</script>
<%
	
end Sub
%>

<%
Sub csMakeReport(ByVal apstrRptNm,ByVal apstrSelString,ByVal apvalTblData,ByVal apbolConfig,ByVal apvalSRTblData)
'************************************************************************
'*  関数名		: Sub csMakeReport()
'*  版数		: 003
'*  機能概要	: レポート出力を行う
'*  引数		: ByVal apstrRptNm		レポート名
'*				: ByVal apstrSelString	抽出条件文
'*				: ByVal apbolPageFlg	ページ番号出力フラグ(TRUE=ページ番号表示,FALSE=ページ番号非表示)
'*				: ByVal apbolConfig		ページ設定画面表示フラグ(TRUE=設定画面表示,FALSE=設定画面非表示)
'*  戻り値　	: 無し
'*  備考　　	: 
'*  更新履歴	: 2001/01/24 Ver 001 版数を001とする  by 山口
'*  更新履歴	: 2001/02/01 Ver 002 引数apbolConfig追加  by 山口
'*  更新履歴	: 2001/04/18 Ver 003 引数apvalSRTblData追加  by 山口
'************************************************************************
dim apintIdx

If apbolConfig Then
%>
<div id=divconf align=right><a href="javascript:makeConfig();initSyori();">設　定</a></div>
<table width=100% height=95%>
<%
Else
%>
<table width=100% height=100%>
<%
End If
%>

<tr><td>
<OBJECT id=CRViewer 
style="MARGIN-TOP: 0px; WIDTH: 100%; HEIGHT: 100%; BACKGROUND-COLOR: lightcoral" 
 codebase="http://<%=Request.ServerVariables("SERVER_NAME")%>/viewer/activeXViewer/activexviewer.cab#Version=8,0,0,502" 
classid=CLSID:8569D715-FF88-44BA-8D1D-AD3E59543DDE width="100%" height="100%">
<PARAM NAME="DisplayGroupTree" VALUE="0">
<PARAM NAME="DisplayToolbar" VALUE="-1">
<PARAM NAME="EnableGroupTree" VALUE="-1">
<PARAM NAME="EnableNavigationControls" VALUE="-1">
<PARAM NAME="EnableStopButton" VALUE="-1">
<PARAM NAME="EnablePrintButton" VALUE="-1">
<PARAM NAME="EnableZoomControl" VALUE="-1">
<PARAM NAME="EnableCloseButton" VALUE="-1">
<PARAM NAME="EnableProgressControl" VALUE="-1">
<PARAM NAME="EnableSearchControl" VALUE="-1">
<PARAM NAME="EnableRefreshButton" VALUE="-1">
<PARAM NAME="EnableDrillDown" VALUE="-1">
<PARAM NAME="EnableAnimationControl" VALUE="-1">
<PARAM NAME="EnableSelectExpertButton" VALUE="0">
<PARAM NAME="EnableToolbar" VALUE="-1">
<PARAM NAME="DisplayBorder" VALUE="-1">
<PARAM NAME="DisplayTabs" VALUE="-1">
<PARAM NAME="DisplayBackgroundEdge" VALUE="-1">
<PARAM NAME="SelectionFormula" VALUE="">
<PARAM NAME="EnablePopupMenu" VALUE="-1">
<PARAM NAME="EnableExportButton" VALUE="-1">
<PARAM NAME="EnableSearchExpertButton" VALUE="0">
<PARAM NAME="EnableHelpButton" VALUE="0">
</OBJECT>
</td></tr></table>
<SCRIPT LANGUAGE="VBScript">
<!--

Sub window_onLoad()
	Page_Initialize()
End Sub

Sub Page_Initialize()
    On Error Resume Next
    Dim webBroker
	dim apstrErr
    Dim webSource0
    Dim command
    
    Set webBroker = CreateObject("WebReportBroker.WebReportBroker")
    

    if err.number <> 0 then
		apstrErr = "Seagate Software ActiveX Viewer でリソース オブジェクトを作成することができません。"
		apstrErr = apstrErr & "この問題を解決するためには、Internet Explorer 4.0 をインストールするか、"
		apstrErr = apstrErr & "あるいは DCOM for Windows 95 と 最新の Microsoft スクリプト エンジンをインストールしてください。"
		apstrErr = apstrErr & "これらのファイルは Microsoft のウェブ サイトからダウンロードすることができます。"
		
        window.alert apstrErr
        
        CRViewer.ReportName = "http://<%=Request.ServerVariables("SERVER_NAME")%>/scrreports/General Business/Product Catalog_jp.rpt"
    else
		Set webSource0 = CreateObject("WebReportSource.WebReportSource")
		webSource0.ReportSource = webBroker
		

		webSource0.AddParameter "sf","<%= apstrSelString %>"
		webSource0.AddParameter "user0","rptuser"
		webSource0.AddParameter "password0","readonly"
<%		

		If IsNull(apvalSRTblData) = false then
			apintIdx = 0
			Do until apintIdx > ubound(apvalSRTblData,1)
%>
		webSource0.AddParameter "user0@<%= apvalSRTblData(apintIdx) %>","rptuser"
		webSource0.AddParameter "password0@<%= apvalSRTblData(apintIdx) %>","readonly"
<%
				apintIdx = apintIdx + 1
			loop
		End If
%>


<%		

		If IsNull(apvalTblData) = false then
			apintIdx = 0
			Do until apintIdx > ubound(apvalTblData,1)
%>
		webSource0.AddParameter "prompt<%= apintIdx %>",<%= apvalTblData(apintIdx) %>
<%
				apintIdx = apintIdx + 1
			loop
		End If
%>

		webSource0.ReportSource
<%
		If Session("radLogIn") = "2" Then
%>
			webSource0.URL = "http://<%=Request.ServerVariables("SERVER_NAME")%>/list/test_rpt/<%= apstrRptNm %>?promptOnRefresh=0"
<%
		Else
%>
			webSource0.URL = "http://<%=Request.ServerVariables("SERVER_NAME")%>/list/rpt/<%= apstrRptNm %>?promptOnRefresh=0"
<%
		End If
%>
		webSource0.PromptOnRefresh = True
		CRViewer.ReportSource = webSource0
   end if
   CRViewer.ViewReport
End Sub

-->
</SCRIPT>

<%

If apbolConfig Then
	call csSetCookie	'クッキー作成関数の呼び出し
	call csGetCookie	'クッキー取得関数の呼び出し
	call csMakeConfig	'帳票設定画面の作成
	
End If

end Sub
%>

<%
function cfGetLastDate(apstrDate)
'************************************************************************
'*  関数名　　: function cfGetLastDate(apstrDate)
'*  版数　　　: 001
'*  機能概要　: 月末日を取得
'*  引数　　　: apstrDate 日付(yyyy/mm/dd)
'*  戻り値　　: yyyy/mm/dd
'*  備考　　　:
'*  更新履歴　: 2001/02/01 Ver 001 版数を001とする  by 大谷
'************************************************************************
dim apLastDate

	apLastDate=dateadd("m",1,left(apstrDate,7) & "/01")
	apLastDate=dateadd("d",-1,apLastDate)
	cfGetLastDate=cfFormatDate(datepart("yyyy",apLastDate),datepart("m",apLastDate),datepart("d",apLastDate))

end function
%>

<%
function cfGetZei(apstrDate) 
'************************************************************************
'*  関数名　　: cfGetZei
'*  版数　　　: 001
'*  機能概要　: 消費税率の取得
'*  引数　　　: apstrDate:日付 (yyyy/mm/dd)
'*  戻り値　　: 消費税率, SQL_NG:失敗, SQL_DATA_NONE:ｺﾝﾄﾛｰﾙM未設定 
'*  備考　　　:
'*  更新履歴　: 2001/02/01 Ver 001 版数を001とする  by 山村
'************************************************************************
	on error resume next
	
	'データベース接続
	call cfConnectDatabase

    xStr = "SELECT 新消費税開始日,新消費税率,旧消費税率 FROM M_ｺﾝﾄﾛｰﾙ WHERE ID=1"
    
 	objRS.Open xStr,objConn  
 	
 	if objRS.EOF then
		'データベース接続解除
		call cfCloseDatabase
		cfGetZei=SQL_DATA_NONE
	else
		if objRS("新消費税開始日") > apstrDate then
			cfGetZei=objRS("旧消費税率")
		else
			cfGetZei=objRS("新消費税率")
		end if
	end if

	'データベース接続解除
	call cfCloseDatabase

	if err<>0 then
		'エラー有り
		cfGetZei=SQL_NG
	end if
	
end function
%>

<%
Function cfZeroFmt(apcurNumber, apintZeroLen)
'************************************************************************
'*  関数名　　: Function cfZeroFmt()
'*  版数　　　: 001
'*  機能概要　: ZEROフォーマットを行う
'*  引数　　　: apcurNumber(in)   処理対象数値
'*  　　　　　: apintZeroLen(in)  ZERO文字数
'*  戻り値　　: フォーマット後文字列
'*  備考　　　:
'*  更新履歴　: 2001/02/08 Ver 001 版数を001とする  by 山口
'************************************************************************

	if isNumeric(apcurNumber) then
		cfZeroFmt = right(String(apintZeroLen, "0") & ccur(apcurNumber),apintZeroLen)
	else
		cfZeroFmt = apcurNumber
	end if
end function
%>

<%
function cfRecipe(ByVal apstrKigyoCd,ByVal apstrTenpoCd,ByVal apstrMenuTbl(),ByRef apstrRecBuf())
'*************************************************************************************
'*  関数名　　: function cfRecipe() 
'*  版数　　　: 001
'*  機能概要　: M_ﾚｼﾋﾟを参照し、指定されたﾒﾆｭｰの構成原材料を抽出する
'*  引数　　　: apstrKigyoCd           企業コード
'*  　　　　　: apstrTenpoCd           店舗コード
'*  　　　　　: apstrMenuTbl           ﾒﾆｭｰ配列(ﾒﾆｭｰCD,数量,ﾒﾆｭｰ区分(0:ﾒﾆｭｰ,1:半製品))
'*  　　　　　: apstrRecBuf() (OUT)    抽出ﾃﾞｰﾀ(ﾌｨｰﾙﾄﾞ,ﾚｺｰﾄﾞ)
'*                                             (0,n) :原材料コード
'*                                             (1,n) :使用量
'*                                             (2,n) :使用量（廃棄率込み）
'*                                             ※使用量は少数第４位を切上
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　: 速度向上のためDB接続は前もって行っておいてください
'*  更新履歴　: 2001/02/09 Ver 001 版数を001とする  by 志藤
'*  更新履歴　: 2005/06/01 Ver 002 発注区分,発注制御区分追加対応  by 山村
'*************************************************************************************
    Dim apstrGyotaiCd			'業態コード
    Dim apstrWkTable()			'ワーク配列
    Dim xIdx1					'ループカウンタ１
    Dim xIdx2					'ループカウンタ２
    Dim apintKensu				'原材料件数
    Dim apstrFindFlg			'配列検索用フラグ
    Dim apintRecipeCnt          '原材料件数カウント（集計前）
    
    cfRecipe = False            '関数の戻り値
    apintKensu = 0              '原材料件数（集計後）
    apintRecipeCnt = 0			'原材料件数カウント（集計前）
    
    '業態コード取得
    xStr = "SELECT 業態CD FROM M_店舗 WHERE 企業CD = " & apstrKigyoCd & " AND 店舗CD = " & apstrTenpoCd
	select case cfGetSearchData(xStr,apstrGyotaiCd,false)
	case SQL_DATA_NONE
		exit function
	case SQL_NG
	'エラー
		exit function
	end select
    
    for xIdx1=0 to ubound(apstrMenuTbl,2)
		'レシピ情報取得
		If cfGetRecipe(apstrKigyoCd,apstrGyotaiCd,apstrMenuTbl(0,xIdx1),apstrMenuTbl(2,xIdx1),apstrMenuTbl(1,xIdx1),0,1,1,apintRecipeCnt,apstrWkTable) = False Then
		    Exit Function
		End If
	next
        
    '原材料集計
    ReDim apstrRecBuf(5, 0)
    For xIdx1 = 0 To ubound(apstrWkTable,2)
        apstrFindFlg = False
        For xIdx2 = 0 To apintKensu - 1
            If cstr(apstrWkTable(0, xIdx1)) = cstr(apstrRecBuf(0, xIdx2)) Then
                '配列に原材料コードが存在していたとき
                apstrRecBuf(1, xIdx2) = Int((CCur(apstrRecBuf(1, xIdx2)) + CCur(apstrWkTable(1, xIdx1)) + 0.0009) * 1000) / 1000
                apstrRecBuf(2, xIdx2) = Int((CCur(apstrRecBuf(2, xIdx2)) + CCur(apstrWkTable(2, xIdx1)) + 0.0009) * 1000) / 1000
                apstrFindFlg = True
                Exit For
            End If
        Next
        If apstrFindFlg = False Then
            '配列に原材料コードが存在しなかったとき
            ReDim Preserve apstrRecBuf(5, apintKensu)
            apstrRecBuf(0, apintKensu) = apstrWkTable(0, xIdx1)
            apstrRecBuf(1, apintKensu) = Int((CCur(apstrWkTable(1, xIdx1)) + 0.0009) * 1000) / 1000
            apstrRecBuf(2, apintKensu) = Int((CCur(apstrWkTable(2, xIdx1)) + 0.0009) * 1000) / 1000
            apstrRecBuf(3, apintKensu) = apstrWkTable(3, xIdx1)
            apstrRecBuf(4, apintKensu) = apstrWkTable(4, xIdx1)
            apstrRecBuf(5, apintKensu) = apstrWkTable(5, xIdx1)
            apintKensu = apintKensu + 1
        End If
    Next
    
    cFRecipe = True                 '関数の戻り値
End function
%>

<%
function cfGetRecipe(ByVal apstrKigyoCd,ByVal apstrGyotaiCd,ByVal apstrMenuCd,ByVal apstrMenuKbn,ByVal apstrSuryo, _
ByVal apstrLevel,ByVal apcurBairitsu,ByVal apcurSiyouRuiseki,ByRef apintRecipeCnt,ByRef apstrRecBuf())
'************************************************************************
'*  関数名　　: function cfGetRecipe
'*  版数　　　: 001
'*  機能概要　: ﾚｼﾋﾟ展開補助関数（共通関数cfRecipeから呼び出される。）
'*  引数　　　: apstrKigyoCd				企業コード
'*  　　　　　: apstrGyotaiCd			業態コード
'*  　　　　　: apstrMenuCd				メニューコード
'*  　　　　　: apstrMenuKbn				メニュー区分
'*  　　　　　: apstrSuryo				数量
'*  　　　　　: apstrLevel              レシピ階層
'*  　　　　　: apcurBairitsu			調理倍率の累積
'*  　　　　　: apcurSiyouRuiseki		廃棄率込みの使用率累積
'*  　　　　　: apintRecipeCnt			原材料件数カウント
'*  　　　　　: apstrRecBuf() (OUT)		抽出ﾃﾞｰﾀ(ﾌｨｰﾙﾄﾞ,ﾚｺｰﾄﾞ)
'*                                              (0,n) : 原材料コード
'*                                              (1,n) : 使用量
'*                                              (2,n) : 使用量（廃棄率込み）
'*                                              (3,n) : 上位半製品コード
'*                                              (4,n) : 0:発注対象外 1:発注対象
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　: 
'*  更新履歴　: 2001/02/09 Ver 001 版数を001とする  by 志藤
'*  更新履歴　: 2003/06/24 Ver 002 SQLバグ修正(M_ﾚｼﾋﾟのﾒﾆｭｰCDはvarchar)  by 山村
'*  更新履歴　: 2004/09/15 Ver 003 廃棄率込使用量計算部バグ修正  by 山村
'*  更新履歴　: 2005/06/01 Ver 004 発注区分,発注制御区分追加対応  by 山村
'************************************************************************
    Dim apstrZairyoData()			'原材料マスタ用
    Dim xTemp						'Temp
    Dim xIdx1						'ループカウンタ１

    cfGetRecipe = False             '関数の戻り値
    
    'レシピ階層チェック
    apstrLevel = apstrLevel + 1
    If apstrLevel > 3 Then              'レシピが３階層を超えるとエラー
        Exit Function
    End If
    
	xStr = "SELECT M_ﾚｼﾋﾟ.食材CD"
	xStr = xStr & ",M_企業食材.半製品区分"
	xStr = xStr & ",M_ﾚｼﾋﾟ.使用数量"
	xStr = xStr & ",M_企業食材.調理倍率"
	xStr = xStr & ",M_企業食材.廃棄率"
	xStr = xStr & ",M_ﾚｼﾋﾟ.発注制御区分"
	xStr = xStr & " FROM (SELECT * FROM M_ﾚｼﾋﾟ WHERE 企業CD=" & apstrKigyoCd
	if cint(apstrMenuKbn)=1 then
		xStr = xStr & "       AND 業態CD=0"
	else
		xStr = xStr & "       AND 業態CD=" & apstrGyotaiCd
	end if
	xStr = xStr & "           AND M_ﾚｼﾋﾟ.ﾒﾆｭｰCD= '" & apstrMenuCd & "'"
	xStr = xStr & "           AND M_ﾚｼﾋﾟ.ﾒﾆｭｰ区分 = " & apstrMenuKbn & ") M_ﾚｼﾋﾟ"
	xStr = xStr & " INNER JOIN M_企業食材"
	xStr = xStr & "    ON M_ﾚｼﾋﾟ.企業CD=M_企業食材.企業CD "
	xStr = xStr & "   AND M_ﾚｼﾋﾟ.食材CD=M_企業食材.企業食材CD "
	select case cfMkArraySearchData(xStr,xTemp,apstrZairyoData,false)
	case SQL_DATA_NONE
		exit function
	case SQL_NG
	'エラー
		exit function
	end select
	
	For xIdx1=0 to ubound(apstrZairyoData,2)
		'調理倍率の累積
		apcurBairitsu = ccur(apcurBairitsu) * ccur(apstrZairyoData(3,xIdx1))
		'廃棄率込みの使用率累積
'		apcurSiyouRuiseki = ccur(apcurSiyouRuiseki) * (1 - ccur(apstrZairyoData(4,xIdx1)) / 100)
		apcurSiyouRuiseki = ccur(apcurSiyouRuiseki) * (1 + ccur(apstrZairyoData(4,xIdx1)) / (100-ccur(apstrZairyoData(4,xIdx1))))
        
        '原材料     使用量をテーブルに読み込む
        ReDim Preserve apstrRecBuf(5, apintRecipeCnt)
        '原材料コード
        apstrRecBuf(0, apintRecipeCnt) = apstrZairyoData(0, xIdx1)
        apstrRecBuf(5, apintRecipeCnt) = apstrZairyoData(5, xIdx1)
        if apcurBairitsu = 0 then
			'使用量
			apstrRecBuf(1, apintRecipeCnt) = 0
			'使用量（廃棄率込み）
			apstrRecBuf(2, apintRecipeCnt) = 0
        else
			'使用量
			apstrRecBuf(1, apintRecipeCnt) = CCur(apstrSuryo) * CCur(apstrZairyoData(2, xIdx1)) / CCur(apcurBairitsu)
			'使用量（廃棄率込み）
			apstrRecBuf(2, apintRecipeCnt) = CCur(apstrSuryo) * CCur(apstrZairyoData(2, xIdx1)) * CCur(apcurSiyouRuiseki) / CCur(apcurBairitsu)
		end if
        
		If apstrZairyoData(1,xIdx1) = "0" Then
			if apstrLevel=1 then
				apstrRecBuf(3, apintRecipeCnt)=""
				apstrRecBuf(4, apintRecipeCnt)=1
			else
				apstrRecBuf(3, apintRecipeCnt)=apstrMenuCd
				apstrRecBuf(4, apintRecipeCnt)=1
			end if
			'原材料件数カウント
			apintRecipeCnt = apintRecipeCnt + 1
        Else
        '半製品     
			xStr = "SELECT M_ﾚｼﾋﾟ.食材CD FROM M_ﾚｼﾋﾟ "
			xStr = xStr & "WHERE M_ﾚｼﾋﾟ.企業CD = " & apstrKigyoCd 
			xStr = xStr & "AND M_ﾚｼﾋﾟ.ﾒﾆｭｰCD = '" & apstrZairyoData(0,xIdx1) & "' AND M_ﾚｼﾋﾟ.ﾒﾆｭｰ区分 = " & apstrZairyoData(1,xIdx1)
			select case cfGetSearchData(xStr,xTemp,false)
			case SQL_SUCCESS
				if apstrLevel=1 then
					apstrRecBuf(3, apintRecipeCnt)=""
					apstrRecBuf(4, apintRecipeCnt)=0
				else
					apstrRecBuf(3, apintRecipeCnt)=apstrMenuCd
					apstrRecBuf(4, apintRecipeCnt)=0
				end if
				'原材料件数カウント
				apintRecipeCnt = apintRecipeCnt + 1
				If cfGetRecipe(apstrKigyoCd,apstrGyotaiCd,apstrZairyoData(0, xIdx1),1,ccur(apstrSuryo) * apstrZairyoData(2,xIdx1), _
					apstrLevel,apcurBairitsu,apcurSiyouRuiseki,apintRecipeCnt,apstrRecBuf) = False Then
				    Exit Function
				End If
			case SQL_DATA_NONE
				if apstrLevel=1 then
					apstrRecBuf(3, apintRecipeCnt)=""
					apstrRecBuf(4, apintRecipeCnt)=0
				else
					apstrRecBuf(3, apintRecipeCnt)=apstrMenuCd
					apstrRecBuf(4, apintRecipeCnt)=0
				end if
				'原材料件数カウント
				apintRecipeCnt = apintRecipeCnt + 1
			case SQL_NG
				exit function
			end select
        End If
        apcurBairitsu = 1			'調理倍率のクリア
        apcurSiyouRuiseki = 1		'廃棄率込みの使用率のクリア
    Next
    
    cfGetRecipe = True              '関数の戻り値
End Function
%>

<%
Public Function cfExpandMenu(ByVal apstrKigyoCd, ByRef apstrMenuTbl(), ByRef apstrRecBuf()) 
'*************************************************************************************
'*  関数名　　: function cfExpandMenu()
'*  版数　　　: 001
'*  機能概要　: ﾚｼﾋﾟを参照し、指定されたﾒﾆｭｰの構成原材料を抽出する
'*  引数　　　: apstrKigyoCd           企業コード
'*  　　　　　: apstrMenuTbl           ﾒﾆｭｰ配列(ﾒﾆｭｰCD,数量,ﾒﾆｭｰ区分(0:ﾒﾆｭｰ,1:半製品),新旧区分(0:共通,1:旧ﾒﾆｭｰ,2:新ﾒﾆｭｰ),業態CD,店舗CD
'*  　　　　　: apstrRecBuf() (OUT)    抽出ﾃﾞｰﾀ(ﾌｨｰﾙﾄﾞ,ﾚｺｰﾄﾞ)
'*                                             (0,n) :原材料コード
'*                                             (1,n) :使用量
'*                                             (2,n) :使用量（廃棄率込み）
'*                                             (3,n) :調理倍率
'*                                             (4,n) :基本食材コード
'*                                             (5,n) :業者食材コード
'*                                             (6,n) :業者コード
'*                                             (7,n) :調理単位区分
'*                                             ※使用量は少数第４位を切上
'*  戻り値　　: True 成功, False 失敗
'*  更新履歴　: 2008/02/28 Rev 8.2.28 新規作成 by 大庭
'*************************************************************************************
    Dim apIdx 
    Dim apCnt
    Dim apbSuccess 
    Dim apintRecipeCnt 
    Dim apintKensu 
    Dim apstrWkTbl() 
    Dim apbFindFlg 

    cfExpandMenu = False
    apbSuccess = False
    apintRecipeCnt = 0

    For apIdx = 0 To UBound(apstrMenuTbl, 2)
        ' 引数:企業CD, 業態CD, 店舗CD, ﾒﾆｭｰCD, 数量, ﾒﾆｭｰ区分, 新旧区分, ﾚｼﾋﾟ階層, 調理倍率の累積, 廃棄率込みの使用率累積, 原材料件数のｶｳﾝﾄ, 食材情報受取ﾊﾞｯﾌｧ
        If cfExpandRecipe(apstrKigyoCd, CLng(apstrMenuTbl(4, apIdx)), CLng(apstrMenuTbl(5, apIdx)), CStr(apstrMenuTbl(0, apIdx)) _
                , CCur(apstrMenuTbl(1, apIdx)), CLng(apstrMenuTbl(2, apIdx)), CLng(apstrMenuTbl(3, apIdx)), 0, 1, 1, apintRecipeCnt, apstrWkTbl) = False Then
            ' レシピ展開に失敗しているが無視して次のメニューの処理を実行
        Else
            ' レシピ展開に成功
            apbSuccess = True
        End If
    Next

    apintKensu = 0
    ' 1メニューでもレシピ展開に成功していれば材料の集計処理を実行
    If apbSuccess = True Then
        '原材料集計
        ReDim Preserve apstrRecBuf(7, 0)
        For apIdx = 0 To UBound(apstrWkTbl, 2)
            apbFindFlg = False
            For apCnt = 0 To apintKensu - 1
''                If CStr(apstrWkTbl(0, apIdx)) = CStr(apstrRecBuf(0, apCnt)) Then
                If (CStr(apstrWkTbl(0, apIdx)) = CStr(apstrRecBuf(0, apCnt)) _
                 And CStr(apstrWkTbl(4, apIdx)) = CStr(apstrRecBuf(4, apCnt)) _
                 And CStr(apstrWkTbl(5, apIdx)) = CStr(apstrRecBuf(5, apCnt)) _
                 And CStr(apstrWkTbl(6, apIdx)) = CStr(apstrRecBuf(6, apCnt))) Then
                    '配列に原材料コードが存在していたとき
                    apstrRecBuf(1, apCnt) = Int((CCur(apstrRecBuf(1, apCnt)) + CCur(apstrWkTbl(1, apIdx)) + 0.0009) * 1000) / 1000
                    apstrRecBuf(2, apCnt) = Int((CCur(apstrRecBuf(2, apCnt)) + CCur(apstrWkTbl(2, apIdx)) + 0.0009) * 1000) / 1000
                    apbFindFlg = True
                    Exit For
                End If
            Next

            If apbFindFlg = False Then
                '配列に原材料コードが存在しなかったとき
                ReDim Preserve apstrRecBuf(7, apintKensu)
                ' 原材料コード(企業食材コード)を保存
                apstrRecBuf(0, apintKensu) = apstrWkTbl(0, apIdx)
                ' 使用量を保存
                apstrRecBuf(1, apintKensu) = Int((CCur(apstrWkTbl(1, apIdx)) + 0.0009) * 1000) / 1000
                ' 使用量(廃棄分込み)を保存
                apstrRecBuf(2, apintKensu) = Int((CCur(apstrWkTbl(2, apIdx)) + 0.0009) * 1000) / 1000
                ' 調理倍率を保存
                apstrRecBuf(3, apintKensu) = CCur(apstrWkTbl(3, apIdx))
                ' 基本食材コードを保存
                apstrRecBuf(4, apintKensu) = CStr(apstrWkTbl(4, apIdx))
                ' 業者食材コードを保存
                apstrRecBuf(5, apintKensu) = CStr(apstrWkTbl(5, apIdx))
                ' 業者コードを保存
                apstrRecBuf(6, apintKensu) = CStr(apstrWkTbl(6, apIdx))
                ' 調理単位区分を保存
                apstrRecBuf(7, apintKensu) = CStr(apstrWkTbl(7, apIdx))
                apintKensu = apintKensu + 1
            End If
        Next
    End If

    cfExpandMenu = True
    Exit Function
End Function
%>
<%
Public Function cfExpandRecipe(ByVal aplngKigyoCd, ByVal aplngGyotaiCd, ByVal aplngTenpoCd _
                        , ByVal apstrMenuCd, ByVal apcurSuryo, ByVal aplngMenuKbn, ByVal aplngOldKbn _
                        , ByRef aplngLevel, ByRef apcurBairitsu, ByRef apcurSiyouRuiseki _
                        , ByRef aplngZairyouCnt, ByRef apstrRecBuf())
'************************************************************************
'*  関数名　　: function cfExpandRecipe
'*  版数　　　: 001
'*  機能概要　: ﾚｼﾋﾟ展開補助関数（共通関数cfExpandMenuから呼び出される。）
'*  引数　　　: aplngKigyoCd            企業コード
'*  　　　　　: aplngGyotaiCd           業態コード
'*  　　　　　: aplngTenpoCd            店舗コード
'*  　　　　　: apstrMenuCd             メニューコード
'*  　　　　　: apcurSuryo              数量
'*  　　　　　: aplngMenuKbn            メニュー区分(0:ﾒﾆｭｰ 1:半製品)
'*  　　　　　: aplngOldKbn             新旧区分(0:共通 1:旧ﾒﾆｭｰ 2:新ﾒﾆｭｰ)
'*  　　　　　: aplngLevel              レシピ階層
'*  　　　　　: apcurBairitsu           調理倍率の累積
'*  　　　　　: apcurSiyouRuiseki       廃棄率込みの使用率累積
'*  　　　　　: aplngZairyouCnt         原材料件数カウント
'*  　　　　　: apstrRecBuf() (OUT)     抽出ﾃﾞｰﾀ(ﾌｨｰﾙﾄﾞ,ﾚｺｰﾄﾞ)
'*                                              (0,n) :原材料コード(企業食材コード)
'*                                              (1,n) :使用量
'*                                              (2,n) :使用量（廃棄率込み）
'*                                              (3,n) :基本食材コード
'*                                              (4,n) :業者食材コード
'*                                              (5,n) :業者コード
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2008/02/28 Rev 8.2.28 新規作成 by 大庭
'************************************************************************
    Dim aplngResult
    Dim apstrZairyoData() 
    Dim apstrTemp() 
    Dim xSql
    Dim apIdx 
    Dim xTemp
    
    cfExpandRecipe = False

    ' 現在のﾚｼﾋﾟ階層を1階層深める
    aplngLevel = aplngLevel + 1
    ' レシピ展開の現在階層チェック(最大深度は3)
    If aplngLevel > 3 Then
        ' これ以上はレシピ展開を行わないので現在の半製品情報を原材料情報として保存
        ReDim Preserve apstrRecBuf(7, aplngZairyouCnt)

        xSql = "select 調理倍率, 廃棄率 from M_企業食材 "
        xSql = xSql & " where 企業CD = " & aplngKigyoCd
        xSql = xSql & " and 企業食材CD = '" & apstrMenuCd & "' "
        xSql = xSql & " and 半製品区分 = 1 "
        
		select case cfGetSearchData(xSql,apstrTemp,false)
        Case SQL_NG, SQL_DATA_NONE
            Exit Function
        End Select

        ' 原材料(半製品の企業食材CD)
        apstrRecBuf(0, aplngZairyouCnt) = apstrMenuCd
        ' 調理倍率の累積
        apcurBairitsu = CCur(apcurBairitsu) * CCur(apstrTemp(0, 0))
        ' 廃棄率を含めた使用率の累積
        apcurSiyouRuiseki = CCur(apcurSiyouRuiseki) * (1 + CCur(apstrTemp(1, 0)) / 100)
        If apcurBairitsu = 0 Then
            ' 使用量
            apstrRecBuf(1, aplngZairyouCnt) = 0
            ' 使用量(廃棄込み)
            apstrRecBuf(2, aplngZairyouCnt) = 0
        Else
            ' 使用量
            apstrRecBuf(1, aplngZairyouCnt) = CCur(apcurSuryo)
            ' 使用量(廃棄込み)
            apstrRecBuf(2, aplngZairyouCnt) = CCur(apcurSuryo) * CCur(apcurSiyouRuiseki)
        End If
        ' 調理倍率
        apstrRecBuf(3, aplngZairyouCnt) = apcurBairitsu
        ' 基本食材CD
        apstrRecBuf(4, aplngZairyouCnt) = ""
        ' 業者食材CD
        apstrRecBuf(5, aplngZairyouCnt) = ""
        ' 業者CD
        apstrRecBuf(6, aplngZairyouCnt) = 0
        ' 調理単位区分
        apstrRecBuf(7, aplngZairyouCnt) = 1
        ' 原材料件数カウンタインクリメント
        aplngZairyouCnt = aplngZairyouCnt + 1

        Exit Function
    End If

    ' 該当メニューのレシピ情報を検索
    ' 新旧設定が新もしくは旧で店舗レシピに登録されているか調べる
    aplngResult = cfGetTenpoRecipeInfo(aplngKigyoCd, aplngTenpoCd, apstrMenuCd, aplngMenuKbn, aplngOldKbn, apstrZairyoData)
    Select Case aplngResult
    Case SQL_NG
        Exit Function
    Case SQL_DATA_NONE
        ' 新旧設定が共通の店舗レシピに登録されているか調べる
        aplngResult = cfGetTenpoRecipeInfo(aplngKigyoCd, aplngTenpoCd, apstrMenuCd, aplngMenuKbn, 0, apstrZairyoData)
        Select Case aplngResult
        Case SQL_NG
            Exit Function
        Case SQL_DATA_NONE
            ' 新旧設定が新もしくは旧で業態専用レシピとして登録されているか調べる
            aplngResult = cfGetGyotaiRecipeInfo(aplngKigyoCd, aplngGyotaiCd, apstrMenuCd, aplngMenuKbn, aplngOldKbn, 0, apstrZairyoData)
            Select Case aplngResult
            Case SQL_NG
                Exit Function
            Case SQL_DATA_NONE
                ' 新旧設定が共通で業態専用レシピとして登録されているか調べる
                aplngResult = cfGetGyotaiRecipeInfo(aplngKigyoCd, aplngGyotaiCd, apstrMenuCd, aplngMenuKbn, 0, 0, apstrZairyoData)
                Select Case aplngResult
                Case SQL_NG
                    Exit Function
                Case SQL_DATA_NONE
                    ' 新旧設定が新もしくは旧で業態/店舗共通レシピに登録されているか調べる
                    aplngResult = cfGetGyotaiRecipeInfo(aplngKigyoCd, aplngGyotaiCd, apstrMenuCd, aplngMenuKbn, aplngOldKbn, 1, apstrZairyoData)
                    Select Case aplngResult
                    Case SQL_NG
                        Exit Function
                    Case SQL_DATA_NONE
                        ' 新旧設定が共通の業態/店舗共通レシピに登録されているか調べる
                        aplngResult = cfGetGyotaiRecipeInfo(aplngKigyoCd, aplngGyotaiCd, apstrMenuCd, aplngMenuKbn, 0, 1, apstrZairyoData)
                        Select Case aplngResult
                        Case SQL_NG
                            Exit Function
                        Case SQL_DATA_NONE
                            ' 企業専用レシピとして登録されているか調べる(この登録がされるのは半製品のみ)
                            aplngResult = cfGetGyotaiRecipeInfo(aplngKigyoCd, 0, apstrMenuCd, aplngMenuKbn, 0, 3, apstrZairyoData)
                            Select Case aplngResult
                            Case SQL_NG
                                Exit Function
                            Case SQL_DATA_NONE
                                ' 2階層目以下のチェック中で上記の全てのパターンで見つからなかった(レシピ登録のされていない半製品)
                                If aplngLevel > 1 Then
                                    ' 現在の半製品の情報を保存
                                    ReDim Preserve apstrRecBuf(7, aplngZairyouCnt)

                                    xSql = "select 調理倍率, 廃棄率 from M_企業食材 "
                                    xSql = xSql & " where 企業CD = " & aplngKigyoCd
                                    xSql = xSql & " and 企業食材CD = '" & apstrMenuCd & "' "
                                    xSql = xSql & " and 半製品区分 = 1 "
									Select Case cfMkArraySearchData(xSql,xTemp,apstrTemp,false)
                                    Case SQL_NG, SQL_DATA_NONE
                                        Exit Function
                                    End Select
                                    
                                    ' 原材料(半製品の企業食材)CD
                                    apstrRecBuf(0, aplngZairyouCnt) = apstrMenuCd
                                    ' 調理倍率の累積
                                    apcurBairitsu = CCur(apcurBairitsu) * CCur(apstrTemp(0, 0))
                                    ' 廃棄率を含めた使用率の累積
                                    apcurSiyouRuiseki = CCur(apcurSiyouRuiseki) * (1 + CCur(apstrTemp(1, 0)) / 100)
                                    If apcurBairitsu = 0 Then
                                        ' 使用量
                                        apstrRecBuf(1, aplngZairyouCnt) = 0
                                        ' 使用量(廃棄込み)
                                        apstrRecBuf(2, aplngZairyouCnt) = 0
                                    Else
                                        ' 使用量
                                        apstrRecBuf(1, aplngZairyouCnt) = CCur(apcurSuryo)
                                        ' 使用量(廃棄込み)
                                        apstrRecBuf(2, aplngZairyouCnt) = CCur(apcurSuryo) * CCur(apcurSiyouRuiseki)
                                    End If
                                    ' 調理倍率
                                    apstrRecBuf(3, aplngZairyouCnt) = apcurBairitsu
                                    ' 基本食材CD
                                    apstrRecBuf(4, aplngZairyouCnt) = ""
                                    ' 業者食材CD
                                    apstrRecBuf(5, aplngZairyouCnt) = ""
                                    ' 業者CD
                                    apstrRecBuf(6, aplngZairyouCnt) = 0
                                    ' 調理単位区分
                                    apstrRecBuf(7, aplngZairyouCnt) = 1
                                    ' 原材料件数カウンタをインクリメント
                                    aplngZairyouCnt = aplngZairyouCnt + 1
                                End If
                                Exit Function
                            End Select
                        End Select
                    End Select
                End Select
            End Select
        End Select
    End Select

    ' 取得した材料情報でループしながら食材情報を保存
    For apIdx = 0 To UBound(apstrZairyoData, 2)
        If apstrZairyoData(0, apIdx) = "" Then
        
            ' 食材CD(企業食材CD)が空の場合は基本食材情報から取得
        
            xSql = "select top 1 isnull(M_基本食材選択.企業食材CD, '') as 企業食材CD "
            xSql = xSql & ", isnull(M_基本食材選択.調理倍率, 1) as 調理倍率 "
            xSql = xSql & ", isnull(VM_企業店舗食材.業者食材CD, '') as 業者食材CD "
            xSql = xSql & ", isnull(VM_企業店舗食材.仕入先CD, 0) as 仕入先CD "
            xSql = xSql & ", VM_企業店舗食材.廃棄率 "
            xSql = xSql & "from M_基本食材選択 "
            xSql = xSql & "left join ("
            xSql = xSql & "  select * from VM_企業店舗食材 "
            xSql = xSql & "  where 企業CD = " & aplngKigyoCd & " and 店舗CD = " & aplngTenpoCd
            xSql = xSql & " ) as VM_企業店舗食材  "
            xSql = xSql & "  on  M_基本食材選択.企業CD = VM_企業店舗食材.企業CD "
            xSql = xSql & "  and M_基本食材選択.企業食材CD = VM_企業店舗食材.企業食材CD "
            xSql = xSql & "where M_基本食材選択.企業CD = " & aplngKigyoCd
            xSql = xSql & "  and M_基本食材選択.基本食材CD = '" & apstrZairyoData(5, apIdx) & "' "
            xSql = xSql & "  and VM_企業店舗食材.業者食材CD is not null "
            xSql = xSql & "order by M_基本食材選択.優先順位, M_基本食材選択.企業食材CD "
            
            Select Case cfMkArraySearchData(xSql,xTemp,apstrTemp,false)
            Case SQL_NG
                Exit Function
            Case SQL_SUCCESS
                ' 取得した基本食材の情報を設定
                ' 企業食材CD
                apstrZairyoData(0, apIdx) = apstrTemp(0, 0)
                ' 調理倍率
                apstrZairyoData(3, apIdx) = apstrTemp(1, 0)
                ' 業者食材CD
                apstrZairyoData(6, apIdx) = apstrTemp(2, 0)
                ' 仕入先CD
                apstrZairyoData(7, apIdx) = apstrTemp(3, 0)
                ' 廃棄率
                apstrZairyoData(4, apIdx) = apstrTemp(4, 0)
            End Select

            ' 調理単位区分を基本食材を基準に設定
            apstrZairyoData(8, apIdx) = 0
        End If

        ' 調理倍率の累積
        apcurBairitsu = CCur(apcurBairitsu) * CCur(apstrZairyoData(3, apIdx))
        ' 廃棄率を含めた使用率の累積
        apcurSiyouRuiseki = CCur(apcurSiyouRuiseki) * (1 + CCur(apstrZairyoData(4, apIdx)) / 100)

        If apstrZairyoData(1, apIdx) = "0" Then
            ' 食材についての処理
            ReDim Preserve apstrRecBuf(7, aplngZairyouCnt)

            ' 原材料(企業食材)コード
            apstrRecBuf(0, aplngZairyouCnt) = apstrZairyoData(0, apIdx)
            If apcurBairitsu = 0 Then
                ' 使用量
                apstrRecBuf(1, aplngZairyouCnt) = 0
                ' 使用量(廃棄込み)
                apstrRecBuf(2, aplngZairyouCnt) = 0
            Else
                ' 使用量
                apstrRecBuf(1, aplngZairyouCnt) = CCur(apcurSuryo) * CCur(apstrZairyoData(2, apIdx))
                ' 使用量(廃棄込み)
                apstrRecBuf(2, aplngZairyouCnt) = CCur(apcurSuryo) * CCur(apstrZairyoData(2, apIdx)) * CCur(apcurSiyouRuiseki)
            End If
            ' 調理倍率
            apstrRecBuf(3, aplngZairyouCnt) = apcurBairitsu
            ' 基本食材コード
            apstrRecBuf(4, aplngZairyouCnt) = CStr(apstrZairyoData(5, apIdx))
            ' 業者食材コード
            apstrRecBuf(5, aplngZairyouCnt) = CStr(apstrZairyoData(6, apIdx))
            ' 業者コード
            apstrRecBuf(6, aplngZairyouCnt) = CStr(apstrZairyoData(7, apIdx))
            ' 調理単位区分
            apstrRecBuf(7, aplngZairyouCnt) = CStr(apstrZairyoData(8, apIdx))

            ' 原材料件数カウンタをインクリメント
            aplngZairyouCnt = aplngZairyouCnt + 1
        Else
            ' 半製品に対しての処理(企業CD,業態CD,店舗CD,ﾒﾆｭｰCD(半製品の食材CD),数量,半製品区分
            ' ,新旧区分,階層レベル,調理倍率,廃棄込使用率,食材カウンタ,データ受取バッファ
            If cfExpandRecipe(aplngKigyoCd, aplngGyotaiCd, aplngTenpoCd, apstrZairyoData(0, apIdx) _
                    , CCur(apcurSuryo) * CCur(apstrZairyoData(2, apIdx)), 1, aplngOldKbn, aplngLevel _
                    , apcurBairitsu, apcurSiyouRuiseki, aplngZairyouCnt, apstrRecBuf) = False Then
                ' 半製品の場合も展開に失敗しても無視して処理続行
            End If

            ' 1階層上へ戻る
            aplngLevel = aplngLevel - 1
        End If

        apcurBairitsu = 1
        apcurSiyouRuiseki = 1
    Next 
    
    cfExpandRecipe = True
    Exit Function
End Function
%>

<%
Public Function cfGetTenpoRecipeInfo(ByVal aplngKigyoCd, ByVal aplngTenpoCd, ByVal apstrMenuCd _
                            , ByVal aplngMenuKbn, ByVal aplngOldKbn, ByRef apstrZairyoData())
'************************************************************************
'* 関数名     : Function  cfGetTenpoRecipeInfo()
'* 版数       : 001
'* 機能概要   : 引数情報から店舗レシピに該当メニューがあるか調べ、あればそのレシピ情報を取得する
'* 引数       : aplngKigyoCd            企業CD
'*            : aplngTenpoCd            店舗CD
'*            : apstrMenuCd             メニューCD
'*            : aplngMenuKbn            メニュー区分(0:メニュー 1:半製品)
'*            : aplngOldKbn             新旧区分(0:共通 1:旧ﾒﾆｭｰ 2:新ﾒﾆｭｰ)
'*            : apstrZairyoData         材料情報(食材CD,半製品区分,使用数量,調理倍率,廃棄率
'*            :                         ,基本食材CD,業者食材CD,仕入先CD,調理単位区分)
'* 戻り値     : SQL_SUCCESS: 成功　それ以外:失敗など
'* 備考       :
'* 更新履歴　: 2008/02/28 Rev 8.2.28 新規作成 by 大庭
'************************************************************************
    Dim xSql 
    Dim xTemp

    On Error resume next
    cfGetTenpoRecipeInfo = SQL_NG

    If CLng(aplngTenpoCd) <> 0 Then
        ' 店舗レシピから該当メニューの情報を検索
        xSql = "select isnull(M_店舗ﾚｼﾋﾟ.食材CD, '') as 食材CD "
        xSql = xSql & ", isnull(VM_企業店舗食材.半製品区分, 0) as 半製品区分 "
        xSql = xSql & ", isnull(M_店舗ﾚｼﾋﾟ.使用数量, 1) as 使用数量 "
        xSql = xSql & ", isnull(VM_企業店舗食材.調理倍率, 1) as 調理倍率 "
        xSql = xSql & ", isnull(VM_企業店舗食材.廃棄率, 1) as 廃棄率 "
        xSql = xSql & ", isnull(M_店舗ﾚｼﾋﾟ.基本食材CD, '') as 基本食材CD "
        xSql = xSql & ", isnull(VM_企業店舗食材.業者食材CD, '') as 業者食材CD "
        xSql = xSql & ", isnull(VM_企業店舗食材.仕入先CD, 0) as 仕入先CD "
        xSql = xSql & ", 1 as 調理単位区分 "
        xSql = xSql & " from ( "
        xSql = xSql & "   select * from M_店舗ﾚｼﾋﾟ"
        xSql = xSql & "   where 企業CD = " & aplngKigyoCd
        xSql = xSql & "     and 店舗CD = " & aplngTenpoCd
        xSql = xSql & "     and ﾒﾆｭｰCD = '" & apstrMenuCd & "'"
        xSql = xSql & "     and ﾒﾆｭｰ区分 = " & aplngMenuKbn
        xSql = xSql & "     and 新旧区分 = " & aplngOldKbn
        xSql = xSql & " ) as M_店舗ﾚｼﾋﾟ "
        xSql = xSql & " left join ("
        xSql = xSql & "   select * from VM_企業店舗食材 "
        xSql = xSql & "   where 企業CD = " & aplngKigyoCd 
        xSql = xSql & "     and 店舗CD = " & aplngTenpoCd 
        xSql = xSql & " ) as VM_企業店舗食材"
        xSql = xSql & "   on  M_店舗ﾚｼﾋﾟ.食材CD = VM_企業店舗食材.企業食材CD "
        xSql = xSql & "   and M_店舗ﾚｼﾋﾟ.企業CD = VM_企業店舗食材.企業CD "
        xSql = xSql & "   and M_店舗ﾚｼﾋﾟ.店舗CD = VM_企業店舗食材.店舗CD "
        xSql = xSql & " where M_店舗ﾚｼﾋﾟ.企業CD = " & aplngKigyoCd
        xSql = xSql & "   and M_店舗ﾚｼﾋﾟ.店舗CD = " & aplngTenpoCd
        xSql = xSql & "   and M_店舗ﾚｼﾋﾟ.ﾒﾆｭｰCD = '" & apstrMenuCd & "'"
        xSql = xSql & "   and M_店舗ﾚｼﾋﾟ.ﾒﾆｭｰ区分 = " & aplngMenuKbn
        xSql = xSql & "   and M_店舗ﾚｼﾋﾟ.新旧区分 = " & aplngOldKbn
		
		cfGetTenpoRecipeInfo = cfMkArraySearchData(xSql,xTemp,apstrZairyoData,false)
    Else
        cfGetTenpoRecipeInfo = SQL_DATA_NONE
    End If
    
    Exit Function

End Function
%>
<%
Public Function cfGetGyotaiRecipeInfo(ByVal aplngKigyoCd, ByVal aplngGyotaiCd, ByVal apstrMenuCd _
                            , ByVal aplngMenuKbn, ByVal aplngOldKbn, ByVal aplngRecipeKbn, ByRef apstrZairyoData())
'************************************************************************
'* 関数名     : Function  cfGetGyotaiRecipeInfo()
'* 版数       : 001
'* 機能概要   : 引数情報から業態レシピに該当メニューがあるか調べ、あればそのレシピ情報を取得する
'* 引数       : aplngKigyoCd            企業CD
'*            : aplngGyotaiCd           業態CD
'*            : apstrMenuCd             メニューCD
'*            : aplngMenuKbn            メニュー区分(0:メニュー 1:半製品)
'*            : aplngOldKbn             新旧区分(0:共通 1:旧ﾒﾆｭｰ 2:新ﾒﾆｭｰ)
'*            : aplngRecipeKbn          レシピ区分(0:業態専用ﾚｼﾋﾟ 1:業態/店舗共通ﾚｼﾋﾟ 3:企業専用ﾚｼﾋﾟ)
'*            : apstrZairyoData         材料情報(食材CD,半製品区分,使用数量,調理倍率,廃棄率
'*            :                                 ,基本食材CD,業者食材CD,仕入先CD,調理単位区分)
'* 戻り値     : SQL_SUCCESS: 成功　それ以外:失敗など
'* 備考       :
'* 更新履歴　 : 2008/02/28 Rev 8.2.28 新規作成 by 大庭
'************************************************************************
    Dim xSql
    Dim xTemp
    
    On Error resume next
    
    cfGetGyotaiRecipeInfo = SQL_NG

    If CLng(aplngGyotaiCd) = 0 And CLng(aplngRecipeKbn) <> 3 Then
        ' 業態CDの指定がなく、かつ企業専用レシピでもないので処理しない
        cfGetGyotaiRecipeInfo = SQL_DATA_NONE
    Else
        ' 業態レシピから該当メニューの情報を検索
        xSql = "select isnull(M_ﾚｼﾋﾟ.食材CD, '') as 食材CD  "
        xSql = xSql & " , isnull(VM_ﾚｼﾋﾟ用_企業業態食材.半製品区分, 0) as 半製品区分 "
        xSql = xSql & " , isnull(M_ﾚｼﾋﾟ.使用数量, 0) as 使用数量 "
        xSql = xSql & " , isnull(VM_ﾚｼﾋﾟ用_企業業態食材.調理倍率, 1) as 調理倍率 "
        xSql = xSql & " , isnull(VM_ﾚｼﾋﾟ用_企業業態食材.廃棄率, 1) as 廃棄率 "
        xSql = xSql & " , isnull(M_ﾚｼﾋﾟ.基本食材CD, '') as 基本食材CD "
        xSql = xSql & " , isnull(VM_ﾚｼﾋﾟ用_企業業態食材.業者食材CD, '') as 業者食材CD "
        xSql = xSql & " , isnull(VM_ﾚｼﾋﾟ用_企業業態食材.仕入先CD, 0) as 仕入先CD "
        xSql = xSql & " , 1 as 調理単位区分 "
        xSql = xSql & " from ( "
        xSql = xSql & "   select * from M_ﾚｼﾋﾟ"
        xSql = xSql & "   where 企業CD = " & aplngKigyoCd
        xSql = xSql & "     and 業態CD = " & aplngGyotaiCd
        xSql = xSql & "     and ﾒﾆｭｰCD = '" & apstrMenuCd & "'"
        xSql = xSql & "     and ﾒﾆｭｰ区分 = " & aplngMenuKbn
        xSql = xSql & "     and 新旧区分 = " & aplngOldKbn
        xSql = xSql & "     and ﾚｼﾋﾟ区分 = " & aplngRecipeKbn
        xSql = xSql & " ) as M_ﾚｼﾋﾟ"
        xSql = xSql & " left join ( "
        xSql = xSql & "   select * from VM_ﾚｼﾋﾟ用_企業業態食材"
        xSql = xSql & "   where 企業CD = " & aplngKigyoCd
        
        If CLng(aplngRecipeKbn) <> 3 Then
            ' 企業専用ﾚｼﾋﾟでない場合
            xSql = xSql & " and 業態CD = " & aplngGyotaiCd
        End If
        
        xSql = xSql & " ) as VM_ﾚｼﾋﾟ用_企業業態食材 "
        xSql = xSql & "   on  M_ﾚｼﾋﾟ.企業CD = VM_ﾚｼﾋﾟ用_企業業態食材.企業CD "
        xSql = xSql & "   and M_ﾚｼﾋﾟ.食材CD = VM_ﾚｼﾋﾟ用_企業業態食材.企業食材CD "
        If CLng(aplngRecipeKbn) <> 3 Then
            ' 企業専用ﾚｼﾋﾟでない場合
            xSql = xSql & " and M_ﾚｼﾋﾟ.業態CD = VM_ﾚｼﾋﾟ用_企業業態食材.業態CD "
        End If
        xSql = xSql & " where M_ﾚｼﾋﾟ.企業CD = " & aplngKigyoCd
        xSql = xSql & "   and M_ﾚｼﾋﾟ.業態CD = " & aplngGyotaiCd
        xSql = xSql & "   and M_ﾚｼﾋﾟ.ﾒﾆｭｰCD = '" & apstrMenuCd & "'"
        xSql = xSql & "   and M_ﾚｼﾋﾟ.ﾒﾆｭｰ区分 = " & aplngMenuKbn
        xSql = xSql & "   and M_ﾚｼﾋﾟ.新旧区分 = " & aplngOldKbn
        xSql = xSql & "   and M_ﾚｼﾋﾟ.ﾚｼﾋﾟ区分 = " & aplngRecipeKbn
        
        cfGetGyotaiRecipeInfo = cfMkArraySearchData(xSql,xTemp,apstrZairyoData,false)
    End If
    Exit Function

End Function
%>

<%
function cfSrchWriteLog(apbolDbCon,pWkTime)
'*************************************************************************************
'*  関数名　　: function cfSrchWriteLog() 
'*  版数　　　: 001
'*  機能概要　: 操作監視履歴作成処理
'*  引数　　　: apbolDbCon	True=データベース接続解除あり, False=なし(IN)
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　: 
'*  更新履歴　: 2004/02/13 Ver 001 版数を001とする  by toho大森
'*  更新履歴　: 2004/10/13 Ver 002 エラー時にエラーコードを初期化  by 山村
'*************************************************************************************
    
    cfSrchWriteLog = False      '関数の戻り値

	on error resume next

	'データベース接続
	if apbolDbCon = True then call cfConnectDatabase

    '検索ボタン押下履歴データ作成
    xStr = "INSERT INTO WZ_操作監視履歴 "
	xStr = xStr & "(SESSIONID,作成日時,企業CD,店舗CD,ProgramId,ﾕｰｻﾞID) "
	xStr = xStr & " VALUES ("
    xStr = xStr & "'" & SESSION.SessionID   & "', "
 '   xStr = xStr & "'" & Format(NOW,"yyyy/mm/dd") &" "& Format(NOW,"hh:nn:ss") & "', "
    xStr = xStr & "'" & pWkTime & "', "
    xStr = xStr & ""  & Session("wk_ComCD") & ", "
    xStr = xStr & ""  & Session("wk_BrcCD") & ", "
    xStr = xStr & "'" & SESSION("PROCID")   & "', "
    xStr = xStr & "'" & Session("LogonID")  & "') "

	call cfExecSql(xStr)

	'データベース接続解除
	if apbolDbCon = True then call cfCloseDatabase
	
	if err<>0 then
		On error goto 0
	end if

    cfSrchWriteLog = True                 '関数の戻り値

End function
%>

<%
function cfSrchWriteEndLog(apbolDbCon,pWkTime)
'*************************************************************************************
'*  関数名　　: function cfSrchWriteLog() 
'*  版数　　　: 001
'*  機能概要　: 操作監視履歴作成処理
'*  引数　　　: apbolDbCon	True=データベース接続解除あり, False=なし(IN)
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　: 
'*  更新履歴　: 2004/03/10 Ver 001 版数を001とする  by 山村
'*  更新履歴　: 2004/10/13 Ver 002 エラー時にエラーコードを初期化  by 山村
'*************************************************************************************
Dim xTime
    
    xTime = Format(NOW,"yyyy/mm/dd") &" "& Format(NOW,"hh:nn:ss")
    
    cfSrchWriteEndLog = False      '関数の戻り値

	on error resume next

	'データベース接続
	if apbolDbCon = True then call cfConnectDatabase

    '検索ボタン押下履歴データ作成
    xStr = "UPDATE WZ_操作監視履歴 SET"
	xStr = xStr & " 検索完了='" & xTime & "'"
	xStr = xStr & ",経過時間=" & datediff("s",pWkTime,xTime)
    xStr = xStr & " WHERE SESSIONID='" & SESSION.SessionID   & "' "
    xStr = xStr & " AND 作成日時='" & pWkTime & "'"

	call cfExecSql(xStr)

	'データベース接続解除
	if apbolDbCon = True then call cfCloseDatabase
	
	if err<>0 then
		On error goto 0
	end if

    cfSrchWriteEndLog = True                 '関数の戻り値

End function
%>

<%
Sub csInsLog(apSyoriKbn,Byval apstrSQL,aplngRecCnt,apstrStatus,apstrMSG,apbolDbCon)
'*******************************************************************************************************************
'*  関数名　　: function csInsLog()
'*  版数　　　: 001
'*  機能概要　: ログを書き込む
'*  引数　　　: apSyoriKbn	処理区分(IN)  0=参照,1=登録・更新・削除
'*  　　　　　: apstrSQL	実行SQL文(IN)
'*      　　　: aplngRecCnt	実行レコード数(IN)
'*      　　　: apstrStatus	実行結果(ERR.NUMBER)
'*      　　　: apstrMSG	実行結果(ERR.DESCRIPTION)
'*      　　　: apbolDbCon	True=データベース接続解除あり, False=なし(IN)
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2001/03/15 Ver 001 版数を001とする  by 山口
'*		     : 2001/04/03 Ver 002 SQL2000BYTEで切り捨て by 山村
'*******************************************************************************************************************
	DIM apstrMakeSQL
	Dim logConnect		'Connectionオブジェクト
	Dim logRs			'RecordSetオブジェクト	

	on error resume next
	
	'追加　2000BYTEで切り捨て 2001/04/03 by yamamura
	apstrSQL = leftb(apstrSQL,2000)
	
	'DB接続
	select case Session("DB_TYPE")
	case "SQLserver"
	'SQLServer用
		Set logConnect = CreateObject("ADODB.Connection")

		logConnect.Provider = "SQLOLEDB"
		logConnect.ConnectionString = Session("DB_CONNECTSTRING_MSSQL")
		logConnect.Open

		Set logRs=server.CreateObject ("ADODB.Recordset")
	end select
	
	apstrMSG = replace(apstrMSG,"'",chr(34))
	apstrSQL = replace(apstrSQL,"'",chr(34))
	
	apstrMakeSQL = "Insert into L_ﾛｸﾞ(ﾕｰｻﾞID,処理ID,処理区分,処理ｽﾃｰﾀｽ,処理MSG,処理SQL,処理件数,処理日時) "
	apstrMakeSQL = apstrMakeSQL & "values ('" _
							& Session("LogonID") & "', '"  _
							& SESSION("PROCID") & "'," _
							& apSyoriKbn & "," _ 							
							& apstrStatus & ",'" _ 
							& apstrMSG & "','" _
							& apstrSQL & "'," _
							& aplngRecCnt & ",'" _
							& cfSetDatetime() & "')"
	
	logConnect.execute(apstrMakeSQL)
	

	'DB接続解除
	Set logRs = Nothing
	logConnect.Close
	Set logConnect = Nothing

End Sub 
%>

<%
Sub	csDownLoad(apstrHeadder(),apstrData(),apstrFileNm,apFlg,apFlg2)
'************************************************************************
'*  関数名　　	: csDownLoad 
'*  版数　　　	: 001
'*  機能概要　	: ﾃﾞｰﾀﾀﾞｳﾝﾛｰﾄﾞ(csv)
'*  引数　　　	: apstrHeadder:ヘッダ情報(二次元配列)1行目_ﾍｯﾀﾞｰ名称,2行目_数値文字ﾌﾗｸﾞ(1:数値)
'*				: apstrData:ﾀﾞｳﾝﾛｰﾄﾞﾃﾞｰﾀ(二次元配列), apFlg:文字列判定(true:有 false:無)
'*				: apstrFileNm:ﾀﾞｳﾝﾛｰﾄﾞFile名
'*              : apFlg2:最終レコード(e)ﾀﾞｳﾝﾛｰﾄﾞの有無
'*  戻り値　　	: 無し
'*  備考　　　	:
'*  更新履歴　	: 2001/05/14 Ver 001 版数を001とする  by 山村
'*  更新履歴　	: 2001/11/02 Ver 002 スピードアップ対応  by 山村
'*  更新履歴　	: 2001/11/08 Ver 003 ","対応 by 山村
'*  更新履歴　	: 2001/11/12 Ver 004 バグ修正 by 山村
'************************************************************************
Dim apstrCsv    
Dim apintIdx_c
Dim apintIdx_r

    'ﾀﾞｳﾝﾛｰﾄﾞ
    Response.Expires = 0
    Response.Buffer = true
    Response.Clear
 
	Response.AddHeader "Content-Disposition","filename=" & apstrFileNm & ".csv"
	Response.AddHeader "Content-Type", "text/csv; charset=iso-8859-1"
	Response.ContentType = "application/x-download"
	
	'ﾃﾞｰﾀｸﾘｱ
	apstrCsv = ""
	'ﾍｯﾀﾞｰｾｯﾄ
	for apintIdx_c = 0 to ubound(apstrHeadder,2)
		apstrCsv = apstrCsv & """" & apstrHeadder(0,apintIdx_c) & ""","
    next
    if (apFlg2) then
		apstrCsv = apstrCsv & """最終行ﾌﾗｸﾞ"","
	end if
    apstrCsv = apstrCsv & VbNewLine
	
	'ｶｳﾝﾀ初期化
	apintIdx_r = 0
    Do until apintIdx_r > ubound(apstrData,2)
		for apintIdx_c = 0 to ubound(apstrHeadder,2)
			'数値判断
			if cint(apstrHeadder(1,apintIdx_c))=0 then
				'文字列
				if right(apstrHeadder(0,apintIdx_c),4)="食材CD" and not(apstrData(apintIdx_c,apintIdx_r)="" or isnull(apstrData(apintIdx_c,apintIdx_r))) then
				'食材CD
					apstrCsv = apstrCsv & """[" & apstrData(apintIdx_c,apintIdx_r) & "]"","
				else
				'その他				 
					apstrCsv = apstrCsv & """" & apstrData(apintIdx_c,apintIdx_r) & ""","
				end if
			else
				'数値
'				apstrCsv = apstrCsv & apstrHeadder(1,apintIdx_c) & ","
				apstrCsv = apstrCsv & apstrData(apintIdx_c,apintIdx_r) & ","
			end if
        next
		if (apFlg2) then
			apstrCsv = apstrCsv & """e"","
		end if
        apstrCsv = apstrCsv & VbNewLine
        apintIdx_r = apintIdx_r + 1
	    Response.Write apstrCsv
	    Response.flush
		apstrCsv=""
    loop
    
'    Response.Write apstrCsv
    Response.End

end sub
%>

<%
function cfDownLoadSQL(apstrTblNm,apsteSelLine,apstrKeyNm,apstrWhere)
'************************************************************************
'*  関数名　　	: cfDownLoadSQL 
'*  版数　　　	: 001
'*  機能概要　	: ﾃﾞｰﾀﾀﾞｳﾝﾛｰﾄﾞ用SQL文作成(csv)
'*  引数　　　	: apstrTblNm:ﾃｰﾌﾞﾙ名称,apsteSelLine:選択項目(カンマ編集)
'*				: apstrKeyNm:Keyﾁｪｯｸ(企業CD) ,apstrWhere:where文
'*  戻り値　　	: SQL_DATA_NONE,SQL_DATA_DEL, ﾃﾞｰﾀ無し,SQL_NG 異常終了,SQL_SUCCESS 成功
'*      　　　	: 
'*  備考　　　	:
'*  更新履歴　	: 2001/05/21 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apstrResultFlg
Dim aglngCnt
Dim agstrField()
Dim	apintIdx		'ｶｳﾝﾀ
Dim aglngDataCnt
Dim agstrTblData()
Dim apstrGroup
Dim apselKeyNm

	'ﾌｨｰﾙﾄﾞ名取得
	xStr = "SELECT dbo.syscolumns.name,CASE WHEN dbo.syscolumns.xtype=167 THEN 0 ELSE 1 END " & _
		   "FROM dbo.sysobjects LEFT JOIN dbo.syscolumns ON " & _
		   "dbo.sysobjects.id=dbo.syscolumns.id " & _
		   "WHERE dbo.sysobjects.name= '" & apstrTblNm & "' " & _
		   "AND dbo.syscolumns.colorder IN (" & apsteSelLine & ") " & _
		   "ORDER BY dbo.syscolumns.colorder"

	'検索データの取得
	apstrResultFlg = cfMkArraySearchData(xStr,aglngCnt,agstrField,true)
	
	if apstrResultFlg <> SQL_SUCCESS then
		cfDownLoadSQL = apstrResultFlg		
		exit function
	end if

	'SQL文作成
	xStr = "SELECT "
	apstrGroup = "GROUP BY "
	apintIdx = 0
	Do until apintIdx > aglngCnt - 1
		if xStr <> "SELECT " then
			xStr = xStr & ","
			apstrGroup= apstrGroup & ","
		end if
		
		xStr = xStr & agstrField(0,apintIdx)
		apstrGroup = apstrGroup & agstrField(0,apintIdx)
		apintIdx = apintIdx + 1
	loop
	
	
	if isnull(apstrKeyNm) then
		xStr = xStr & " FROM " & apstrTblNm
	else
		xStr = xStr & " FROM " & apstrTblNm & " WHERE " & apstrKeyNm & " = " & clng(Session("WK_ComCD"))
	end if
	
	if not(isnull(apstrWhere)) then
		xStr = xStr & " " & apstrWhere & " " & apstrGroup
	else
		xStr = xStr & " " & apstrGroup
	end if
	
	
	'検索データの取得
	apstrResultFlg = cfMkArraySearchData(xStr,aglngDataCnt,agstrTblData,true)

	if apstrResultFlg <> SQL_SUCCESS then
		cfDownLoadSQL = apstrResultFlg		
		exit function
	end if

	'ダウンロード
	call csDownLoad(agstrField,agstrTblData,apstrTblNm,false,false)
			
end function
%>

<%
function cfDownLoadSQL2(apstrTblNm,apsteSelLine,apstrKeyNm,apstrWhere,apstrDownNm,apFlg)
'************************************************************************
'*  関数名　　	: cfDownLoadSQL 
'*  版数　　　	: 001
'*  機能概要　	: ﾃﾞｰﾀﾀﾞｳﾝﾛｰﾄﾞ用SQL文作成(csv)
'*  引数　　　	: apstrTblNm:ﾃｰﾌﾞﾙ名称,apsteSelLine:選択項目(カンマ編集)
'*				: apstrKeyNm:Keyﾁｪｯｸ(企業CD) apstrWhere:where条件
'*				: apstrDownNm:ﾀﾞｳﾝﾛｰﾄﾞFile名
'*				: apFlg: true:最終行ﾌﾗｸﾞﾀﾞｳﾝﾛｰﾄﾞ false:最終行ﾌﾗｸﾞ無(項目名のみ)
'*  戻り値　　	: SQL_DATA_NONE,SQL_DATA_DEL, ﾃﾞｰﾀ無し,SQL_NG 異常終了,SQL_SUCCESS 成功
'*      　　　	: 
'*  備考　　　	: cfDownLoadSQLのダウンロードファイル名称指定版
'*  更新履歴　	: 2001/11/30 Ver 001 版数を001とする  by 山村
'*  更新履歴　	: 2001/12/14 Ver 002 版数を002とする,戻り値部分修正  by 宮城
'************************************************************************
Dim apstrResultFlg
Dim aglngCnt
Dim agstrField()
Dim	apintIdx		'ｶｳﾝﾀ
Dim aglngDataCnt
Dim agstrTblData()
Dim apstrGroup
Dim apselKeyNm

	'ﾌｨｰﾙﾄﾞ名取得
	xStr = "SELECT dbo.syscolumns.name,CASE WHEN dbo.syscolumns.xtype=167 THEN 0 ELSE 1 END " & _
		   "FROM dbo.sysobjects LEFT JOIN dbo.syscolumns ON " & _
		   "dbo.sysobjects.id=dbo.syscolumns.id " & _
		   "WHERE dbo.sysobjects.name= '" & apstrTblNm & "' " & _
		   "AND dbo.syscolumns.colorder IN (" & apsteSelLine & ") " & _
		   "ORDER BY dbo.syscolumns.colorder"

	'検索データの取得
	apstrResultFlg = cfMkArraySearchData(xStr,aglngCnt,agstrField,true)
	if apstrResultFlg <> SQL_SUCCESS then
		cfDownLoadSQL2 = apstrResultFlg		'2を追加 miyagi
		exit function
	end if

	'SQL文作成
	xStr = "SELECT "
	apstrGroup = "GROUP BY "
	apintIdx = 0
	Do until apintIdx > aglngCnt - 1
		if xStr <> "SELECT " then
			xStr = xStr & ","
			apstrGroup= apstrGroup & ","
		end if
		
		xStr = xStr & agstrField(0,apintIdx)
		apstrGroup = apstrGroup & agstrField(0,apintIdx)
		apintIdx = apintIdx + 1
	loop
	
	
	if isnull(apstrKeyNm) then
		xStr = xStr & " FROM " & apstrTblNm
	else
		xStr = xStr & " FROM " & apstrTblNm & " WHERE " & apstrKeyNm & " = " & clng(Session("WK_ComCD"))
	end if
	
	if not(isnull(apstrWhere)) then
		xStr = xStr & " " & apstrWhere & " " & apstrGroup
	else
		xStr = xStr & " " & apstrGroup
	end if
	
	'検索データの取得
	apstrResultFlg = cfMkArraySearchData(xStr,aglngDataCnt,agstrTblData,true)

	if apstrResultFlg <> SQL_SUCCESS then
		cfDownLoadSQL2 = apstrResultFlg		
		exit function
	end if

	'ダウンロード
	call csDownLoad(agstrField,agstrTblData,apstrDownNm,false,apFlg)
			
end function
%>

<%
'***********************************************
'  サブルーチンの開始
'　アクティブレポート関連
'***********************************************

'***********************************************
' 最後尾のドキュメントタグをHTMLに送ります。
'***********************************************
Sub SendHTMLFooter()

	Response.Write "</BODY></HTML>"

End Sub

'***********************************************
'HEADとHTMLタグをブラウザに送ります。
'***********************************************
Sub SendHTMLHeader()

	If False  = bHeaderAdded Then
		Response.Write "<HTML><HEAD><TITLE>ActiveReports - ASP Sample</TITLE></HEAD><BODY BGCOLOR=""WHITE"">"
		bHeaderAdded = True
	End If
	End Sub

	'rptServer.RunReport() の実行に失敗した場合にエラーメッセージをブラウザに送ります。
	Sub SendRunReportError()
	Call SendHTMLHeader()
	Dim s
	s = "<P>エラー: ReportServer() の実行に失敗しました。 レポートを作成できません。<BR>"
	s = s + "詳細は、サーバーのアプリケーションイベントログを確認してください。"

	Response.Write s
	
	call csInsErrRepLog(err.Description,err.number)
	call csInsErrLog(1,err.Description)
	
End Sub

'***********************************************
'フッタとASPの終端をHTMLに送ります。
'***********************************************
Sub CloseAndCleanup()

	'ヘッダが送られていたら、フッタも送ります。
	If bHeaderAdded Then
		SendHTMLFooter
	End If
	Call Response.End()

End Sub

'***********************************************
' ActiveX Viewer コントロール用のコードをHTMLに送ります。
'***********************************************
Sub SendActiveXHTML(apSubwin,apProc)
	Dim s

'	Response.Write "<DIV id=RPT_STATUS ><table border=1 width=450 ><tr><td align=center  width=300>帳票イメージ作成中</td><td  width=150>" & now & "</td></tr></table></div>"
'	Response.Flush 

    call csClrRPTSTATUS()
	
	if apProc <> "" then
		call csSetCookie	'クッキー作成関数の呼び出し
		call csGetCookie	'クッキー取得関数の呼び出し
		call csMakeConfigActiveX(apProc)	'帳票設定画面の作成
	end if

'	Call SendHTMLHeader()
	
'	s = s + "<body onload=""if(step.length==2){step[0].innerText=''}"">"
'	s = s + "<div color=red id='step'></div>"	'ダミーＩＤ

'	s = s + "<body onload=setTimeout('csClrRPTSTATUS()',3000)>"
	s = s + "<body>"

	if apSubwin then
		s = s + "<input type=button value='閉じる' style='WIDTH: 90px' onclick='parent.close()' id=button1 name=button1>"
	end if
	if apProc <> "" then
	'DL対応 2003/10/21 yamamura --S
		s = s + "<div id=ss align=right>"
		s = s + "<iframe name='ifraDL' src='../../common/repdl.asp?hidPhase=99&fname=" + fname + "&repSysDate=" + format(now,"yyyymmdd") + format(now,"hhnnss") + "' width=370px height=20px frameborder=0 marginheight=0 scrolling=no allowtransparency=true></iframe>&nbsp;&nbsp;"
	'DL対応 2003/10/21 yamamura --e
		s = s + "<span id=divconf align=right>"
		s = s + "<a href='javascript:makeConfig();initSyori();'>設　定</a></span></div>"
	end if
	s = s + "<OBJECT ID='arv' WIDTH=100% HEIGHT=95%"
	s = s + " CLASSID='CLSID:8569D715-FF88-44BA-8D1D-AD3E59543DDE'"
	s = s + " codebase='../../ardll/arview2.cab#VERSION=2,0,0,1169'"
	s = s + " STANDBY='ActiveReports Viewerコントロールのロード中...'>"
	s = s + " <PARAM NAME='_ExtentX' VALUE='17674'>"
	s = s + " <PARAM NAME='_ExtentY' VALUE='10478'>"
	s = s + "</OBJECT>"
	s = s + "</DIV>"
	s = s + "<P>" + Chr(13) & Chr(10)

	s = s + "<SCRIPT LANGUAGE='VBScript'>" + Chr(13) & Chr(10)
	s = s + "<!--" + Chr(13) & Chr(10)
	s = s + "Sub window_onLoad()" + Chr(13) & Chr(10)
'	s = s + "arv.DataPath = """ + "../../rdf/" + fname + Chr(34) + Chr(13) & Chr(10)
	s = s + "arv.Printer.RenderMode = 1" + Chr(13) & Chr(10)
	s = s + "arv.DataPath = """ + "/temprdf/" + fname + Chr(34) + Chr(13) & Chr(10)
	s = s + "End Sub" + Chr(13) & Chr(10)
	s = s + "</SCRIPT>" + Chr(13) & Chr(10) + Chr(13) & Chr(10)

	Call Response.Write(s)


End Sub
%>

<%
'***********************************************
' ActiveX Viewer コントロール用のコードをHTMLに送ります。(共通ASP使用版)
'***********************************************
Sub SendActiveXHTML2(apSubwin,apProc)
	Dim s

	if apProc <> "" then
		call csMakeConfigActiveXNew(apSubwin,apProc)	'帳票設定画面の作成
	end if
	s = s + "<body>"

	if apSubwin then
		s = s + "<input type=button value='閉じる' style='WIDTH: 90px' onclick='parent.close()'>"
	end if
	if apProc <> "" then
		s = s + "<div id=ss align=right>"
		s = s + "<iframe name='ifraDL' src='../../common/repdl.asp?hidPhase=99&fname=" + fname + "&repSysDate=" + format(now,"yyyymmdd") + format(now,"hhnnss") + "' width=370px height=20px frameborder=0 marginheight=0 scrolling=no allowtransparency=true></iframe>&nbsp;&nbsp;"
		s = s + "<span id=divconf align=right>"
		s = s + "<a href='javascript:makeConfig();initSyori();'>設　定</a></span></div>"
	end if
	s = s + "<OBJECT ID='arv' WIDTH=100% HEIGHT=95%"
	s = s + " CLASSID='CLSID:8569D715-FF88-44BA-8D1D-AD3E59543DDE'"
	s = s + " codebase='../../ardll/arview2.cab#VERSION=2,0,0,1169'"
	s = s + " STANDBY='ActiveReports Viewerコントロールのロード中...'>"
	s = s + " <PARAM NAME='_ExtentX' VALUE='17674'>"
	s = s + " <PARAM NAME='_ExtentY' VALUE='10478'>"
	s = s + "</OBJECT>"
	s = s + "</DIV>"
	s = s + "<P>" + Chr(13) & Chr(10)

	s = s + "<SCRIPT LANGUAGE='VBScript'>" + Chr(13) & Chr(10)
	s = s + "<!--" + Chr(13) & Chr(10)
	s = s + "Sub window_onLoad()" + Chr(13) & Chr(10)
	s = s + "arv.Printer.RenderMode = 1" + Chr(13) & Chr(10)
	s = s + "arv.DataPath = """ + "/temprdf/" + fname + Chr(34) + Chr(13) & Chr(10)
	s = s + "End Sub" + Chr(13) & Chr(10)
	s = s + "-->" + Chr(13) & Chr(10)
	s = s + "</SCRIPT>" + Chr(13) & Chr(10) + Chr(13) & Chr(10)

	Call Response.Write(s)

End Sub
%>

<%
Sub csGetGetudoDate(xDate,xShime,xFlg,xStartDay,xEndDay)
'************************************************************************
'*  関数名　　: Sub csGetGetudoDate()
'*  版数　　　: 001
'*  機能概要　: 月度開始日、終了日を返す
'*  引数　　　: xDate:入力月度, xShime:締日, xFlg:月度ﾌﾗｸﾞ
'*  戻り値　　: xStartDay:月度開始日, xEndDay:月度終了日
'*  備考　　　:
'*  更新履歴　: 2001/08/07 Ver 001 版数を001とする  by 山村
'************************************************************************

    If CInt(xShime) = 99 Then
        xStartDay = Datepart("yyyy",xDate) & "/" & right("0" & Datepart("m",xDate),2) & "/01"
        xEndDay = Datepart("yyyy",DateAdd("m", 1, xDate)) & "/" & right("0" & Datepart("m",DateAdd("m", 1, xDate)),2) & "/01"
        xEndDay = Datepart("yyyy",DateAdd("d", -1, xEndDay)) & "/" & _
				  right("0" & Datepart("m",DateAdd("d", -1, xEndDay)),2) & "/" & _
				  right("0" & Datepart("d",DateAdd("d", -1, xEndDay)),2)
    Else
		if cint(xFlg)=0 then
			xStartDay = DateAdd("d", 1, Datepart("yyyy",xDate) & "/" & _
					    right("0" & Datepart("m",xDate),2) & "/" & right("0" & xShime,2))
			xStartDay = Datepart("yyyy",xStartDay) & "/" & right("0" & Datepart("m",xStartDay),2) & "/" & right("0" & Datepart("d",xStartDay),2)
			xEndDay = Datepart("yyyy",DateAdd("m",1,xDate)) & "/" & right("0" & Datepart("m",DateAdd("m",1,xDate)),2) & "/" & right("0" & xShime,2)
		else
			xStartDay = DateAdd("d", 1, Datepart("yyyy",DateAdd("m", -1, xDate)) & "/" & _
					    right("0" & Datepart("m",DateAdd("m", -1, xDate)),2) & "/" & right("0" & xShime,2))
			xStartDay = Datepart("yyyy",xStartDay) & "/" & right("0" & Datepart("m",xStartDay),2) & "/" & right("0" & Datepart("d",xStartDay),2)
			xEndDay = Datepart("yyyy",xDate) & "/" & right("0" & Datepart("m",xDate),2) & "/" & right("0" & xShime,2)
		end if
    End If
        
End Sub
%>

<%
Sub csGetGetudo(xDate,xShime,xFlg,xMonth)
'************************************************************************
'*  関数名　　: Sub csGetGetudo()
'*  版数　　　: 001
'*  機能概要　: 月度を返す
'*  引数　　　: xDate:入力日付, xShime:締日, xFlg:月度ﾌﾗｸﾞ
'*  戻り値　　: xMonth:月度
'*  備考　　　:
'*  更新履歴　: 2001/08/07 Ver 001 版数を001とする  by 山村
'************************************************************************

	if cint(xFlg)=1 then
		if cint(Datepart("d",xDate)) <= cint(xShime) then
			xMonth = Datepart("yyyy",xDate) & "/" & right("0" & Datepart("m",xDate),2)
		else
			xMonth = Datepart("yyyy",Dateadd("m",1,xDate)) & "/" & right("0" & Datepart("m",Dateadd("m",1,xDate)),2)
		end if
	else
		if cint(Datepart("d",xDate)) > cint(xShime) or cint(xShime)=99 then
			xMonth = Datepart("yyyy",xDate) & "/" & right("0" & Datepart("m",xDate),2)
		else
			xMonth = Datepart("yyyy",Dateadd("m",-1,xDate)) & "/" & right("0" & Datepart("m",Dateadd("m",-1,xDate)),2)
		end if
	end if
        
End Sub
%>

<%
function cfGetTaisyoNendo(apstrTaishoYM,apstrKessanM,apstrKessanD,apintNendoFlg,apintGetudoFlg)
'************************************************************************
'*  関数名　　: Sub cfGetTaisyoNendo() 
'*  版数　　　: 001
'*  機能概要　: 対象年月の年度を取得
'*  引数　　　: apstrTaishoYM：対象年月度(yyyy/mm)
'*  　　　　　: apstrKessanM：決算月(mm),apstrKessanD：決算月(dd)
'*  　　　　　: apstrNendoFlg：年度ﾌﾗｸﾞ,apintGetudoFlg：月度ﾌﾗｸﾞ
'*  戻り値　　: cfGetTaisyoNendo：年度(yyyy)
'*  備考　　　:
'*  更新履歴　: 2002/03/27 Ver 001 版数を001とする  by 林田
'************************************************************************

	Dim apintKessanGetsudo 
	Dim apintNendo     '年度

	if apstrKessanD = "99" then
	'決算日が月末
	    apintKessanGetsudo = apstrKessanM
	else
	'それ以外
	    if apintGetudoFlg = "0" then
	    '月度=開始月
	        if apintKessanGetsudo = "1" then
	            apintKessanGetsudo = "12"
	        else
	            apintKessanGetsudo = cint(apstrKessanM) - 1
			end if
	    else
	    '月度=終了月
	        apintKessanGetsudo = apstrKessanM
		end if
	end if

	if apstrKessanM = "12" then
		cfGetTaisyoNendo = DatePart("yyyy",apstrTaishoYM & "/01")
	else
		if cint(DatePart("m",apstrTaishoYM & "/01")) > cint(apintKessanGetsudo) then
			cfGetTaisyoNendo = DatePart("yyyy",Dateadd("yyyy",apintNendoFlg,apstrTaishoYM & "/01"))
		else
			cfGetTaisyoNendo = DatePart("yyyy",Dateadd("yyyy",-1,Dateadd("yyyy",apintNendoFlg,apstrTaishoYM & "/01")))
		end if
	end if

end function
%>

<%
function cfGetNendo(apstrTaishoYM,apstrKessanM,apintNendoFlg)
'************************************************************************
'*  関数名　　: function cfGetNendo(apstrTaishoYM,apstrKessanM,apstrNendoFlg)
'*  版数　　　: 001
'*  機能概要　: 年度を取得する
'*  引数　　　: apstrTaishoM：対象年月度(yyyy/mm)、apstrKessanM：決算月(mm)、apstrNendoFlg：年度ﾌﾗｸﾞ
'*  戻り値　　: 年度(yyyy)
'*  備考　　　:
'*  更新履歴　: 2001/08/22 Ver 001 版数を001とする  by 大谷
'************************************************************************
	if (apstrKessanM = "12") then
		cfGetNendo = Datepart("yyyy",apstrTaishoYM & "/01")

	else
		if (Datepart("m",apstrTaishoYM) > cint(apstrKessanM)) then
			cfGetNendo = Datepart("yyyy",Dateadd("yyyy",apintNendoFlg,apstrTaishoYM & "/01"))
		else
			cfGetNendo = Datepart("yyyy",Dateadd("yyyy",-1,Dateadd("yyyy",apintNendoFlg,apstrTaishoYM & "/01")))
		end if
	end if
	
	
end function
%>

<%
sub csChangeNendo(apstrNendo,apstrKessanM,apstrKessanD,apintNendoFlg,apintGetudoFlg,apstrDateF,apstrDateT)
'************************************************************************
'*  関数名　　: sub csChangeNendo(apstrNendo,apstrKessanM,apstrKessanD,apintNendoFlg,apintGetudoFlg,apstrDateF,apstrDateT)
'*  版数　　　: 001
'*  機能概要　: 開始日付と終了日付を取得
'*  引数　　　: apstrNendo:年度(yyyy),apstrKessanM:決算月(mm), apstrKessanD:決算日(dd),
'*		　　　: apintNendoFlg:年度ﾌﾗｸﾞ, apintGetudoFlg:月度ﾌﾗｸﾞ 
'*  戻り値　　: apstrDateF:開始日付(yyyy/mm/dd), apstrDateT:終了日付(yyyy/mm/dd)
'*  備考　　　:
'*  更新履歴　: 2001/08/26 Ver 001 版数を001とする  by 大谷
'*  更新履歴　: 2003/05/28 Ver 001 バグ修正  by 山村
'*  更新履歴　: 2007/03/15 Ver 002 バグ修正  by 飯塚
'************************************************************************
Dim apstrY
Dim apstrM
Dim apstrD

	'開始日 2001/10/31 Otani
	if (apstrKessanM = "12") and (apstrKessanD = "99") then
		apstrY = apstrNendo
	else
		apstrY = cint(apstrNendo) - cint(apintNendoFlg)
	end if
		
	if (apstrKessanD = "99") then
		apstrM = right("00" & Datepart("m",Dateadd("m",1,apstrY & "/" & apstrKessanM & "/01")),2)
		apstrD = "01"
	else
'		apstrM = right("00" & Datepart("m",Dateadd("d",1,Dateadd("m",-cint(apintGetudoFlg),apstrY & "/" & apstrKessanM & "/01"))),2)
		apstrM = right("00" & Datepart("m",Dateadd("m",1,Dateadd("m",-cint(apintGetudoFlg),apstrY & "/" & apstrKessanM & "/01"))),2)
		apstrD = right("00" & Datepart("d",Dateadd("d",1,apstrY & "/" & apstrM & "/" & apstrKessanD)),2)
	end if
	
	apstrDateF = apstrY & "/" & apstrM & "/" & apstrD
	
	'終了日
	apstrY = Datepart("yyyy",Dateadd("d",-1,Dateadd("yyyy",1,apstrDateF)))
	apstrM = right("00" & Datepart("m",Dateadd("d",-1,Dateadd("yyyy",1,apstrDateF))),2)
	apstrD = right("00" & Datepart("d",Dateadd("d",-1,Dateadd("yyyy",1,apstrDateF))),2)
	
	apstrDateT = apstrY & "/" & apstrM & "/" & apstrD
	
end sub
%>
<%
sub csChangeGetudo(apstrGetudo,apstrKessanM,apstrKessanD,apintNendoFlg,apintGetudoFlg,apstrDateF,apstrDateT)
'************************************************************************
'*  関数名　　: sub csChangeGetudo(apstrGetudo,apstrKessanM,apstrKessanD,apintNendoFlg,apintGetudoFlg,apstrDateF,apstrDateT)
'*  版数　　　: 001
'*  機能概要　: 開始日付と終了日付を取得
'*  引数　　　: apstrGetudo:月度(yyyy/mm),apstrKessanM:決算月(mm), apstrKessanD:決算日(dd),
'*		　　　: apintNendoFlg:年度ﾌﾗｸﾞ, apintGetudoFlg:月度ﾌﾗｸﾞ 
'*  戻り値　　: apstrDateF:開始日付(yyyy/mm/dd), apstrDateT:終了日付(yyyy/mm/dd)
'*  備考　　　:
'*  更新履歴　: 2001/08/26 Ver 001 版数を001とする  by 大谷
'*  更新履歴　: 2003/05/28 Ver 002 バグ修正  by 山村
'*  更新履歴　: 2006/12/12 Ver 003 バグ修正  by 山村
'*  更新履歴　: 2006/12/28 Ver 004 csGetGetudoDateで取得するよう修正  by 山村
'************************************************************************
'Dim apstrY
'Dim apstrM
'Dim apstrD

	call csGetGetudoDate(apstrGetudo,apstrKessanD,apintGetudoFlg,apstrDateF,apstrDateT)
	'開始日
	'2001/10/31 Otani
	'年
'	if (apstrKessanM = "12") then
'		if (apstrKessanD = "99") then
'			apstrY = left(apstrGetudo,4)
'		else
'			apstrY = Datepart("yyyy",Dateadd("yyyy",-cint(apintNendoFlg),Dateadd("yyyy",apintGetudoFlg,apstrGetudo & "/01")))		
'		end if
'	else
'		if (right(apstrGetudo,2) <= apstrKessanM) then
'			apstrY = cint(left(apstrGetudo,4)) - cint(apintNendoFlg) + 1
'		else
'			apstrY = cint(left(apstrGetudo,4)) - cint(apintNendoFlg)
'		end if
'	end if	

'	if (apstrKessanD = "99") then
'		apstrM = right(apstrGetudo,2)
'		apstrD = "01"
'	else
''		apstrM = right("00" & Datepart("m",Dateadd("m",-cint(apintGetudoFlg),apstrY & "/" & right(apstrGetudo,2))),2)
''		apstrM = right("00" & Datepart("d",Dateadd("m",-cint(apintGetudoFlg),apstrY & "/" & right(apstrGetudo,2) & "/01")),2)
'		apstrM = right("00" & Datepart("m",Dateadd("m",-cint(apintGetudoFlg),apstrY & "/" & right(apstrGetudo,2) & "/01")),2)
'		apstrD = right("00" & Datepart("d",Dateadd("d",1,apstrY & "/" & apstrM & "/" & apstrKessanD)),2)
'	end if
	
'	apstrDateF = apstrY & "/" & apstrM & "/" & apstrD	
	
	'終了日
'	apstrY = Datepart("yyyy",Dateadd("d",-1,Dateadd("m",1,apstrDateF)))
'	apstrM = right("00" & Datepart("m",Dateadd("d",-1,Dateadd("m",1,apstrDateF))),2)
'	apstrD = right("00" & Datepart("d",Dateadd("d",-1,Dateadd("m",1,apstrDateF))),2)
	
'	apstrDateT = apstrY & "/" & apstrM & "/" & apstrD
	
end sub
%>
<%
function cfChangeNengetudo(apstrYMD,apstrKessanM,apstrKessanD,apintNendoFlg,apintGetudoFlg)
'************************************************************************
'*  関数名　　: function cfChangeNengetudo(apstrYMD,apstrKessanM,apstrKessanD,apintNendoFlg,apintGetudoFlg)
'*  版数　　　: 001
'*  機能概要　: 年月度を取得する
'*  引数　　　: apstrNendo:対象日(yyyy/mm/dd),apstrKessanM:決算月(mm), apstrKessanD:決算日(dd),
'*		　　　: apintNendoFlg:年度ﾌﾗｸﾞ, apintGetudoFlg:月度ﾌﾗｸﾞ 
'*  戻り値　　: 年月度(yyyy/mm)
'*  備考　　　:
'*  更新履歴　: 2001/08/27 Ver 001 版数を001とする  by 大谷
'************************************************************************
Dim apstrY
Dim apstrM

Dim apstrKM '決算月
Dim apstrKD '決算日

	if (apstrKessanM = "12") then
		
		'2001/10/31 Otani
		if (apstrKessanD = "99") then
		'月末
			cfChangeNengetudo = left(apstrYMD,4) & "/" & mid(apstrYMD,6,2)
		
		else
		'月末以外
			
			'月
			if (right(apstrYMD,2) > apstrKessanD) then
				apstrM = right("00" & Datepart("m",Dateadd("m",apintGetudoFlg,apstrYMD)),2)
			else
				apstrM = right("00" & Datepart("m",Dateadd("m",-1,Dateadd("m",apintGetudoFlg,apstrYMD))),2)
			end if
			
			'年
			if (apintGetudoFlg = "0") then
			'開始年
				apstrKM = "01"
			else
			'終了年
				apstrKM = "12"
			end if
			

			if (right(apstrYMD,5) > apstrKM & "/" & apstrKessanD) then
				apstrY = Datepart("yyyy",Dateadd("yyyy",apintNendoFlg,apstrYMD))
			else
				apstrY = Datepart("yyyy",Dateadd("yyyy",-1,Dateadd("yyyy",apintNendoFlg,apstrYMD)))
			end if
		
			cfChangeNengetudo = apstrY & "/" & apstrM
		
		end if
	
	else
		apstrKM = right("00" & cint(apstrKessanM) + 1,2)

		'月
		if (apstrKessanD = "99") then
			apstrKD = "00"
			apstrM = Mid(apstrYMD,6,2)
		else
			apstrKD = apstrKessanD
			if (right(apstrYMD,2) > apstrKessanD) then
				apstrM = right("00" & Datepart("m",Dateadd("m",apintGetudoFlg,apstrYMD)),2)
			else
				apstrM = right("00" & Datepart("m",Dateadd("m",-1,Dateadd("m",apintGetudoFlg,apstrYMD))),2)
			end if
		end if

		'年
		if (right(apstrYMD,5) > apstrKM & "/" & apstrKD) then
			apstrY = Datepart("yyyy",Dateadd("yyyy",apintNendoFlg,apstrYMD))
		else
			apstrY = Datepart("yyyy",Dateadd("yyyy",-1,Dateadd("yyyy",apintNendoFlg,apstrYMD)))
		end if
	
		cfChangeNengetudo = apstrY & "/" & apstrM

	end if


	
end function
%>

<%
Sub csGetTodayDate(xNow,xKirikae,xToday)
'************************************************************************
'*  関数名　　: Sub csGetTodayDate()
'*  版数　　　: 001
'*  機能概要　: 本日度の日付を返す
'*  引数　　　: xNow:入力日付(yyyy/mm/dd hh:nn:ss), xKirikae:切替時間(nn:ss)
'*  戻り値　　: xToday:本日度(yyyy/mm/dd)
'*  備考　　　:
'*  更新履歴　: 2001/08/07 Ver 001 版数を001とする  by 山村
'*  更新履歴　: 2001/12/12 Ver 002 日付短形式(yy/mm/dd)対応  by 宮城
'************************************************************************
    '切替時間比較
    If Format(xNow,"HH:NN:SS") >= xKirikae Then
        xToday = Format(xNow,"YYYY/MM/DD")
    Else
        xToday = Format(DateAdd("d", -1, xNow),"YYYY/MM/DD")
    End If
End Sub
%>

<%
function cfChgKingaku(xNum)
'************************************************************************
'*  関数名　　: function cfChgKingaku() 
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

	cfChgKingaku = ""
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
	cfChgKingaku = xMinus & Result
end function

Function cfGetWeekCd(xDate,xWeekFirst, xWeekDay,xKessan,xYFlg,xMFlg)
'************************************************************************
'*  関数名　　: cfGetWeekCd()
'*  版数　　　: 001
'*  機能概要　: 週CDを返す
'*  引数　　　: xDate:対象日付(yyyy/mm/dd)
'*  引数　　　: xWeekFist:週初曜日, xWeedDay:週初日(mm/dd)
'*  引数　　　: xKessan:決算日(mm/dd), xYFlg:年度ﾌﾗｸﾞ, xMFlg:月度ﾌﾗｸﾞ
'*  戻り値　　: 週CD(yyyy99)
'*  備考　　　: VB版(by 山村)のASP対応版
'*  更新履歴　: 2001/11/14 Ver 001 版数を001とする  by 宮城
'*  更新履歴　: 2002/03/26 Ver 002 年度の取得を変更  by 宮城
'*  更新履歴　: 2002/11/26 Ver 002 年度の取得部のバグ修正  by 山村
'************************************************************************
Dim xFirstDay
Dim xEndDay 
Dim xTempDay 
Dim xTempWeekDay 
Dim xYoubi 
Dim xIdx 
Dim xCnt 
Dim xMonth 
Dim xNendo
Dim xSpan 

    xTempWeekDay = DateAdd("yyyy", 1, cdate(year(CDATE(xDate)) & "/" & xWeekDay))
    xYoubi = CInt(weekday(cdate(xTempWeekDay)))                        '週初日の曜日を取得
    
    if cint(xYoubi) - cint(xWeekFirst) < 0 then
		xCnt = cint(xYoubi) - cint(xWeekFirst) + 7
	else
		xCnt = cint(xYoubi) - cint(xWeekFirst)
	end if
	
    xTempDay = Format(DateAdd("d", -xCnt, cdate(xTempWeekDay)), "yyyy/mm/dd")

    If cdate(xTempDay) > cdate(xDate) Then
        xTempWeekDay = year(cdate(xDate)) & "/" & xWeekDay
        xYoubi = CInt(weekday(cdate(xTempWeekDay)))                        '週初日の曜日を取得
        if cint(xYoubi) - cint(xWeekFirst) < 0 then
			xCnt = cint(xYoubi) - cint(xWeekFirst) + 7
		else
			xCnt = cint(xYoubi) - cint(xWeekFirst)
		end if
        xTempDay = format(DateAdd("d", -xCnt, cdate(xTempWeekDay)), "yyyy/mm/dd")
        
        If cdate(xTempDay) <= cdate(xDate) Then
            xFirstDay = xTempDay
        Else
            xTempWeekDay = DateAdd("yyyy", -1, cdate(year(cdate(xDate)) & "/" & xWeekDay))
            xYoubi = CInt(weekday(cdate(xTempWeekDay)))	              '週初日の曜日を取得
            if cint(xYoubi) - cint(xWeekFirst) < 0 then
				xCnt = cint(xYoubi) - cint(xWeekFirst) + 7
			else
				xCnt = cint(xYoubi) - cint(xWeekFirst)
			end if
            xFirstDay = format(DateAdd("d", -xCnt, cdate(xTempWeekDay)), "yyyy/mm/dd")
        End If
    Else
        xFirstDay = xTempDay
    End If
    
    Call csGetGetudo(xTempWeekDay, CInt(Right(xKessan, 2)), xMFlg, xMonth)   '月度取得
    'xNendo = cfGetNendo(xMonth, CInt(Left(xKessan, 2)), xYFlg)		         '年度取得
    
'    if (CInt(right(xKessan, 2)) = "12") then
    if (CInt(left(xKessan, 2)) = 12) then
		xNendo = Datepart("yyyy",xMonth & "/01")
	else
		if (right("00" & Datepart("m",xTempWeekDay),2) & "/" & right("00" & Datepart("d",xTempWeekDay),2) > xKessan) then
			xNendo = Datepart("yyyy",Dateadd("yyyy",xYFlg,xMonth & "/01"))
		else
			xNendo = Datepart("yyyy",Dateadd("yyyy",-1,Dateadd("yyyy",xYFlg,xMonth & "/01")))
		end if
	end if
	    
	xSpan = cint(DateDiff("w", cdate(xFirstDay), cdate(xDate))) + 1        '日付の間隔を取得

	cfGetWeekCd = CStr(xNendo) & CStr(right("00" & cstr(xSpan),2))
	
End Function
%>

<%
function cfRoundFormatNumber(apcurNumber,apintKeta)
'************************************************************************
'*  関数名　　: function cfRoundFormatNumber()
'*  版数　　　: 001
'*  機能概要　: 四捨五入をする
'*  引数　　　: apcurNumber(in) 変換対象数値
'*  　　　　　: apintKeta(in) 変換桁数  0:整数 1:小数点第壱位 2:小数点第弐位,,,
'*  戻り値　　: 変換後文字列
'*  備考　　　: 小数点以下の四捨五入のみ
'*  更新履歴　: 2001/11/22 Ver 001 版数を001とする  by 志藤
'************************************************************************
	
	cfRoundFormatNumber = FormatNumber(apcurNumber,apintKeta,,,0)
	
end function
%>

<%
function cfArrayCount(xTemp(),xFlg)
'************************************************************************
'*  関数名　　: cfArrayCount(xTemp())
'*  版数　　　: 001
'*  機能概要　: 配列の行数・列数を返す
'*  引数　　　: xTemp():配列,xFlg(1:列,2:行)
'*  戻り値　　: 行数(列数)
'*  備考　　　:
'*  更新履歴　: 2001/01/24 Ver 001 版数を001とする  by 山村
'*  更新履歴　: 2004/08/25 Ver 002 配列がない場合はｴﾗｰを初期化  by 山村
'************************************************************************
Dim xCnt

on error resume next

	xCnt = Ubound(xTemp,xFlg) + 1
	
	if err<>0 then
		cfArrayCount = 0
		on error goto 0
	else
		cfArrayCount = xCnt
	end if
	
end function
%>

<%
Sub csSetRPTSTATUS()
'************************************************************************
'*  関数名　　: Sub csSetRPTSTATUS()
'*  版数　　　: 001
'*  機能概要　: 帳票作成処理開始ﾒｯｾｰｼﾞを表示する
'*  引数　　　: 
'*  戻り値　　: 
'*  備考　　　: 
'*  更新履歴　: 2002/04/24 Ver 001 版数を001とする  by 中本
'************************************************************************
	
	Response.Write "<center><div id=RPT_STATUS><table border=1 width=450 ><tr><td align=center width=300>帳票作成処理開始　しばらくお待ちください</td><td  width=150>" & now & "</td></tr></table>"
	Response.Write "<table border=1 width=450 ><tr><td align=center  width=300>データベース問合せ中</td><td  width=150>" & now & "</td></tr></table></div>"
	Response.Flush 
	
end Sub
%>

<%
Sub csInsErrLog(pFlg,pErrMsg)
'*******************************************************************************************************************
'*  関数名　　: function csInsErrLog()
'*  版数　　　: 001
'*  機能概要　: ログを書き込む
'*  引数　　　: pFlg 1:レポート 2:ＳＱＬ   pErrMsg :SQL文,ｴﾗｰﾒｯｾｰｼﾞ等
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2004/09/08 Ver 001 版数を001とする  by 山村
'*******************************************************************************************************************
Dim xSql
Dim errConnect		'Connectionオブジェクト
Dim errRs			'RecordSetオブジェクト	
Dim WshNetwork
Dim xIdx
Dim xLine
Dim xMsg(7)

Const CON_TITLE=0
Const CON_MSG1=1
Const CON_MSG2=2
Const CON_MSG3=3
Const CON_MSG4=4
Const CON_MSG5=5
Const CON_MSG6=6
Const CON_MSG7=7

	on error resume next

	pErrMsg=replace(replace(pErrMsg,"'",""),"""","")
	'DB接続
	select case Session("DB_TYPE")
	case "SQLserver"
	'SQLServer用
		Set errConnect = CreateObject("ADODB.Connection")

		errConnect.Provider = "SQLOLEDB"
		errConnect.ConnectionString = Session("DB_CONNECTSTRING_MSSQL")
		errConnect.Open

		Set errRs=server.CreateObject ("ADODB.Recordset")
	end select

	Set WshNetwork = CreateObject("WScript.Network")
	
	select case cint(pFlg)
	case 1
		xMsg(CON_TITLE)="～レポート出力_異常終了～"
		xMsg(CON_MSG7)="【エラー内容】：" & leftb(pErrMsg,2000)
	case 2
		xMsg(CON_TITLE)="～ＳＱＬ実行_異常終了～"
		xMsg(CON_MSG7)="【ＳＱＬ】：" & leftb(pErrMsg,2000)
	case 3
		xMsg(CON_TITLE)="～ＡＳＰ実行_異常終了～"
		xMsg(CON_MSG7)="【エラー内容】：" & leftb(pErrMsg,2000)
	end select
	
	xMsg(CON_MSG1)="【対象帳票】：" & Session("PROCID")
	xMsg(CON_MSG2)="【発生時間】：" & Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss")
	xMsg(CON_MSG3)="【発生サーバー】：" & WshNetwork.ComputerName 
	xMsg(CON_MSG4)="【企業(仕入先)】：(" & Session("Wk_ComCD") & ")" & Session("wk_ComName") 
	xMsg(CON_MSG5)="【店舗(営業所)】：(" & Session("Wk_BrcCd") & ")" & Session("wk_BrcName") 
	xMsg(CON_MSG6)="【ユーザ】：" & Session("LogonID")  

	Set WshNetwork = Nothing
	
	for xIdx=0 to ubound(xMsg) 
		if xIdx=ubound(xMsg) then
			xLine=99999
		else
			xLine=xIdx
		end if	
		'システム管理者（企業名）をはずすと携帯メール（送信区分=2）へのメール送信が可能
		xSql = "Insert into L_ﾒｰﾙF(ﾒｰﾙｱﾄﾞﾚｽ,ProgramID,ﾌｧｲﾙ名,行番号,企業名,営業所名,ﾒｯｾｰｼﾞ) "
		xSql = xSql & "select ASP担当ﾒｰﾙｱﾄﾞﾚｽ,'" & Session("PROCID") & "',''," & xLine & ",'システム管理者',''"
		xSql = xSql & ",'" & xMsg(xIdx) & "' FROM M_ｺﾝﾄﾛｰﾙ WHERE ID=1"
	
		errConnect.execute(xSql)
    next

	'DB接続解除
	Set errRs = Nothing
	errConnect.Close
	Set errConnect = Nothing

	on error goto 0
	
End Sub 
%>

<%
Sub csInsErrRepLog(pErrMsg,pErrNum)
'*******************************************************************************************************************
'*  関数名　　: function csInsErrRepLog()
'*  版数　　　: 001
'*  機能概要　: ログを書き込む
'*  引数　　　: pErrMsg ｴﾗｰﾒｯｾｰｼﾞ,  pErrNum ｴﾗｰｺｰﾄﾞ
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2004/11/10 Ver 001 版数を001とする  by 山村
'*******************************************************************************************************************
Dim xSql
Dim errConnect		'Connectionオブジェクト
Dim errRs			'RecordSetオブジェクト	
Dim WshNetwork

	on error resume next

	
	pErrMsg=replace(replace(pErrMsg,"'",""),"""","")
	'DB接続
	select case Session("DB_TYPE")
	case "SQLserver"
	'SQLServer用
		Set errConnect = CreateObject("ADODB.Connection")

		errConnect.Provider = "SQLOLEDB"
		errConnect.ConnectionString = Session("DB_CONNECTSTRING_MSSQL")
		errConnect.Open

		Set errRs=server.CreateObject ("ADODB.Recordset")
	end select

	Set WshNetwork = CreateObject("WScript.Network")
		
	'システム管理者（企業名）をはずすと携帯メール（送信区分=2）へのメール送信が可能
	xSql = " INSERT INTO L_ﾚﾎﾟｰﾄｴﾗｰﾛｸﾞF ("
	xSql = xSql & " SESSIONID,処理日時,ﾕｰｻﾞID,ComCd,ComNm,BrcCd,BrcNm,ServerNo,処理ID,処理ｽﾃｰﾀｽ,処理MSG"
	xSql = xSql & ") VALUES ("
	xSql = xSql & " '" & Session.SessionID & "','" & Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss") & "'"
	xSql = xSql & ",'" & Session("LogonID") & "'," & Session("Wk_ComCD") & ",'" & Session("wk_ComName") & "'"
	xSql = xSql & "," & Session("Wk_BrcCd") & ",'" & Session("wk_BrcName") & "','" & WshNetwork.ComputerName & "'"
	xSql = xSql & ",'" & Session("PROCID") & "'," & pErrNum & ",'" & pErrMsg & "')"
	
	errConnect.execute xSql

	Set WshNetwork = Nothing

	'DB接続解除
	Set errRs = Nothing
	errConnect.Close
	Set errConnect = Nothing

	on error goto 0
	
End Sub 
%>

<%
Sub csCheckUseFunction(xScreenId)
'*******************************************************************************************************************
'*  関数名　　: Sub csCheckUseFunction()
'*  版数　　　: 001
'*  機能概要　: 対象画面を使用可能ユーザであるか調べ、使用不可能であるならばエラー画面を表示する
'*  引数　　　: xScreenId : 画面ID
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2008/05/09 Rev 8.5.9 新規作成 by tamura
'*******************************************************************************************************************
	Dim xSql

	On Error Resume Next

	If CLng(Session("ComType")) = 1 Then
		' 対象ﾕｰｻﾞが管理者ならば全ての画面は表示可能
		Exit Sub
	End If

	' データベースに接続
	If cfConnectDatabase = False Then
		' エラー画面の表示
		Response.Redirect ("../../common/errorselect.asp?errorCd=0")
		Exit Sub
	End If

	xSql = " select * from M_PDAﾒﾆｭｰ管理 "
	xSql = xSql & " left join M_ﾒﾆｭｰ定義 "
	xSql = xSql & " on M_PDAﾒﾆｭｰ管理.ﾒﾆｭｰ番号 = M_ﾒﾆｭｰ定義.ﾒﾆｭｰID "
	xSql = xSql & " where M_ﾒﾆｭｰ定義.GPID = " & Session("WK_ComType")
	xSql = xSql & " and M_PDAﾒﾆｭｰ管理.企業CD = " & Session("WK_ComCD")
	xSql = xSql & " and M_PDAﾒﾆｭｰ管理.ﾕｰｻﾞID = '" & Session("LogonID") & "'"
	xSql = xSql & " and LinkURL like '%" & xScreenId & "%'  "

	objRS.Open xSql, objConn
	If objRS.EOF Then
		' 該当ﾕｰｻﾞは対象画面の使用が認められていない 
		' エラー画面の表示
		Response.Redirect ("../../common/errorselect.asp?errorCd=3")
	End If

	Call cfCloseDatabase
	If err <> 0 Then
		' エラー画面の表示
		Response.Redirect ("../../common/errorselect.asp?errorCd=0")
	End If

End Sub
%>
