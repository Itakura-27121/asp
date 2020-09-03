	<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名　  : copy.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 複写画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2011/04/01 Ver 001 版数を001とする  by 樋野
'*                : Rev 20.8.12  No.156 イートアンド様ホールディングス化に伴う分社化対応（s-1067） by 松尾
'************************************************************************
%>
<html>
<head><meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft FrontPage 4.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
</head>
<%
'物流センター利用企業CD
Const P_CON_BUTSURYU_KIGYO_CODE = "92005000"
'変数宣言
Dim agstrDataTbl()		'保存配列
Dim agintDataCnt		'保存配列・件数
Dim agstrSaveTbl()		'保存配列
Dim agintSaveCnt		'保存配列・件数
Dim agstrUserId			'ﾕｰｻﾞID
Dim aglngKigyoCd		'企業CD
Dim agintPhase			'フェイズ（0:検索,1:改ページ,2:選択分 3:未選択分 9:全件 99:更新）
Dim agintJyouken		'検索条件
Dim aglngButuCdF		'物流ｾﾝﾀｰCD-FROM
Dim aglngShireCdF		'仕入先CD-FROM
Dim aglngButuCdT		'物流ｾﾝﾀｰCD-TO
Dim aglngShireCdT		'仕入先CD-TO
Dim aglngWk				'ワーク
Dim aglngDBunruiCnt		'大分類件数
Dim aglngDBunruiTbl()	'大分類ﾃｰﾌﾞﾙ
Dim aglngDataCnt		'件数
Dim aglngWkTbl()		'ﾃｰﾌﾞﾙ
Dim aglngWkCnt			'件数
Dim aglngDataTbl()		'ﾃｰﾌﾞﾙ
Dim aglngDataCsv  		'CSVﾃｰﾌﾞﾙ
Dim aglngDataCsvCnt  	'CSVﾃｰﾌﾞﾙ件数
Dim aglngKankokuChk		'発注勧告数チェック
Dim aglngMemoChk		'メモチェック
Dim aglngNyukaChk		'入荷区分チェック
Dim agstrSysDate		'システム日付
Dim agstrSessionID		'セッションID
Dim xSql 


	'セッションチェック
	if cfSessionChk then 	
		'DB接続
		if (cfConnectDatabase()) then
			call asMain()
			'DB切断
			call cfCloseDatabase
		end if
	end if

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
'*  更新履歴　: 2011/04/01 Ver 001 版数を001とする  by 樋野
'*            : Rev 20.8.12  No.156 イートアンド様ホールディングス化に伴う分社化対応（s-1067） by 松尾
'************************************************************************
	
	aglngKigyoCd		= Session("wk_ComCD")
	agstrUserId         = Session("LogonID")
	agstrSysDate        = Request("hidSysDate")			'作成日付
	agstrSessionID	    = Session.SessionID				'セッションID
	
	if agstrSysDate="" then
		agstrSysDate = Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss")
	end if

	'発注勧告数チェック有無
	if trim( Request("chkKankoku")) = "" then	'チェック無
		aglngKankokuChk = 0
	else										'チェック有
		aglngKankokuChk = 1
	end if
	
	'メモチェック有無
	if trim( Request("chkMemo")) = "" then		'チェック無
		aglngMemoChk = 0
	else										'チェック有
		aglngMemoChk = 1
	end if
	
	'入荷区分チェック有無
	if trim( Request("chkNyuka")) = "" then		'チェック無
		aglngNyukaChk = 0
	else										'チェック有
		aglngNyukaChk = 1
	end if
	
	'複写元
	aglngWk = Request("selFromCd")
	if aglngWk <> "" then
		aglngButuCdF  = left(aglngWk,4)			'物流ｾﾝﾀｰCD
		aglngShireCdF = right(aglngWk,8)		'仕入先CD
	end if
	
	'複写先
	aglngWk = Request("selToCd")
	if aglngWk <> "" then
		aglngButuCdT  = left(aglngWk,4)			'物流ｾﾝﾀｰCD
		aglngShireCdT = right(aglngWk,8)		'仕入先CD
	end if
	
	if Request("hidPhase") = "9" then
		if Not(afCopy()) then exit sub
		call asDisplayMsg(9)
	else	
		'物流センターデータ取得
		if Not (afGetButu()) then
			exit sub
		end if
			
		'HTML作成
		call asMakeHTML
	end if
	
End Sub
%>

<%
function afGetButu()
'************************************************************************
'*  関数名　　: afGetButu() 
'*  版数　　　: 001
'*  機能概要　: 物流センターデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/04/01 Ver 001 版数を001とする  by 樋野
'*            : Rev 20.8.12  No.156 イートアンド様ホールディングス化に伴う分社化対応（s-1067） by 松尾
'************************************************************************

	afGetButu= false
	
		'物流センターマスタ取得
		xSql = "SELECT "
		xSql = xSql & "M_物流ｾﾝﾀｰ営業所店舗関連.企業CD,"
		xSql = xSql & "M_物流ｾﾝﾀｰ営業所店舗関連.物流ｾﾝﾀｰCD,"
		xSql = xSql & "M_物流ｾﾝﾀｰ.物流ｾﾝﾀｰ名称,"
		xSql = xSql & "M_物流ｾﾝﾀｰ営業所店舗関連.仕入先CD,"	
		xSql = xSql & "RIGHT('000' + CONVERT(VARCHAR,M_物流ｾﾝﾀｰ営業所店舗関連.物流ｾﾝﾀｰCD),4)+RIGHT('0000000' + CONVERT(VARCHAR,M_物流ｾﾝﾀｰ営業所店舗関連.仕入先CD),8) "	
		xSql = xSql & "FROM M_物流ｾﾝﾀｰ営業所店舗関連 "
		xSql = xSql & "LEFT JOIN M_物流ｾﾝﾀｰ "
		xSql = xSql & "       ON M_物流ｾﾝﾀｰ営業所店舗関連.仕入先CD   = M_物流ｾﾝﾀｰ.仕入先CD AND " 
		xSql = xSql & "          M_物流ｾﾝﾀｰ営業所店舗関連.物流ｾﾝﾀｰCD = M_物流ｾﾝﾀｰ.物流ｾﾝﾀｰCD " 
		select case Session("wk_ComType")
		case   "3"	'企業本部ﾛｸﾞｲﾝ  
			If Session("wk_ComCD") = P_CON_BUTSURYU_KIGYO_CODE Then
				xSql = xSql & "WHERE 企業CD IN (SELECT DISTINCT 新企業CD "
				xSql = xSql & "                   FROM MNT_物流ｾﾝﾀｰ利用企業CD切替 WITH(NOLOCK) "
				xSql = xSql & "                ) "
			Else
				xSql = xSql & "WHERE 企業CD = " & Session("wk_ComCD") 
			End If
'		case   "2"	'仕入先ﾛｸﾞｲﾝ
'			if Session("wk_BrcCD") = "0" then	'営業所選択無
'				xSql = xSql & "WHERE 仕入先CD = " & Session("wk_ComCD")
'			else								'営業所選択有
'				xSql = xSql & "WHERE 仕入先CD = " & Session("wk_ComCD")
'				xSql = xSql & "AND   営業所CD = " & Session("wk_BrcCD")
'			end if
		end select
		xSql = xSql & " GROUP BY M_物流ｾﾝﾀｰ営業所店舗関連.企業CD,"
		xSql = xSql & "          M_物流ｾﾝﾀｰ営業所店舗関連.物流ｾﾝﾀｰCD,"
		xSql = xSql & "          M_物流ｾﾝﾀｰ.物流ｾﾝﾀｰ名称,"
		xSql = xSql & "          M_物流ｾﾝﾀｰ営業所店舗関連.仕入先CD "
		xSql = xSql & " ORDER BY 仕入先CD,物流ｾﾝﾀｰCD "

	select case cfMkArraySearchData(xSql,agintDataCnt,agstrDataTbl,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetButu(copy.asp):" & err.Description & "【SQL】" & xSql, "Error","gmfh70")	
		Call csInsLog(0,xSQL,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asDisplayMsg(1)
		exit function
	end select
	
	afGetButu= true
	
End function
%>

<%
function afCopy()
'************************************************************************
'*  関数名　　: afCopy()
'*  版数　　　: 001
'*  機能概要　: 複写処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2011/04/01 Ver 001 版数を001とする  by 樋野
'************************************************************************
Dim xSql	'SQL
Dim xChkKankoku
Dim xChkMemo
Dim xChkNyuka
Dim aglntResult
Dim xIdx

	afCopy=false	'戻値初期化
		
	'企業CD取得
	select case Session("wk_ComType")
	case "3"	'企業本部ﾛｸﾞｲﾝ
		aglngKigyoCd = Session("wk_ComCD")
'	case "2"	'仕入先ﾛｸﾞｲﾝ
'		xSql = " SELECT M_大分類.企業CD " 
'		xSql = xSql & " FROM  M_大分類  "
'		xSql = xSql & " WHERE M_大分類.企業CD IN (SELECT M_物流ｾﾝﾀｰ営業所店舗関連.企業CD "
'		xSql = xSql & "                           FROM   M_物流ｾﾝﾀｰ営業所店舗関連 "
'		xSql = xSql & "                           WHERE  M_物流ｾﾝﾀｰ営業所店舗関連.仕入先CD = " & Session("wk_ComCD") 
'		xSql = xSql & "                           GROUP  BY M_物流ｾﾝﾀｰ営業所店舗関連.企業CD  " & ")" 
'		xSql = xSql & " GROUP BY M_大分類.企業CD "
'		xSql = xSql & " ORDER BY M_大分類.企業CD,M_大分類.大分類CD "
'		aglntResult = cfMkArraySearchData(xSql,aglngDBunruiCnt,aglngDBunruiTbl,false)
'		select case aglntResult
'		case SQL_NG
'			call asDisplayMsg(99)
'			exit function
'		end select 	
'		aglngKigyoCd = aglngDBunruiTbl(0,0)
	end select

	aglngDataCsvCnt = 0
	'DELETE用CSVファイル作成
	xSql = "SELECT "	
	xSql = xSql & " WK_複写先.物流ｾﾝﾀｰCD,"
	xSql = xSql & " WK_複写先.物流ｾﾝﾀｰ仕入先CD,"
	xSql = xSql & " WK_複写先.企業CD,"	
	xSql = xSql & " WK_複写先.企業食材CD,"	
	xSql = xSql & " WK_複写元.物流ｾﾝﾀｰCD,"
	xSql = xSql & " WK_複写元.物流ｾﾝﾀｰ仕入先CD,"
	xSql = xSql & " WK_複写元.企業CD, "	
	xSql = xSql & " WK_複写元.企業食材CD "	
	xSql = xSql & "FROM "
	xSql = xSql & "(SELECT "
	xSql = xSql & "  M_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰCD,"
	xSql = xSql & "  M_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰ仕入先CD,"
	xSql = xSql & "  M_物流ｾﾝﾀｰ取扱商品.企業CD,"
	xSql = xSql & "  M_物流ｾﾝﾀｰ取扱商品.企業食材CD"
	xSql = xSql & " FROM M_物流ｾﾝﾀｰ取扱商品 "
	xSql = xSql & " WHERE  物流ｾﾝﾀｰCD       = " & aglngButuCdT  
	xSql = xSql & " AND    物流ｾﾝﾀｰ仕入先CD = " & aglngShireCdT 
	xSql = xSql & " AND    企業CD           = " & aglngKigyoCd 
	xSql = xSql & " ) AS WK_複写先 "
	xSql = xSql & " LEFT JOIN "
	xSql = xSql & " (SELECT "
	xSql = xSql & "  M_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰCD,"
	xSql = xSql & "  M_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰ仕入先CD,"
	xSql = xSql & "  M_物流ｾﾝﾀｰ取扱商品.企業CD,"
	xSql = xSql & "  M_物流ｾﾝﾀｰ取扱商品.企業食材CD"
	xSql = xSql & "  FROM M_物流ｾﾝﾀｰ取扱商品 "
	xSql = xSql & "  WHERE  物流ｾﾝﾀｰCD       = " & aglngButuCdF 
	xSql = xSql & "  AND    物流ｾﾝﾀｰ仕入先CD = " & aglngShireCdF  
	xSql = xSql & "  AND    企業CD           = " & aglngKigyoCd 
	xSql = xSql & " ) AS WK_複写元 "	
	xSql = xSql & "  ON WK_複写元.物流ｾﾝﾀｰ仕入先CD = WK_複写先.物流ｾﾝﾀｰ仕入先CD"	
	xSql = xSql & " AND WK_複写元.企業CD           = WK_複写先.企業CD"	
	xSql = xSql & " AND WK_複写元.企業食材CD       = WK_複写先.企業食材CD"	
	aglntResult = cfMkArraySearchData(xSql,aglngWkCnt,aglngWkTbl,false)
	select case aglntResult
	case SQL_SUCCESS
		'複写削除ﾃﾞｰﾀ企業食材ｺｰﾄﾞ取得
		aglngDataCsv = ""	
		For xIdx = 0 To UBound(aglngWkTbl,2)
			If 	isnull(aglngWkTbl(4,xIdx)) then
				If aglngDataCsv <> "" Then	
					aglngDataCsv = aglngDataCsv & ","
				End if
				aglngDataCsv = aglngDataCsv & "'" & Trim(CStr(aglngWkTbl(3,xIdx))) & "'"	
				aglngDataCsvCnt = aglngDataCsvCnt + 1
			end if
		Next		
	case SQL_NG
		call csOutputLogTxt(err.number, "afCopy(copy.asp):" & err.Description & "【SQL】" & xSql, "Error","gmfh70")	
		Call csInsLog(0,xSQL,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(99)		
		exit function
	Case SQL_DATA_NONE
'		call asDisplayMsg(2)
'		exit function		
	end select 	

	if aglngDataCsvCnt > 0 then
		'複写先削除
		xSql = "DELETE "
		xSql = xSql & "FROM  M_物流ｾﾝﾀｰ取扱商品 "
		xSql = xSql & "WHERE M_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰCD       = "  & aglngButuCdT 
		xSql = xSql & "  AND M_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰ仕入先CD = "  & aglngShireCdT
		xSql = xSql & "  AND M_物流ｾﾝﾀｰ取扱商品.企業CD           = "  & aglngKigyoCd  
		xSql = xSql & "  AND M_物流ｾﾝﾀｰ取扱商品.企業食材CD      IN (" & aglngDataCsv & ")"  
		if not(cfExecSql(xSql)) then
			call csOutputLogTxt(err.number, "afCopy(copy.asp):" & err.Description & "【SQL】" & xSql, "Error","gmfh70")	
			Call csInsLog(1,xSQL,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(99)	
			objConn.RollbackTrans		
			exit function
		end if
	end if

	'複写元格納
	xSql = "SELECT "
	xSql = xSql & "M_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰCD,"			'0
	xSql = xSql & "M_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰ仕入先CD,"	'1
	xSql = xSql & "M_物流ｾﾝﾀｰ取扱商品.仕入先CD,"			'2
	xSql = xSql & "M_物流ｾﾝﾀｰ取扱商品.企業CD,"				'3
	xSql = xSql & "M_物流ｾﾝﾀｰ取扱商品.企業食材CD,"			'4
	xSql = xSql & "M_物流ｾﾝﾀｰ取扱商品.発注勧告数,"			'5
	xSql = xSql & "M_物流ｾﾝﾀｰ取扱商品.ﾒﾓ,"					'6
	xSql = xSql & "M_物流ｾﾝﾀｰ取扱商品.入荷区分,"			'7
	xSql = xSql & "M_物流ｾﾝﾀｰ取扱商品.ﾕｰｻﾞID,"				'8
	xSql = xSql & "M_物流ｾﾝﾀｰ取扱商品.更新日付 "			'9	
	xSql = xSql & "FROM  M_物流ｾﾝﾀｰ取扱商品 "
	xSql = xSql & "WHERE M_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰCD = "       & aglngButuCdF 
	xSql = xSql & "  AND M_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰ仕入先CD = " & aglngShireCdF 
	xSql = xSql & "  AND M_物流ｾﾝﾀｰ取扱商品.企業CD     = "       & aglngKigyoCd  
	aglntResult = cfMkArraySearchData(xSql,agintSaveCnt,agstrSaveTbl,false)
	select case aglntResult
	case SQL_NG
		call csOutputLogTxt(err.number, "afCopy(copy.asp):" & err.Description & "【SQL】" & xSql, "Error","gmfh70")	
		Call csInsLog(0,xSQL,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(99)		
		exit function
	Case SQL_DATA_NONE
		call asDisplayMsg(2)
		exit function		
	end select 	

	'複写先登録
	for xIdx=0 to agintSaveCnt - 1	
	
		'発注勧告数複写
		if aglngKankokuChk = 0 then '無
			xChkKankoku = "NULL"
		else						'有
			xChkKankoku = agstrSaveTbl(5,xIdx) 
		end if
	
		'メモ複写
		if aglngMemoChk = 0 then	'無
			xChkMemo = "NULL"
		else						'有
			xChkMemo = agstrSaveTbl(6,xIdx) 
		end if
		
		'入荷区分複写
		if aglngNyukaChk = 0 then	'無
			xChkNyuka = "NULL"
		else						'有
			xChkNyuka = agstrSaveTbl(7,xIdx) 
		end if
		
		xSql = "SELECT  " 	
		xSql = xSql & "物流ｾﾝﾀｰCD "
		xSql = xSql & "FROM  M_物流ｾﾝﾀｰ取扱商品 "
		xSql = xSql & "WHERE M_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰCD       = "  & aglngButuCdT 
		xSql = xSql & "  AND M_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰ仕入先CD = "  & aglngShireCdT
		xSql = xSql & "  AND M_物流ｾﾝﾀｰ取扱商品.仕入先CD         = "  & agstrSaveTbl(2,xIdx) 
		xSql = xSql & "  AND M_物流ｾﾝﾀｰ取扱商品.企業CD           = "  & agstrSaveTbl(3,xIdx) 
		xSql = xSql & "  AND M_物流ｾﾝﾀｰ取扱商品.企業食材CD       = '" & agstrSaveTbl(4,xIdx) & "'" 
		aglntResult = cfMkArraySearchData(xSql,aglngDataCnt,aglngDataTbl,false)
		select case aglntResult
		case SQL_SUCCESS
			xSql = "UPDATE M_物流ｾﾝﾀｰ取扱商品 "
			xSql = xSql & "SET "
			if aglngKankokuChk = 1 then '発注勧告数複写有
				if isnull(agstrSaveTbl(5,xIdx)) then
				else
					xSql = xSql & " M_物流ｾﾝﾀｰ取扱商品.発注勧告数 = " & agstrSaveTbl(5,xIdx) & ","
				end if
			end if
			if aglngMemoChk = 1 then 'メモ複写有
				if isnull(agstrSaveTbl(5,xIdx)) then
				else
					xSql = xSql & " M_物流ｾﾝﾀｰ取扱商品.ﾒﾓ = '" & agstrSaveTbl(6,xIdx) & "'," 
				end if
			end if
			if aglngNyukaChk = 1 then '入荷区分複写有
				if isnull(agstrSaveTbl(7,xIdx)) then
				else
					xSql = xSql & " M_物流ｾﾝﾀｰ取扱商品.入荷区分 = " & agstrSaveTbl(7,xIdx) & "," 
				end if
			end if
			xSql = xSql & " M_物流ｾﾝﾀｰ取扱商品.ﾕｰｻﾞID   = '" & agstrUserId  & "',"
			xSql = xSql & " M_物流ｾﾝﾀｰ取扱商品.更新日付 = '" & agstrSysDate & "' "
			xSql = xSql & "WHERE M_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰCD       = "  & aglngButuCdT 
			xSql = xSql & "  AND M_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰ仕入先CD = "  & aglngShireCdT
			xSql = xSql & "  AND M_物流ｾﾝﾀｰ取扱商品.仕入先CD         = "  & agstrSaveTbl(2,xIdx) 
			xSql = xSql & "  AND M_物流ｾﾝﾀｰ取扱商品.企業CD           = "  & agstrSaveTbl(3,xIdx) 
			xSql = xSql & "  AND M_物流ｾﾝﾀｰ取扱商品.企業食材CD       = '" & agstrSaveTbl(4,xIdx) & "'" 			
			if not(cfExecSql(xSql)) then
				call csOutputLogTxt(err.number, "afCopy(copy.asp):" & err.Description & "【SQL】" & xSql, "Error","gmfh70")	
				Call csInsLog(1,xSQL,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				call asDisplayMsg(99)			
				exit function
			end if			
		Case SQL_DATA_NONE
			xSql = "INSERT INTO M_物流ｾﾝﾀｰ取扱商品 ("
			xSql = xSql & "     物流ｾﾝﾀｰCD,"
			xSql = xSql & "     物流ｾﾝﾀｰ仕入先CD,"
			xSql = xSql & "     仕入先CD,"
			xSql = xSql & "     企業CD,"
			xSql = xSql & "     企業食材CD,"
			if isnull(agstrSaveTbl(5,xIdx)) then
			else
				xSql = xSql & "     発注勧告数,"
			end if
			if isnull(agstrSaveTbl(6,xIdx)) then
			else
				xSql = xSql & "     ﾒﾓ,"
			end if
			if isnull(agstrSaveTbl(7,xIdx)) then
			else
				xSql = xSql & "     入荷区分,"
			end if
			xSql = xSql & "     ﾕｰｻﾞID,"
			xSql = xSql & "     更新日付 ) "
			xSql = xSql & " SELECT "
			xSql = xSql &       aglngButuCdT         & ","		'物流ｾﾝﾀｰCD
			xSql = xSql &       aglngShireCdT        & ","		'物流ｾﾝﾀｰ仕入先CD
			xSql = xSql &       agstrSaveTbl(2,xIdx) & ","		'仕入先CD
			xSql = xSql &       agstrSaveTbl(3,xIdx) & ",'"		'企業CD
			xSql = xSql &       agstrSaveTbl(4,xIdx) & "',"		'企業食材CD
			if isnull(agstrSaveTbl(5,xIdx)) then
			else
				xSql = xSql &       xChkKankoku      & ","		'発注勧告数
			end if
			if isnull(agstrSaveTbl(6,xIdx)) then
			else
				xSql = xSql & "'" &     xChkMemo	 & "',"		'メモ
			end if
			if isnull(agstrSaveTbl(7,xIdx)) then
			else
				xSql = xSql &      xChkNyuka		& ","		'入荷区分
			end if
			xSql = xSql & "'" &  agstrUserId     & "',"			'ﾕｰｻﾞID
			xSql = xSql & "'" &  agstrSysDate    & "'"			'更新日付	
			if not(cfExecSql(xSql)) then
				call csOutputLogTxt(err.number, "afCopy(copy.asp):" & err.Description & "【SQL】" & xSql, "Error","gmfh70")	
				Call csInsLog(1,xSQL,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				call asDisplayMsg(99)			
				exit function
			end if
		case SQL_NG
			call csOutputLogTxt(err.number, "afCopy(copy.asp):" & err.Description & "【SQL】" & xSql, "Error","gmfh70")	
			Call csInsLog(0,xSQL,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(99)			
			exit function
		end select 			 
	next

	Call csInsLog(0,xSql,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	
	afCopy=true	'戻値設定
	
end function
%>

<%
Sub asMakeHTML()
'************************************************************************
'*  関数名　　: Sub asMakeHTML() 
'*  版数　　　: 001
'*  機能概要　: 企業側起動時HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/04/01 Ver 001 版数を001とする  by 樋野
'************************************************************************
Dim xIdx
Dim xStrNm

%>
<!--HTML本文開始-->
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

function ajChkCopy()
{
	if (frmCopy.selFromCd.value==frmCopy.selToCd.value){
		alert("同一物流センターへの複写はできません")
		return false;}
		
	if (confirm("複写しますか？")==false){	
		return false;}
		
	frmCopy.submit();
}

//-->
</script>

<body>

	<form action="copy.asp" method="POST" name="frmCopy" target="_self" onsubmit="return false">
	<table height="100%" width="100%" align="center">
		<tr><td>
		<!--検索条件-->
		<table WIDTH="280px" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>" align="center">
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" height="10px" nowrap>
				<font color="white">複写元</font>
			</td>
			<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" height="10px" nowrap colspan="2">
				<select name="selFromCd" style="WIDTH: 220px">
					<%call csMakeList(agstrDataTbl,4,2,null,false,agintDataCnt)%>
				</select></td>
			<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" height="10px" nowrap colspan="3">				
			</td>
		</tr>
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" height="10px" nowrap>
				<font color="white">複写先</font>
			</td>
			<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" height="10px" nowrap colspan="2">
				<select name="selToCd" style="WIDTH: 220px">
					<%call csMakeList(agstrDataTbl,4,2,null,false,agintDataCnt)%>
				</select>
			</td>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" height="10px" nowrap>
				<font color="white">複写項目</font>
			</td>
			<td bgcolor="<% = MASTER_TABLE_FIELD %>" width="300px" height="10px" nowrap>
				<input type="checkbox" id="chkKankoku" name="chkKankoku">
				<label for="chkKankoku">発注勧告数　</label>
				<input type="checkbox" id="chkMemo" name="chkMemo">
				<label for="chkMemo">メモ　</label>
				<input type="checkbox" id="chkNyuka" name="chkNyuka">
				<label for="chkNyuka">入荷対象/対象外　</label>
			</td>	
			<td bgcolor="<% = MASTER_TABLE_FIELD %>">
				<input type="button" name="btnCopy" value="複写" onclick="ajChkCopy();">
			</td>
			<input type="hidden" name="hidPhase" value="9">	
		</tr>
		</table>
	</form>
		</td>
		</tr>
		</table>	
		
</body>
</html>
<%

End Sub
%>


<%
Sub asDisplayMsg(pMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/04/01 Ver 001 版数を001とする  by 樋野
'************************************************************************
Dim xMsg

	select case pMsgCd
	case "1"
		xMsg="物流センターマスタに必要なデータが存在しませんでした"
	case "2"
		xMsg="複写元のデータが存在しません"
	case "9"
		xMsg = "複写が完了しました"
	case "99"
		xMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	end select	
	
%>
	
<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center">
			<center>
			<font color="red"><strong><%=xMsg%></strong></font>
			</center></td></tr>
	</table>
</body>
</html>
<% 

End sub
%>


