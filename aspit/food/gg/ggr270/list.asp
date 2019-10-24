<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　　: list.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 検索画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2004/09/03 Ver 001 版数を001とする  by toho大森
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
<link rel="StyleSheet" type="text/css" href="<% = GG_STYLESHEET %>">
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
-->
</script>
</head>

<%
    '変数宣言
	Dim apFcOwnerKigyoCd			'FCｵｰﾅｰ企業CD(ﾛｸﾞｲﾝ企業)

    Dim aglngKigyoCd			    '所属企業コード
    Dim aglngTenpoCd			    '所属店舗コード
    Dim agstrTenpoNm			    '所属店舗名
    Dim agintTenpoKbn			    '店舗区分【0：店舗 1：本部】

	Dim apstrKigyoData()			'企業検索結果データ
	Dim aglngKigyoCnt				'企業検索データ総数
	Dim apstrKigyoResult			'検索結果フラグ

    Dim agstrTenpoDataTbl()		    '店舗名保存配列
    Dim agintTenpoDataCnt		    '店舗名保存配列・件数
	Dim apstrTenpoResult			'検索結果フラグ
	Dim agstrTenpoData				'全店舗ｺｰﾄﾞ格納文字列

    Dim agstrBumonDataTbl()         '部門名保存配列
    Dim agintBumonDataCnt           '部門名保存配列・件数
	Dim apstrBumonResult			'検索結果フラグ

    Dim agstrHattyuuBunruiDataTbl() '発注分類保存配列
    Dim agintHattyuuBunruiDataCnt   '発注分類保存配列・件数
	Dim apstrHattyuuBunruiResult	'検索結果フラグ

    Dim agstrDaiBunruiDataTbl()     '大分類保存配列
    Dim agintDaiBunruiDataCnt       '大分類保存配列・件数
	Dim apstrDaiBunruiResult		'検索結果フラグ
    Dim agstrTyuuBunruiDataTbl()    '中分類保存配列
    Dim agintTyuuBunruiDataCnt      '中分類保存配列・件数
	Dim apstrTyuuBunruiResult		'検索結果フラグ

    Dim aglngIdx                    'ループカウンタ
    
	call asMain()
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
'*  更新履歴　: 2004/09/03 Ver 001 版数を001とする  by toho大森
'************************************************************************

	'セッションチェック
	if not cfSessionChk then exit sub

	'ログイン情報から企業CDを変数に格納
	apFcOwnerKigyoCd = Session("wk_ComCD")
	aglngKigyoCd = Session("wk_ComCD")		'企業CD
	aglngTenpoCd = Session("wk_BrcCD")		'店舗CD
    agstrTenpoNm = Session("wk_BrcName")    '店舗名

	call csChgSecondListValue
	call csChgThirdListValue

	'FC企業ﾏｽﾀの取得
	if Not(afGetKigyoM) then
		exit sub
	end if
    
	'店舗区分を取得
	if afGetTenpoKbn() = false then exit sub
	
'	'本部の場合のみ店舗マスタの情報取得
'	if (agintTenpoKbn = "1") then
	    if afGetTenpo() = false then exit sub
'	else
'	    Redim agstrTenpoDataTbl(1,0)		'店舗名保存配列
'	    agstrTenpoDataTbl(0,0) = aglngTenpoCd
'	    agstrTenpoDataTbl(1,0) = agstrTenpoNm
'        agintTenpoDataCnt = 1		        '店舗名保存配列・件数
'	end if
	
	'部門マスタの情報取得
	if afGetBumon() = false then exit sub
	
	'発注分類マスタの情報取得
    if afGetHattyuuBunrui() = false then exit sub

	'大分類マスタの情報取得
    if afGetDaiBunrui() = false then exit sub

	'中分類マスタの情報取得
    if afGetTyuuBunrui() = false then exit sub
	
	'在庫コントロールの存在チェック
	if afChkZaikoControl() = false then exit sub
	
    'HTML作成
	call asMakeHTML
	
End Sub

function afGetKigyoM()
'************************************************************************
'*  関数名　　	: afGetKigyoM() 
'*  版数　　　	: 001
'*  機能概要　	: 検索条件の企業データ取得
'*  引数　　　	: 無し
'*  戻り値　　	: True : 成功  False : 失敗
'*  備考　　　	: 
'*  更新履歴　	: 2004/09/03 Ver 001 版数を001とする  by toho大森
'************************************************************************
	Dim xSql 
	
	afGetKigyoM = false	'戻値初期化
	
	'SQL文作成
	xSql = "SELECT 0,'選択なし',決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ,0 FROM M_企業 WHERE 企業CD=" & apFcOwnerKigyoCd
	xSql = xSql & " UNION SELECT M_企業.企業CD,M_企業.企業略称,決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ,売上初期日付 FROM M_企業"
'	xSql = "SELECT M_企業.企業CD,M_企業.企業略称,決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ,売上初期日付 FROM M_企業"
	xSql = xSql & " INNER JOIN (SELECT 企業CD FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & apFcOwnerKigyoCd & " GROUP BY 企業CD) FC_店舗"
	xSql = xSql & " ON M_企業.企業CD=FC_店舗.企業CD"
	xSql = xSql & " LEFT JOIN M_企業修正" 
	xSql = xSql & " ON M_企業.企業CD=M_企業修正.企業CD" 
	xSql = xSql & " ORDER BY 1" 

	'検索データの取得
	apstrKigyoResult = cfMkArraySearchData(xSql,aglngKigyoCnt,apstrKigyoData,True)		
	select case apstrKigyoResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML(3)
		exit function
	case SQL_NG
	'Dbエラー時処理
		call asErrorHTML(SQL_NG)
		exit function
	case SQL_SUCCESS
		if aglngKigyoCnt<2 then
			call asErrorHTML(3)
			exit function
		end if	
	end select
	
	afGetKigyoM = true	'戻値セット
	
end function

function afGetTenpoKbn()
'************************************************************************
'*  関数名　　: function afGetTenpoKbn() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2004/09/03 Ver 001 版数を001とする  by toho大森
'************************************************************************
    Dim apstrSQL				'SQL文

	afGetTenpoKbn = false
	
	'店舗マスタからデータ取得
	apstrSQL = "SELECT M_店舗.店舗区分"
	apstrSQL = apstrSQL & " FROM M_店舗"
	apstrSQL = apstrSQL & " WHERE M_店舗.企業CD = " & aglngKigyoCd
	apstrSQL = apstrSQL & " AND	M_店舗.店舗CD = " & aglngTenpoCd
			 
	select case cfGetSearchData(apstrSQL,agintTenpoKbn,True)
	case SQL_NG
	'エラー
		call asErrorHTML(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asErrorHTML(0)
		exit function
	end select
	
	afGetTenpoKbn = true
	
End function

function afGetTenpo()
'************************************************************************
'*  関数名　　: function afGetTenpo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2004/09/03 Ver 001 版数を001とする  by toho大森
'************************************************************************
    Dim apstrSQL		'SQL文
	Dim aplngIndex		'ﾙｰﾌﾟｶｳﾝﾀ

	afGetTenpo = false
	
	'店舗マスタからデータ取得
'	apstrSQL = "SELECT 店舗CD,店舗名称"
'	apstrSQL = apstrSQL & " FROM M_店舗"
'	apstrSQL = apstrSQL & " WHERE 企業CD=" & aglngKigyoCd
'	apstrSQL = apstrSQL & " ORDER BY 店舗CD"
'	apstrSQL = " SELECT 0,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,店舗CD),4)"
'	apstrSQL = apstrSQL & ",店舗名称 FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & apFcOwnerKigyoCd & " AND 店舗区分=0"
'	apstrSQL = apstrSQL & " UNION SELECT 企業CD,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,店舗CD),4)"

	apstrSQL = "SELECT 企業CD,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,店舗CD),4),店舗名称 "
	apstrSQL = apstrSQL & "FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & apFcOwnerKigyoCd & " AND 店舗区分=0"
	apstrSQL = apstrSQL & " ORDER BY 1,2"

	apstrTenpoResult = cfMkArraySearchData(apstrSQL,agintTenpoDataCnt,agstrTenpoDataTbl,True)
	select case apstrTenpoResult
	case SQL_NG
	'エラー
		call asErrorHTML(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asErrorHTML(0)
		exit function
	case SQL_SUCCESS

	end select

	'選択無し対応のため、全店舗分の店舗ｺｰﾄﾞも変数にもっておく
	agstrTenpoData = ""
	for aplngIndex = 0 to ubound(agstrTenpoDataTbl,2)
		if clng(agstrTenpoDataTbl(0,aplngIndex))<>0 then
			agstrTenpoData = agstrTenpoData & agstrTenpoDataTbl(1,aplngIndex)
		end if
	next

    '親子ドロップダウンリスト用配列作成
	cgstrSecondValueNm	= "valTenpo"								    '店舗リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtTenpo"										'店舗リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntTenpo"								    '店舗リストカウント JAVA格納配列名
	call csMoveArray(apstrKigyoData,cgintFirst)						'配列セット(企業)
	call csMoveArray(agstrTenpoDataTbl,cgintSecond)					'配列セット(店舗)
	call csMakeSecondArray(apstrTenpoResult,aglngKigyoCnt,0,0,1,2)	'Java配列セット

	afGetTenpo = true

End function

function afGetBumon()
'************************************************************************
'*  関数名　　: function afGetBumon() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の部門データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2004/09/03 Ver 001 版数を001とする  by toho大森
'************************************************************************
    Dim apstrSQL				'SQL文

	afGetBumon = false
	
	'部門マスタからデータ取得
'	apstrSQL = "SELECT 店舗CD,部門CD,部門名称"
'	apstrSQL = apstrSQL & " FROM M_部門"
'	apstrSQL = apstrSQL & " WHERE 企業CD=" & aglngKigyoCd
'	apstrSQL = apstrSQL & " UNION SELECT 店舗CD,0 AS 部門CD,'未設定' AS 部門名称"
'	apstrSQL = apstrSQL & " FROM M_店舗"
'	apstrSQL = apstrSQL & " WHERE 企業CD=" & aglngKigyoCd
'	apstrSQL = apstrSQL & " ORDER BY 店舗CD,部門CD"

'	apstrSQL = "SELECT M_部門.企業CD,RIGHT('0000000' + CONVERT(VARCHAR,M_部門.企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,M_部門.店舗CD),4)"
	apstrSQL = "SELECT M_部門.企業CD,RIGHT('0000000' + CONVERT(VARCHAR,M_部門.企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,M_部門.店舗CD),4),部門CD,部門名称 "
	apstrSQL = apstrSQL & "FROM M_部門 INNER JOIN M_店舗 "
	apstrSQL = apstrSQL & "ON M_部門.企業CD = M_店舗.企業CD AND M_部門.店舗CD = M_店舗.店舗CD "
	apstrSQL = apstrSQL & "WHERE FCｵｰﾅｰ企業CD=" & apFcOwnerKigyoCd & " AND 店舗区分=0 "
	apstrSQL = apstrSQL & "UNION SELECT 企業CD,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,店舗CD),4),0 AS 部門CD,'未設定' AS 部門名称 "
	apstrSQL = apstrSQL & "FROM M_店舗 "
	apstrSQL = apstrSQL & "WHERE FCｵｰﾅｰ企業CD=" & apFcOwnerKigyoCd & " AND 店舗区分=0 "
	apstrSQL = apstrSQL & "ORDER BY 1,2"

	apstrBumonResult = cfMkArraySearchData(apstrSQL,agintBumonDataCnt,agstrBumonDataTbl,True)
	select case apstrBumonResult
	case SQL_SUCCESS
	case SQL_NG
	'エラー
		call asErrorHTML(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asErrorHTML(1)
		exit function
	end select

    '親子ドロップダウンリスト用配列作成
	cgstrThirdValueNm = "valBumon"										'部門リストボックスVALUE JAVA格納配列名
	cgstrThirdTextNm = "txtBumon"										'部門リストボックスTEXT JAVA格納配列名
	cgstrThirdCountNm = "cntBumon"										'部門リスト親毎カウント JAVA格納配列名
	call csMoveArray(agstrBumonDataTbl,cgintThird)					        '配列セット(部門)
	call csMakeThirdArray(apstrBumonResult,aglngKigyoCnt,0,0,1,0,1,2,3)	'Java配列セット
	
	afGetBumon = true

End function

function afGetHattyuuBunrui()
'************************************************************************
'*  関数名　　: function afGetHattyuuBunrui() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の発注分類データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2004/09/03 Ver 001 版数を001とする  by toho大森
'************************************************************************
    Dim apstrSQL				'SQL文
    Dim apstrTempTbl()          'データ取得用テンポラリ
    Dim aplngIdx                'ループカウンタ

	afGetHattyuuBunrui = false
	
'		apstrSQL = "SELECT 店舗CD,発注分類CD,発注分類名称,0 FROM M_発注分類"
'		apstrSQL = apstrSQL & " WHERE 企業CD=" & aglngKigyoCd
'		apstrSQL = apstrSQL & " UNION ALL"
'		apstrSQL = apstrSQL & " SELECT M_店舗.店舗CD,M_業態発注分類.発注分類CD,M_業態発注分類.発注分類名称,1"
'		apstrSQL = apstrSQL & " FROM M_業態発注分類 RIGHT JOIN M_店舗 ON M_業態発注分類.企業CD = M_店舗.企業CD"
'		apstrSQL = apstrSQL & " AND M_業態発注分類.業態CD=M_店舗.業態CD"
'		apstrSQL = apstrSQL & " WHERE M_業態発注分類.企業CD=" & aglngKigyoCd
'		apstrSQL = apstrSQL & " UNION ALL"
'		apstrSQL = apstrSQL & " SELECT 店舗CD,0 as 発注分類CD,'未設定' as 発注分類名称,-1"
'		apstrSQL = apstrSQL & " FROM M_店舗 WHERE 企業CD=" & aglngKigyoCd
'		apstrSQL = apstrSQL & " ORDER BY 1,4,2"

'		apstrSQL = "SELECT M_発注分類.企業CD,RIGHT('0000000' + CONVERT(VARCHAR,M_発注分類.企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,M_発注分類.店舗CD),4) "
		apstrSQL = "SELECT M_発注分類.企業CD,RIGHT('0000000' + CONVERT(VARCHAR,M_発注分類.企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,M_発注分類.店舗CD),4),発注分類CD,発注分類名称,0 "
		apstrSQL = apstrSQL & "FROM M_発注分類 INNER JOIN M_店舗 "
		apstrSQL = apstrSQL & "ON M_発注分類.企業CD = M_店舗.企業CD AND M_発注分類.店舗CD = M_店舗.店舗CD "
		apstrSQL = apstrSQL & "WHERE FCｵｰﾅｰ企業CD=" & apFcOwnerKigyoCd & " AND 店舗区分=0 "

		apstrSQL = apstrSQL & " UNION ALL "
'		apstrSQL = apstrSQL & "SELECT M_業態発注分類.企業CD,RIGHT('0000000' + CONVERT(VARCHAR,M_店舗.企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4) "
		apstrSQL = apstrSQL & "SELECT M_業態発注分類.企業CD,RIGHT('0000000' + CONVERT(VARCHAR,M_店舗.企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4),発注分類CD,発注分類名称,1 "
		apstrSQL = apstrSQL & "FROM M_業態発注分類 INNER JOIN M_店舗 "
		apstrSQL = apstrSQL & "ON M_業態発注分類.企業CD = M_店舗.企業CD AND M_業態発注分類.業態CD = M_店舗.業態CD "
		apstrSQL = apstrSQL & "WHERE FCｵｰﾅｰ企業CD=" & apFcOwnerKigyoCd & " AND 店舗区分=0 "

		apstrSQL = apstrSQL & " UNION ALL "
'		apstrSQL = apstrSQL & "SELECT 企業CD,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,店舗CD),4) "
		apstrSQL = apstrSQL & "SELECT 企業CD,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,店舗CD),4),0 as 発注分類CD,'未設定' as 発注分類名称,-1 "
		apstrSQL = apstrSQL & "FROM M_店舗 "
		apstrSQL = apstrSQL & "WHERE FCｵｰﾅｰ企業CD=" & apFcOwnerKigyoCd & " AND 店舗区分=0 "

		apstrSQL = apstrSQL & " ORDER BY 1,2,5,3"
	
	apstrHattyuuBunruiResult = cfMkArraySearchData(apstrSQL,agintHattyuuBunruiDataCnt,apstrTempTbl,True)
	select case apstrHattyuuBunruiResult
	case SQL_SUCCESS
		ReDim agstrHattyuuBunruiDataTbl(3,Ubound(apstrTempTbl,2))
		for aplngIdx=0 to ubound(apstrTempTbl,2)
			if cint(apstrTempTbl(4,aplngIdx)) = 1 then
			'業態発注分類
				agstrHattyuuBunruiDataTbl(0,aplngIdx) = apstrTempTbl(0,aplngIdx)
				agstrHattyuuBunruiDataTbl(1,aplngIdx) = apstrTempTbl(1,aplngIdx)
				agstrHattyuuBunruiDataTbl(2,aplngIdx) = "G" & apstrTempTbl(2,aplngIdx)
				agstrHattyuuBunruiDataTbl(3,aplngIdx) = "(業態)" & apstrTempTbl(3,aplngIdx)
			else
			'発注分類
				agstrHattyuuBunruiDataTbl(0,aplngIdx) = apstrTempTbl(0,aplngIdx)
				agstrHattyuuBunruiDataTbl(1,aplngIdx) = apstrTempTbl(1,aplngIdx)
				agstrHattyuuBunruiDataTbl(2,aplngIdx) = apstrTempTbl(2,aplngIdx)
				agstrHattyuuBunruiDataTbl(3,aplngIdx) = apstrTempTbl(3,aplngIdx)
			end if
		next
	case SQL_DATA_NONE
	    afGetHattyuuBunrui = true
	    exit function
	case SQL_NG
	'エラー
		call asErrorHTML(99)
		exit function
	end select
	
    '親子ドロップダウンリスト用配列作成
	cgstrThirdValueNm	= "valHattyuuBunrui"								'発注分類リストボックスVALUE JAVA格納配列名
	cgstrThirdTextNm = "txtHattyuuBunrui"									'発注分類リストボックスTEXT JAVA格納配列名
	cgstrThirdCountNm	= "cntHattyuuBunrui"								'発注分類リスト組織上位毎カウント JAVA格納配列名
	call csMoveArray(agstrHattyuuBunruiDataTbl,cgintThird)					'配列セット(発注分類)
	call csMakeThirdArray(apstrHattyuuBunruiResult,aglngKigyoCnt,0,0,1,0,1,2,3)	    'Java配列セット

	afGetHattyuuBunrui = true
	
End function

function afGetDaiBunrui()
'************************************************************************
'*  関数名　　: function afGetDaiBunrui() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の大分類データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2004/09/03 Ver 001 版数を001とする  by toho大森
'************************************************************************
    Dim apstrSQL				'SQL文

	afGetDaiBunrui = false
	
	'大分類マスタからデータ取得
'	apstrSQL = " SELECT 企業CD,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,大分類CD),4), "
	apstrSQL = " SELECT 企業CD,大分類CD,大分類名称 "
	apstrSQL = apstrSQL & "FROM M_大分類 WHERE 企業CD IN ( "
	apstrSQL = apstrSQL & "  SELECT 企業CD FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & apFcOwnerKigyoCd & " AND 店舗区分=0 "
	apstrSQL = apstrSQL & "  GROUP BY 企業CD) "
	apstrSQL = apstrSQL & "ORDER BY 1,2 "

	apstrDaiBunruiResult = cfMkArraySearchData(apstrSQL,agintDaiBunruiDataCnt,agstrDaiBunruiDataTbl,True)
	select case apstrDaiBunruiResult
	case SQL_SUCCESS
	case SQL_DATA_NONE
	case SQL_NG
	'エラー
		call asErrorHTML(99)
		exit function
	end select

    '親子ドロップダウンリスト用配列作成
	cgstrSecondValueNm	= "valDBunrui"								    '大分類リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtDBunrui"									'大分類リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntDBunrui"								    '大分類リストカウント JAVA格納配列名
	call csMoveArray(agstrDaiBunruiDataTbl,cgintSecond)					'配列セット(大分類)
	call csMakeSecondArray(apstrDaiBunruiResult,aglngKigyoCnt,0,0,1,2)			'Java配列セット
	
	afGetDaiBunrui = true
	
End function

function afGetTyuuBunrui()
'************************************************************************
'*  関数名　　: function afGetTyuuBunrui() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の中分類データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2004/09/03 Ver 001 版数を001とする  by toho大森
'************************************************************************
    Dim apstrSQL				'SQL文
    Dim apstrKekka

	afGetTyuuBunrui = false
	
	if agintDaiBunruiDataCnt <> 0 then
	    '中分類マスタからデータ取得
'		apstrSQL = "SELECT 企業CD,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,大分類CD),4), "
		apstrSQL = "SELECT 企業CD,大分類CD,中分類CD,中分類名称 "
		apstrSQL = apstrSQL & "FROM M_中分類 WHERE 企業CD IN ( "
		apstrSQL = apstrSQL & "  SELECT 企業CD FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & apFcOwnerKigyoCd & " AND 店舗区分=0 "
		apstrSQL = apstrSQL & "  GROUP BY 企業CD) "
		apstrSQL = apstrSQL & "ORDER BY 1,2,3 "

		apstrTyuuBunruiResult = cfMkArraySearchData(apstrSQL,agintTyuuBunruiDataCnt,agstrTyuuBunruiDataTbl,True)
		select case apstrTyuuBunruiResult
	    case SQL_SUCCESS
			apstrKekka = SQL_SUCCESS
	    case SQL_DATA_NONE
			apstrKekka = SQL_DATA_NONE
	    case SQL_NG
	    'エラー
	    	call asErrorHTML(99)
	    	exit function
	    end select
	
		'親子ドロップダウンリスト用配列作成
	    cgstrThirdValueNm	= "valTyuuBunrui"								        '中分類リストボックスVALUE JAVA格納配列名
	    cgstrThirdTextNm = "txtTyuuBunrui"									        '中分類リストボックスTEXT JAVA格納配列名
	    cgstrThirdCountNm	= "cntTyuuBunrui"								        '中分類リスト組織上位毎カウント JAVA格納配列名
		call csMoveArray(agstrTyuuBunruiDataTbl,cgintThird)							'配列セット(中分類)
		call csMakeThirdArray(apstrTyuuBunruiResult,aglngKigyoCnt,0,0,1,0,1,2,3)				'Java配列セット
    end if
    
	afGetTyuuBunrui = true
	
End function

function afChkZaikoControl()
'************************************************************************
'*  関数名　　: function afChkZaikoControl() 
'*  版数　　　: 001
'*  機能概要　: 在庫締年月の取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2004/09/03 Ver 001 版数を001とする  by toho大森
'************************************************************************
    Dim apstrSQL				'SQL文
    Dim apstrWork               'ワーク

    afChkZaikoControl = false
    
	apstrSQL = " SELECT 締年月 FROM M_在庫ｺﾝﾄﾛｰﾙ WHERE 企業CD IN ( "
	apstrSQL = apstrSQL & "  SELECT 企業CD FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & apFcOwnerKigyoCd & " AND 店舗区分=0 "
	apstrSQL = apstrSQL & "  GROUP BY 企業CD) "
    
    select case cfGetSearchData(apstrSQL,apstrWork,true)
    case SQL_SUCCESS
	case SQL_DATA_NONE
		call asErrorHTML(2)
		exit function
	case SQL_NG
		call asErrorHTML(99)
		exit function
    end select
    
    afChkZaikoControl = true
    
end function        

Sub asMakeHTML()
'************************************************************************
'*  関数名　　: Sub asMakeHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/09/03 Ver 001 版数を001とする  by toho大森
'************************************************************************
%>
	<!--HTML本文開始-->
	<body onload="frmSearch.radKensakuJyouken[0].focus();
    frmSearch.radKensakuJyouken.value='0';afChgKensakuJyouken();
	csChgSecondListValue(frmSearch.selTenpo,frmSearch.selkigyo.selectedIndex,null
		,false,true,valTenpo,txtTenpo,cntTenpo);
	csChgThirdListValue(frmSearch.selBumon,frmSearch.selkigyo.selectedIndex
		,frmSearch.selTenpo.selectedIndex,null,false,true,true,valBumon,txtBumon,cntBumon,1);
	csChgThirdListValue(frmSearch.selHattyuuBunrui,frmSearch.selkigyo.selectedIndex
		,frmSearch.selTenpo.selectedIndex,null,false,true,true,valHattyuuBunrui,txtHattyuuBunrui,cntHattyuuBunrui,1);
	csChgSecondListValue(frmSearch.selDaiBunrui,frmSearch.selkigyo.selectedIndex,null
		,false,true,valDBunrui,txtDBunrui,cntDBunrui);
	csChgThirdListValue(frmSearch.selTyuuBunrui,frmSearch.selkigyo.selectedIndex
		,frmSearch.selDaiBunrui.selectedIndex,null,false,true,true,valTyuuBunrui,txtTyuuBunrui,cntTyuuBunrui,1);
	">

    <form action="crw.asp" method="post" name="frmSearch" target="fraPreview" onsubmit="return false">
	
	<!--検索条件-->
	<table width="490px" border="1" cellspacing="1" cellpadding="2" align="center" bordercolor="<% = GG_TABLE_BORDERCOLOR %>" bordercolordark="<% = GG_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GG_TABLE_BORDERCOLORLIGHT %>">
		<!--検索条件-->
		<tr>
		    <td nowrap width="80px" bgcolor="<% = GG_TABLE_TITLE %>">
		    	<font color="white">検索条件</font></td>
			<td nowrap height="20px" bgcolor="<% = GG_TABLE_FIELD %>" colspan="2">
				<input type="radio" name="radKensakuJyouken" value="0" checked onclick="frmSearch.radKensakuJyouken.value=this.value;afChgKensakuJyouken();">コード順
				<input type="radio" name="radKensakuJyouken" value="1" onclick="frmSearch.radKensakuJyouken.value=this.value;afChgKensakuJyouken();">分類順</td>
			<td nowrap bgcolor="<% = GG_TABLE_FIELD %>" width="80px">
				<input type="button" value="入力リセット" style="HEIGHT:20x; WIDTH:80px" id="reset1" name="btnReset" onclick="reset();afSetDefault();"></td></tr>
		<!--棚卸日-->
	    <tr>
		    <td nowrap width="80px" bgcolor="<% = GG_TABLE_TITLE %>">
		    	<font color="white">棚卸実施日</font></td>
		    <td nowrap width="230px" bgcolor="<% = GG_TABLE_FIELD %>" colspan="3">
				<% call afCrtHtml_InputDate("selYear","selMonth","selDay","lblYoubi","afGetYoubi()")%></td></tr>
		<!--企業名-->
		<tr>
			<td width="80px" nowrap bgcolor="<% = GG_TABLE_TITLE %>"><font color="white">企業名(R)</font></td>
			<td width="150px" nowrap bgcolor="<% = GG_TABLE_FIELD %>">
				<select name="selkigyo" style="WIDTH:100%" size="1" onchange="afChgKigyo();">
					<%
					call csMakeList(apstrKigyoData,0,1,null,false,aglngKigyoCnt)
					%>	
				</select>
            </td>    
	    <!--店舗名-->
			<td width="65px" nowrap bgcolor="<% = GG_TABLE_TITLE %>"><font color="white">店舗名</font></td> 
			<td width="165px" nowrap bgcolor="<% = GG_TABLE_FIELD %>">
				<select name="selTenpo" style="WIDTH:100%" size="1" onchange="afChgTenpo();">
					<option value="NOSELECT" selected>選択なし</option>
					<%' call csMakeList(agstrTenpoDataTbl,1,2,"NOSELECT",true,agintTenpoDataCnt) %>
				</select>
			</td></tr>
        <!--部門名-->
		<tr> 
			<td width="80px" nowrap bgcolor="<% = GG_TABLE_TITLE %>"><font color="white">部門名</font></td>
			<td width="150px" nowrap bgcolor="<% = GG_TABLE_FIELD %>">
				<select name="selBumon" style="WIDTH:100%" size="1">
					<option value="NOSELECT" selected>選択なし</option>
				</select>
			</td>
		<!--発注分類-->
			<td width='65px' rowspan=3 nowrap bgcolor=<% = GG_TABLE_TITLE %>><font color=white>発注分類</font></td>
			<td width="165px" rowspan=3 nowrap bgcolor=<% = GG_TABLE_FIELD %>>
				<select name='selHattyuuBunrui' style='WIDTH:150px' multiple size='5'>
				 <option value='NOSELECT'>選択なし</option>
				</select>
			</td></tr>
		<!--食材大分類-->
		<tr>
			<td width='80px' nowrap bgcolor='<% = GG_TABLE_TITLE %>'><font color='white'>食材大分類</font></td>
			<td width='150px' nowrap valign='top' bgcolor='<% = GG_TABLE_FIELD %>'>
				<select name='selDaiBunrui' style='WIDTH:100%' size='1'
						onchange='csChgThirdListValue(frmSearch.selTyuuBunrui,frmSearch.selkigyo.selectedIndex,frmSearch.selDaiBunrui.selectedIndex,null,false,true,true,valTyuuBunrui,txtTyuuBunrui,cntTyuuBunrui,1);'>
				 <option value='NOSELECT' selected>選択なし</option>
				</select></td></tr>
		<!--食材中分類-->
		<tr>
			<td width='80px' nowrap bgcolor='<% = GG_TABLE_TITLE %>'><font color='white'>食材中分類</font></td>
			<td width='150px' nowrap valign='top' bgcolor='<% = GG_TABLE_FIELD %>'>
				<select name='selTyuuBunrui' style='WIDTH:100%' size='1'>
				 <option value='NOSELECT' selected>選択なし</option>
				</select></td></tr>


	    <input type="hidden" name="hidTenpoKbn" value="<% = agintTenpoKbn %>">
        <input type="hidden" name="hidSysDate" value="<%= Format(now,"yyyy/mm/dd")%>">
	</table>

	<!--<span id="spnBunrui"></span>-->

	</form>
	</body>
	</html>
<%
End Sub

function afCrtHtml_InputDate(ByVal apstrYear,ByVal apstrMounth,ByVal apstrDate _
							,ByVal apstrYoubi,Byval apstrGetYoubi)
'************************************************************************
'*  関数名　　: function afCrtHtml_InputDate()
'*  版数　　　: 001
'*  機能概要　: 日付入力部のHtml作成
'*  引数　　　: ByVal apstrYear 年のオブジェクト名
'*  　　　　　: ByVal apstrMounth 月のオブジェクト名
'*  　　　　　: ByVal apstrDate 日のオブジェクト名
'*  　　　　　: ByVal apstrYoubi 曜日のオブジェクト名
'*  　　　　　: ByVal apstrGetYoubi 曜日取得関数名
'*  戻り値　　: 日付入力部のHtml
'*  備考　　　: デフォルトをシステム日付とする
'*  更新履歴　: 2004/09/03 Ver 001 版数を001とする  by toho大森
'************************************************************************
    Dim aplngNow            'システム日付
    Dim aplngNow_Year       'システム日付(年)
    Dim aplngNow_Month      'システム日付(月)
    Dim aplngNow_Day        'システム日付(日)
    Dim aplngNow_Week       'システム日付(曜日)
    Dim aplngIdx            'ループカウンタ
    Dim apstrHtml           'HTML
    
    'システム日付の取得
    aplngNow = now
    aplngNow_Year = DatePart("yyyy",aplngNow) 
    aplngNow_Month = DatePart("m",aplngNow) 
    aplngNow_Day = DatePart("d",aplngNow) 
    aplngNow_Week = "(" & Format(now,"aaa") & ")"
    
	'年:システム日付-2～システム日付+2で表示
    Response.Write("<select name='" & apstrYear & "' size='1' style='HEIGHT: 20px; WIDTH: 55px' onchange='" & apstrGetYoubi & ";'>" & vbCrLf) 
    for aplngIdx = aplngNow_Year - ZAIKO_YEARRANGE to  aplngNow_Year
        if aplngIdx = aplngNow_Year then
		    Response.Write("    <option value=" & aplngIdx & " selected>" & aplngIdx & "</option>" & vbCrLf)
        else
		    Response.Write("    <option value=" & aplngIdx & ">" & aplngIdx & "</option>" & vbCrLf)
        end if
    next
    Response.Write("</select>年" & vbCrLf)
    '月
    Response.Write("<select name='" & apstrMounth & "' size='1' style='HEIGHT: 20px; WIDTH: 40px' onchange='" & apstrGetYoubi & ";'>" & vbCrLf)
    for aplngIdx = 1 to 12
        if aplngIdx = aplngNow_Month then
		    Response.Write("    <option value=" & Right("00" & aplngIdx,2) & " selected>" & aplngIdx & "</option>" & vbCrLf)
        else
		    Response.Write("    <option value=" & Right("00" & aplngIdx,2) & ">" & aplngIdx & "</option>" & vbCrLf)
        end if
    next
    Response.Write("</select>月" & vbCrLf)
    '日
    Response.Write("<select name='" & apstrDate & "' size='1' style='HEIGHT: 20px; WIDTH: 40px' onchange='" & apstrGetYoubi & ";'>" & vbCrLf)
    for aplngIdx = 1 to 31
        if aplngIdx = aplngNow_Day then
		    Response.Write("    <option value=" & Right("00" & aplngIdx,2) & " selected>" & aplngIdx & "</option>" & vbCrLf)
        else
		    Response.Write("    <option value=" & Right("00" & aplngIdx,2) & ">" & aplngIdx & "</option>" & vbCrLf)
        end if
    next
    Response.Write("</select>日" & vbCrLf)
    '曜日
    Response.Write("<font id='" & apstrYoubi & "'>" & aplngNow_Week & "</font>" & vbCrLf)

	afCrtHtml_InputDate = apstrHtml

end function

function afMakeList(ByVal apvalTblData(), _
				   ByVal apintValIdx,ByVal apintDispIdx, _
				   ByVal apstrSelValue,ByVal apbolNoSelect, _
				   ByVal apintRecCnt)
'************************************************************************
'*  関数名　　: function afMakeList()
'*  版数　　　: 001
'*  機能概要　: リストボックス作成関数
'*  引数　　　: ByVal apvalTblData()	リストボックス格納配列名	
'*  　　　　　: ByVal apintValIdx		リストボックスVALUE値テーブル指定添え字
'*  　　　　　: ByVal apintDispIdx		リストボックス表示項目テーブル添え字
'*  　　　　　: ByVal apstrSelValue		リストボックス初期選択行VALUE値
'*  　　　　　: ByVal apbolNoSelect		TRUE=「選択無し」表示あり,FALSE=「選択無し」表示無し
'*  　　　　　: ByVal apintRecCnt		取得レコード件数
'*  戻り値　　: HTML
'*  備考　　　:
'*  更新履歴　: 2004/09/03 Ver 001 版数を001とする  by toho大森
'************************************************************************
    DIM apintIdx	'繰り返し処理用添え字
    Dim apstrHTML	'HTML文格納変数

    afMakeList = ""

    apstrHTML = ""
	'「選択無し」表示あり
	If apbolNoSelect Then
		if apstrSelValue="NOSELECT" then
			apstrHTML = apstrHTML & "<OPTION VALUE=NOSELECT selected>選択なし</OPTION>"
		else
			apstrHTML = apstrHTML & "<OPTION VALUE=NOSELECT>選択なし</OPTION>"
		end if
	End If

	If apintRecCnt = 0 Then
		Exit function
	End If
	
	apintIdx = 0
	
	Do until apintIdx > ubound(apvalTblData,2)

		apstrHTML = apstrHTML & "<OPTION VALUE=" & apvalTblData(apintValIdx,apintIdx)
		
		'選択行のVALUE値が設定してある場合、その行を選択行にする。
		'NULL値の場合は選択行は先頭行となる。
		If IsNull(apstrSelValue) Then
			apstrHTML = apstrHTML &  ">"
		ELSEIf Cstr(apstrSelValue) = Cstr(apvalTblData(apintValIdx,apintIdx)) Then
			apstrHTML = apstrHTML &  " SELECTED>"
		Else
			apstrHTML = apstrHTML &  ">"
		End If
		apstrHTML = apstrHTML & apvalTblData(apintDispIdx,apintIdx) & "</OPTION>"
		apintIdx = apintIdx + 1
	loop

    afMakeList = apstrHTML

end function

Sub asErrorHTML(apintError)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/09/03 Ver 001 版数を001とする  by toho大森
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "error.asp?errorCd=<% = apintError %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
End Sub
%>

<script language="JavaScript">
<!--
//検索実行
function afSearch()
{
    if (afErrorChk() == false){return;}
	parent.fraList.frmSearch.submit();
}

//初期値設定
function afSetDefault()
{
	afChgKensakuJyouken();
	afGetYoubi();
	csChgSecondListValue(frmSearch.selTenpo,frmSearch.selkigyo.selectedIndex,null
		,false,true,valTenpo,txtTenpo,cntTenpo);
	csChgThirdListValue(frmSearch.selBumon,frmSearch.selkigyo.selectedIndex
		,frmSearch.selTenpo.selectedIndex,null,false,true,true,valBumon,txtBumon,cntBumon,1);
	csChgThirdListValue(frmSearch.selHattyuuBunrui,frmSearch.selkigyo.selectedIndex
		,frmSearch.selTenpo.selectedIndex,null,false,true,true,valHattyuuBunrui,txtHattyuuBunrui,cntHattyuuBunrui,1);
	csChgSecondListValue(frmSearch.selDaiBunrui,frmSearch.selkigyo.selectedIndex,null
		,false,true,valDBunrui,txtDBunrui,cntDBunrui);
	csChgThirdListValue(frmSearch.selTyuuBunrui,frmSearch.selkigyo.selectedIndex
		,frmSearch.selDaiBunrui.selectedIndex,null,false,true,true,valTyuuBunrui,txtTyuuBunrui,cntTyuuBunrui,1);
}

//検索条件変更時、大分類と中分類の表示・非表示を切り替える
function afChgKensakuJyouken()
{
//    var apstrHtml;
//
	//発注分類と大分類・中分類の表示・非表示を切り替える
	if (frmSearch.radKensakuJyouken[0].checked  == true) {
/*		apstrHtml = "<!--発注分類-->"
	    	      + "<table width='490px' border='1' cellspacing='1' cellpadding='2' align='center'"
	    	      + "bordercolor='<% = GG_TABLE_BORDERCOLOR %>'" 
	    	      + "bordercolordark='<% = GG_TABLE_BORDERCOLORDARK %>'" 
	    	      + "bordercolorlight='<% = GG_TABLE_BORDERCOLORLIGHT %>'>"
	    	      + "<tr>"
	    	      + "<td width='80px' nowrap bgcolor=<% = GG_TABLE_TITLE %>><font color=white>発注分類</font></td>" 
	    	      + "<td nowrap bgcolor=<% = GG_TABLE_FIELD %> colspan='3'>"
	    	      + "<select name='selHattyuuBunrui' style='WIDTH:150px' multiple size='3'>"
	    	      + " <option value='NOSELECT'>選択なし</option>"
	    	      + "</select></td></tr>"
	    	      + "</table>"
	    	      + "<input type='hidden' name='selDaiBunrui' value='NOSELECT'>"
	    	      + "<input type='hidden' name='selTyuuBunrui' value='NOSELECT'>";
        spnBunrui.innerHTML = apstrHtml;

	    //親子コンボ
		csChgThirdListValue(frmSearch.selHattyuuBunrui,frmSearch.selkigyo.selectedIndex,
			frmSearch.selTenpo.selectedIndex,null,false,true,true,valHattyuuBunrui,txtHattyuuBunrui,cntHattyuuBunrui,1);
*/
//		//発注分類選択時は大分類・中分類を選択なしにする
//		frmSearch.selDaiBunrui.selectedIndex = 0;
//		frmSearch.selTyuuBunrui.selectedIndex = 0;
		frmSearch.selHattyuuBunrui.disabled = false;
    }else{
/*        apstrHtml = "<!--食材大分類-->"
	    	      + "<table width='490px' border='1' cellspacing='1' cellpadding='2' align='center'"
	    	      + "bordercolor='<% = GG_TABLE_BORDERCOLOR %>'" 
	    	      + "bordercolordark='<% = GG_TABLE_BORDERCOLORDARK %>'" 
	    	      + "bordercolorlight='<% = GG_TABLE_BORDERCOLORLIGHT %>'>"
	    	      + "<tr>"
	    	      + "<td width='80px' nowrap bgcolor='<% = GG_TABLE_TITLE %>'><font color='white'>食材大分類</font></td>"
	    	      + "<td width='150px' nowrap valign='top' bgcolor='<% = GG_TABLE_FIELD %>'>"
	    	      + "<select name='selDaiBunrui' style='WIDTH:100%' size='1'"
	    	      + " onchange='csChgThirdListValue(frmSearch.selTyuuBunrui,frmSearch.selkigyo.selectedIndex,frmSearch.selDaiBunrui.selectedIndex,null,false,true,true,valTyuuBunrui,txtTyuuBunrui,cntTyuuBunrui,1);'>"
	    	      + " <option value='NOSELECT' selected>選択なし</option>"
	    	      + "</select></td>"
	    	      + "<!--食材中分類-->"
	    	      + "<td width='80px' nowrap bgcolor='<% = GG_TABLE_TITLE %>'><font color='white'>食材中分類</font></td>"
	    	      + "<td width='150px' nowrap valign='top' bgcolor='<% = GG_TABLE_FIELD %>'>"
	    	      + "<select name='selTyuuBunrui' style='WIDTH:100%' size='1'>"
	    	      + " <option value='NOSELECT' selected>選択なし</option>"
	    	      + "</select></td></tr>"
	    	      + "</table>"
	    	      + "<input type='hidden' name='selHattyuuBunrui' value='NOSELECT'>";
        spnBunrui.innerHTML = apstrHtml;

	    //親子コンボ
		csChgThirdListValue(frmSearch.selTyuuBunrui,frmSearch.selkigyo.selectedIndex,
			frmSearch.selDaiBunrui.selectedIndex,null,false,true,true,valTyuuBunrui,txtTyuuBunrui,cntTyuuBunrui,1);
*/
		//大分類・中分類選択時は発注分類を選択なしにする
		frmSearch.selHattyuuBunrui.selectedIndex = 0;
		frmSearch.selHattyuuBunrui.disabled = true;
    }
    
    return;
}

//企業変更時
function afChgKigyo()
{
    //親子コンボ
	csChgSecondListValue(frmSearch.selTenpo,frmSearch.selkigyo.selectedIndex,null
		,false,true,valTenpo,txtTenpo,cntTenpo);
	csChgThirdListValue(frmSearch.selBumon,frmSearch.selkigyo.selectedIndex
		,frmSearch.selTenpo.selectedIndex,null,false,true,true,valBumon,txtBumon,cntBumon,1);
	csChgThirdListValue(frmSearch.selHattyuuBunrui,frmSearch.selkigyo.selectedIndex
		,frmSearch.selTenpo.selectedIndex,null,false,true,true,valHattyuuBunrui,txtHattyuuBunrui,cntHattyuuBunrui,1);
	csChgSecondListValue(frmSearch.selDaiBunrui,frmSearch.selkigyo.selectedIndex,null
		,false,true,valDBunrui,txtDBunrui,cntDBunrui);
	csChgThirdListValue(frmSearch.selTyuuBunrui,frmSearch.selkigyo.selectedIndex
		,frmSearch.selDaiBunrui.selectedIndex,null,false,true,true,valTyuuBunrui,txtTyuuBunrui,cntTyuuBunrui,1);
}

//店舗変更時
function afChgTenpo()
{
    //親子コンボ
	csChgThirdListValue(frmSearch.selBumon,frmSearch.selkigyo.selectedIndex
		,frmSearch.selTenpo.selectedIndex,null,false,true,true,valBumon,txtBumon,cntBumon,1);
	csChgThirdListValue(frmSearch.selHattyuuBunrui,frmSearch.selkigyo.selectedIndex
		,frmSearch.selTenpo.selectedIndex,null,false,true,true,valHattyuuBunrui,txtHattyuuBunrui,cntHattyuuBunrui,1);
}

//棚卸日の曜日取得
function afGetYoubi()
{
	<% csGetDayname "document.frmSearch.selYear", _
					"document.frmSearch.selMonth", _
					"document.frmSearch.selDay","lblYoubi" %>
	return true;
}

//検索実行
function afErrorChk()
{
	//棚卸日の妥当性チェック
	if (asChkDate(frmSearch.selYear,frmSearch.selMonth,frmSearch.selDay)==false){return false;}
	
	//未来日付は指定出来ない
    var apstrDate = frmSearch.selYear.value + "/" + frmSearch.selMonth.value + "/" + frmSearch.selDay.value;
    if (apstrDate > "<%=Format(now,"yyyy/mm/dd")%>"){
        alert("未来日付は指定できません");
        frmSearch.selYear.focus();
        return false;
    }
	
	return true;
}

//日付妥当性チェック
function asChkDate(apstrYear,apstrMonth,apstrDay)
{
	//日付チェック
	<% csChkDate "apstrYear","apstrMonth","apstrDay" %>
}
-->
</script>