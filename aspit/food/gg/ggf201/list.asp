<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名　　: list.asp
'*  機能概要　　　: 検索部を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2004/09/09 Ver 001 版数を001とする  by 山村
'* 　             : 2008/07/07 Rev 8.7.7 FC統合のためID変更(ggf280→ggf201) by 大庭
'*                : 2009/06/05 Rev 9.6.4 分類別棚卸対応 by 大庭
'*			      : Rev 11.12.8 単価洗替え対応 by 酒匂
'*			　    : Rev 14.1.20 入力状況チェック機能追加 by 酒匂
'*			　    : Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GG_STYLESHEET %>">
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//表示件数セット
function asSetDispCnt(chkNo)
{
	csSetCookie("DefaultKensu",chkNo);
}
//デフォルト表示順設定
function asSetKensu()
{
	var jchkNo
	jchkNo = csGetCookie("DefaultKensu");
	if (jchkNo==""){jchkNo=10}
	frmSearch.selKensu.value=jchkNo;	
}
//-->
</script>
</head>

<%
'変数宣言
Dim apFranchiSeeCd			        '所属企業コード(FCジー)
Dim apFranchiSer()					'FCｻﾞｰ取得配列
Dim apFranchiSerCnt					'FCｻﾞｰ取得件数
Dim apFranchiSerResult				'FCｻﾞｰ取得結果
Dim apstrTenpo()					'店舗取得配列
Dim apintTenpoCnt					'店舗取得件数
Dim apTenpoResult					'店舗取得結果
Dim apstrBumon()					'部門名保存配列
Dim apintBumonCnt					'部門名保存配列・件数
Dim apBumonResult					'部門取得結果
Dim apstrBunrui()					'部門名保存配列
Dim apintBunruiCnt					'部門名保存配列・件数
Dim apBunruiResult					'部門取得結果
Dim apstrDaiBunrui()				'大分類保存配列
Dim apintDaiBunruiCnt				'大分類保存配列・件数
Dim apDaiBunruiResult				'大分類取得結果
Dim apstrChuBunrui()				'中分類保存配列
Dim apintChuBunruiCnt				'中分類保存配列・件数
Dim apChuBunruiResult				'中分類取得結果
Dim apstrPrcId						'プロジェクトID
Dim apstrKigyoInfo()

Dim apstrSessionID                  'セッションID   
Dim apstrSysDate                    'システム日付
Dim apstrGatsudoFr

	call csGetCookie
	call csSetCookie

	'セッションチェック
	if cfSessionChk then 
		'DB接続
		call cfConnectDatabase
		call asMain()
		'DB切断
		call cfCloseDatabase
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
'*  更新履歴　: 2002/01/18 Ver 001 版数を001とする  by 田代
'************************************************************************

	call csChgSecondListValue
	call csChgThirdListValue
	call csOpenTenpoSubWin	

	apFranchiSeeCd = Session("wk_ComCD")	'企業CD(FCジー)
	apstrSysDate = Format(now,"yyyy/mm/dd") 'システム日付
	apstrPrcId   = SESSION("PROCID")

	'FCｻﾞｰ情報取得
	if Not(afGetKigyoM()) then exit sub
	
	'店舗マスタの情報取得
	if Not(afGetTenpo()) then exit sub
	
	'部門マスタの情報取得
	if Not(afGetBumon()) then exit sub
	
	'発注分類マスタの情報取得
    if Not(afGetHattyuuBunrui()) then exit sub

	'大分類マスタの情報取得
    if Not(afGetDaiBunrui()) then exit sub

	'中分類マスタの情報取得
    if Not(afGetTyuuBunrui()) then exit sub
	
    'HTML作成
	call asMakeHTML
	
End Sub

function afGetKigyoM()
'************************************************************************
'*  関数名　　: afGetKigyoM() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の企業データ取得
'*  引数　　　: 無し
'*  戻り値　　: True : 成功  False : 失敗
'*  備考　　　: 
'*  更新履歴　: 2004/09/09 Ver 001 版数を001とする  by 山村
'*			　: Rev 14.1.20 入力状況チェック機能追加 by 酒匂
'************************************************************************
Dim xSql 
Dim xIdx
Dim xCol
Dim xGetumatu
Dim xYobi
Dim xNow
Dim xDay
	
	afGetKigyoM = false	'戻値初期化
	
	'SQL文作成
	xSql = " SELECT M_企業.企業CD,M_企業.企業略称,決算日,月度ﾌﾗｸﾞ,棚卸日表示区分"
	xSql = xSql & ",曜日棚卸区分1,曜日棚卸区分2,曜日棚卸区分3,曜日棚卸区分4,曜日棚卸区分5"
    xSql = xSql & ",曜日棚卸区分6,曜日棚卸区分7,月末棚卸区分,'' AS 棚卸日,締年月,分類別棚卸区分,入力状況ﾁｪｯｸ使用区分 FROM M_企業"
	xSql = xSql & " INNER JOIN (SELECT 企業CD FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & apFranchiseeCd & ") FC_店舗"
	xSql = xSql & " ON M_企業.企業CD=FC_店舗.企業CD"
	xSql = xSql & " INNER JOIN M_在庫ｺﾝﾄﾛｰﾙ" 
	xSql = xSql & " ON M_企業.企業CD=M_在庫ｺﾝﾄﾛｰﾙ.企業CD" 
	xSql = xSql & " GROUP BY M_企業.企業CD,M_企業.企業略称,決算日,月度ﾌﾗｸﾞ,棚卸日表示区分,締年月"
	xSql = xSql & ",曜日棚卸区分1,曜日棚卸区分2,曜日棚卸区分3,曜日棚卸区分4,曜日棚卸区分5,曜日棚卸区分6,曜日棚卸区分7,月末棚卸区分,分類別棚卸区分,入力状況ﾁｪｯｸ使用区分" 
	xSql = xSql & " ORDER BY 1" 

	'検索データの取得
	apFranchiSerResult = cfMkArraySearchData(xSql,apFranchiSerCnt,apFranchiSer,false)		
	select case apFranchiSerResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML(3)
		exit function
	case SQL_NG
	'Dbエラー時処理
		call asErrorHTML(99)
		call csOutputLogTxt(err.number, "afGetKigyoM(list.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPrcId)	
		exit function
	end select
	
	xNow=Format(now,"yyyy/mm/dd")
	for xIdx=0 to ubound(apFranchiSer,2)
	
		'締年月が設定されていない場合→ｴﾗｰとする
		if apFranchiSer(14,xIdx)=""then
			call asErrorHTML(5)
			exit function
		end if
		
		if apFranchiSer(4,xIdx)="1" then	'棚卸日表示
			xGetumatu=""
			if apFranchiSer(12,xIdx)="1" then	'月末棚卸有り
				'直近月末の取得
				Call csGetGetudo(xNow,apFranchiSer(2,xIdx),apFranchiSer(3,xIdx),apFranchiSer(13,xIdx))
				Call csGetGetudoDate(apFranchiSer(13,xIdx),apFranchiSer(2,xIdx),apFranchiSer(3,xIdx),xDay,xGetumatu)
				if xGetumatu<>xNow then
					xGetumatu=Format(DateAdd("d",-1,xDay),"yyyy/mm/dd")
				end if
			end if
			apFranchiSer(13,xIdx)=xGetumatu
			for xCol=0 to 6
				xYobi = Datepart("w",DateAdd("d",xCol*-1,xNow))
				if apFranchiSer(cint(xYobi)+4,xIdx) = "1" then	'nowが棚卸区分=1か？
					xDay = Format(DateAdd("d",xCol*-1,now),"yyyy/mm/dd")
					if xGetumatu<xDay then
						apFranchiSer(13,xIdx)=xDay
						exit for
					end if
				end if		
			next
			if apFranchiSer(14,xIdx)<>"" then
			'締処理が行われている場合(最終締日と棚卸日の比較)
				Call csGetGetudoDate(apFranchiSer(14,xIdx),apFranchiSer(2,xIdx),apFranchiSer(3,xIdx),xDay,xGetumatu)
				if xGetumatu>=apFranchiSer(13,xIdx) then
					apFranchiSer(13,xIdx)=""		'初期化(初期表示無し)
				end if
			end if
		else
			apFranchiSer(13,xIdx)=""
		end if
	next
	
	'SQL文作成
	xSql = " SELECT Distinct 分類別棚卸区分,入力状況ﾁｪｯｸ使用区分 FROM  M_在庫ｺﾝﾄﾛｰﾙ" 
	xSql = xSql & " WHERE 企業CD=" & apFranchiseeCd 

	'検索データの取得
	select case  cfMkArraySearchData(xSql,xIdx,apstrKigyoInfo,false)	
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		Redim apstrKigyoInfo(1,0)
		apstrKigyoInfo(0,0) = "0"
		apstrKigyoInfo(1,0) = "0"
	case SQL_NG
	'Dbエラー時処理
		call asErrorHTML(99)
		call csOutputLogTxt(err.number, "afGetKigyoM(list.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPrcId)	
		exit function
	end select	
	
	afGetKigyoM = true	'戻値セット
	
end function

function afGetTenpo()
'************************************************************************
'*  関数名　　: function afGetTenpo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗ﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/09/09 Ver 001 版数を001とする  by 山村
'* 　         : 2008/07/07 Rev 8.7.7 閉店店舗非表示対応 by 大庭
'************************************************************************
Dim xSql		'SQL文
Dim xTemp
Dim xTempData()
Dim xGatsudo
Dim xGatsudoTo

	afGetTenpo = false
	
	'本日月度の最終日取得(決算日より求める)
	xSql = " SELECT 決算日,月度ﾌﾗｸﾞ FROM M_企業 WHERE 企業CD=" & apFranchiseeCd
	select case cfMkArraySearchData(xSql,xTemp,xTempData,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetTenpo(list.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPrcId)
		call asErrorHTML(99)
		exit function
	end select

	call csGetGetudo(cfSetDatetime,xTempData(0,0),xTempData(1,0),xGatsudo)	'月度取得
	call csGetGetudoDate(xGatsudo,xTempData(0,0),xTempData(1,0),apstrGatsudoFr,xGatsudoTo) '月度開始日取得
	
	
	'店舗ﾏｽﾀからﾃﾞｰﾀ取得
	xSql = " SELECT M_店舗.企業CD,RIGHT('0000000' + CONVERT(VARCHAR,M_店舗.企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4)"
	xSql = xSql & ",店舗名称 FROM M_店舗"
	xSql = xSql & " INNER JOIN M_在庫ｺﾝﾄﾛｰﾙ" 
	xSql = xSql & " ON M_店舗.企業CD=M_在庫ｺﾝﾄﾛｰﾙ.企業CD" 
	xSql = xSql & " left join M_企業修正 "
	xSql = xSql & "   on  M_店舗.企業CD = M_企業修正.企業CD"
	xSql = xSql & " left join M_店舗詳細 "
	xSql = xSql & "   on  M_店舗.企業CD = M_店舗詳細.企業CD "
	xSql = xSql & "   and M_店舗.店舗CD = M_店舗詳細.店舗CD "	
	xSql = xSql & " where (case when M_店舗詳細.ASPITデータ終了日付<>'9999/99/99' "
	xSql = xSql & "       then CONVERT(varchar,DATEADD(month,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	xSql = xSql & "       else '9999/99/99' end)>='" & apstrGatsudoFr & "'"		
	xSql = xSql & "   and FCｵｰﾅｰ企業CD=" & apFranchiseeCd
	xSql = xSql & " ORDER BY 1,2"

	apTenpoResult = cfMkArraySearchData(xSql,apintTenpoCnt,apstrTenpo,false)
	select case apTenpoResult
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		call asErrorHTML(2)
		exit function
	case SQL_NG
	'ｴﾗｰ
		call asErrorHTML(99)
		call csOutputLogTxt(err.number, "afGetTenpo(list.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPrcId)	
		exit function
	case SQL_SUCCESS
	end select

    '親子ドロップダウンリスト用配列作成
	cgstrSecondValueNm	= "valTenpo"								    '店舗リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtTenpo"										'店舗リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntTenpo"								    '店舗リストカウント JAVA格納配列名
	call csMoveArray(apFranchiSer,cgintFirst)					        '配列セット(企業)
	call csMoveArray(apstrTenpo,cgintSecond)					        '配列セット(店舗)
	call csMakeSecondArray(apTenpoResult,apFranchiSerCnt,0,0,1,2)		'Java配列セット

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
'*  更新履歴　: 2004/09/21 Ver 001 版数を001とする  by 山村
'* 　         : 2008/07/07 Rev 8.7.7 閉店店舗非表示対応 by 大庭
'************************************************************************
Dim xSql				'SQL文

	afGetBumon = false
	
	xSql = " SELECT M_店舗.企業CD,RIGHT('0000000' + CONVERT(VARCHAR,M_店舗.企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4)"
	xSql = xSql & ",0,'未設定' FROM M_店舗"
	xSql = xSql & " INNER JOIN M_在庫ｺﾝﾄﾛｰﾙ" 
	xSql = xSql & " ON M_店舗.企業CD=M_在庫ｺﾝﾄﾛｰﾙ.企業CD" 
	xSql = xSql & " left join M_企業修正 "
	xSql = xSql & "   on  M_店舗.企業CD = M_企業修正.企業CD"
	xSql = xSql & " left join M_店舗詳細 "
	xSql = xSql & "   on  M_店舗.企業CD = M_店舗詳細.企業CD "
	xSql = xSql & "   and M_店舗.店舗CD = M_店舗詳細.店舗CD "	
	xSql = xSql & " where (case when M_店舗詳細.ASPITデータ終了日付<>'9999/99/99' "
	xSql = xSql & "       then CONVERT(varchar,DATEADD(month,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	xSql = xSql & "       else '9999/99/99' end)>='" & apstrGatsudoFr & "'"		
	xSql = xSql & "   and FCｵｰﾅｰ企業CD=" & apFranchiseeCd	
	xSql = xSql & " UNION SELECT M_店舗.企業CD,RIGHT('0000000' + CONVERT(VARCHAR,M_店舗.企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4)"
	xSql = xSql & ",部門CD,部門名称 FROM M_店舗"
	xSql = xSql & " INNER JOIN M_在庫ｺﾝﾄﾛｰﾙ" 
	xSql = xSql & " ON M_店舗.企業CD=M_在庫ｺﾝﾄﾛｰﾙ.企業CD" 
	xSql = xSql & " INNER JOIN M_部門" 
	xSql = xSql & " ON M_店舗.企業CD=M_部門.企業CD" 
	xSql = xSql & " AND M_店舗.店舗CD=M_部門.店舗CD"
	xSql = xSql & " left join M_企業修正 "
	xSql = xSql & "   on  M_店舗.企業CD = M_企業修正.企業CD"
	xSql = xSql & " left join M_店舗詳細 "
	xSql = xSql & "   on  M_店舗.企業CD = M_店舗詳細.企業CD "
	xSql = xSql & "   and M_店舗.店舗CD = M_店舗詳細.店舗CD "	
	xSql = xSql & " where (case when M_店舗詳細.ASPITデータ終了日付<>'9999/99/99' "
	xSql = xSql & "       then CONVERT(varchar,DATEADD(month,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	xSql = xSql & "       else '9999/99/99' end)>='" & apstrGatsudoFr & "'"		
	xSql = xSql & "   and FCｵｰﾅｰ企業CD=" & apFranchiseeCd 
	xSql = xSql & " ORDER BY 1,2,3"

	apBumonResult=cfMkArraySearchData(xSql,apintBumonCnt,apstrBumon,false)
	select case apBumonResult
	case SQL_SUCCESS
	case SQL_DATA_NONE
	'検索データ無し
		call asErrorHTML(3)
		exit function
	case SQL_NG
	'エラー
		call asErrorHTML(99)
		call csOutputLogTxt(err.number, "afGetBumon(list.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPrcId)
		exit function
	end select

    '親子ドロップダウンリスト用配列作成
	cgstrThirdValueNm = "valBumon"										'部門リストボックスVALUE JAVA格納配列名
	cgstrThirdTextNm = "txtBumon"										'部門リストボックスTEXT JAVA格納配列名
	cgstrThirdCountNm = "cntBumon"										'部門リスト親毎カウント JAVA格納配列名
	call csMoveArray(apstrBumon,cgintThird)
	call csMakeThirdArray(apBumonResult,apFranchiSerCnt,0,0,1,0,1,2,3)	'Java配列セット
	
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
'*  更新履歴　: 2004/09/21 Ver 001 版数を001とする  by 山村
'* 　         : 2008/07/07 Rev 8.7.7 閉店店舗非表示対応 by 大庭
'************************************************************************
Dim xSql

	afGetHattyuuBunrui = false

	xSql = " SELECT M_店舗.企業CD,RIGHT('0000000' + CONVERT(VARCHAR,M_店舗.企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4)"
	xSql = xSql & ",0,'未設定' FROM M_店舗"
	xSql = xSql & " INNER JOIN M_在庫ｺﾝﾄﾛｰﾙ" 
	xSql = xSql & " ON M_店舗.企業CD=M_在庫ｺﾝﾄﾛｰﾙ.企業CD" 	
	xSql = xSql & " left join M_企業修正 "
	xSql = xSql & "   on  M_店舗.企業CD = M_企業修正.企業CD"
	xSql = xSql & " left join M_店舗詳細 "
	xSql = xSql & "   on  M_店舗.企業CD = M_店舗詳細.企業CD "
	xSql = xSql & "   and M_店舗.店舗CD = M_店舗詳細.店舗CD "	
	xSql = xSql & " where (case when M_店舗詳細.ASPITデータ終了日付<>'9999/99/99' "
	xSql = xSql & "       then CONVERT(varchar,DATEADD(month,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	xSql = xSql & "       else '9999/99/99' end)>='" & apstrGatsudoFr & "'"		
	xSql = xSql & "   and FCｵｰﾅｰ企業CD=" & apFranchiseeCd
	xSql = xSql & " UNION SELECT M_店舗.企業CD,RIGHT('0000000' + CONVERT(VARCHAR,M_店舗.企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4)"
	xSql = xSql & ",発注分類CD,発注分類名称 FROM M_店舗"
	xSql = xSql & " INNER JOIN M_在庫ｺﾝﾄﾛｰﾙ" 
	xSql = xSql & " ON M_店舗.企業CD=M_在庫ｺﾝﾄﾛｰﾙ.企業CD" 
	xSql = xSql & " INNER JOIN M_発注分類" 
	xSql = xSql & " ON M_店舗.企業CD=M_発注分類.企業CD" 
	xSql = xSql & " AND M_店舗.店舗CD=M_発注分類.店舗CD" 
	xSql = xSql & " left join M_企業修正 "
	xSql = xSql & "   on  M_店舗.企業CD = M_企業修正.企業CD"
	xSql = xSql & " left join M_店舗詳細 "
	xSql = xSql & "   on  M_店舗.企業CD = M_店舗詳細.企業CD "
	xSql = xSql & "   and M_店舗.店舗CD = M_店舗詳細.店舗CD "	
	xSql = xSql & " where (case when M_店舗詳細.ASPITデータ終了日付<>'9999/99/99' "
	xSql = xSql & "       then CONVERT(varchar,DATEADD(month,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	xSql = xSql & "       else '9999/99/99' end)>='" & apstrGatsudoFr & "'"		
	xSql = xSql & "   and FCｵｰﾅｰ企業CD=" & apFranchiseeCd
	xSql = xSql & " UNION SELECT M_店舗.企業CD,RIGHT('0000000' + CONVERT(VARCHAR,M_店舗.企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4)"
	xSql = xSql & ",100000+発注分類CD,'(業態)'+発注分類名称 FROM M_店舗"
	xSql = xSql & " INNER JOIN M_在庫ｺﾝﾄﾛｰﾙ" 
	xSql = xSql & " ON M_店舗.企業CD=M_在庫ｺﾝﾄﾛｰﾙ.企業CD" 
	xSql = xSql & " INNER JOIN M_業態発注分類" 
	xSql = xSql & " ON M_店舗.企業CD=M_業態発注分類.企業CD" 
	xSql = xSql & " AND M_店舗.業態CD=M_業態発注分類.業態CD" 
	xSql = xSql & " left join M_企業修正 "
	xSql = xSql & "   on  M_店舗.企業CD = M_企業修正.企業CD"
	xSql = xSql & " left join M_店舗詳細 "
	xSql = xSql & "   on  M_店舗.企業CD = M_店舗詳細.企業CD "
	xSql = xSql & "   and M_店舗.店舗CD = M_店舗詳細.店舗CD "	
	xSql = xSql & " where (case when M_店舗詳細.ASPITデータ終了日付<>'9999/99/99' "
	xSql = xSql & "       then CONVERT(varchar,DATEADD(month,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	xSql = xSql & "       else '9999/99/99' end)>='" & apstrGatsudoFr & "'"		
	xSql = xSql & "   and FCｵｰﾅｰ企業CD=" & apFranchiseeCd
	xSql = xSql & " ORDER BY 1,2,3"
	
	apBunruiResult=cfMkArraySearchData(xSql,apintBunruiCnt,apstrBunrui,false)
	
	select case apBunruiResult
	case SQL_SUCCESS
	case SQL_DATA_NONE
	    afGetHattyuuBunrui = true
	    exit function
	case SQL_NG
	'エラー
		call asErrorHTML(99)
		call csOutputLogTxt(err.number, "afGetHattyuuBunrui(list.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPrcId)
		exit function
	end select
	
    '親子ドロップダウンリスト用配列作成
	cgstrThirdValueNm = "valBunrui"										'発注分類リストボックスVALUE JAVA格納配列名
	cgstrThirdTextNm = "txtBunrui"										'発注分類リストボックスTEXT JAVA格納配列名
	cgstrThirdCountNm = "cntBunrui"										'発注分類リスト親毎カウント JAVA格納配列名
	call csMoveArray(apstrBunrui,cgintThird)
	call csMakeThirdArray(apBunruiResult,apFranchiSerCnt,0,0,1,0,1,2,3)	'Java配列セット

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
'*  更新履歴　: 2004/09/21 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql	'SQL文

	afGetDaiBunrui = false
	
	'企業仕入先マスタからデータ取得
	xSql = " SELECT M_大分類.企業CD,M_大分類.大分類CD"
	xSql = xSql & ",大分類名称 FROM M_大分類"
	xSql = xSql & " INNER JOIN M_在庫ｺﾝﾄﾛｰﾙ" 
	xSql = xSql & " ON M_大分類.企業CD=M_在庫ｺﾝﾄﾛｰﾙ.企業CD" 
	xSql = xSql & " WHERE M_大分類.企業CD IN "
	xSql = xSql & " (SELECT 企業CD FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & apFranchiseeCd & " GROUP BY 企業CD)"
	xSql = xSql & " ORDER BY 1,2"

	apDaiBunruiResult=cfMkArraySearchData(xSql,apintDaiBunruiCnt,apstrDaiBunrui,false)
	
	select case apDaiBunruiResult
	case SQL_SUCCESS
	case SQL_DATA_NONE
		call asErrorHTML(4)
		exit function
	case SQL_NG
	'エラー
		call asErrorHTML(99)
		call csOutputLogTxt(err.number, "afGetDaiBunrui(list.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPrcId)
		exit function
	end select

    '親子ドロップダウンリスト用配列作成
	cgstrSecondValueNm	= "valDBunrui"								    '大分類リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtDBunrui"									'大分類リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntDBunrui"								    '大分類リストカウント JAVA格納配列名
	call csMoveArray(apstrDaiBunrui,cgintSecond)					    '配列セット(大分類)
	call csMakeSecondArray(apDaiBunruiResult,apFranchiSerCnt,0,0,1,2)	'Java配列セット
	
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
'*  更新履歴　: 2004/09/21Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql	'SQL文

	afGetTyuuBunrui = false
	
	if apintDaiBunruiCnt <> 0 then
	    '中分類マスタからデータ取得
		xSql = "  SELECT M_大分類.企業CD,M_大分類.大分類CD"
		xSql = xSql & ",中分類CD,中分類名称 FROM M_大分類"
		xSql = xSql & " INNER JOIN M_在庫ｺﾝﾄﾛｰﾙ" 
		xSql = xSql & " ON M_大分類.企業CD=M_在庫ｺﾝﾄﾛｰﾙ.企業CD" 
		xSql = xSql & " INNER JOIN M_中分類" 
		xSql = xSql & " ON M_大分類.企業CD=M_中分類.企業CD" 
		xSql = xSql & " AND M_大分類.大分類CD=M_中分類.大分類CD" 
		xSql = xSql & " WHERE M_大分類.企業CD IN "
		xSql = xSql & " (SELECT 企業CD FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & apFranchiseeCd & " GROUP BY 企業CD)"
		xSql = xSql & " ORDER BY 1,2,3"
		
		apChuBunruiResult = cfMkArraySearchData(xSql,apintChuBunruiCnt,apstrChuBunrui,false)
		
	    select case apChuBunruiResult
	    case SQL_SUCCESS
	    case SQL_DATA_NONE
	    case SQL_NG
	    'エラー
	    	call asErrorHTML(99)
			call csOutputLogTxt(err.number, "afGetTyuuBunrui(list.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPrcId)
	    	exit function
	    end select
	
		'親子ドロップダウンリスト用配列作成
		cgstrThirdValueNm = "valCBunrui"										'中分類リストボックスVALUE JAVA格納配列名
		cgstrThirdTextNm = "txtCBunrui"											'中分類リストボックスTEXT JAVA格納配列名
		cgstrThirdCountNm = "cntCBunrui"										'中分類リスト親毎カウント JAVA格納配列名
		call csMoveArray(apstrChuBunrui,cgintThird)
		call csMakeThirdArray(apChuBunruiResult,apFranchiSerCnt,0,0,1,0,1,2,3)	'Java配列セット
    end if
    
	afGetTyuuBunrui = true
	
End function

Sub asMakeHTML()
'************************************************************************
'*  関数名　　: Sub asMakeHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/09/21Ver 001 版数を001とする  by 山村
'*            : 2009/06/05 Rev 9.6.4 分類別棚卸対応 by 大庭
'************************************************************************
Dim xIdx
%>
	<!--HTML本文開始-->
	<body onload="frmSearch.radKensakuJyouken[0].focus();afGetYoubi();asSetKensu();
	csChgSecondListValue(frmSearch.selTenpo,frmSearch.selkigyo.selectedIndex,null,false,false,valTenpo,txtTenpo,cntTenpo);
	csChgSecondListValue(frmSearch.selDaiBunrui,frmSearch.selkigyo.selectedIndex,null,false,true,valDBunrui,txtDBunrui,cntDBunrui);
	csChgThirdListValue(frmSearch.selBumon,frmSearch.selkigyo.selectedIndex,frmSearch.selTenpo.selectedIndex,null,false,false,false,valBumon,txtBumon,cntBumon,1);
	csChgThirdListValue(frmSearch.selBunrui,frmSearch.selkigyo.selectedIndex,frmSearch.selTenpo.selectedIndex,null,false,false,false,valBunrui,txtBunrui,cntBunrui,1);
	csChgThirdListValue(frmSearch.selChuBunrui,frmSearch.selkigyo.selectedIndex,frmSearch.selDaiBunrui.selectedIndex,null,false,true,true,valCBunrui,txtCBunrui,cntCBunrui,1);
    "
    onunload="afjWinClose()">
    <form action="../ggf200/meisai.asp" method="post" name="frmSearch" target="fraMeisai" onsubmit="return false">
	
	<!--検索条件-->
	<table width="660px" border="1" cellspacing="1" cellpadding="1" align="center" bordercolor="<% = GG_TABLE_BORDERCOLOR %>" bordercolordark="<% = GG_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GG_TABLE_BORDERCOLORLIGHT %>">
	<tr height="23px">
	    <td nowrap width="80px" rowspan="2" bgcolor="<% = GG_TABLE_TITLE %>">
	    	<font color="white">検索条件</font></td>
		<td nowrap width="230px" bgcolor="<% = GG_TABLE_FIELD %>">
			<input type="radio" name="radKensakuJyouken" value="0" checked onclick="frmSearch.radKensakuJyouken.value=this.value;">コード順
			<input type="radio" name="radKensakuJyouken" value="1" onclick="frmSearch.radKensakuJyouken.value=this.value;">分類順</td>				
		<td nowrap width="80px" bgcolor="<% = GG_TABLE_TITLE %>"><font color="white">表示件数</font></td> 
		<td nowrap bgcolor="<% = GG_TABLE_FIELD %>" align="left"  colspan="1">
			<select name="selKensu" style="WIDTH:50px" size="1" onchange="asSetDispCnt(this.value);">
			<option value="5">5</option>
			<option value="10">10</option>
			<option value="15">15</option>
			<option value="20" selected>20</option>
			<option value="25">25</option>
			<option value="42">42</option>
			<option value="50">50</option>
			<option value="100">100</option>
			</select></td>
		<td nowrap bgcolor="<% = GG_TABLE_FIELD %>" align="center"  colspan="1">
			<input type="button" value="入力リセット" style="HEIGHT:20x;  WIDTH:100%" id="reset1" name="btnReset" onclick="reset();afSetDefault();"></td></tr>
	<tr height="23px">
		<td nowrap bgcolor="<% = GG_TABLE_FIELD %>" colspan="1">
			<input type="radio" name="radKensakuJyouken2" value="0" onclick="frmSearch.radKensakuJyouken2.value=this.value;">未入力
			<input type="radio" name="radKensakuJyouken2" value="1" onclick="frmSearch.radKensakuJyouken2.value=this.value;">入力済
			<input type="radio" name="radKensakuJyouken2" value="2" checked onclick="frmSearch.radKensakuJyouken2.value=this.value;">全て</td>
    <!--食材ｺｰﾄﾞ-->
	    <td width="80px" nowrap bgcolor="<% = GG_TABLE_TITLE %>"><font color="white">食材ｺｰﾄﾞ</font></td>
	    <td nowrap valign="top" bgcolor="<% = GG_TABLE_FIELD %>" colspan="2">        
			<input type="radio" name="radSyokuzaiCd" value="0" checked>非表示
			<input type="radio" name="radSyokuzaiCd" value="1">表示</td></tr>
	<!--棚卸日-->
	<tr height="23px">
		<td nowrap width="80px" bgcolor="<% = GG_TABLE_TITLE %>">
			<font color="white">棚卸実施日</font></td>
		<td nowrap width="230px" bgcolor="<% = GG_TABLE_FIELD %>" colspan="4">
<%
	call afCretHtmlDate
%>
		</td></tr>
	<!--企業データ-->
	<tr height="23px"> 
		<td nowrap bgcolor="<% = GG_TABLE_TITLE %>"><font color="white">企業名</font></td> 
		<td nowrap bgcolor="<% = GG_TABLE_FIELD %>">
			<select name="selkigyo" style="WIDTH:100%" size="1" onchange="csChgSecondListValue(frmSearch.selTenpo,frmSearch.selkigyo.selectedIndex,null,false,false,valTenpo,txtTenpo,cntTenpo);
					   csChgSecondListValue(frmSearch.selDaiBunrui,frmSearch.selkigyo.selectedIndex,null,false,true,valDBunrui,txtDBunrui,cntDBunrui);
			           csChgThirdListValue(frmSearch.selBumon,frmSearch.selkigyo.selectedIndex,frmSearch.selTenpo.selectedIndex,null,false,false,false,valBumon,txtBumon,cntBumon,1);
			           csChgThirdListValue(frmSearch.selBunrui,frmSearch.selkigyo.selectedIndex,frmSearch.selTenpo.selectedIndex,null,false,false,false,valBunrui,txtBunrui,cntBunrui,1);
			           csChgThirdListValue(frmSearch.selChuBunrui,frmSearch.selkigyo.selectedIndex,frmSearch.selDaiBunrui.selectedIndex,null,false,true,true,valCBunrui,txtCBunrui,cntCBunrui,1);
			           ajSetTanaorosi();afGetYoubi();afjWinClose();">
<%
	 call csMakeList(apFranchiSer,0,1,null,false,apFranchiSerCnt) 
%>
			</select></td>
	<!--店舗データ-->
		<td nowrap bgcolor="<% = GG_TABLE_TITLE %>"><font color="white">店舗名</font></td> 
		<td nowrap bgcolor="<% = GG_TABLE_FIELD %>" width="200px">
			<select name="selTenpo" style="WIDTH:100%" size="1" onchange="afChgTenpo();">
			</select></td>
		<td nowrap bgcolor="<% = GG_TABLE_FIELD %>">	
			<input type="button" value="店舗検索" style="HEIGHT:20x; WIDTH:100%" 
			 onclick="csOpenTenpoSubWinSFC('frmSearch.selTenpo',<%=apFranchiseeCd%>,'<%=apstrGatsudoFr%>',frmSearch.selkigyo.value,1,9,'afChgTenpo()')" >
		</td>
	</tr>   
	<tr height="23px"> 
    <!--部門名-->
		<td nowrap bgcolor="<% = GG_TABLE_TITLE %>"><font color="white">部門名</font></td>
		<td nowrap bgcolor="<% = GG_TABLE_FIELD %>">
			<select name="selBumon" style="WIDTH:100%" size="1">
			</select></td>
    <!--発注分類-->
		<td nowrap bgcolor="<% = GG_TABLE_TITLE %>"><font color="white">発注分類</font></td> 
		<td nowrap bgcolor="<% = GG_TABLE_FIELD %>" colspan="2">
			<select name="selBunrui" style="WIDTH:100%" size="1">
			</select></td></tr>
    <tr height="23px">
    <!--食材大分類-->
	    <td width="80px" nowrap bgcolor="<% = GG_TABLE_TITLE %>"><font color="white">食材大分類</font></td>
	    <td nowrap valign="top" bgcolor="<% = GG_TABLE_FIELD %>">
	        <select name="selDaiBunrui" style="WIDTH:100%" size="1" onchange="csChgThirdListValue(frmSearch.selChuBunrui,frmSearch.selkigyo.selectedIndex,frmSearch.selDaiBunrui.selectedIndex,null,false,true,true,valCBunrui,txtCBunrui,cntCBunrui,1);">
	        </select></td>
    <!--食材中分類-->
	    <td width="80px" nowrap bgcolor="<% = GG_TABLE_TITLE %>"><font color="white">食材中分類</font></td>
	    <td nowrap valign="top" bgcolor="<% = GG_TABLE_FIELD %>" colspan="2">
	        <select name="selChuBunrui" style="WIDTH:100%" size="1">
	        </select></td></tr>
<%
	if apstrKigyoInfo(1,0) = "1" and apstrKigyoInfo(0,0) = "0" then '入力状況ﾁｪｯｸ使用区分：使用する　かつ　分類別棚卸を行わない
%>	        
    <!--入力状況-->
	    <td width="80px" nowrap bgcolor="<% = GG_TABLE_TITLE %>"><font color="white">入力状況</font></td>
	    <td nowrap valign="top" bgcolor="<% = GG_TABLE_FIELD %>" colspan="4">
		<!--<input type="radio" name="radNyuryokuJokyo" value="0" onclick="frmSearch.radNyuryokuJokyo.value=this.value;">未入力(在庫有り)
			<input type="radio" name="radNyuryokuJokyo" value="1" onclick="frmSearch.radNyuryokuJokyo.value=this.value;">数量不整合
			<input type="radio" name="radNyuryokuJokyo" value="2" checked onclick="frmSearch.radNyuryokuJokyo.value=this.value;">全て</td></tr> -->
            <input type="checkbox" name="chkMinyuryokuHyouji" value="1" onclick="if(this.checked){hidMinyuryokuHyouji.value=1;}else{hidMinyuryokuHyouji.value=0;};">
            発注分類「未設定」で未入力（在庫有り）の食材は常に表示</td></tr> 
            <input type="hidden" name="hidMinyuryokuHyouji" value="0"/>
<%
	end if
%>	        
	</table>	
<%
	for xIdx=0 to ubound(apFranchiSer,2)
		if apFranchiSer(13,xIdx)="" then
%>
	<input type="hidden" name="hidDefY" value="0000">
	<input type="hidden" name="hidDefM" value="00">
	<input type="hidden" name="hidDefD" value="00">
<%
		else
%>
	<input type="hidden" name="hidDefY" value="<%=left(apFranchiSer(13,xIdx),4)%>">
	<input type="hidden" name="hidDefM" value="<%=mid(apFranchiSer(13,xIdx),6,2)%>">
	<input type="hidden" name="hidDefD" value="<%=right(apFranchiSer(13,xIdx),2)%>">
<%
		end if
	next
%>
	<input type="hidden" name="hidRcdNumber" value="0">
	<input type="hidden" name="hidKensakuHoukou" value="0">
	<input type="hidden" name="hidUpFlg" value="0">
	<input type="hidden" name="hidTankaUpdFlg" value="0">
	</form>
	
</body>
</html>
<%
End Sub


function afCretHtmlDate()
'************************************************************************
'*  関数名　　: function afCrtHtml_InputDate()
'*  版数　　　: 001
'*  機能概要　: 日付入力部のHtml作成
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　: デフォルトをシステム日付とする
'*  更新履歴　: 2002/01/18 Ver 001 版数を001とする  by 田代
'************************************************************************
Dim xIdx

Dim xNow            'システム日付
Dim xNow_Year       'システム日付(年)
Dim xNow_Month      'システム日付(月)
Dim xNow_Day        'システム日付(日)
Dim xNow_Week       'システム日付(曜日)

Dim xDef_Year      'ﾌﾞﾗﾝｸ(年)
Dim xDef_Month     'ﾌﾞﾗﾝｸ(月)
Dim xDef_Day       'ﾌﾞﾗﾝｸ(日)
Dim xDef_Week      'ﾌﾞﾗﾝｸ(曜日)
    
    'システム日付の取得
	xNow = now
	xNow_Year = DatePart("yyyy",xNow) 
	xNow_Month = DatePart("m",xNow) 
	xNow_Day = DatePart("d",xNow) 
	xNow_Week = "(" & Format(xNow,"aaa") & ")"
	'ﾃﾞﾌｫﾙﾄ日付の取得
	if apFranchiSer(13,0) <> "" then
		xDef_Year = DatePart("yyyy",apFranchiSer(13,0)) 
		xDef_Month = DatePart("m",apFranchiSer(13,0)) 
		xDef_Day = DatePart("d",apFranchiSer(13,0)) 
		xDef_Week = "(" & Format(apFranchiSer(13,0),"aaa") & ")"
	else
		xDef_Year = ""
		xDef_Month = "" 
		xDef_Day = ""
		xDef_Week = "&nbsp;"
	end if
	
	'年Fromセット%>
	 	<select size="1" id="idYear" name="selYear" style="HEIGHT: 20px; WIDTH: 55px" onChange="afGetYoubi();">
	 			<option value="0000"></option>
<%
	 	for xIdx = xNow_Year-ZAIKO_YEARRANGE to xNow_Year
	 		if xIdx = xDef_Year then		%>
	 			<option value="<%=xIdx%>" selected><%=xIdx%></option><%
	 		else
	 		%>	<option value="<%=xIdx%>"><%=xIdx%></option><%
	 		end if			
	 	next 
%>
	 	</select>年
<%			
		'月Fromセット%>
	 	<select size="1" id="idMonth" name="selMonth" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubi();">
	 			<option value="00"></option>
<%
	 	for xIdx = 1 to  12
	 		if xIdx =xDef_Month then	%>
	 			<option value="<%=cfZeroFmt(xIdx,2)%>" selected><%=xIdx%></option><%
	 		else
	 		%>	<option value="<%=cfZeroFmt(xIdx,2)%>"><%=xIdx%></option><%
	 		end if			
	 	next 
%>
	 	</select>月
<%
		'日Fromセット%>
	 	<select size="1" id="idDay" name="selDay" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubi();">
	 			<option value="00"></option>
<%
	 	for xIdx = 1 to  31
	 		if xIdx = xDef_Day then	%>
	 			<option value="<%=cfZeroFmt(xIdx,2)%>" selected><%=xIdx%></option><%
	 		else
	 			%><option value="<%=cfZeroFmt(xIdx,2)%>"><%=xIdx%></option><%
	 		end if			
	 	next 
%>
	 	</select>日
	 	<font id="lblYoubi" name="YoubiFrom"><%=xDef_Week%></font>
<%
end function
   

Sub asErrorHTML(apintError)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/09/21Ver 001 版数を001とする  by 山村
'*  　　　　　: Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "../ggf200/error.asp?errorCd=<% = apintError %>";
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
	frmSearch.radKensakuJyouken[0].focus();afGetYoubi();asSetKensu();
	csChgSecondListValue(frmSearch.selTenpo,frmSearch.selkigyo.selectedIndex,null,false,false,valTenpo,txtTenpo,cntTenpo);
	csChgSecondListValue(frmSearch.selDaiBunrui,frmSearch.selkigyo.selectedIndex,null,false,true,valDBunrui,txtDBunrui,cntDBunrui);
	csChgThirdListValue(frmSearch.selBumon,frmSearch.selkigyo.selectedIndex,frmSearch.selTenpo.selectedIndex,null,false,false,false,valBumon,txtBumon,cntBumon,1);
	csChgThirdListValue(frmSearch.selBunrui,frmSearch.selkigyo.selectedIndex,frmSearch.selTenpo.selectedIndex,null,false,false,false,valBunrui,txtBunrui,cntBunrui,1);
	csChgThirdListValue(frmSearch.selChuBunrui,frmSearch.selkigyo.selectedIndex,frmSearch.selDaiBunrui.selectedIndex,null,false,true,true,valCBunrui,txtCBunrui,cntCBunrui,1);

}

//棚卸日の設定
function ajSetTanaorosi()
{
	frmSearch.selYear.value=frmSearch.hidDefY[frmSearch.selkigyo.selectedIndex].value;
	frmSearch.selMonth.value=frmSearch.hidDefM[frmSearch.selkigyo.selectedIndex].value;
	frmSearch.selDay.value=frmSearch.hidDefD[frmSearch.selkigyo.selectedIndex].value;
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
    var apstrDate = frmSearch.selYear.value + "/" + frmSearch.selMonth.value

    //編集中の場合、編集内容を破棄するか確認
    if (frmSearch.hidUpFlg.value == "1"){
        if (confirm("変更された内容が無効になります。よろしいですか？")==false){
            return false;
        }
    }

	//棚卸日の妥当性チェック
	if (asChkDate(frmSearch.selYear,frmSearch.selMonth,frmSearch.selDay)==false){return false;}

    apstrDate = apstrDate + "/" + frmSearch.selDay.value;
    
    //未来日付は指定できない
    if (apstrDate > "<%=Format(now,"yyyy/mm/dd")%>"){
        alert("未来日付は指定できません");
        return false;
    }
    parent.fraCommand.imgKensaku.setAttribute("disabled", true);
    parent.fraCommand.imgKoushin.setAttribute("disabled", true);
    parent.fraCommand.imgUpLoad.setAttribute("disabled", true);
	parent.fraCommand.imgKensaku.src="../images/kensakukaishi_disable.gif";
	parent.fraCommand.imgUpLoad.src="../images/upload_disable.gif";
	parent.fraCommand.imgKoushin.src="../images/koushin_disable.gif";

	//frmSearch.submit();
}

//日付妥当性チェック
function asChkDate(apstrYear,apstrMonth,apstrDay)
{
	//日付チェック
	<% csChkDate "apstrYear","apstrMonth","apstrDay" %>
}

//店舗選択変更時処理
function afChgTenpo(){

	csChgThirdListValue(frmSearch.selBumon,frmSearch.selkigyo.selectedIndex,frmSearch.selTenpo.selectedIndex,null,false,false,false,valBumon,txtBumon,cntBumon,1);
	csChgThirdListValue(frmSearch.selBunrui,frmSearch.selkigyo.selectedIndex,frmSearch.selTenpo.selectedIndex,null,false,false,false,valBunrui,txtBunrui,cntBunrui,1);
}
//店舗検索ウィンドウclose
function afjWinClose(){
	if(window.subWin){
		window.subWin.close();
	}
}
//-->

</script>