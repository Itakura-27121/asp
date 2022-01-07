
<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>

<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common_t/include.asp"-->

<%
'************************************************************************
'*  ファイル名　　: list.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 検索部を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2004/09/22 Ver 001 版数を001とする  by 山村
'* 　             : 2008/07/07 Rev 8.7.7 棚卸単位変換対応 by 大庭
'*                : 2009/06/05 Rev 9.6.4 分類別棚卸対応 by 大庭
'*                : Rev 11.9.8 部門取得時に終了日を見るように修正 by 神田
'*			      : Rev 11.12.8 単価洗替え対応 by 酒匂
'*			      : Rev 13.11.6 棚卸制御対応 by 原田
'*		　　　　　: Rev 14.1.20 入力状況チェック機能追加 by 酒匂
'*		　　　　　: Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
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
    function asSetDispCnt(chkNo) {
        csSetCookie("DefaultKensu", chkNo);
    }
    //デフォルト表示順設定
    function asSetKensu() {
        var jchkNo
        jchkNo = csGetCookie("DefaultKensu");
        if (jchkNo == "") { jchkNo = 10 }
        frmSearch.selKensu.value = jchkNo;
    }

//-->
</script>
</head>

<%
'変数宣言
Dim aplngKigyoCd			        '所属企業コード
Dim aplngTenpoCd			        '所属店舗コード
Dim apintTenpoKbn			        '所属店舗区分
Dim apstrKigyoInfo()				'企業取得配列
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

Dim apstrSessionID                  'セッションID   
Dim apstrSysDate                    'システム日付
Dim apstrPrcId						'プロジェクトID
Dim apstrGatsudoFr

Dim apInitDate                      '初期棚卸実施日     --Rev 13.11.6

Dim apCheckUseFlg                   '入力チェック機能を使う：1　使わない：0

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

	aplngKigyoCd = Session("wk_ComCD")		'企業CD
	aplngTenpoCd = Session("wk_BrcCD")		'店舗CD
	apstrSysDate = Format(now,"yyyy/mm/dd") 'システム日付
	apstrPrcId   = SESSION("PROCID")

	'企業情報取得
	if Not(afGetKigyoM()) then exit sub
	
	'店舗マスタの情報取得
	if Not(afGetTenpo()) then exit sub
	
	'部門マスタの情報取得
'	if Not(afGetBumon()) then exit sub
	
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
'*          　: Rev 13.11.6 取得項目（棚卸制御区分、棚卸日設定区分）追加 by 原田
'*			　: Rev 14.1.20 入力状況チェック機能追加 by 酒匂
'************************************************************************
Dim xSql 
Dim xResult
Dim xIdx
Dim xCol
Dim xGetumatu
Dim xYobi
Dim xNow
Dim xDay
Dim xStartDay
Dim xEndDay
Dim xStartDay2
Dim xEndDay2
Dim xInfoTbl()
Dim xInfoCnt
	
	afGetKigyoM = false	'戻値初期化
	
	'SQL文作成
	xSql = " SELECT M_企業.企業CD,M_企業.企業略称,決算日,月度ﾌﾗｸﾞ,棚卸日表示区分"
	xSql = xSql & ",曜日棚卸区分1,曜日棚卸区分2,曜日棚卸区分3,曜日棚卸区分4,曜日棚卸区分5"
    xSql = xSql & ",曜日棚卸区分6,曜日棚卸区分7,月末棚卸区分,'' AS 棚卸日,締年月,Tbl_店舗.店舗区分, 棚卸制御区分, 棚卸日設定区分,分類別棚卸区分"
    xSql = xSql & ",入力状況ﾁｪｯｸ使用区分,棚卸ｶﾚﾝﾀﾞｰ使用区分 FROM M_企業"                    '--Rev 13.11.6
	xSql = xSql & " INNER JOIN (SELECT 企業CD,店舗区分 FROM M_店舗 WHERE 企業CD=" & aplngKigyoCd & " AND 店舗CD=" & aplngTenpoCd & ") Tbl_店舗"
	xSql = xSql & " ON M_企業.企業CD=Tbl_店舗.企業CD"
	xSql = xSql & " INNER JOIN M_在庫ｺﾝﾄﾛｰﾙ" 
	xSql = xSql & " ON M_企業.企業CD=M_在庫ｺﾝﾄﾛｰﾙ.企業CD" 
	xSql = xSql & " GROUP BY M_企業.企業CD,M_企業.企業略称,決算日,月度ﾌﾗｸﾞ,棚卸日表示区分,締年月,Tbl_店舗.店舗区分"
	xSql = xSql & ",曜日棚卸区分1,曜日棚卸区分2,曜日棚卸区分3,曜日棚卸区分4,曜日棚卸区分5,曜日棚卸区分6,曜日棚卸区分7,月末棚卸区分,棚卸制御区分, 棚卸日設定区分,分類別棚卸区分,入力状況ﾁｪｯｸ使用区分,棚卸ｶﾚﾝﾀﾞｰ使用区分" '--Rev 13.11.6
	xSql = xSql & " ORDER BY 1" 

	'検索データの取得
	xResult = cfMkArraySearchData(xSql,xIdx,apstrKigyoInfo,false)		
	select case xResult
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
	apintTenpoKbn=apstrKigyoInfo(15,0)
	xNow=Format(now,"yyyy/mm/dd")
	
	for xIdx=0 to ubound(apstrKigyoInfo,2)
		'締年月が設定されていない場合→ｴﾗｰとする
		if apstrKigyoInfo(14,xIdx)=""then
			call asErrorHTML(5)
			exit function
		end if
		
		if apstrKigyoInfo(4,xIdx)="1" then	'棚卸日表示
		    '◆棚卸ｶﾚﾝﾀﾞｰ不使用時
		    If apstrKigyoInfo(20,xIdx)="0" then
			    xGetumatu=""
			    if apstrKigyoInfo(12,xIdx)="1" then	'月末棚卸有り
				    '直近月末の取得
				    Call csGetGetudo(xNow,apstrKigyoInfo(2,xIdx),apstrKigyoInfo(3,xIdx),apstrKigyoInfo(13,xIdx))
				    Call csGetGetudoDate(apstrKigyoInfo(13,xIdx),apstrKigyoInfo(2,xIdx),apstrKigyoInfo(3,xIdx),xDay,xGetumatu)
				    if xGetumatu<>xNow then
					    xGetumatu=Format(DateAdd("d",-1,xDay),"yyyy/mm/dd")
				    end if
			    end if
			    apstrKigyoInfo(13,xIdx)=xGetumatu
			    for xCol=0 to 6
				    xYobi = Datepart("w",DateAdd("d",xCol*-1-CInt(apstrKigyoInfo(17,0)),xNow))
				    if apstrKigyoInfo(cint(xYobi)+4,xIdx) = "1" then	'nowが棚卸区分=1か？
					    xDay = Format(DateAdd("d",xCol*-1-CInt(apstrKigyoInfo(17,0)),now),"yyyy/mm/dd")
					    if xGetumatu<xDay then
						    apstrKigyoInfo(13,xIdx)=xDay
						    exit for
					    end if
				    end if		
			    next
			    if apstrKigyoInfo(14,xIdx)<>"" then
			    '締処理が行われている場合(最終締日と棚卸日の比較)
				    Call csGetGetudoDate(apstrKigyoInfo(14,xIdx),apstrKigyoInfo(2,xIdx),apstrKigyoInfo(3,xIdx),xDay,xGetumatu)
				    if xGetumatu>=apstrKigyoInfo(13,xIdx) then
					    apstrKigyoInfo(13,xIdx)=""		'初期化(初期表示無し)
				    end if
			    end if
			Else
            '◆棚卸ｶﾚﾝﾀﾞｰ使用時
            
                '■月度開始日～月度終了日を取得
                Call csGetGetudoDate(DateAdd("m", "1", apstrKigyoInfo(14,xIdx)),apstrKigyoInfo(2,xIdx),apstrKigyoInfo(3,xIdx), xStartDay, xEndDay)
                Call csGetGetudoDate(DateAdd("m", "2", apstrKigyoInfo(14,xIdx)),apstrKigyoInfo(2,xIdx),apstrKigyoInfo(3,xIdx), xStartDay2, xEndDay2)            
                
                xSql = ""
                xSql = xSql & " SELECT ISNULL(MAX(M_棚卸ｶﾚﾝﾀﾞｰ.棚卸日),'" & xNow & "')"
                xSql = xSql & " FROM M_棚卸ｶﾚﾝﾀﾞｰ"
	            xSql = xSql & " WHERE "
                xSql = xSql & " M_棚卸ｶﾚﾝﾀﾞｰ.企業CD = " & aplngKigyoCd
                If apstrKigyoInfo(20,xIdx) = "1" Then     '企業単位
                    xSql = xSql & " AND M_棚卸ｶﾚﾝﾀﾞｰ.店舗CD = 0"
                Else                                          '店舗単位
                    xSql = xSql & " AND M_棚卸ｶﾚﾝﾀﾞｰ.店舗CD = " & aplngTenpoCd
                End If
                xSql = xSql & " AND M_棚卸ｶﾚﾝﾀﾞｰ.棚卸日 BETWEEN '" & xStartDay & "' AND '" & xEndDay2 & "' " 
                xSql = xSql & " AND M_棚卸ｶﾚﾝﾀﾞｰ.棚卸日 <'" & xNow & "'"
                
                Select Case cfMkArraySearchData(xSql, xInfoCnt, xInfoTbl, false)
		            Case SQL_SUCCESS
                        apstrKigyoInfo(13,xIdx)=xInfoTbl(0,0)		    
		            Case SQL_DATA_NONE
			            apstrKigyoInfo(13,xIdx)=xNow
		            Case Else
			            Call csOutputLogTxt(Err.Number, "DateCheck(common_meisai.asp) " & Err.Description & "：" & xSql, "Error", "GGF209")
			            Call asErrorHTML(99)
			            Exit Function
	            End Select   
            
			End If
		else
			apstrKigyoInfo(13,xIdx)=""
		end if
	next
	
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
	xSql = " SELECT 決算日,月度ﾌﾗｸﾞ FROM M_企業 WHERE 企業CD=" & aplngKigyoCd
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
	xSql = " SELECT M_店舗.店舗CD,M_店舗.店舗名称 FROM M_店舗"
	xSql = xSql & " left join M_企業修正 "
	xSql = xSql & "   on  M_店舗.企業CD = M_企業修正.企業CD"
	xSql = xSql & " left join M_店舗詳細 "
	xSql = xSql & "   on  M_店舗.企業CD = M_店舗詳細.企業CD "
	xSql = xSql & "   and M_店舗.店舗CD = M_店舗詳細.店舗CD "	
	xSql = xSql & " where (case when M_店舗詳細.ASPITデータ終了日付<>'9999/99/99' "
	xSql = xSql & "       then CONVERT(varchar,DATEADD(month,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	xSql = xSql & "       else '9999/99/99' end)>='" & apstrGatsudoFr & "'"	
	xSql = xSql & "   AND M_店舗.企業CD=" & aplngKigyoCd

	if cstr(apintTenpoKbn)<>"1" then
		xSql = xSql & " AND M_店舗.店舗CD=" & aplngTenpoCd
	end if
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
'************************************************************************
Dim xSql				'SQL文

	afGetBumon = false
	
	xSql = " SELECT M_店舗.店舗CD"
	xSql = xSql & ",0,'未設定' FROM M_店舗"
	xSql = xSql & " WHERE M_店舗.企業CD=" & aplngKigyoCd
	if cstr(apintTenpoKbn)<>"1" then
		xSql = xSql & " AND M_店舗.店舗CD=" & aplngTenpoCd
	end if
	xSql = xSql & " UNION SELECT M_店舗.店舗CD"
	xSql = xSql & ",部門CD,部門名称 FROM M_店舗"
	xSql = xSql & " INNER JOIN M_部門" 
	xSql = xSql & " ON M_店舗.企業CD=M_部門.企業CD" 
	xSql = xSql & " AND M_店舗.店舗CD=M_部門.店舗CD" 
	xSql = xSql & " WHERE M_店舗.企業CD=" & aplngKigyoCd
	xSql = xSql & " AND ISNULL(M_部門.終了日付,'9999/99/99') > = '" & Format(now,"yyyy/mm/dd") & "'"
	if cstr(apintTenpoKbn)<>"1" then
		xSql = xSql & " AND M_店舗.店舗CD=" & aplngTenpoCd
	end if
	xSql = xSql & " ORDER BY 1,2"

	apBumonResult=cfMkArraySearchData(xSql,apintBumonCnt,apstrBumon,false)
	select case apBumonResult
	case SQL_SUCCESS
	case SQL_DATA_NONE
	'検索データ無し
		call asErrorHTML(1)
		exit function
	case SQL_NG
	'エラー
		call asErrorHTML(99)
		call csOutputLogTxt(err.number, "afGetBumon(list.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPrcId)
		exit function
	end select

	if cstr(apintTenpoKbn)="1" then
	'本部起動の場合
		'親子ドロップダウンリスト用配列作成
		cgstrSecondValueNm	= "valBumon"								    '部門リストボックスVALUE JAVA格納配列名
		cgstrSecondTextNm = "txtBumon"										'部門リストボックスTEXT JAVA格納配列名
		cgstrSecondCountNm	= "cntBumon"								    '部門リストカウント JAVA格納配列名
		call csMoveArray(apstrTenpo,cgintFirst)								'配列セット(店舗)
		call csMoveArray(apstrBumon,cgintSecond)					        '配列セット(部門)
		call csMakeSecondArray(apBumonResult,apintTenpoCnt,0,0,1,2)			'Java配列セット
	end if
		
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
'************************************************************************
Dim xSql

	afGetHattyuuBunrui = false

	xSql = " SELECT M_店舗.店舗CD"
	xSql = xSql & ",発注分類CD,発注分類名称 FROM M_店舗"
	xSql = xSql & " INNER JOIN M_発注分類" 
	xSql = xSql & " ON M_店舗.企業CD=M_発注分類.企業CD" 
	xSql = xSql & " AND M_店舗.店舗CD=M_発注分類.店舗CD" 
	xSql = xSql & " WHERE M_店舗.企業CD=" & aplngKigyoCd
	if cstr(apintTenpoKbn)<>"1" then
		xSql = xSql & " AND M_店舗.店舗CD=" & aplngTenpoCd
	end if
	xSql = xSql & " UNION SELECT M_店舗.店舗CD"
	xSql = xSql & ",100000+発注分類CD,'(業態)'+発注分類名称 FROM M_店舗"
	xSql = xSql & " INNER JOIN M_業態発注分類" 
	xSql = xSql & " ON M_店舗.企業CD=M_業態発注分類.企業CD" 
	xSql = xSql & " AND M_店舗.業態CD=M_業態発注分類.業態CD" 
	xSql = xSql & " WHERE M_店舗.企業CD=" & aplngKigyoCd
	if cstr(apintTenpoKbn)<>"1" then
		xSql = xSql & " AND M_店舗.店舗CD=" & aplngTenpoCd
	end if
	xSql = xSql & " ORDER BY 1,2"
	
	apBunruiResult=cfMkArraySearchData(xSql,apintBunruiCnt,apstrBunrui,false)
	
	select case apBunruiResult
	case SQL_SUCCESS
	case SQL_DATA_NONE
		call asErrorHTML(6)
	    exit function
	case SQL_NG
	'エラー
		call asErrorHTML(99)
		call csOutputLogTxt(err.number, "afGetHattyuuBunrui(list.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPrcId)
		exit function
	end select

	if cstr(apintTenpoKbn)="1" then
	'本部起動の場合
		'親子ドロップダウンリスト用配列作成
		cgstrSecondValueNm	= "valBunrui"								    '発注分類リストボックスVALUE JAVA格納配列名
		cgstrSecondTextNm = "txtBunrui"										'発注分類リストボックスTEXT JAVA格納配列名
		cgstrSecondCountNm	= "cntBunrui"								    '発注分類リストカウント JAVA格納配列名
		call csMoveArray(apstrTenpo,cgintFirst)								'配列セット(店舗)
		call csMoveArray(apstrBunrui,cgintSecond)					        '配列セット(発注分類)
		call csMakeSecondArray(apBunruiResult,apintTenpoCnt,0,0,1,2)		'Java配列セット
	end if
	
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
	xSql = " SELECT M_大分類.大分類CD"
	xSql = xSql & ",大分類名称 FROM M_大分類"
	xSql = xSql & " WHERE M_大分類.企業CD=" & aplngKigyoCd
	xSql = xSql & " ORDER BY 1,2"

	apDaiBunruiResult=cfMkArraySearchData(xSql,apintDaiBunruiCnt,apstrDaiBunrui,false)
	
	select case apDaiBunruiResult
	case SQL_SUCCESS
	case SQL_DATA_NONE
		call asErrorHTML(4)
	case SQL_NG
	'エラー
		call asErrorHTML(99)
		call csOutputLogTxt(err.number, "afGetDaiBunrui(list.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPrcId)
		exit function
	end select
	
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
		xSql = "  SELECT M_大分類.大分類CD"
		xSql = xSql & ",中分類CD,中分類名称 FROM M_大分類"
		xSql = xSql & " INNER JOIN M_中分類" 
		xSql = xSql & " ON M_大分類.企業CD=M_中分類.企業CD" 
		xSql = xSql & " AND M_大分類.大分類CD=M_中分類.大分類CD" 
		xSql = xSql & " WHERE M_大分類.企業CD=" & aplngKigyoCd 
		xSql = xSql & " ORDER BY 1,2"
		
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
		cgstrSecondValueNm	= "valCBunrui"								    '大分類リストボックスVALUE JAVA格納配列名
		cgstrSecondTextNm = "txtCBunrui"									'大分類リストボックスTEXT JAVA格納配列名
		cgstrSecondCountNm	= "cntCBunrui"								    '大分類リストカウント JAVA格納配列名
		call csMoveArray(apstrDaiBunrui,cgintFirst)							'配列セット(店舗)
		call csMoveArray(apstrChuBunrui,cgintSecond)					    '配列セット(大分類)
		call csMakeSecondArray(apChuBunruiResult,apintDaiBunruiCnt,0,0,1,2)	'Java配列セット
	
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
'* 　         : 2008/07/07 Rev 8.7.7 店舗検索POPUP機能追加 by 大庭
'* 　         : Rev 13.11.6 棚卸日設定POPUP機能追加 by 原田
'************************************************************************
Dim xIdx
Dim xDate

%>
	<!--HTML本文開始-->
	<body onload="frmSearch.radKensakuJyouken[0].focus();afGetYoubi();asSetKensu();
<%	if cstr(apintTenpoKbn)="1" then	%>
	csChgSecondListValue(frmSearch.selBunrui,frmSearch.selTenpo.selectedIndex,null,false,false,valBunrui,txtBunrui,cntBunrui);
<%	end if	%>
	csChgSecondListValue(frmSearch.selChuBunrui,frmSearch.selDaiBunrui.selectedIndex,null,true,true,valCBunrui,txtCBunrui,cntCBunrui);
    "
    onunload="afjWinClose();">
    <form action="meisai.asp" method="post" name="frmSearch" target="fraMeisai" onsubmit="return false">

	<!--検索条件-->
	<table width="600px" border="1" cellspacing="1" cellpadding="1" align="center" bordercolor="<% = GG_TABLE_BORDERCOLOR %>" bordercolordark="<% = GG_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GG_TABLE_BORDERCOLORLIGHT %>">
	<tr height="23px">
	    <td nowrap width="80px" rowspan="2" bgcolor="<% = GG_TABLE_TITLE %>">
	    	<font color="white">検索条件</font></td>
		<td nowrap width="200px" bgcolor="<% = GG_TABLE_FIELD %>">
			<input type="radio" name="radKensakuJyouken" value="0" checked onclick="frmSearch.radKensakuJyouken.value=this.value;">コード順
			<input type="radio" name="radKensakuJyouken" value="1" onclick="frmSearch.radKensakuJyouken.value=this.value;">分類順</td>				
		<td nowrap width="80px" bgcolor="<% = GG_TABLE_TITLE %>"><font color="white">表示件数</font></td> 
		<td nowrap bgcolor="<% = GG_TABLE_FIELD %>" align="left">
			<select name="selKensu" style="WIDTH:50px" size="1" onchange="//asSetDispCnt(this.value);">
			<option value="5">5</option>
			<option value="10">10</option>
			<option value="15">15</option>
			<option value="20" selected>20</option>
			<option value="25">25</option>
			<option value="42">42</option>
			<option value="50">50</option>
			<option value="100">100</option>
			</select>&nbsp件</td>
		<td nowrap bgcolor="<% = GG_TABLE_FIELD %>" width="90px" align="center">	
			<input type="button" value="入力リセット" style="HEIGHT:20x; WIDTH:80px" id="reset1" name="btnReset" onclick="reset();afSetDefault();afjWinClose();"></td></tr>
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
		<td nowrap width="100px" bgcolor="<% = GG_TABLE_TITLE %>">
			<font color="white">棚卸実施日</font>
			<!-- Rev 13.11.6 -->
			<% 
			If apstrKigyoInfo(13,0) <> "" AND apstrKigyoInfo(16,0) <> "2" Then %>
			    <!-- (店舗ﾛｸﾞｲﾝ時、棚卸制御区分が"1(日付の変更可能)"の場合) OR (本部ﾛｸﾞｲﾝ時、棚卸制御区分が"0(制御しない)"以外の場合) OR (ジーﾛｸﾞｲﾝ時、棚卸制御区分が"0(制御しない)"以外の場合)表示 -->
		        <% If (Trim(Session("ComType")) = CON_TENPO AND apstrKigyoInfo(16,0) = "1") OR (Trim(Session("ComType")) = CON_HONBU AND apstrKigyoInfo(16,0) <> "0") OR (Trim(Session("ComType")) = 3 AND apstrKigyoInfo(16,0) <> "0") Then %> 
		            <img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle; cursor: pointer;" onclick="afPopupRunDateWindow();">
		        <% End If%>
            <% End If%>
        </td>
		<td nowrap width="230px" bgcolor="<% = GG_TABLE_FIELD %>" colspan="4">
<%
	call afCretHtmlDate
%>
		</td></tr>
<%	if cstr(apintTenpoKbn)="1" then	%>
	<tr height="23px"> 
	<!--店舗データ-->
		<td nowrap bgcolor="<% = GG_TABLE_TITLE %>"><font color="white">店舗名</font></td> 
		<td nowrap bgcolor="<% = GG_TABLE_FIELD %>" colspan="3">
			<select name="selTenpo" style="WIDTH:100%" size="1" onchange="afChgTenpo();">
<%
	 call csMakeList(apstrTenpo,0,1,null,false,apintTenpoCnt) 
%>
			</select></td> 
		<td nowrap bgcolor="<% = GG_TABLE_FIELD %>" width="90px" align="center">
		<input type="button" value="店舗検索" style="HEIGHT:20x; WIDTH:80px" name="btnTenpo" 
		onclick="csOpenTenpoSubWinS('frmSearch.selTenpo',<%=aplngKigyoCd%>,'<%=apstrGatsudoFr%>','afChgTenpo()')"> </td>
	</tr>  
	<%	end if	%>	
	<tr height="23px"> 
    <!--部門名-->
		<td nowrap bgcolor="<% = GG_TABLE_TITLE %>" style="display:none;"><font color="white">部門名</font></td>
		<td nowrap bgcolor="<% = GG_TABLE_FIELD %>" style="display:none;">
			<select name="selBumon" style="WIDTH:100%" size="1">
				<option value="0"></option>
			</select></td>
    <!--発注分類-->
		<td nowrap bgcolor="<% = GG_TABLE_TITLE %>"><font color="white">発注分類</font></td> 
		<td nowrap bgcolor="<% = GG_TABLE_FIELD %>" colspan="4">
			<select name="selBunrui" id="idSelBunrui" style="WIDTH:100%" size="1">
<%
	if cstr(apintTenpoKbn)<>"1" then	
		call csMakeList(apstrBunrui,1,2,null,false,apintBunruiCnt) 
	end if	
%>
			</select></td></tr>
    <tr height="23px">
    <!--食材大分類-->
	    <td width="80px" nowrap bgcolor="<% = GG_TABLE_TITLE %>"><font color="white">食材大分類</font></td>
	    <td nowrap valign="top" bgcolor="<% = GG_TABLE_FIELD %>">
	        <select name="selDaiBunrui" style="WIDTH:100%" size="1" 
			 onchange="csChgSecondListValue(frmSearch.selChuBunrui,frmSearch.selDaiBunrui.selectedIndex,null,true,true,valCBunrui,txtCBunrui,cntCBunrui);">
<%
	 call csMakeList(apstrDaiBunrui,0,1,null,true,apintDaiBunruiCnt) 
%>
	        </select></td>
    <!--食材中分類-->
	    <td width="80px" nowrap bgcolor="<% = GG_TABLE_TITLE %>"><font color="white">食材中分類</font></td>
	    <td nowrap valign="top" bgcolor="<% = GG_TABLE_FIELD %>" colspan="2">
	        <select name="selChuBunrui" style="WIDTH:100%" size="1">
	        </select></td></tr>       
<%
	'if apstrKigyoInfo(19,0) <> "0" and apstrKigyoInfo(18,0) = "0" then '入力状況ﾁｪｯｸ使用区分：使用する　かつ　分類別棚卸を行わない
	if apstrKigyoInfo(19,0) = "0"  then '暫定-非表示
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
	if apstrKigyoInfo(13,0)="" then
%>
	<input type="hidden" name="hidDefY" value="0000">
	<input type="hidden" name="hidDefM" value="00">
	<input type="hidden" name="hidDefD" value="00">
<%
	else
%>
	<input type="hidden" name="hidDefY" value="<%=left(apstrKigyoInfo(13,0),4)%>">
	<input type="hidden" name="hidDefM" value="<%=mid(apstrKigyoInfo(13,0),6,2)%>">
	<input type="hidden" name="hidDefD" value="<%=right(apstrKigyoInfo(13,0),2)%>">
<%
	end if
	if cstr(apintTenpoKbn)<>"1" then	
%>
	<input type="hidden" name="selTenpo" value="<%=aplngTenpoCd%>">
<%
	end if
%>
	<input type="hidden" name="hidRcdNumber" value="0">
	<input type="hidden" name="hidKensakuHoukou" value="0">
	<input type="hidden" name="hidUpFlg" value="0">
	<input type="hidden" name="hidTankaUpdFlg" value="0">
	<input type="hidden" name="hidSeigyo" value="<%=apstrKigyoInfo(16,0)%>">    <!-- Rev 13.11.6 -->
	</form>
	
	<!-- Rev 13.11.6 -->
	<form action="RunDate.asp" method="post" name="frmRunDateWindow" target="RunDateWindow">
	    <input type="hidden" name="hidPopKigyoCd" value=" <%= apstrKigyoInfo(2,0) %> ">
	    <input type="hidden" name="hidPopKessanDay" value=" <%= apstrKigyoInfo(2,0) %> ">
	    <input type="hidden" name="hidPopGetudoFlg" value=" <%= apstrKigyoInfo(3,0) %> ">
	    <input type="hidden" name="hidPopInitDate" value=" <%= apstrKigyoInfo(13,0) %> ">
	    <input type="hidden" name="hidPopSystemDate" value=" <%= apstrKigyoInfo(17,0) %> ">
	    <input type="hidden" name="hidPopTenpoCd">
	    <input type="hidden" name="hidPopBumonCd">
	</form>
</body>
</html>
<%
End Sub
%>

<%
function afCretHtmlDate()
'************************************************************************
'*  関数名　　: function afCrtHtml_InputDate()
'*  版数　　　: 001
'*  機能概要　: 日付入力部のHtml作成
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　: デフォルトをシステム日付とする
'*  更新履歴　: 2002/01/18 Ver 001 版数を001とする  by 田代
'*			  : Rev 13.11.6 表示制御 by 原田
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

'--------Rev 13.11.6------------------------------
Dim xDef_Date      'ﾌﾞﾗﾝｸ(算出日付-棚卸日設定区分)
Dim xDisabled      '表示制御
'-------------------------------------------------

    'システム日付の取得
	xNow = now
	xNow_Year = DatePart("yyyy",xNow) 
	xNow_Month = DatePart("m",xNow) 
	xNow_Day = DatePart("d",xNow) 
	xNow_Week = "(" & Format(xNow,"aaa") & ")"
	
	'ﾃﾞﾌｫﾙﾄ日付の取得
	if apstrKigyoInfo(13,0) <> "" then   
		xDef_Year = DatePart("yyyy",apstrKigyoInfo(13,0)) 
		xDef_Month = DatePart("m",apstrKigyoInfo(13,0)) 
		xDef_Day = DatePart("d",apstrKigyoInfo(13,0)) 
		xDef_Week = "(" & Format(apstrKigyoInfo(13,0),"aaa") & ")"
	else
		xDef_Year = ""
		xDef_Month = "" 
		xDef_Day = ""
		xDef_Week = "&nbsp;"
	end if
	
	'制御区分によって活性・非活性-------Rev 13.11.6-----
    If apstrKigyoInfo(16,0) = "2" Then
        xDisabled = "disabled"
    Else
        xDisabled = ""
    End If
    '---------------------------------------------------
    
	'年Fromセット%>
	 	<select size="1" id="idYear" name="selYear" style="HEIGHT: 20px; WIDTH: 55px" onChange="afGetYoubi();" <%= xDisabled %>>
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
	 	<select size="1" id="idMonth" name="selMonth" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubi();" <%= xDisabled %>>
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
	 	<select size="1" id="idDay" name="selDay" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubi();" <%= xDisabled %>>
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
%>


<%
Sub asErrorHTML(apintError)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/09/21Ver 001 版数を001とする  by 山村
'*          　: Rev 13.11.6 棚卸日が使用不可の場合に対応 by 原田
'*          　: Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	    function GotoError() {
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
var SubWin2;

//検索実行
function afSearch()
{
    if (afErrorChk() == false){return;}
    asSetDispCnt(frmSearch.selKensu.value);
	parent.fraList.frmSearch.hidUpFlg.value=0; 
    
	//Disable対応　--Rev 13.11.6
	if (parent.fraCommand.afIsEnabled(document.getElementById("selYear")) == false){
	    document.getElementById("selYear").removeAttribute("disabled")
	    document.getElementById("selMonth").removeAttribute("disabled")
	    document.getElementById("selDay").removeAttribute("disabled")

	    parent.fraList.frmSearch.submit();
	    
	    document.getElementById("selYear").setAttribute("disabled", true)
	    document.getElementById("selMonth").setAttribute("disabled", true)
	    document.getElementById("selDay").setAttribute("disabled", true)
	}else{
	    parent.fraList.frmSearch.submit();
    }
}

//初期値設定
function afSetDefault()
{
	frmSearch.radKensakuJyouken[0].focus();afGetYoubi();asSetKensu();
<%	if cstr(apintTenpoKbn)="1" then	%>
	csChgSecondListValue(frmSearch.selBunrui,frmSearch.selTenpo.selectedIndex,null,false,false,valBunrui,txtBunrui,cntBunrui);
<%	end if	%>
	csChgSecondListValue(frmSearch.selChuBunrui,frmSearch.selDaiBunrui.selectedIndex,null,true,true,valCBunrui,txtCBunrui,cntCBunrui);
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
	//発注分類選択チェック（本部用）
	var xIdx = frmSearch.elements["selBunrui"].selectedIndex;
	if(document.frmSearch.selBunrui.options[xIdx].value == -1 || document.frmSearch.selBunrui.options[xIdx].value == ""){
		alert("発注分類を選択して下さい。");
		return false;
	}

    var apstrDate = frmSearch.selYear.value + "/" + frmSearch.selMonth.value

    //編集中の場合、編集内容を破棄するか確認
    if (frmSearch.hidUpFlg.value == "1"){
        if (confirm("変更された内容が無効になります。よろしいですか？")==false){
            return false;
        }
    }
	
	//棚卸日の妥当性チェック
	if (document.frmSearch.selYear.value == '0000'){
		alert("日付の設定が誤っています");
		if(parent.fraCommand.afIsEnabled(document.frmSearch.selYear)){
			document.frmSearch.selYear.focus();
		}
		return false;
	}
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
    parent.fraCommand.imgKensakuTankaUpd.setAttribute("disabled", true);
	parent.fraCommand.imgKensaku.src="../images/kensakukaishi_disable.gif";
	parent.fraCommand.imgUpLoad.src="../images/upload_disable.gif";
	parent.fraCommand.imgKoushin.src="../images/koushin_disable.gif";
	parent.fraCommand.imgKensakuTankaUpd.src="../images/kensakuTankaUpd_disable.gif";
   
//	frmSearch.submit();
}
  
//日付妥当性チェック
function asChkDate(apstrYear,apstrMonth,apstrDay)
{ 
	//日付チェック
	<% csChkDate "apstrYear","apstrMonth","apstrDay" %>
}

//店舗セレクト変更時処理
function afChgTenpo(){
	csChgSecondListValue(frmSearch.selBunrui,frmSearch.selTenpo.selectedIndex,null,false,false,valBunrui,txtBunrui,cntBunrui);
}

//店舗検索ウィンドウclose
// Rev 13.11.6 棚卸日選択ウィンドウclose
function afjWinClose(){
	if(window.subWin){
		window.subWin.close();
	}
	
	if(window.SubWin2){
		window.SubWin2.close();
	}
}

// --Rev 13.11.6
// 棚卸日ポップアップ呼出
function afPopupRunDateWindow() {

	// 棚卸日画面をポップアップ呼出
	SubWin2 = window.open("", "RunDateWindow", "width=400,height=360 toolbar=no,menubar=no,scrollbars=no,status=no,location=no,resizable=yes");
	frmRunDateWindow.hidPopKigyoCd.value        = <%= aplngKigyoCd %>;
	frmRunDateWindow.hidPopTenpoCd.value        = frmSearch.selTenpo.value;
	frmRunDateWindow.hidPopBumonCd.value        = frmSearch.selBumon.value;
	frmRunDateWindow.submit();
}
//-->

</script>
