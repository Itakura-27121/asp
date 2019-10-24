<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　　: default.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 初期画面を表示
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
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GG_StyleSheet %>">
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
-->
</script>
</head>

<%
    Response.Buffer = true 

'共通    
    Dim rptServer
    Dim fName
    Dim bRunSuccess
    Dim bHeaderAdded
    Dim iWhichRpt

	Dim apstrSessionID						'SESSIONID
	Dim apstrSysDate						'ｼｽﾃﾑ日付
    Dim aglngFCKigyoCd                      'FC企業コード
    Dim aglngKigyoCd                        '企業コード

    Dim agintKensakuJyouken                 '検索条件
    Dim agstrYear                           '年
    Dim agstrMonth                          '月
    Dim agstrDay                            '日
    Dim agstrTanaoroshibi                   '棚卸日
    Dim aglngTenpoCd                        '店舗コード
    Dim aglngBumonCd                        '部門コード
    Dim aglngHattyuuBunruiCd                '発注分類コード
    Dim aglngHattyuuBunruiCd_T()            '発注分類コード(店舗)
    Dim aglngHattyuuBunruiCdCnt_T           '発注分類コード(店舗)件数
    Dim aglngHattyuuBunruiCd_G()            '発注分類コード(業態)
    Dim aglngHattyuuBunruiCdCnt_G           '発注分類コード(業態)件数
    Dim agblnHattyuuBunruiTourokunashiFlg   '「発注分類選択なし」選択フラグ
    Dim aglngDaiBunruiCd                    '大分類コード
    Dim aglngTyuuBunruiCd                   '中分類コード

	'企業単位変数
	Dim apselKigyoCd						'処理企業CD
	Dim apselKigyoNm						'処理企業名称
    Dim agstrKessanbi                       '決算日
    Dim agintGetsudoFlg                     '月度フラグ
    Dim agintTankaKeisanKbn                 '単価計算区分
    Dim agstrShimeNengetsu                  '在庫締年月

	Dim apDataFlg							'データ有無ﾌﾗｸﾞ

	call asMain
%>

<%
Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/09/03 Ver 001 版数を001とする  by toho大森
'************************************************************************
	Dim xKigyoData()	'処理対象企業
	Dim xIdx			'ｲﾝﾃﾞｯｸｽ

	'セッションチェック
	if not cfSessionChk then exit sub

'☆☆☆　Satus表示　☆☆☆☆
	apcntStatus=20
	call csSetPGSTATUS_H()
'☆☆☆　Satus表示　☆☆☆☆
	
	'ｾｯｼｮﾝID、WK作成日時    
    apstrSessionID	= session.SessionID     'セッションID   
	apstrSysDate = cfSetDatetime()			'システム日付
	apDataFlg=false

	'操作監視履歴(検索開始)
	if PG_KANSHI="ON" then
		call cfSrchWriteLog(false,apstrSysDate)
	end if

	'情報取得
	call asGetParams
		
	'企業情報取得
	if afGetKigyo(xKigyoData) = false then Exit Sub
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	
'	'在庫締年月の取得
'	if afGetShimeNengatsu() = false then exit sub
'	
'	'決算日の取得
'	if afGetKessanbi() = false then exit sub

	'データ抽出
	for xIdx=0 to Ubound(xKigyoData,2)
		apselKigyoCd   = xKigyoData(0,xIdx)					'企業CD
		apselKigyoNm   = xKigyoData(1,xIdx)					'企業略称
		agstrKessanbi = Right("00" & xKigyoData(2,xIdx),2)	'決算日
		agintGetsudoFlg = xKigyoData(3,xIdx)                '月度ﾌﾗｸﾞ
        agintTankaKeisanKbn = xKigyoData(4,xIdx)			'単価計算区分
        agstrShimeNengetsu = xKigyoData(5,xIdx)				'締年月

		'WKファイル作成
		if afMkWkData = false then Exit Sub
	
'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	next

    '存在チェック
'    if afChkExist = false then exit sub
	if Not(apDataFlg) then
		call asErrorHTML(1)
		exit sub
	end if
%>
<script Language="JavaScript">
<!--
function ajPrevOn(){
	parent.fraCommand.imgPreview.disabled=false;
	parent.fraCommand.imgPreview.src="../images/preview.gif";
}

ajPrevOn();
-->
</script>
<%

    '帳票作成
    call asCrtReport

end sub

Sub asGetParams()
'************************************************************************
'*  関数名　　: Sub asGetParams() 
'*  版数　　　: 001
'*  機能概要　: パラメータ情報の取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/09/03 Ver 001 版数を001とする  by toho大森
'************************************************************************
    Dim apstrWork           'ワーク
    Dim aplngIdx            'ループカウンタ

    '企業コード
    aglngKigyoCd = Session("wk_ComCD")

	aglngFCKigyoCd = Request("selkigyo")	'企業CD(FCｻﾞｰ)
	if aglngFCKigyoCd="" then
	'通常棚卸
		aglngFCKigyoCd = aglngKigyoCd
	end if

    '検索条件
    agintKensakuJyouken = Request("radKensakuJyouken")
    '棚卸日
    agstrYear = Request("selYear")
    agstrMonth = Request("selMonth")
    agstrDay = Request("selDay")
    agstrTanaoroshibi = agstrYear & "/" & agstrMonth & "/" & agstrDay
    '店舗コード
    aglngTenpoCd = Request("selTenpo")
    '部門コード
    aglngBumonCd = Request("selBumon")
    
    '発注分類コード
    apstrWork = Request("selHattyuuBunrui")
    if apstrWork = "" then
        apstrWork = "NOSELECT"
    end if
    aglngHattyuuBunruiCd =  split(cstr(apstrWork),",",-1,1)

    aglngHattyuuBunruiCdCnt_T = 0               '発注分類コード(業態)件数
    aglngHattyuuBunruiCdCnt_G = 0               '発注分類コード(店舗)件数
    agblnHattyuuBunruiTourokunashiFlg = false   '「発注分類選択なし」選択フラグ
    for aplngIdx = 0 to Ubound(aglngHattyuuBunruiCd)
        '「発注分類選択なし」を選んでいるか
        if trim(aglngHattyuuBunruiCd(aplngIdx)) = "0" then
            agblnHattyuuBunruiTourokunashiFlg = true
        else
            if Instr(aglngHattyuuBunruiCd(aplngIdx),"G") <> 0 then
            '業態発注分類
                Redim Preserve aglngHattyuuBunruiCd_G(aglngHattyuuBunruiCdCnt_G)
                aglngHattyuuBunruiCd_G(aglngHattyuuBunruiCdCnt_G) = Replace(aglngHattyuuBunruiCd(aplngIdx),"G","")
                aglngHattyuuBunruiCdCnt_G = aglngHattyuuBunruiCdCnt_G + 1
            else
            '店舗発注分類
                Redim Preserve aglngHattyuuBunruiCd_T(aglngHattyuuBunruiCdCnt_T)
                aglngHattyuuBunruiCd_T(aglngHattyuuBunruiCdCnt_T) = aglngHattyuuBunruiCd(aplngIdx)
                aglngHattyuuBunruiCdCnt_T = aglngHattyuuBunruiCdCnt_T + 1
            end if
        end if
    next

    '大分類コード
    aglngDaiBunruiCd = Request("selDaiBunrui")
    if aglngDaiBunruiCd = "" then
        aglngDaiBunruiCd = "NOSELECT"
    end if    
    '中分類コード
    aglngTyuuBunruiCd = Request("selTyuuBunrui")
    if aglngTyuuBunruiCd = "" then
        aglngTyuuBunruiCd = "NOSELECT"
    end if    
end sub

function afGetKigyo(xpArray())
'************************************************************************
'*  関数名　　: function afGetKigyo(xpArray) 
'*  版数　　　: 001
'*  機能概要　: 企業情報取得
'*  引数　　　: xpArray()
'*  戻り値　　: xpArray()
'*  備考　　　:
'*  更新履歴　: 2004/08/27 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql		'SQL文
Dim xResult		'検索結果
Dim xTemp		'Temp

	afGetKigyo = false	'初期化
	
	xSql = " SELECT M_企業.企業CD,M_企業.企業略称,決算日,月度ﾌﾗｸﾞ,単価計算区分,締年月 FROM M_企業"
	xSql = xSql & " INNER JOIN M_在庫ｺﾝﾄﾛｰﾙ" 
	xSql = xSql & " ON M_企業.企業CD=M_在庫ｺﾝﾄﾛｰﾙ.企業CD" 
	if aglngFCKigyoCd="0" then
		xSql = xSql & " INNER JOIN (SELECT 企業CD FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & aglngKigyoCd & ") FC_店舗"
		xSql = xSql & " ON M_企業.企業CD=FC_店舗.企業CD"
	else
		xSql = xSql & " WHERE M_企業.企業CD =" & aglngFCKigyoCd 
	end if
	xSql = xSql & " GROUP BY M_企業.企業CD,M_企業.企業略称,決算日,月度ﾌﾗｸﾞ,単価計算区分,締年月" 
	xSql = xSql & " ORDER BY 1" 
	
	xResult = cfMkArraySearchData(xSql,xTemp,xpArray,true)		
	select case xResult
	case SQL_SUCCESS
		afGetKigyo = true	'戻値セット
	case else
	'データ無し、エラー処理
		call asErrorHTML(1)
	end select

end function

function afGetShimeNengatsu()
'************************************************************************
'*  関数名　　: function afGetShimeNengatsu() 
'*  版数　　　: 001
'*  機能概要　: 在庫締年月の取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2004/09/03 Ver 001 版数を001とする  by toho大森
'************************************************************************
    Dim apstrSQL				'SQL文
    Dim apstrDataTbl()          '取得データ
    Dim aplngDataCnt            'データ件数

    afGetShimeNengatsu = false
    
    apstrSQL = "SELECT 締年月,単価計算区分 FROM M_在庫ｺﾝﾄﾛｰﾙ WHERE 企業CD=" & aglngKigyoCd
    
	select case cfMkArraySearchData(apstrSQL,aplngDataCnt,apstrDataTbl,True)
    case SQL_SUCCESS
        agstrShimeNengetsu = apstrDataTbl(0,0)
        agintTankaKeisanKbn = apstrDataTbl(1,0)
	case SQL_DATA_NONE
		agstrShimeNengetsu = ""
		agintTankaKeisanKbn = 0
	case SQL_NG
		call asErrorHTML(99)
		exit function
    end select
    
    afGetShimeNengatsu = true
    
end function        

function afGetKessanbi()
'************************************************************************
'*  関数名　　: function afGetKessanbi() 
'*  版数　　　: 001
'*  機能概要　: 決算日の取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2004/09/03 Ver 001 版数を001とする  by toho大森
'************************************************************************
    Dim apstrSQL				'SQL文
    Dim apintTempDataCnt        'データ件数
    Dim apstrTempDataTbl()      'データ
    
    afGetKessanbi = false
    
	'店舗マスタからデータ取得
	apstrSQL = "SELECT 決算日,月度ﾌﾗｸﾞ"
	apstrSQL = apstrSQL & " FROM M_企業"
	apstrSQL = apstrSQL & " WHERE 企業CD = " & aglngKigyoCd
			 
	select case cfMkArraySearchData(apstrSQL,apintTempDataCnt,apstrTempDataTbl,True)
	case SQL_DATA_NONE
	'検索データ無し
		call asErrorHTML(2)
		exit function
	case SQL_NG
	'エラー
		call asErrorHTML(99)
		exit function
	end select
	
	agstrKessanbi = Right("00" & apstrTempDataTbl(0,0),2)       '決算日
	agintGetsudoFlg = apstrTempDataTbl(1,0)                     '月度ﾌﾗｸﾞ

    afGetKessanbi = true
    
end function

function afChkExist()
'************************************************************************
'*  関数名　　: function afChkExist() 
'*  版数　　　: 001
'*  機能概要　: SQL文の作成
'*  引数　　　: apintFlg:0=存在チェック,1=データ取得
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/09/03 Ver 001 版数を001とする  by toho大森
'************************************************************************
    Dim apstrSQL        'SQL
    Dim apstrResutl     '戻り値            

    afChkExist = false  

	apstrSQL = afCrtSQL(0)

    select case cfGetSearchData(apstrSQL,apstrResutl,true)
    case SQL_SUCCESS
        if apstrResutl = 0 then
		    call asErrorHTML(1)
            exit function
        end if
    case SQL_DATA_NONE
		call asErrorHTML(1)
        exit function
    case SQL_NG
		call asErrorHTML(99)
        exit function
    end select
    
    afChkExist = true
    
end function

function afMkWkData()
'************************************************************************
'*  関数名　　: function afMkWkData() 
'*  版数　　　: 001
'*  機能概要　: WKファイル作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/05/13 Ver 001 版数を001とする  by 中本
'************************************************************************
	Dim xSql		'SQL文
	Dim xTenpoMSQL
	Dim xTemp

    Dim apstrTanka          '単価区分
    Dim apblnWork           'ワーク
    Dim apstrGetsudo        '月度
	
	'DB接続
	if Not(cfConnectDatabase) then
		call asErrorHTML(99)
		exit function
	end if
    
    '月度を取得
    Call csGetGetudo(agstrTanaoroshibi,agstrKessanbi,agintGetsudoFlg,apstrGetsudo)

	on error resume next
	
	afMkWkData = false		'初期化

    '抽出単価の選択
    if agintTankaKeisanKbn = "0" then
        apstrTanka = "当月末最終仕入単価"
    else
        apstrTanka = "当月末月別総平均単価"
    end if
	
    '店舗抽出SQL
	xTenpoMSQL = " (SELECT 店舗CD FROM M_店舗"
	xTenpoMSQL = xTenpoMSQL & " WHERE FCｵｰﾅｰ企業CD=" & aglngKigyoCd
	xTenpoMSQL = xTenpoMSQL & " AND 企業CD=" & apselKigyoCd & ")"

    'SQL
	xSql = "INSERT INTO WG_棚卸一覧表 (SESSIONID,作成日時,FCKEY, "
	xSql = xSql & "企業CD,企業名称,店舗CD,店舗名称,部門CD,部門名称, "
    if agintKensakuJyouken = "0" then	'コード順
		xSql = xSql & "発注分類CD,発注分類名称, "
    else								'分類順
		xSql = xSql & "発注分類CD,大分類CD,大分類名称,中分類CD,中分類名称, "
    end if
	xSql = xSql & "企業食材CD,企業食材名称,規格,単位名称,棚卸数,棚卸金額,棚卸単価 ) "
    
	xSql = xSql & "SELECT '" & apstrSessionID & "','" & apstrSysDate & "', "
	xSql = xSql & "'" & cfZeroFmt(apselKigyoCd,8) & "'+RIGHT('00000'+CONVERT(VARCHAR,G_棚卸F.店舗CD),5), "
	xSql = xSql & "" & apselKigyoCd & ",'" &  apselKigyoNm & "', "
	xSql = xSql & "G_棚卸F.店舗CD,M_店舗.店舗名称, "
    xSql = xSql & "G_棚卸F.部門CD,CASE"
    xSql = xSql & " WHEN G_棚卸F.部門CD = 0 THEN '未設定'"
    xSql = xSql & " ELSE M_部門.部門名称"
    xSql = xSql & " END AS 部門名称"
        
    if agintKensakuJyouken = "0" then	'コード順
		'未設定データを最後にする為、MAX桁越えの5桁ALL9とする
'        xSql = xSql & ",CASE WHEN VM_店舗ｵｰﾀﾞﾌﾞｯｸ.発注分類CD IS NULL THEN 99999 ELSE VM_店舗ｵｰﾀﾞﾌﾞｯｸ.発注分類CD END as 発注分類CD"
        xSql = xSql & ",CASE WHEN VM_店舗ｵｰﾀﾞﾌﾞｯｸ.発注分類CD IS NULL "
        xSql = xSql & "      THEN 99999 "
        xSql = xSql & "      ELSE (CASE WHEN VM_店舗ｵｰﾀﾞﾌﾞｯｸ.登録区分=0 "
        xSql = xSql & "            THEN VM_店舗ｵｰﾀﾞﾌﾞｯｸ.発注分類CD "
        xSql = xSql & "            ELSE CONVERT(numeric,'1' + CONVERT(varchar,VM_店舗ｵｰﾀﾞﾌﾞｯｸ.発注分類CD)) END) "
        xSql = xSql & "      END as 発注分類CD "
        xSql = xSql & ",ISNULL(VM_店舗ｵｰﾀﾞﾌﾞｯｸ.発注分類名称,'未設定') as 発注分類名称"
    else								'分類順
        xSql = xSql & ",99999 as 発注分類CD"
        xSql = xSql & ",VM_企業店舗食材.大分類CD"
        xSql = xSql & ",ISNULL(M_大分類.大分類名称,'未設定') as 大分類名称"
        xSql = xSql & ",VM_企業店舗食材.中分類CD"
        xSql = xSql & ",ISNULL(M_中分類.中分類名称,'未設定') as 中分類名称"
    end if
        
    xSql = xSql & ",G_棚卸F.企業食材CD,VM_企業店舗食材.企業食材名称"
    xSql = xSql & ",規格 = CASE"
    xSql = xSql & " WHEN VM_企業店舗食材.新仕入先開始日 > '" & agstrTanaoroshibi & "' THEN VM_企業店舗食材.規格"
    xSql = xSql & " ELSE VM_企業店舗食材.新規格"
    xSql = xSql & " END"
    xSql = xSql & ",M_単位.単位名称"
    xSql = xSql & ",G_棚卸F.棚卸数"
    if agstrShimeNengetsu >= apstrGetsudo then
        xSql = xSql & ",G_棚卸F.棚卸数 * ISNULL(G_在庫履歴F." & apstrTanka
        xSql = xSql & ",G_棚卸F.棚卸単価) AS 棚卸金額"
        xSql = xSql & ",ISNULL(G_在庫履歴F." & apstrTanka & ",G_棚卸F.棚卸単価) AS 棚卸単価"
    else
        xSql = xSql & ",G_棚卸F.棚卸金額"
        xSql = xSql & ",G_棚卸F.棚卸単価"
    end if
	xSql = xSql & " FROM ((((("
	    
    if agintKensakuJyouken = "1" then	'分類順
	    xSql = xSql & "("
    end if
        
	xSql = xSql & " G_棚卸F LEFT JOIN ("
	xSql = xSql & " SELECT * FROM VM_企業店舗食材"
    xSql = xSql & " WHERE VM_企業店舗食材.企業CD=" & apselKigyoCd
    '店舗コード：選択・未選択／通常・FCにより条件付与
    if aglngTenpoCd = "NOSELECT" then	'店舗未選択
		'FC版かどうかの判断
		if aglngFCKigyoCd <> aglngKigyoCd then	'FC
			xSql = xSql & " AND VM_企業店舗食材.店舗CD IN " & xTenpoMSQL
		end if
	else								'店舗選択
		'FC版かどうかの判断
		if aglngFCKigyoCd = aglngKigyoCd then	'通常
			xSql = xSql & " AND VM_企業店舗食材.店舗CD=" & aglngTenpoCd
		else									'FC
			'現在の企業CDと画面選択した店舗の合成コードの企業CD部分を比較
			if clng(apselKigyoCd) = clng(left(aglngTenpoCd,8)) then		'一致
			    xSql = xSql & " AND VM_企業店舗食材.店舗CD=" & clng(right(aglngTenpoCd,4))
			end if
		end if
    end if
    xSql = xSql & " ) AS VM_企業店舗食材"
    xSql = xSql & " ON (G_棚卸F.企業CD=VM_企業店舗食材.企業CD"
    xSql = xSql & " AND G_棚卸F.店舗CD=VM_企業店舗食材.店舗CD"
    xSql = xSql & " AND G_棚卸F.企業食材CD=VM_企業店舗食材.企業食材CD))"
    xSql = xSql & " LEFT JOIN M_部門"
    xSql = xSql & " ON (G_棚卸F.企業CD=M_部門.企業CD"
    xSql = xSql & " AND G_棚卸F.店舗CD=M_部門.店舗CD"
    xSql = xSql & " AND G_棚卸F.部門CD=M_部門.部門CD))"
    xSql = xSql & " LEFT JOIN M_店舗"
    xSql = xSql & " ON (G_棚卸F.企業CD = M_店舗.企業CD"
    xSql = xSql & " AND G_棚卸F.店舗CD = M_店舗.店舗CD))"
        
    if agintKensakuJyouken = "0" then	'コード順
        xSql = xSql & " LEFT JOIN VM_店舗ｵｰﾀﾞﾌﾞｯｸ"
        xSql = xSql & " ON (G_棚卸F.企業CD=VM_店舗ｵｰﾀﾞﾌﾞｯｸ.企業CD"
        xSql = xSql & " AND G_棚卸F.店舗CD=VM_店舗ｵｰﾀﾞﾌﾞｯｸ.店舗CD"
        xSql = xSql & " AND G_棚卸F.企業食材CD=VM_店舗ｵｰﾀﾞﾌﾞｯｸ.食材CD))"
    else								'分類順
        xSql = xSql & " LEFT JOIN M_中分類"
        xSql = xSql & " ON (VM_企業店舗食材.企業CD = M_中分類.企業CD"
        xSql = xSql & " AND VM_企業店舗食材.大分類CD = M_中分類.大分類CD"
        xSql = xSql & " AND VM_企業店舗食材.中分類CD = M_中分類.中分類CD))"
        xSql = xSql & " LEFT JOIN M_大分類"
        xSql = xSql & " ON (VM_企業店舗食材.企業CD = M_大分類.企業CD"
        xSql = xSql & " AND VM_企業店舗食材.大分類CD = M_大分類.大分類CD))"
    end if
        
    xSql = xSql & " LEFT JOIN M_単位"
    xSql = xSql & " ON CASE"
    xSql = xSql & " WHEN VM_企業店舗食材.新仕入先開始日>'" & agstrTanaoroshibi & "' THEN VM_企業店舗食材.単価単位"
    xSql = xSql & " ELSE VM_企業店舗食材.新単価単位"
    xSql = xSql & " END = M_単位.単位CD)"
    xSql = xSql & " LEFT JOIN"
    xSql = xSql & " (SELECT 企業CD,店舗CD,部門CD,企業食材CD," & apstrTanka
    xSql = xSql & " FROM G_在庫履歴F WHERE 年月='" & apstrGetsudo & "') AS G_在庫履歴F"
    xSql = xSql & " ON (G_棚卸F.企業CD=G_在庫履歴F.企業CD"
    xSql = xSql & " AND G_棚卸F.店舗CD=G_在庫履歴F.店舗CD"
    xSql = xSql & " AND G_棚卸F.部門CD=G_在庫履歴F.部門CD"
    xSql = xSql & " AND G_棚卸F.企業食材CD=G_在庫履歴F.企業食材CD)"
	xSql = xSql & " WHERE"
    xSql = xSql & " G_棚卸F.企業CD=" & apselKigyoCd
    xSql = xSql & " AND G_棚卸F.年月日='" & agstrTanaoroshibi & "'"
    xSql = xSql & " AND G_棚卸F.棚卸数<>0"
    '店舗コード：選択・未選択／通常・FCにより条件付与
    if aglngTenpoCd = "NOSELECT" then	'店舗未選択
'		xSql = xSql & " AND G_棚卸F.店舗CD=" & aglngTenpoCd
		'FC版かどうかの判断
		if aglngFCKigyoCd <> aglngKigyoCd then	'FC
			xSql = xSql & " AND G_棚卸F.店舗CD IN " & xTenpoMSQL
		end if
	else								'店舗選択
'		xSql = xSql & " AND G_棚卸F.店舗CD>=0"
		'FC版かどうかの判断
		if aglngFCKigyoCd = aglngKigyoCd then	'通常
			xSql = xSql & " AND G_棚卸F.店舗CD=" & aglngTenpoCd
		else									'FC
			'現在の企業CDと画面選択した店舗の合成コードの企業CD部分を比較
			if clng(apselKigyoCd) = clng(left(aglngTenpoCd,8)) then		'一致
			    xSql = xSql & " AND G_棚卸F.店舗CD=" & clng(right(aglngTenpoCd,4))
			end if
		end if
    end if
    '部門コード
    if aglngBumonCd <> "NOSELECT" then
        xSql = xSql & " AND G_棚卸F.部門CD=" & aglngBumonCd
'    else
'		xSql = xSql & " AND G_棚卸F.部門CD>=0"
    end if
    '発注分類コード
    if agintKensakuJyouken = "0" then	'コード順
		if aglngHattyuuBunruiCd(0) <> "NOSELECT" then
		    xSql = xSql & " AND ("
		    apblnWork = false
		    '店舗
		    if aglngHattyuuBunruiCdCnt_T <> 0 then
		        xSql = xSql & " (VM_店舗ｵｰﾀﾞﾌﾞｯｸ.発注分類CD IN (" & join(aglngHattyuuBunruiCd_T,",") & ")"
		        xSql = xSql & " AND VM_店舗ｵｰﾀﾞﾌﾞｯｸ.登録区分=0)"
		        apblnWork = true
		    end if
		    '業態
		    if aglngHattyuuBunruiCdCnt_G <> 0 then
		        if apblnWork = false then
		            xSql = xSql & " (VM_店舗ｵｰﾀﾞﾌﾞｯｸ.発注分類CD IN (" & join(aglngHattyuuBunruiCd_G,",") & ")"
		            xSql = xSql & " AND VM_店舗ｵｰﾀﾞﾌﾞｯｸ.登録区分=1)"
		            apblnWork = true
		        else             
		            xSql = xSql & " OR (VM_店舗ｵｰﾀﾞﾌﾞｯｸ.発注分類CD IN (" & join(aglngHattyuuBunruiCd_G,",") & ")"
		            xSql = xSql & " AND VM_店舗ｵｰﾀﾞﾌﾞｯｸ.登録区分=1)"
		        end if
		    end if
		    '登録なし
		    if agblnHattyuuBunruiTourokunashiFlg = true then
		        if apblnWork = false then
		            xSql = xSql & " (VM_店舗ｵｰﾀﾞﾌﾞｯｸ.発注分類CD IS NULL)"
		        else
		            xSql = xSql & " OR (VM_店舗ｵｰﾀﾞﾌﾞｯｸ.発注分類CD IS NULL)"
		        end if
		    end if
		    xSql = xSql & " )"
		end if
	end if

    '大分類コード
    if aglngDaiBunruiCd <> "NOSELECT" then
        xSql = xSql & " AND VM_企業店舗食材.大分類CD=" & aglngDaiBunruiCd
    end if
    '中分類コード
    if aglngTyuuBunruiCd <> "NOSELECT" then
        xSql = xSql & " AND VM_企業店舗食材.中分類CD=" & aglngTyuuBunruiCd
    end if

'INSERT分なので不要
'    xSql = xSql & " ORDER BY G_棚卸F.店舗CD,G_棚卸F.部門CD"
'        
'    if agintKensakuJyouken = "0" then	'コード順
'        xSql = xSql & ",ISNULL(VM_店舗ｵｰﾀﾞﾌﾞｯｸ.登録区分,-1)"
'        xSql = xSql & ",ISNULL(VM_店舗ｵｰﾀﾞﾌﾞｯｸ.発注分類CD,99999)"
'        xSql = xSql & ",ISNULL(VM_店舗ｵｰﾀﾞﾌﾞｯｸ.優先順位,99999)"
'    else								'分類順
'        xSql = xSql & ",VM_企業店舗食材.大分類CD,VM_企業店舗食材.中分類CD"
'    end if
'        
'    xSql = xSql & ",G_棚卸F.企業食材CD"

	xTemp=0
	objconn.execute xsql,xTemp
	
	if err<>0 then 
		call asErrorHTML(99)
		exit function
	end if
	
	if xTemp>0 then
		apDataFlg=true
	end if
	
	'DB切断
	call cfCloseDatabase()
	
	afMkWkData = true		'戻り値ｾｯﾄ

end function

Sub asCrtReport()
'************************************************************************
'*  関数名　　: Sub asCrtReport() 
'*  版数　　　: 001
'*  機能概要　: レポートの作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/09/03 Ver 001 版数を001とする  by toho大森
'************************************************************************
    Dim apstrSQL                'SQL 

    'オブジェクト生成
    if agintKensakuJyouken = "0" then	'コード順
 		Set rptServer = CreateObject(AR_GGR210 & ".ReportServer")
    else								'分類順
 		Set rptServer = CreateObject(AR_GGR220 & ".ReportServer")
 	end if
 	
 	rptServer.CommandTime= RPT_TIMEOUT

    'パラメータ設定
	rptServer.rptConnectString = DB_CONNECTSTRING_ARPT      'DB接続文字列

	iWhichRpt = CInt(Request.QueryString("cboReport"))

    if agintKensakuJyouken = "0" then	'コード順
	    rptServer.Report = cint(RPT_GGR210)                 '起動レポート
    else								'分類順
	    rptServer.Report = cint(RPT_GGR220)                 '起動レポート
	end if
	rptServer.EnhancedLogging = False                       '        
	rptServer.RptPath = RPT_OUTPUT_PATH                     '出力フォルダ

	'ﾊﾟﾗﾒｰﾀ指定(ﾍﾟｰｼﾞ・日付・時間)
	rptServer.PagePtn = Request("hidPage")
	rptServer.DatePtn = Request("hidDate")
	rptServer.timePtn = Request("hidTime")
	rptServer.SessionId = SESSION.SessionID
	rptServer.RecordTime = Left(cfSetDatetime(),10)
	
	'検索条件
    if agintKensakuJyouken = "0" then	'コード順
	    rptServer.ggr210_Tanaoroshibi = agstrTanaoroshibi
    else								'分類順
	    rptServer.ggr220_Tanaoroshibi = agstrTanaoroshibi
	end if

	rptServer.Biko	  = Request("selkigyo")					'FCｼﾞｰCDとして使用
	rptServer.KigyoCd = aglngKigyoCd
	rptServer.KigyoNm = Session("wk_ComName")
	
	'SQL文作成
	apstrSQL = "SELECT * FROM WG_棚卸一覧表 "
	apstrSQL = apstrSQL & "WHERE SESSIONID='" & apstrSessionID & "' "
	apstrSQL = apstrSQL & "AND 作成日時='" & apstrSysDate & "' "
	apstrSQL = apstrSQL & "ORDER BY 企業CD,店舗CD,部門CD,発注分類CD, "
	apstrSQL = apstrSQL & "大分類CD,中分類CD,企業食材CD "
'	apstrSQL = afCrtSQL(1)
	
	rptServer.SQL = apstrSQL                                'SQL
		
	'レポート作成
	bRunSuccess = rptServer.RunReport() 

    '作成ファイル名の取得
	fName = rptServer.FileName
	
	'操作監視履歴(検索終了)
	if PG_KANSHI="ON" then
		call cfSrchWriteEndLog(false,apstrSysDate)
	end if
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_F()
	call csClsPGSTATUS()	
'☆☆☆　Satus表示　☆☆☆☆
				
	if bRunSuccess then ' 成功
		'ActiveX Controlのコードを作成します。
		call SendActiveXHTML(false,"parent.fraCommand.afPreview();")
	else '<!-- rptServer.RunReport() 失敗 -->
		call SendRunReportError()
	end if
			
	Set rptServer = Nothing

	call CloseAndCleanup()

end sub

function afCrtSQL(apintFlg)
'************************************************************************
'*  関数名　　: function afCrtSQL() 
'*  版数　　　: 001
'*  機能概要　: SQL文の作成
'*  引数　　　: apintFlg:0=存在チェック,1=データ取得
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/09/03 Ver 001 版数を001とする  by toho大森
'************************************************************************
    Dim apstrSQL            'SQL文
    Dim aplngIdx            'ループカウンタ
    Dim apstrTanka          '単価区分
    Dim apblnWork           'ワーク
    Dim apstrGetsudo        '月度
    
    '月度を取得
    Call csGetGetudo(agstrTanaoroshibi,agstrKessanbi,agintGetsudoFlg,apstrGetsudo)
    
    if apintFlg = 0 then
    '存在チェック
		'SQL文作成
		apstrSQL = "SELECT COUNT(G_棚卸F.企業CD)"
		apstrSQL = apstrSQL & " FROM (( G_棚卸F LEFT JOIN ("
		apstrSQL = apstrSQL & " SELECT * FROM VM_企業店舗食材"
		apstrSQL = apstrSQL & " WHERE VM_企業店舗食材.企業CD=" & aglngKigyoCd
		'店舗コード
		if aglngTenpoCd <> "NOSELECT" then
		    apstrSQL = apstrSQL & " AND VM_企業店舗食材.店舗CD=" & aglngTenpoCd
		end if
		apstrSQL = apstrSQL & " ) AS VM_企業店舗食材"
		apstrSQL = apstrSQL & " ON (G_棚卸F.企業CD=VM_企業店舗食材.企業CD"
		apstrSQL = apstrSQL & " AND G_棚卸F.店舗CD=VM_企業店舗食材.店舗CD"
		apstrSQL = apstrSQL & " AND G_棚卸F.企業食材CD=VM_企業店舗食材.企業食材CD))"
		if agintKensakuJyouken = "0" then
		'コード順
		    apstrSQL = apstrSQL & " LEFT JOIN VM_店舗ｵｰﾀﾞﾌﾞｯｸ"
		    apstrSQL = apstrSQL & " ON (G_棚卸F.企業CD=VM_店舗ｵｰﾀﾞﾌﾞｯｸ.企業CD"
		    apstrSQL = apstrSQL & " AND G_棚卸F.店舗CD=VM_店舗ｵｰﾀﾞﾌﾞｯｸ.店舗CD"
		    apstrSQL = apstrSQL & " AND G_棚卸F.企業食材CD=VM_店舗ｵｰﾀﾞﾌﾞｯｸ.食材CD))"
		else
		'分類順
		    apstrSQL = apstrSQL & " LEFT JOIN M_中分類"
		    apstrSQL = apstrSQL & " ON (VM_企業店舗食材.企業CD = M_中分類.企業CD"
		    apstrSQL = apstrSQL & " AND VM_企業店舗食材.大分類CD = M_中分類.大分類CD"
		    apstrSQL = apstrSQL & " AND VM_企業店舗食材.中分類CD = M_中分類.中分類CD))"
		    apstrSQL = apstrSQL & " LEFT JOIN M_大分類"
		    apstrSQL = apstrSQL & " ON (VM_企業店舗食材.企業CD = M_大分類.企業CD"
		    apstrSQL = apstrSQL & " AND VM_企業店舗食材.大分類CD = M_大分類.大分類CD)"
		end if
		apstrSQL = apstrSQL & " WHERE"
		apstrSQL = apstrSQL & " G_棚卸F.企業CD=" & aglngKigyoCd
		apstrSQL = apstrSQL & " AND G_棚卸F.年月日='" & agstrTanaoroshibi & "'"
		apstrSQL = apstrSQL & " AND G_棚卸F.棚卸数<>0"
		'店舗コード
		if aglngTenpoCd <> "NOSELECT" then
		    apstrSQL = apstrSQL & " AND G_棚卸F.店舗CD=" & aglngTenpoCd
		else
			apstrSQL = apstrSQL & " AND G_棚卸F.店舗CD>=0"
		end if
		'部門コード
		if aglngBumonCd <> "NOSELECT" then
		    apstrSQL = apstrSQL & " AND G_棚卸F.部門CD=" & aglngBumonCd
		else
			apstrSQL = apstrSQL & " AND G_棚卸F.部門CD>=0"
		end if
		'発注分類コード
		if aglngHattyuuBunruiCd(0) <> "NOSELECT" then
		    apstrSQL = apstrSQL & " AND ("
		    apblnWork = false
		    '店舗
		    if aglngHattyuuBunruiCdCnt_T <> 0 then
		        apstrSQL = apstrSQL & " (VM_店舗ｵｰﾀﾞﾌﾞｯｸ.発注分類CD IN (" & join(aglngHattyuuBunruiCd_T,",") & ")"
		        apstrSQL = apstrSQL & " AND VM_店舗ｵｰﾀﾞﾌﾞｯｸ.登録区分=0)"
		        apblnWork = true
		    end if
		    '業態
		    if aglngHattyuuBunruiCdCnt_G <> 0 then
		        if apblnWork = false then
		            apstrSQL = apstrSQL & " (VM_店舗ｵｰﾀﾞﾌﾞｯｸ.発注分類CD IN (" & join(aglngHattyuuBunruiCd_G,",") & ")"
		            apstrSQL = apstrSQL & " AND VM_店舗ｵｰﾀﾞﾌﾞｯｸ.登録区分=1)"
		            apblnWork = true
		        else
		            apstrSQL = apstrSQL & " OR (VM_店舗ｵｰﾀﾞﾌﾞｯｸ.発注分類CD IN (" & join(aglngHattyuuBunruiCd_G,",") & ")"
		            apstrSQL = apstrSQL & " AND VM_店舗ｵｰﾀﾞﾌﾞｯｸ.登録区分=1)"
		        end if
		    end if
		    '登録なし
		    if agblnHattyuuBunruiTourokunashiFlg = true then
		        if apblnWork = false then
		            apstrSQL = apstrSQL & " (VM_店舗ｵｰﾀﾞﾌﾞｯｸ.発注分類CD IS NULL)"
		        else
		            apstrSQL = apstrSQL & " OR (VM_店舗ｵｰﾀﾞﾌﾞｯｸ.発注分類CD IS NULL)"
		        end if
		    end if
		    apstrSQL = apstrSQL & " )"
		end if
		'大分類コード
		if aglngDaiBunruiCd <> "NOSELECT" then
		    apstrSQL = apstrSQL & " AND VM_企業店舗食材.大分類CD=" & aglngDaiBunruiCd
		end if
		'中分類コード
		if aglngTyuuBunruiCd <> "NOSELECT" then
		    apstrSQL = apstrSQL & " AND VM_企業店舗食材.中分類CD=" & aglngTyuuBunruiCd
		end if
    else
    'データ取得
        if agintTankaKeisanKbn = "0" then
            apstrTanka = "当月末最終仕入単価"
        else
            apstrTanka = "当月末月別総平均単価"
        end if
    
	    apstrSQL = "SELECT G_棚卸F.店舗CD,M_店舗.店舗名称"
        apstrSQL = apstrSQL & ",G_棚卸F.部門CD,CASE"
        apstrSQL = apstrSQL & " WHEN G_棚卸F.部門CD = 0 THEN '未設定'"
        apstrSQL = apstrSQL & " ELSE M_部門.部門名称"
        apstrSQL = apstrSQL & " END AS 部門名称"
        
        if agintKensakuJyouken = "0" then
        'コード順
            apstrSQL = apstrSQL & ",VM_店舗ｵｰﾀﾞﾌﾞｯｸ.発注分類CD"
            apstrSQL = apstrSQL & ",ISNULL(VM_店舗ｵｰﾀﾞﾌﾞｯｸ.発注分類名称,'未設定') as 発注分類名称"
        else
        '分類順
            apstrSQL = apstrSQL & ",VM_企業店舗食材.大分類CD"
            apstrSQL = apstrSQL & ",ISNULL(M_大分類.大分類名称,'未設定') as 大分類名称"
            apstrSQL = apstrSQL & ",VM_企業店舗食材.中分類CD"
            apstrSQL = apstrSQL & ",ISNULL(M_中分類.中分類名称,'未設定') as 中分類名称"
        end if
        
        apstrSQL = apstrSQL & ",G_棚卸F.企業食材CD,VM_企業店舗食材.企業食材名称"
        apstrSQL = apstrSQL & ",規格 = CASE"
        apstrSQL = apstrSQL & " WHEN VM_企業店舗食材.新仕入先開始日 > '" & agstrTanaoroshibi & "' THEN VM_企業店舗食材.規格"
        apstrSQL = apstrSQL & " ELSE VM_企業店舗食材.新規格"
        apstrSQL = apstrSQL & " END"
        apstrSQL = apstrSQL & ",M_単位.単位名称"
        apstrSQL = apstrSQL & ",G_棚卸F.棚卸数"
        if agstrShimeNengetsu >= apstrGetsudo then
            apstrSQL = apstrSQL & ",G_棚卸F.棚卸数 * ISNULL(G_在庫履歴F." & apstrTanka
            apstrSQL = apstrSQL & ",G_棚卸F.棚卸単価) AS 棚卸金額"
            apstrSQL = apstrSQL & ",ISNULL(G_在庫履歴F." & apstrTanka & ",G_棚卸F.棚卸単価) AS 棚卸単価"
        else
            apstrSQL = apstrSQL & ",G_棚卸F.棚卸金額"
            apstrSQL = apstrSQL & ",G_棚卸F.棚卸単価"
        end if
	    apstrSQL = apstrSQL & " FROM ((((("
	    
        if agintKensakuJyouken = "1" then
        '分類順
	        apstrSQL = apstrSQL & "("
        end if
        
	    apstrSQL = apstrSQL & " G_棚卸F LEFT JOIN ("
	    apstrSQL = apstrSQL & " SELECT * FROM VM_企業店舗食材"
        apstrSQL = apstrSQL & " WHERE VM_企業店舗食材.企業CD=" & aglngKigyoCd
        '店舗コード
        if aglngTenpoCd <> "NOSELECT" then
            apstrSQL = apstrSQL & " AND VM_企業店舗食材.店舗CD=" & aglngTenpoCd
        end if
        apstrSQL = apstrSQL & " ) AS VM_企業店舗食材"
        apstrSQL = apstrSQL & " ON (G_棚卸F.企業CD=VM_企業店舗食材.企業CD"
        apstrSQL = apstrSQL & " AND G_棚卸F.店舗CD=VM_企業店舗食材.店舗CD"
        apstrSQL = apstrSQL & " AND G_棚卸F.企業食材CD=VM_企業店舗食材.企業食材CD))"
        apstrSQL = apstrSQL & " LEFT JOIN M_部門"
        apstrSQL = apstrSQL & " ON (G_棚卸F.企業CD=M_部門.企業CD"
        apstrSQL = apstrSQL & " AND G_棚卸F.店舗CD=M_部門.店舗CD"
        apstrSQL = apstrSQL & " AND G_棚卸F.部門CD=M_部門.部門CD))"
        apstrSQL = apstrSQL & " LEFT JOIN M_店舗"
        apstrSQL = apstrSQL & " ON (G_棚卸F.企業CD = M_店舗.企業CD"
        apstrSQL = apstrSQL & " AND G_棚卸F.店舗CD = M_店舗.店舗CD))"
        
        if agintKensakuJyouken = "0" then
        'コード順
            apstrSQL = apstrSQL & " LEFT JOIN VM_店舗ｵｰﾀﾞﾌﾞｯｸ"
            apstrSQL = apstrSQL & " ON (G_棚卸F.企業CD=VM_店舗ｵｰﾀﾞﾌﾞｯｸ.企業CD"
            apstrSQL = apstrSQL & " AND G_棚卸F.店舗CD=VM_店舗ｵｰﾀﾞﾌﾞｯｸ.店舗CD"
            apstrSQL = apstrSQL & " AND G_棚卸F.企業食材CD=VM_店舗ｵｰﾀﾞﾌﾞｯｸ.食材CD))"
        else
        '分類順
            apstrSQL = apstrSQL & " LEFT JOIN M_中分類"
            apstrSQL = apstrSQL & " ON (VM_企業店舗食材.企業CD = M_中分類.企業CD"
            apstrSQL = apstrSQL & " AND VM_企業店舗食材.大分類CD = M_中分類.大分類CD"
            apstrSQL = apstrSQL & " AND VM_企業店舗食材.中分類CD = M_中分類.中分類CD))"
            apstrSQL = apstrSQL & " LEFT JOIN M_大分類"
            apstrSQL = apstrSQL & " ON (VM_企業店舗食材.企業CD = M_大分類.企業CD"
            apstrSQL = apstrSQL & " AND VM_企業店舗食材.大分類CD = M_大分類.大分類CD))"
        end if
        
        apstrSQL = apstrSQL & " LEFT JOIN M_単位"
        apstrSQL = apstrSQL & " ON CASE"
        apstrSQL = apstrSQL & " WHEN VM_企業店舗食材.新仕入先開始日>'" & agstrTanaoroshibi & "' THEN VM_企業店舗食材.単価単位"
        apstrSQL = apstrSQL & " ELSE VM_企業店舗食材.新単価単位"
        apstrSQL = apstrSQL & " END = M_単位.単位CD)"
        apstrSQL = apstrSQL & " LEFT JOIN"
        apstrSQL = apstrSQL & " (SELECT 企業CD,店舗CD,部門CD,企業食材CD," & apstrTanka
        apstrSQL = apstrSQL & " FROM G_在庫履歴F WHERE 年月='" & apstrGetsudo & "') AS G_在庫履歴F"
        apstrSQL = apstrSQL & " ON (G_棚卸F.企業CD=G_在庫履歴F.企業CD"
        apstrSQL = apstrSQL & " AND G_棚卸F.店舗CD=G_在庫履歴F.店舗CD"
        apstrSQL = apstrSQL & " AND G_棚卸F.部門CD=G_在庫履歴F.部門CD"
        apstrSQL = apstrSQL & " AND G_棚卸F.企業食材CD=G_在庫履歴F.企業食材CD)"
	    apstrSQL = apstrSQL & " WHERE"
        apstrSQL = apstrSQL & " G_棚卸F.企業CD=" & aglngKigyoCd
        apstrSQL = apstrSQL & " AND G_棚卸F.年月日='" & agstrTanaoroshibi & "'"
        apstrSQL = apstrSQL & " AND G_棚卸F.棚卸数<>0"
        '店舗コード
        if aglngTenpoCd <> "NOSELECT" then
            apstrSQL = apstrSQL & " AND G_棚卸F.店舗CD=" & aglngTenpoCd
        else
			apstrSQL = apstrSQL & " AND G_棚卸F.店舗CD>=0"
        end if
        '部門コード
        if aglngBumonCd <> "NOSELECT" then
            apstrSQL = apstrSQL & " AND G_棚卸F.部門CD=" & aglngBumonCd
        else
			apstrSQL = apstrSQL & " AND G_棚卸F.部門CD>=0"
        end if
        '発注分類コード
        if aglngHattyuuBunruiCd(0) <> "NOSELECT" then
            apstrSQL = apstrSQL & " AND ("
            apblnWork = false
            '店舗
            if aglngHattyuuBunruiCdCnt_T <> 0 then
                apstrSQL = apstrSQL & " (VM_店舗ｵｰﾀﾞﾌﾞｯｸ.発注分類CD IN (" & join(aglngHattyuuBunruiCd_T,",") & ")"
                apstrSQL = apstrSQL & " AND VM_店舗ｵｰﾀﾞﾌﾞｯｸ.登録区分=0)"
                apblnWork = true
            end if
            '業態
            if aglngHattyuuBunruiCdCnt_G <> 0 then
                if apblnWork = false then
                    apstrSQL = apstrSQL & " (VM_店舗ｵｰﾀﾞﾌﾞｯｸ.発注分類CD IN (" & join(aglngHattyuuBunruiCd_G,",") & ")"
                    apstrSQL = apstrSQL & " AND VM_店舗ｵｰﾀﾞﾌﾞｯｸ.登録区分=1)"
                    apblnWork = true
                else             
                    apstrSQL = apstrSQL & " OR (VM_店舗ｵｰﾀﾞﾌﾞｯｸ.発注分類CD IN (" & join(aglngHattyuuBunruiCd_G,",") & ")"
                    apstrSQL = apstrSQL & " AND VM_店舗ｵｰﾀﾞﾌﾞｯｸ.登録区分=1)"
                end if
            end if
            '登録なし
            if agblnHattyuuBunruiTourokunashiFlg = true then
                if apblnWork = false then
                    apstrSQL = apstrSQL & " (VM_店舗ｵｰﾀﾞﾌﾞｯｸ.発注分類CD IS NULL)"
                else
                    apstrSQL = apstrSQL & " OR (VM_店舗ｵｰﾀﾞﾌﾞｯｸ.発注分類CD IS NULL)"
                end if
            end if
            apstrSQL = apstrSQL & " )"
        end if
        '大分類コード
        if aglngDaiBunruiCd <> "NOSELECT" then
            apstrSQL = apstrSQL & " AND VM_企業店舗食材.大分類CD=" & aglngDaiBunruiCd
        end if
        '中分類コード
        if aglngTyuuBunruiCd <> "NOSELECT" then
            apstrSQL = apstrSQL & " AND VM_企業店舗食材.中分類CD=" & aglngTyuuBunruiCd
        end if
        apstrSQL = apstrSQL & " ORDER BY G_棚卸F.店舗CD,G_棚卸F.部門CD"
        
        if agintKensakuJyouken = "0" then
        'コード順
            apstrSQL = apstrSQL & ",ISNULL(VM_店舗ｵｰﾀﾞﾌﾞｯｸ.登録区分,-1)"
            apstrSQL = apstrSQL & ",ISNULL(VM_店舗ｵｰﾀﾞﾌﾞｯｸ.発注分類CD,9999)"
            apstrSQL = apstrSQL & ",ISNULL(VM_店舗ｵｰﾀﾞﾌﾞｯｸ.優先順位,9999)"
        else
        '分類順
            apstrSQL = apstrSQL & ",VM_企業店舗食材.大分類CD,VM_企業店舗食材.中分類CD"
        end if
        
        apstrSQL = apstrSQL & ",G_棚卸F.企業食材CD"
        
    end if

    afCrtSQL = apstrSQL
    
end function

Sub asErrorHTML(apintError)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: apintError
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/09/03 Ver 001 版数を001とする  by toho大森
'************************************************************************
	Dim apstrMsg  'エラーメッセージ
	
	'エラー分別
	select case apintError
	case 1
		apstrMsg = "検索データはありませんでした"
		'操作監視履歴(検索終了)
		if PG_KANSHI="ON" then
			call cfSrchWriteEndLog(false,apstrSysDate)
		end if
	case 99
		apstrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	end select
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_F()
	call csClsPGSTATUS()	
'☆☆☆　Satus表示　☆☆☆☆
	
	'HTML作成
%>
	<!--<body onload="setTimeout('csClrRPTSTATUS()',3000)">-->
	<body>
	<center>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td nowrap align="center"><font color="red"><strong><% = apstrMsg%><strong></font>
	</td></tr>
	</table>
	</center>

	<script Language="JavaScript">
	<!--
	function ajPrevOn(){
		parent.fraCommand.imgPreview.disabled=false;
		parent.fraCommand.imgPreview.src="../images/preview.gif";
	}

	ajPrevOn();
	-->
	</script>

	</body>
	</html>
<%
end sub
%>