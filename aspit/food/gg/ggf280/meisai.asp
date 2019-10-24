<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
' INCLUDE
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->
<%
'************************************************************************
'*  ファイル名　　: meisai.asp
'*  版数　　　　　: 002
'*  機能概要　　　: 明細画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2004/09/13 Ver 001 版数を001とする  by 山村
'*  　　　　　　　: 2005/09/02 Ver 002 レスポンスアップ対応  by toho大森
'*  　　　　　　　: 2005/09/10 Ver 003 レスポンスアップ対応(更新部)  by toho大森
'*  　　　　　　　: 2005/11/07 Ver 004 バグ対応  by toho大森
'*  　　　　　　　:                      更新時キー重複エラーになるバグ修正 by M.Iiduka
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GG_StyleSheet %>">
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

function ajPrevOn(){
	parent.fraCommand.imgKensaku.disabled=false;
	parent.fraCommand.imgKoushin.disabled=false;
	parent.fraCommand.imgUpLoad.disabled=false;
	parent.fraCommand.imgKensaku.src="../images/kensakukaishi.gif";
	parent.fraCommand.imgKoushin.src="../images/koushin.gif";
	parent.fraCommand.imgUpLoad.src="../images/upload.gif";
}
function ajPrevOff(pJflg){
	if (pJflg==1){
		parent.fraCommand.imgKensaku.disabled=false;
		parent.fraCommand.imgUpLoad.disabled=false;
		parent.fraCommand.imgUpLoad.src="../images/upload.gif";
		parent.fraCommand.imgKensaku.src="../images/kensakukaishi.gif";}
	else{
		parent.fraCommand.imgKensaku.disabled=true;
		parent.fraCommand.imgUpLoad.disabled=true;
		parent.fraCommand.imgUpLoad.src="../images/upload_disable.gif";
		parent.fraCommand.imgKensaku.src="../images/kensakukaishi_disable.gif";}
	parent.fraCommand.imgKoushin.disabled=true;
	parent.fraCommand.imgKoushin.src="../images/koushin_disable.gif";
	parent.fraList.frmSearch.hidUpFlg.value=0;
}

//-->
</script>
</head>

<%
Dim aplngKigyoCd                    '企業コード
Dim apintFcKbn						'FCｵｰﾅｰ区分(0:直営,1:FCｵｰﾅｰ)
Dim apintKessanbi                   '決算日
Dim apintGetsudoFlg                 '月度フラグ
Dim apintRironchiKbn				'理論値表示区分
Dim aplngTenpoCd                    '店舗コード
Dim apstrTenpoNm					'店舗名称
Dim apintTenpoKbn			        '店舗区分【0：店舗 1：本部】
Dim aplngBumonCd                    '部門コード
Dim aplngHBunruiCd					'発注分類コード
Dim apintHBunruiKbn					'発注分類登録区分(0:店舗発注分類,1:業態発注分類)
Dim aplngDBunruiCd					'大分類コード
Dim aplngCBunruiCd					'中分類コード
Dim apstrSessionID                  'セッションID
Dim apstrSysDate                    'システム日付(WK作成日付)
Dim apintKensu                      '表示件数
Dim apintKensakuHoukou              '検索方向
Dim apintRcdNumber                  '表示データ先頭
Dim apintKensakuJyouken             '検索条件(ソート順)
Dim apintKensakuJyouken2            '検索条件
Dim apintYear                       '年
Dim apintMonth                      '月
Dim apintDay                        '日
Dim apstrTanaoroshiDay              '棚卸日
Dim apstrTanaGetudo					'棚卸月度
Dim apstrErrMsgSub                  'エラー補助
Dim aplngMidashiCnt                 '見出数
Dim aplngMeisaiCnt                  '明細行数
Dim apstrDataTbl()                  '検索結果データ
Dim aplngDataCnt                    '検索データ総数
Dim apEditFlg                       '編集フラグ
Dim apstrNow

Const COLIDX_SYOKUZAICD = 0         '食材名称
Const COLIDX_SYOKUZAINM = 1         '食材名称
Const COLIDX_RIRONZAIKO = 2         '理論在庫数
Const COLIDX_TANAOROSHISUU = 3      '棚卸数量
Const COLIDX_TANNI = 4              '単位
Const COLIDX_TANAOROSHITANKA = 5    '単価
Const COLIDX_TANAOROSHIKINGAKU = 6  '金額
Const COLIDX_DAIBUNRUICD = 7        '大分類CD
Const COLIDX_DAIBUNRUINM = 8        '大分類名称
Const COLIDX_TYUUBUNRUICD = 9       '中分類CD
Const COLIDX_TYUUBUNRUINM = 10      '中分類名称
Const COLIDX_RECKBN = 11            'レコード区分

    'セッションチェック
    if cfSessionChk then 
		'DB接続
		call cfConnectDatabase
				
		call asMain
		 'JavaScript関数作成
		call cfFormatNumber()
		call csRoundNumber()
		
		'DB切断
		call cfCloseDatabase	
   end if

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
'*  更新履歴　: 2004/09/21 Ver 001 版数を001とする  by 山村
'*  　　　　　: 2005/09/13 Ver 002 マスタデータ取得関数を必ず通す  by toho大森
'************************************************************************

'☆☆☆　Satus表示　☆☆☆☆
	apcntStatus=20
	call csSetPGSTATUS_H()
'☆☆☆　Satus表示　☆☆☆☆
	apstrNow= Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss")
	
    '情報取得
    call asGetParams

	'マスタデータ取得
	if Not(afGetMst()) then exit sub
    
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

    '検索実行時はワーク作成
    if (apintKensakuHoukou = "0") then
		'操作監視履歴(検索開始)
		if PG_KANSHI="ON" then
			call cfSrchWriteLog(false,apstrNow)
		end if
'		'マスタデータ取得
'		if Not(afGetMst()) then exit sub
'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
		'WK作成
	    if afCreateWkData() = false then exit sub
'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
    end if

    select case Request("hidUpFlg")
    case "0"
        'データ取得
        if afGetData = false then exit sub
'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
        'HTML編集
        call asEditHTML
    case "1"
        'ワーク更新
        if afWkUpdate = false then exit sub
        'データ取得
        if afGetData = false then exit sub
'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
        'HTML編集
        call asEditHTML
    case "2"
'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
        'ワーク更新
        if afWkUpdate = false then exit sub
'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
        'データ更新
        if afUpdate = false then exit sub
        '結果表示
        asErrorHTML(11)
        exit sub
    end select
	if PG_KANSHI="ON" then
		call cfSrchWriteEndLog(false,apstrNow)
	end if

end sub

Sub asGetParams()
'************************************************************************
'*  関数名　　: Sub asGetParams()
'*  版数　　　: 001
'*  機能概要　: パラメータ情報の取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/09/21 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xIdx            'ループカウンタ

    '企業コード
    if Request("selKigyo")="" then
		apintFcKbn=0
		aplngKigyoCd = Session("Wk_ComCD")
	else
	'FCｵｰﾅｰ起動
		apintFcKbn=1
		aplngKigyoCd = Request("selKigyo")
	end if	
    '店舗コード
    aplngTenpoCd = Right(Request("selTenpo"),4)
    '部門コード
    aplngBumonCd = Request("selBumon")
    '発注分類コード
    aplngHBunruiCd = Request("selBunrui")
    if aplngHBunruiCd > 10000 then
        aplngHBunruiCd = right(aplngHBunruiCd,4)
        apintHBunruiKbn = 1
    else
        apintHBunruiKbn = 0
    end if
    '大分類コード
    aplngDBunruiCd = Request("selDaiBunrui")
    if aplngDBunruiCd = "" or aplngDBunruiCd = "NOSELECT" then
        aplngDBunruiCd = -1
    end if
    '中分類コード
    aplngCBunruiCd = Request("selChuBunrui")
    if aplngCBunruiCd = "" or aplngCBunruiCd = "NOSELECT" then
        aplngCBunruiCd = -1
    end if
    'SEISSIONID
    apstrSessionID  = Session.SessionID
    '作成日付
    if Request("hidSysDate")="" then
		apstrSysDate = Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss")
	else
		apstrSysDate = Request("hidSysDate")
	end if
	
    '表示件数
    apintKensu = Request("selKensu")
    '検索方向
    apintKensakuHoukou = Request("hidKensakuHoukou")
    '表示データ先頭
    apintRcdNumber = Request("hidRcdNumber")
    '検索条件
    apintKensakuJyouken = Request("radKensakuJyouken")
    apintKensakuJyouken2 = Request("radKensakuJyouken2")
    
    '棚卸日
    apintYear = Request("selYear")
    apintMonth = Request("selMonth")
    apintDay = Request("selDay")
    apstrTanaoroshiDay = apintYear & "/" & apintMonth & "/" & apintDay
    
    '決算日
    apintKessanbi = Request("hidKessanbi")
    '月度フラグ
    apintGetsudoFlg = Request("hidGetsudoFlg")
    '理論値表示区分
    apintRironchiKbn = 0+Request("hidRironchiHyoujiKbn")
    '店舗区分
    apintTenpoKbn = Request("hidTenpoKbn")
    '店舗名称
	apstrTenpoNm = Request("hidTenpoNm")
	
    '見出し数
    aplngMidashiCnt = Request("hidMidashiCnt")
    '明細数
    aplngMeisaiCnt = Request("hidMeisaiCnt")
	
end sub

function afGetMst()
'************************************************************************
'*  関数名　　: function afGetMst() 
'*  版数　　　: 001
'*  機能概要　: 検索条件のマスタデータ取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2004/09/21 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql	'SQL文
Dim xResult	'検索結果
Dim xTemp()	'検索結果格納配列
Dim xCnt	'検索結果件数
Dim xGetudo '月度

	afGetMst = false
	
	'企業仕入先マスタからデータ取得
	xSql = "SELECT M_店舗.店舗名称,M_店舗.店舗区分,M_在庫ｺﾝﾄﾛｰﾙ.理論在庫表示区分"
	xSql = xSql & ",M_企業.決算日,M_企業.月度ﾌﾗｸﾞ,M_在庫ｺﾝﾄﾛｰﾙ.締年月"
	xSql = xSql & " FROM M_店舗"
	xSql = xSql & " INNER JOIN M_企業 ON M_店舗.企業CD=M_企業.企業CD"
	xSql = xSql & " INNER JOIN M_在庫ｺﾝﾄﾛｰﾙ ON M_店舗.企業CD=M_在庫ｺﾝﾄﾛｰﾙ.企業CD"
	xSql = xSql & " WHERE M_店舗.企業CD = " & aplngKigyoCd
	xSql = xSql & " AND M_店舗.店舗CD = " & aplngTenpoCd
	xSql = xSql & " ORDER BY 店舗CD"

	xResult = cfMkArraySearchData(xSql,xCnt,xTemp,false)
	select case xResult
	case SQL_DATA_NONE
	'検索データ無し
		call asErrorHTML(3)
		exit function
	case SQL_NG
	'エラー
		call asErrorHTML(99)
		exit function
	case SQL_SUCCESS
		apstrTenpoNm=xTemp(0,0)
		apintTenpoKbn=xTemp(1,0)
		apintRironchiKbn=xTemp(2,0)
		apintKessanbi=xTemp(3,0)
		apintGetsudoFlg=xTemp(4,0)
		Call csGetGetudo(apstrTanaoroshiDay,apintKessanbi,apintGetsudoFlg,apstrTanaGetudo)
		'在庫締チェック
		if xTemp(4,0)<>"" then
			if apstrTanaGetudo<=xTemp(5,0) then
				apstrErrMsgSub=left(apstrTanaGetudo,4) & "年" & right(apstrTanaGetudo,2) & "月度"
				call asErrorHTML(4)
				exit function
			end if
			if apstrTanaGetudo > left(Format(DateAdd("m",2,xTemp(5,0) & "/01"),"yyyy/mm/dd"),7) then
				xGetudo=left(Format(DateAdd("m",-2,apstrTanaGetudo & "/01"),"yyyy/mm/dd"),7)
				apstrErrMsgSub=left(xGetudo,4) & "年" & right(xGetudo,2) & "月度"
				call asErrorHTML(2)
				exit function
			end if
		end if
	end select
	
	afGetMst = true
	
End function

function afCreateWkData()
'************************************************************************
'*  関数名　　: function afCreateWkData()
'*  版数　　　: 001
'*  機能概要　: ワーク作成
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了,False:異常終了
'*  備考　　　:
'*  更新履歴　: 2004/09/21 Ver 001 版数を001とする  by 山村
'*  　　　　　: 2005/09/02 Ver 002 レスポンスアップ対応  by toho大森
'*  　　　　　: 2005/11/07 Ver 003 バグ対応  by toho大森
'************************************************************************
Dim xobjCommand     'ｺﾏﾝﾄﾞ
Dim xSql            'SQL文
Dim xGetudoT		'処理月度
Dim xGetudoF        '年月

    afCreateWkData=false

On error resume next
'ストアド・関数を移植
'    'オブジェクト生成
'    Set xobjCommand = Server.CreateObject ("ADODB.Command")
'
'    'ワーク作成
'    With xobjCommand
'        'ｺﾈｸﾄ
'        Set .ActiveConnection = objConn
'        'TimeOut時間の設定
'        .CommandTimeout = SQL_TIMEOUT
'        'ｺﾏﾝﾄﾞﾀｲﾌﾟをｽﾄｱﾄﾞに設定
'        .CommandType = 4
'        'ｽﾄｱﾄﾞ名設定
'        .CommandText = "PG_棚卸入力取得"
'        'ﾊﾟﾗﾒｰﾀ設定
'        .Parameters.Append .CreateParameter("Return_Value",3,4)                                 '結果戻り値
'        .Parameters.Append .CreateParameter("KigyouCd",3,1,,aplngKigyoCd)                       '企業CD
'        .Parameters.Append .CreateParameter("Tanaoroshibi",200,1,10,apstrTanaoroshiDay)          '棚卸日
'        .Parameters.Append .CreateParameter("TenpoCd",3,1,,aplngTenpoCd)                        '店舗CD
'        .Parameters.Append .CreateParameter("BumonCd",3,1,,aplngBumonCd)                        '部門CD
'        .Parameters.Append .CreateParameter("HattyuuBunruiCd",3,1,,aplngHBunruiCd)        '発注分類CD
'        .Parameters.Append .CreateParameter("TourokuKbn",3,1,,apintHBunruiKbn)            '発注分類区分
'        .Parameters.Append .CreateParameter("DaibunruiCd",3,1,,aplngDBunruiCd)                '大分類CD
'        .Parameters.Append .CreateParameter("TyuubunruiCd",3,1,,aplngCBunruiCd)              '中分類CD
'        .Parameters.Append .CreateParameter("SessionID",200,1,20,apstrSessionID)                'ｾｯｼｮﾝID
'        .Parameters.Append .CreateParameter("SysDate",200,1,19,apstrSysDate)                    '作成日時
'        .Parameters.Append .CreateParameter("KensakuJyouken",3,1,,apintKensakuJyouken)          '検索条件
'        .Parameters.Append .CreateParameter("KensakuJyouken2",3,1,,apintKensakuJyouken2)        '検索条件2
'        .Parameters.Append .CreateParameter("RironchiHyoujiKbn",3,1,,apintRironchiKbn)    '理論値表示区分
'        .Parameters.Append .CreateParameter("MaxRow",3,1,,apintKensu)					'表示件数
'
'        Err.number = 0
'        '実行
'        .Execute
'        If Err.number <> 0 Then
'            call asErrorHTML(99)
'            exit function
'        End If
'    End With

Dim intDaibunruiCd			'大分類CD
Dim intTyuubunruiCd			'中分類CD

Dim strDaibunruiNm			'大分類名称
Dim strTyuubunruiNm			'中分類名称
Dim strSyokuzaiCd			'企業食材CD
Dim intDaibunruiCd_Sv		'大分類CD
Dim intTyuubunruiCd_Sv		'中分類CD
Dim intRowCount				'行数
Dim intPageCount			'ページ数

Dim strDateFrom				'変動分計算対象範囲FROM
Dim strDateTo				'変動分計算対象範囲TO
Dim strGetsudo				'対象月度
Dim strNengetsu				'年月
Dim intKessanbi				'決算日
Dim intGetsudoFlg			'月度ﾌﾗｸﾞ

Dim xZaikoKakuteiFrom
Dim xZaikoKakuteiTo

Dim xCnt
Dim xTemp()
Dim xIdx            'ループカウンタ

'********
'* 処理 *
'********

	'ワークテーブルからデータを削除
	xSql = "DELETE FROM WG_棚卸入力 "
	xSql = xSql & "WHERE SESSIONID = '" & apstrSessionID & "' "
	xSql = xSql & "AND 作成日時 = '" & apstrSysDate & "' "

	'実行
	objConn.EXECUTE xSql
	if err<>0 then		'エラー
	    call asErrorHTML(99)
	    exit function
	end if

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

'	'M_企業より決算日を取得
'	intKessanbi = 1
'	xSql = "SELECT intKessanbi = 決算日,intGetsudoFlg = 月度ﾌﾗｸﾞ FROM M_企業 "
'	xSql = xSql & "WHERE 企業CD = " & aplngKigyoCd
    
	'在庫締年月を取得
	xSql = "SELECT 締年月 FROM M_在庫ｺﾝﾄﾛｰﾙ WHERE 企業CD = " & aplngKigyoCd
    select case cfGetSearchData(xSql,strNengetsu,false)
    case SQL_DATA_NONE		'データ無し処理
        call asErrorHTML(1)
        exit function
    case SQL_NG				'異常終了
        call asErrorHTML(99)
        exit function
    end select

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
    
    IF ISNULL(strNengetsu) OR strNengetsu = "" then
        '在庫締年月が存在しない場合はシステム日付-1ヶ月度を使用する
        call csGetGetudo(DateAdd("m",-1,Format(now,"yyyy/mm/dd")),apintKessanbi,apintGetsudoFlg,strNengetsu)
    ELSE
        '在庫締年月が存在する場合は在庫締年月+1ヶ月を使用する
		call csGetGetudoDate(strNengetsu,apintKessanbi,apintGetsudoFlg,xZaikoKakuteiFrom,xZaikoKakuteiTo)
        strNengetsu = DateAdd("m",1,strNengetsu & "/01")
    end if

    '処理対象月最新棚卸日の取得
	call csGetGetudoDate(strNengetsu,apintKessanbi,apintGetsudoFlg,strDateFrom,strDateTo)

    '対象月度を取得
    call csGetGetudo(apstrTanaoroshiDay,apintKessanbi,apintGetsudoFlg,strGetsudo)

	'理論在庫計算
'    if cint(apintRironchiKbn) = 1 then	'理論値計算区分ONの場合のみ算出
'		'対象範囲内の在庫変動を取得 ⇒ フェーズ1
'		if afSetHenZaiko(1,strDateFrom,apstrTanaoroshiDay,"") = false then
'			call asErrorHTML(99)
'			exit function
'		end if

		'前回棚卸までの棚卸出庫数を取得
'		xSql = "SELECT G_棚卸F_GRP.企業食材CD,G_棚卸F_GRP.年月日,G_棚卸F.棚卸数 "
'		xSql = xSql & "FROM ( "
'		xSql = xSql & "  SELECT 企業食材CD,MAX(年月日) AS 年月日 "
'		xSql = xSql & "  FROM G_棚卸F "
'		xSql = xSql & "  WHERE 企業CD = " & aplngKigyoCd & " "
'		xSql = xSql & "  AND 店舗CD = " & aplngTenpoCd & " "
'		xSql = xSql & "  AND 部門CD = " & aplngBumonCd & " "
'		xSql = xSql & "  AND 年月日 >= '" & strDateFrom & "' "
'		xSql = xSql & "  AND 年月日 < '" & apstrTanaoroshiDay & "' "
'		xSql = xSql & "  GROUP BY 企業食材CD) AS G_棚卸F_GRP "
'		xSql = xSql & "INNER JOIN ( "
'		xSql = xSql & "  SELECT 企業食材CD,年月日,棚卸数 "
'		xSql = xSql & "  FROM G_棚卸F "
'		xSql = xSql & "  WHERE 企業CD = " & aplngKigyoCd & " "
'		xSql = xSql & "  AND 店舗CD = " & aplngTenpoCd & " "
'		xSql = xSql & "  AND 部門CD = " & aplngBumonCd & ") AS G_棚卸F "
'		xSql = xSql & "ON (G_棚卸F_GRP.企業食材CD = G_棚卸F.企業食材CD "
'		xSql = xSql & "AND G_棚卸F_GRP.年月日 = G_棚卸F.年月日) "
'		xSql = xSql & "ORDER BY G_棚卸F_GRP.企業食材CD "
    
'		select case cfMkArraySearchData(xSql,xCnt,xTemp,false)
'		case SQL_NG
'		'エラー
'			call asErrorHTML(99)
'			exit function
'		case SQL_SUCCESS
'			for xIdx=0 to ubound(xTemp,2)
'				'対象範囲内の在庫変動を取得 ⇒ フェーズ2
'				if afSetHenZaiko(2,strDateFrom,xTemp(1,xIdx),xTemp(0,xIdx)) = false then
'					call asErrorHTML(99)
'					exit function
'				end if

'			    xSql = "INSERT INTO WG_棚卸入力前回棚卸出庫数 ( "
'			    xSql = xSql & "SESSIONID,作成日時,企業食材CD,棚卸出庫数) "
'				xSql = xSql & "SELECT '" & apstrSessionID & "','" & apstrSysDate & "', "
'			    xSql = xSql & "'" & xTemp(0,xIdx) & "', "
'			    xSql = xSql & "  G_在庫F.前月末棚卸数 + 在庫変動.変動数量 - " & xTemp(2,xIdx) & " "
'			    xSql = xSql & "FROM ( "
'			    xSql = xSql & "  SELECT 企業食材CD,前月末棚卸数 "
'			    xSql = xSql & "  FROM G_在庫F "
'			    xSql = xSql & "  WHERE 企業CD = " & aplngKigyoCd & " "
'			    xSql = xSql & "  AND 店舗CD = " & aplngTenpoCd & " "
'			    xSql = xSql & "  AND 部門CD = " & aplngBumonCd & " "
'			    xSql = xSql & "  AND 企業食材CD = '" & xTemp(0,xIdx) & "') AS G_在庫F "
'			    xSql = xSql & "INNER JOIN ( "
'			    xSql = xSql & "  SELECT * FROM WG_棚卸入力在庫変動 "
'			    xSql = xSql & "  WHERE フェーズ = 2 "	'直前で抽出したデータのみ対象
'			    xSql = xSql & "  AND SESSIONID = '" & apstrSessionID & "' "
'			    xSql = xSql & "  AND 作成日時 = '" & apstrSysDate & "' "
'			    xSql = xSql & "  ) AS 在庫変動 "
'			    xSql = xSql & "ON G_在庫F.企業食材CD = 在庫変動.企業食材CD "

				'実行
'				objConn.EXECUTE xSql
				'エラー
'				if err<>0 then
'				    call asErrorHTML(99)
'				    exit function
'				end if
'			next
'		end select
'	end if

    'ワークテーブルにデータ追加
	xSql = "INSERT INTO WG_棚卸入力 ( "
	xSql = xSql & " SESSIONID,作成日時,ﾚｺｰﾄﾞ区分"
	xSql = xSql & ",処理区分"
	xSql = xSql & ",大分類CD,大分類名称"
	xSql = xSql & ",中分類CD,中分類名称"
	xSql = xSql & ",企業食材CD,企業食材名称"
	xSql = xSql & ",年月"
	xSql = xSql & ",単位名称"
	xSql = xSql & ",棚卸数,棚卸金額"
	xSql = xSql & ",棚卸単価,本部最終仕入単価"
    if cint(apintRironchiKbn) = 1 then	'理論値計算区分ONの場合のみ算出
		xSql = xSql & ",理論在庫数"
	end if
	xSql = xSql & ",優先順位,PKEY) "
	xSql = xSql & "SELECT '" & apstrSessionID & "','" & apstrSysDate & "',9"
    xSql = xSql & ",CASE WHEN G_棚卸F.棚卸数 IS NULL THEN 1 ELSE 0 END"	'処理区分
    xSql = xSql & ",VM_企業店舗食材.大分類CD,M_大分類.大分類名称"
    xSql = xSql & ",VM_企業店舗食材.中分類CD,M_中分類.中分類名称"
    xSql = xSql & ",VM_企業店舗食材.企業食材CD,VM_企業店舗食材.企業食材名称"
    xSql = xSql & ",IsNull(G_在庫F.年月,'')"
    xSql = xSql & ",M_単位.単位名称"
    xSql = xSql & ",G_棚卸F.棚卸数,ISNULL(G_棚卸F.棚卸金額,0)"
    xSql = xSql & ",IsNull(G_棚卸F.棚卸単価,IsNull( "
    xSql = xSql & "    CASE WHEN G_在庫F.年月 = '" & strGetsudo & "' THEN G_在庫F.当月末最終仕入単価 ELSE G_在庫F.翌月末最終仕入単価 END,"
    xSql = xSql & "    CASE WHEN 配送部門CD<>0 THEN"
    xSql = xSql & "         CASE WHEN 新振替単価開始日>'" & apstrTanaoroshiDay & "' THEN"
    xSql = xSql & "              CASE 振替単価適用区分"
    xSql = xSql & "              WHEN 0 THEN" 
    xSql = xSql & "                   ROUND((振替単価/100+1) * CASE WHEN VM_企業店舗食材.新仕入先開始日 > '" & apstrTanaoroshiDay & "' AND 仕入先CD Is Not Null "
    xSql = xSql & "                        THEN CASE WHEN VM_企業店舗食材.新単価開始日  > '" & apstrTanaoroshiDay & "' THEN VM_企業店舗食材.店舗旧売価 ELSE VM_企業店舗食材.店舗新売価 END"
    xSql = xSql & "                        ELSE CASE WHEN VM_企業店舗食材.新新単価開始日 > '" & apstrTanaoroshiDay & "' THEN VM_企業店舗食材.新店舗旧売価 ELSE VM_企業店舗食材.新店舗新売価 END END,2)"
    xSql = xSql & "              WHEN 1 THEN"
    xSql = xSql & "                   振替単価 + CASE WHEN VM_企業店舗食材.新仕入先開始日 > '" & apstrTanaoroshiDay & "' AND 仕入先CD Is Not Null "
    xSql = xSql & "                   THEN CASE WHEN VM_企業店舗食材.新単価開始日  > '" & apstrTanaoroshiDay & "' THEN VM_企業店舗食材.店舗旧売価 ELSE VM_企業店舗食材.店舗新売価 END"
    xSql = xSql & "                   ELSE CASE WHEN VM_企業店舗食材.新新単価開始日 > '" & apstrTanaoroshiDay & "' THEN VM_企業店舗食材.新店舗旧売価 ELSE VM_企業店舗食材.新店舗新売価 END END"
	xSql = xSql & "              ELSE 振替単価 END"
    xSql = xSql & "         ELSE"
    xSql = xSql & "              CASE 新振替単価適用区分"
    xSql = xSql & "              WHEN 0 THEN" 
    xSql = xSql & "                   ROUND((新振替単価/100+1) * CASE WHEN VM_企業店舗食材.新仕入先開始日 > '" & apstrTanaoroshiDay & "' AND 仕入先CD Is Not Null"
    xSql = xSql & "                        THEN CASE WHEN VM_企業店舗食材.新単価開始日  > '" & apstrTanaoroshiDay & "' THEN VM_企業店舗食材.店舗旧売価 ELSE VM_企業店舗食材.店舗新売価 END"
    xSql = xSql & "                        ELSE CASE WHEN VM_企業店舗食材.新新単価開始日 > '" & apstrTanaoroshiDay & "' THEN VM_企業店舗食材.新店舗旧売価 ELSE VM_企業店舗食材.新店舗新売価 END END,2)"
    xSql = xSql & "              WHEN 1 THEN"
    xSql = xSql & "                   新振替単価 + CASE WHEN VM_企業店舗食材.新仕入先開始日 > '" & apstrTanaoroshiDay & "' AND 仕入先CD Is Not Null "
    xSql = xSql & "                   THEN CASE WHEN VM_企業店舗食材.新単価開始日  > '" & apstrTanaoroshiDay & "' THEN VM_企業店舗食材.店舗旧売価 ELSE VM_企業店舗食材.店舗新売価 END"
    xSql = xSql & "                   ELSE CASE WHEN VM_企業店舗食材.新新単価開始日 > '" & apstrTanaoroshiDay & "' THEN VM_企業店舗食材.新店舗旧売価 ELSE VM_企業店舗食材.新店舗新売価 END END"
	xSql = xSql & "              ELSE 新振替単価 END"
	xSql = xSql & "         END"         
	xSql = xSql & "    ELSE CASE WHEN 半製品区分=1 THEN 半製品原価"
    xSql = xSql & "         ELSE CASE WHEN VM_企業店舗食材.新仕入先開始日 > '" & apstrTanaoroshiDay & "' AND 仕入先CD Is Not Null "
    xSql = xSql & "                   THEN CASE WHEN VM_企業店舗食材.新単価開始日  > '" & apstrTanaoroshiDay & "' THEN VM_企業店舗食材.店舗旧売価 ELSE VM_企業店舗食材.店舗新売価 END"
    xSql = xSql & "              ELSE CASE WHEN VM_企業店舗食材.新新単価開始日 > '" & apstrTanaoroshiDay & "' THEN VM_企業店舗食材.新店舗旧売価 ELSE VM_企業店舗食材.新店舗新売価 END"
    xSql = xSql & "    END  END  END))"
    xSql = xSql & ",IsNull(G_棚卸F.棚卸単価,IsNull( "
    xSql = xSql & "    CASE WHEN G_在庫F.年月 = '" & strGetsudo & "' THEN G_在庫F.当月末本部最終仕入単価 ELSE G_在庫F.翌月末本部最終仕入単価 END,"
	xSql = xSql & "    CASE WHEN 半製品区分=1 THEN 半製品原価"
    xSql = xSql & "    ELSE CASE WHEN VM_企業店舗食材.新仕入先開始日 > '" & apstrTanaoroshiDay & "' AND 仕入先CD Is Not Null"
    xSql = xSql & "              THEN CASE WHEN VM_企業店舗食材.新単価開始日  > '" & apstrTanaoroshiDay & "' THEN VM_企業店舗食材.本部旧売価 ELSE VM_企業店舗食材.本部新売価 END"
    xSql = xSql & "              ELSE CASE WHEN VM_企業店舗食材.新新単価開始日 > '" & apstrTanaoroshiDay & "' THEN VM_企業店舗食材.新本部旧売価 ELSE VM_企業店舗食材.新本部新売価 END"
    xSql = xSql & "         END"
    xSql = xSql & "    END))"
    if cint(apintRironchiKbn) = 1 then	'理論値計算区分ONの場合のみ算出
'		xSql = xSql & ",G_在庫F.前月末棚卸数 + 在庫変動Tbl.変動数量 - ISNULL(棚卸出庫Tbl.棚卸出庫数,0)"
		xSql = xSql & ",IsNull(TMP_最終棚卸数.棚卸数,G_在庫F.前月末棚卸数)"
	end if
	if clng(aplngHBunruiCd)<>0 then
		xSql = xSql & ",IsNull(VM_店舗ｵｰﾀﾞﾌﾞｯｸ.優先順位,9999)"
	else
		xSql = xSql & ",9999"
	end if
    xSql = xSql & ",99999"
    xSql = xSql & " FROM"
    'ﾒｲﾝﾃｰﾌﾞﾙ(食材ﾏｽﾀ)
    xSql = xSql & " (SELECT *," & aplngBumonCd & " AS 部門CD FROM VM_企業店舗食材"
    xSql = xSql & "  WHERE 企業CD = " & aplngKigyoCd & " AND 店舗CD = " & aplngTenpoCd 
    if aplngDBunruiCd<>-1 then
		xSql = xSql & " AND 大分類CD = " & aplngDBunruiCd
    end if
     if aplngCBunruiCd<>-1 then
		xSql = xSql & " AND 大分類CD = " & aplngDBunruiCd
    end if  
    xSql = xSql & " ) VM_企業店舗食材"
'    xSql = xSql & "    LEFT JOIN "
'   xSql = xSql & "      (SELECT 店舗CD,部門CD FROM M_部門 WHERE 企業CD = " & aplngKigyoCd
'    xSql = xSql & "       UNION SELECT 店舗CD,0 AS 部門CD FROM M_店舗 WHERE 企業CD = " & aplngKigyoCd
'    xSql = xSql & "      ) AS M_部門 "
'    xSql = xSql & "      ON VM_企業店舗食材.店舗CD = M_部門.店舗CD) "
    xSql = xSql & " LEFT JOIN G_在庫F "
    xSql = xSql & "   ON VM_企業店舗食材.企業CD = G_在庫F.企業CD"
    xSql = xSql & "  AND VM_企業店舗食材.店舗CD = G_在庫F.店舗CD"
    xSql = xSql & "  AND VM_企業店舗食材.部門CD = G_在庫F.部門CD"
    xSql = xSql & "  AND VM_企業店舗食材.企業食材CD = G_在庫F.企業食材CD"
   	if clng(aplngHBunruiCd)<>0 then
		xSql = xSql & " INNER JOIN (SELECT * FROM VM_店舗ｵｰﾀﾞﾌﾞｯｸ"
		xSql = xSql & "            WHERE 企業CD = " & aplngKigyoCd & " AND 店舗CD = " & aplngTenpoCd 
		xSql = xSql & "              AND VM_店舗ｵｰﾀﾞﾌﾞｯｸ.発注分類CD = " & aplngHBunruiCd 
		xSql = xSql & "              AND VM_店舗ｵｰﾀﾞﾌﾞｯｸ.登録区分 = " & apintHBunruiKbn & ") VM_店舗ｵｰﾀﾞﾌﾞｯｸ"
		xSql = xSql & "   ON VM_企業店舗食材.企業CD = VM_店舗ｵｰﾀﾞﾌﾞｯｸ.企業CD"
		xSql = xSql & "  AND VM_企業店舗食材.店舗CD = VM_店舗ｵｰﾀﾞﾌﾞｯｸ.店舗CD"
		xSql = xSql & "  AND VM_企業店舗食材.企業食材CD = VM_店舗ｵｰﾀﾞﾌﾞｯｸ.食材CD"
	else
		xSql = xSql & " LEFT JOIN (SELECT 企業CD,店舗CD,食材CD FROM VM_店舗ｵｰﾀﾞﾌﾞｯｸ"
		xSql = xSql & "            WHERE 企業CD = " & aplngKigyoCd & " AND 店舗CD = " & aplngTenpoCd 
		xSql = xSql & "            GROUP BY 企業CD,店舗CD,食材CD) VM_店舗ｵｰﾀﾞﾌﾞｯｸ"
		xSql = xSql & "   ON VM_企業店舗食材.企業CD = VM_店舗ｵｰﾀﾞﾌﾞｯｸ.企業CD"
		xSql = xSql & "  AND VM_企業店舗食材.店舗CD = VM_店舗ｵｰﾀﾞﾌﾞｯｸ.店舗CD"
		xSql = xSql & "  AND VM_企業店舗食材.企業食材CD = VM_店舗ｵｰﾀﾞﾌﾞｯｸ.食材CD"
	end if
'    xSql = xSql & "    LEFT JOIN M_店舗 "
'    xSql = xSql & "      ON (VM_企業店舗食材.企業CD = M_店舗.企業CD "
'    xSql = xSql & "      AND VM_企業店舗食材.店舗CD = M_店舗.店舗CD)) "
    xSql = xSql & " LEFT JOIN M_大分類 "
    xSql = xSql & "   ON VM_企業店舗食材.企業CD = M_大分類.企業CD"
    xSql = xSql & "  AND VM_企業店舗食材.大分類CD = M_大分類.大分類CD"
    xSql = xSql & " LEFT JOIN M_中分類 "
    xSql = xSql & "   ON VM_企業店舗食材.企業CD = M_中分類.企業CD"
    xSql = xSql & "  AND VM_企業店舗食材.大分類CD = M_中分類.大分類CD"
    xSql = xSql & "  AND VM_企業店舗食材.中分類CD = M_中分類.中分類CD"
    xSql = xSql & " LEFT JOIN M_単位 "
    xSql = xSql & "   ON CASE WHEN 半製品区分=1 OR 配送部門CD<>0 THEN 本部在庫単位"
	xSql = xSql & "           ELSE CASE WHEN VM_企業店舗食材.新仕入先開始日 > '" & apstrTanaoroshiDay & "' AND 仕入先CD Is Not Null"
    xSql = xSql & "                THEN VM_企業店舗食材.単価単位 ELSE VM_企業店舗食材.新単価単位 END END= M_単位.単位CD"
    xSql = xSql & " LEFT JOIN (SELECT * FROM G_棚卸F WHERE 企業CD = " & aplngKigyoCd & " AND 店舗CD = " & aplngTenpoCd & " AND 年月日 = '" & apstrTanaoroshiDay & "') G_棚卸F"
    xSql = xSql & "   ON VM_企業店舗食材.企業CD = G_棚卸F.企業CD "
    xSql = xSql & "  AND VM_企業店舗食材.店舗CD = G_棚卸F.店舗CD "
    xSql = xSql & "  AND VM_企業店舗食材.部門CD = G_棚卸F.部門CD "
    xSql = xSql & "  AND VM_企業店舗食材.企業食材CD = G_棚卸F.企業食材CD "
    if cint(apintRironchiKbn) = 1 then	'理論値計算区分ONの場合のみ算出
		'最終棚卸日
		xSql = xSql & " LEFT JOIN (SELECT 企業CD,店舗CD,部門CD,MAX(年月日) 最終棚卸日,企業食材CD FROM G_棚卸F"
		xSql = xSql & "            WHERE 企業CD = " & aplngKigyoCd & " AND 店舗CD = " & aplngTenpoCd & " AND 部門CD = " & aplngBumonCd
		xSql = xSql & "              AND 年月日>'" & xZaikoKakuteiTo & "'"
		xSql = xSql & "              AND 年月日<'" & apstrTanaoroshiDay & "'"
		xSql = xSql & "            GROUP BY 企業CD,店舗CD,部門CD,企業食材CD) TMP_最終棚卸日"
		xSql = xSql & "   ON VM_企業店舗食材.企業CD = TMP_最終棚卸日.企業CD"
		xSql = xSql & "  AND VM_企業店舗食材.店舗CD = TMP_最終棚卸日.店舗CD"
		xSql = xSql & "  AND VM_企業店舗食材.部門CD = TMP_最終棚卸日.部門CD "
		xSql = xSql & "  AND VM_企業店舗食材.企業食材CD = TMP_最終棚卸日.企業食材CD"
		'最終棚卸数量
		xSql = xSql & " LEFT JOIN (SELECT 企業CD,店舗CD,部門CD,年月日 最終棚卸日,企業食材CD,棚卸数 FROM G_棚卸F"
		xSql = xSql & "            WHERE 企業CD = " & aplngKigyoCd & " AND 店舗CD = " & aplngTenpoCd & " AND 部門CD = " & aplngBumonCd
		xSql = xSql & "           ) TMP_最終棚卸数"
		xSql = xSql & "   ON TMP_最終棚卸日.企業CD = TMP_最終棚卸数.企業CD"
		xSql = xSql & "  AND TMP_最終棚卸日.店舗CD = TMP_最終棚卸数.店舗CD"
		xSql = xSql & "  AND TMP_最終棚卸日.部門CD = TMP_最終棚卸数.部門CD "
		xSql = xSql & "  AND TMP_最終棚卸日.企業食材CD = TMP_最終棚卸数.企業食材CD"
		xSql = xSql & "  AND TMP_最終棚卸日.最終棚卸日 = TMP_最終棚卸数.最終棚卸日"
'		xSql = xSql & "LEFT JOIN ( "
'		xSql = xSql & "  SELECT * FROM WG_棚卸入力在庫変動 "
'		xSql = xSql & "  WHERE フェーズ = 1 "	'先に抽出したデータのみ対象
'		xSql = xSql & "  AND SESSIONID = '" & apstrSessionID & "' "
'		xSql = xSql & "  AND 作成日時 = '" & apstrSysDate & "' "
'		xSql = xSql & "  ) AS 在庫変動Tbl "
'		xSql = xSql & "ON G_在庫F.企業食材CD = 在庫変動Tbl.企業食材CD "
'		xSql = xSql & "LEFT JOIN ( "
'		xSql = xSql & "  SELECT * FROM WG_棚卸入力前回棚卸出庫数 "
'		xSql = xSql & "  WHERE SESSIONID = '" & apstrSessionID & "' "
'		xSql = xSql & "  AND 作成日時 = '" & apstrSysDate & "' "
'		xSql = xSql & "  ) AS 棚卸出庫Tbl "
'		xSql = xSql & "ON G_在庫F.企業食材CD = 棚卸出庫Tbl.企業食材CD "
	end if
'    xSql = xSql & "WHERE VM_企業店舗食材.企業CD = " & aplngKigyoCd & " "
'    xSql = xSql & "AND VM_企業店舗食材.店舗CD = " & aplngTenpoCd & " "
'    xSql = xSql & "AND M_部門.部門CD = " & aplngBumonCd & " "
'   xSql = xSql & "AND ((VM_店舗ｵｰﾀﾞﾌﾞｯｸ.発注分類CD = " & aplngHBunruiCd & " "
'   xSql = xSql & "      AND VM_店舗ｵｰﾀﾞﾌﾞｯｸ.登録区分 = " & apintHBunruiKbn & ") "
'   xSql = xSql & "      OR (VM_店舗ｵｰﾀﾞﾌﾞｯｸ.発注分類CD IS NULL AND " & aplngHBunruiCd & "= 0)) "
'	if aplngDBunruiCd <> "" then
'		xSql = xSql & "AND (VM_企業店舗食材.大分類CD = " & aplngDBunruiCd & " OR " & aplngDBunruiCd & " = -1) "
'	end if
'	if aplngCBunruiCd <> "" then
'		xSql = xSql & "AND (VM_企業店舗食材.中分類CD = " & aplngCBunruiCd & " OR " & aplngCBunruiCd & " = -1) "
'	end if
'   xSql = xSql & "AND ((G_棚卸F.棚卸数 IS NULL AND " & apintKensakuJyouken2 & " = 0) "
'    xSql = xSql & "      OR (G_棚卸F.棚卸数 IS NOT NULL AND " & apintKensakuJyouken2 & " = 1) OR " & apintKensakuJyouken2 & " = 2) "

	select case cint(apintKensakuJyouken2)
	case 0
		xSql = xSql & " WHERE G_棚卸F.企業食材CD Is Null"
   		if clng(aplngHBunruiCd)=0 then
   			xSql = xSql & " AND VM_店舗ｵｰﾀﾞﾌﾞｯｸ.食材CD Is Null"
   		end if
	case 1
		xSql = xSql & " WHERE Not G_棚卸F.企業食材CD Is Null"
   		if clng(aplngHBunruiCd)=0 then
   			xSql = xSql & " AND VM_店舗ｵｰﾀﾞﾌﾞｯｸ.食材CD Is Null"
   		end if
	case else
   		if clng(aplngHBunruiCd)=0 then
   			xSql = xSql & " WHERE VM_店舗ｵｰﾀﾞﾌﾞｯｸ.食材CD Is Null"
   		end if
	end select
	
	'実行
	objConn.EXECUTE xSql
	if err<>0 then		'エラー
	    call asErrorHTML(99)
	    exit function
	end if

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

    if cint(apintRironchiKbn) = 1 then	'理論値計算区分ONの場合のみ算出
		xSql = " INSERT INTO WG_棚卸入力_振替出庫 "
		xSql = xSql & " (SESSIONID,作成日時,企業食材CD,振替出庫数)"
		xSql = xSql & "SELECT '" & apstrSessionID & "','" & apstrSysDate & "'"
		xSql = xSql & ",TMP_振替出庫数.企業食材CD,IsNull(TMP_振替出庫数.振替出庫数,0)"
		xSql = xSql & " FROM"
		'棚卸以降振替(出庫)数量
		xSql = xSql & " (SELECT TMP_振出.企業CD,振替元店舗CD,振替元部門CD,TMP_振出.企業食材CD,SUM(振替数量) 振替出庫数"
		xSql = xSql & "  FROM (SELECT * FROM G_振替F"
		xSql = xSql & "        WHERE 企業CD = " & aplngKigyoCd & " AND 振替元店舗CD = " & aplngTenpoCd & " AND 振替元部門CD = " & aplngBumonCd & ") TMP_振出"
		xSql = xSql & "        LEFT JOIN (SELECT 企業CD,店舗CD,部門CD,MAX(年月日) 最終棚卸日,企業食材CD FROM G_棚卸F"
		xSql = xSql & "                   WHERE 企業CD = " & aplngKigyoCd & " AND 店舗CD = " & aplngTenpoCd & " AND 部門CD = " & aplngBumonCd
		xSql = xSql & "                     AND 年月日>'" & xZaikoKakuteiTo & "'"
		xSql = xSql & "                     AND 年月日<'" & apstrTanaoroshiDay & "'"
		xSql = xSql & "                   GROUP BY 企業CD,店舗CD,部門CD,企業食材CD) TMP_最終棚卸日"
		xSql = xSql & "          ON TMP_振出.企業CD = TMP_最終棚卸日.企業CD"
		xSql = xSql & "         AND TMP_振出.振替元店舗CD = TMP_最終棚卸日.店舗CD"
		xSql = xSql & "         AND TMP_振出.振替元部門CD = TMP_最終棚卸日.部門CD "
		xSql = xSql & "         AND TMP_振出.企業食材CD = TMP_最終棚卸日.企業食材CD"
		xSql = xSql & "  WHERE 振替日>IsNull(TMP_最終棚卸日.最終棚卸日,'')"
		xSql = xSql & "    AND 振替日<='" & apstrTanaoroshiDay & "'"
		xSql = xSql & "    AND 振替日>'" & xZaikoKakuteiTo & "'"
		xSql = xSql & "  GROUP BY TMP_振出.企業CD,振替元店舗CD,振替元部門CD,TMP_振出.企業食材CD) TMP_振替出庫数"

		objConn.EXECUTE xSql
		if err<>0 then		'エラー
		    call asErrorHTML(99)
		    exit function
		end if

'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

		xSql = " INSERT INTO WG_棚卸入力_振替入庫 "
		xSql = xSql & " (SESSIONID,作成日時,企業食材CD,振替入庫数)"
		xSql = xSql & "SELECT '" & apstrSessionID & "','" & apstrSysDate & "'"
		xSql = xSql & ",TMP_振替入庫数.企業食材CD,IsNull(TMP_振替入庫数.振替入庫数,0)"
		xSql = xSql & " FROM"
		'棚卸以降振替(入庫)数量
		xSql = xSql & " (SELECT TMP_振入.企業CD,振替先店舗CD,振替先部門CD,TMP_振入.企業食材CD,SUM(振替数量) 振替入庫数"
		xSql = xSql & "  FROM (SELECT * FROM G_振替F"
		xSql = xSql & "        WHERE 企業CD = " & aplngKigyoCd & " AND 振替先店舗CD = " & aplngTenpoCd & " AND 振替先部門CD = " & aplngBumonCd & ") TMP_振入"
		xSql = xSql & "        LEFT JOIN (SELECT 企業CD,店舗CD,部門CD,MAX(年月日) 最終棚卸日,企業食材CD FROM G_棚卸F"
		xSql = xSql & "                   WHERE 企業CD = " & aplngKigyoCd & " AND 店舗CD = " & aplngTenpoCd & " AND 部門CD = " & aplngBumonCd
		xSql = xSql & "                     AND 年月日>'" & xZaikoKakuteiTo & "'"
		xSql = xSql & "                     AND 年月日<'" & apstrTanaoroshiDay & "'"
		xSql = xSql & "                   GROUP BY 企業CD,店舗CD,部門CD,企業食材CD) TMP_最終棚卸日"
		xSql = xSql & "          ON TMP_振入.企業CD = TMP_最終棚卸日.企業CD"
		xSql = xSql & "         AND TMP_振入.振替先店舗CD = TMP_最終棚卸日.店舗CD"
		xSql = xSql & "         AND TMP_振入.振替先部門CD = TMP_最終棚卸日.部門CD "
		xSql = xSql & "         AND TMP_振入.企業食材CD = TMP_最終棚卸日.企業食材CD"
		xSql = xSql & "  WHERE 振替日>IsNull(TMP_最終棚卸日.最終棚卸日,'')"
		xSql = xSql & "    AND 振替日<='" & apstrTanaoroshiDay & "'"
		xSql = xSql & "    AND 振替日>'" & xZaikoKakuteiTo & "'"
		xSql = xSql & "  GROUP BY TMP_振入.企業CD,振替先店舗CD,振替先部門CD,TMP_振入.企業食材CD) TMP_振替入庫数"

		objConn.EXECUTE xSql
		if err<>0 then		'エラー
		    call asErrorHTML(99)
		    exit function
		end if

'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

		xSql = " INSERT INTO WG_棚卸入力_仕入入庫 "
		xSql = xSql & " (SESSIONID,作成日時,企業食材CD,仕入入庫数)"
		xSql = xSql & "SELECT '" & apstrSessionID & "','" & apstrSysDate & "'"
		xSql = xSql & ",TMP_仕入数.企業食材CD,IsNull(TMP_仕入数.仕入数量,0)"
		xSql = xSql & " FROM"
		'棚卸以降仕入数量
		xSql = xSql & " (SELECT TMP_仕入.企業CD,TMP_仕入.店舗CD,TMP_仕入.部門CD,S_仕入伝票MF.企業食材CD,SUM(CASE WHEN 伝票区分=1 THEN -仕入数量 ELSE 仕入数量 END) 仕入数量"
		xSql = xSql & "  FROM (SELECT 企業CD,店舗CD,部門CD,企業伝票番号,伝票区分,精算仕入日 FROM S_仕入伝票HF"
		xSql = xSql & "        WHERE 企業CD = " & aplngKigyoCd & " AND 店舗CD = " & aplngTenpoCd & " AND 部門CD = " & aplngBumonCd & " AND 伝票区分<>2) TMP_仕入"
		xSql = xSql & "        LEFT JOIN S_仕入伝票MF"
		xSql = xSql & "          ON TMP_仕入.企業CD = S_仕入伝票MF.企業CD"
		xSql = xSql & "         AND TMP_仕入.企業伝票番号 = S_仕入伝票MF.企業伝票番号"
		xSql = xSql & "        LEFT JOIN (SELECT 企業CD,店舗CD,部門CD,MAX(年月日) 最終棚卸日,企業食材CD FROM G_棚卸F"
		xSql = xSql & "                    WHERE 企業CD = " & aplngKigyoCd & " AND 店舗CD = " & aplngTenpoCd & " AND 部門CD = " & aplngBumonCd
		xSql = xSql & "                      AND 年月日>'" & xZaikoKakuteiTo & "'"
		xSql = xSql & "                      AND 年月日<'" & apstrTanaoroshiDay & "'"
		xSql = xSql & "                   GROUP BY 企業CD,店舗CD,部門CD,企業食材CD) TMP_最終棚卸日"
		xSql = xSql & "          ON TMP_仕入.企業CD = TMP_最終棚卸日.企業CD"
		xSql = xSql & "         AND TMP_仕入.店舗CD = TMP_最終棚卸日.店舗CD"
		xSql = xSql & "         AND TMP_仕入.部門CD = TMP_最終棚卸日.部門CD "
		xSql = xSql & "         AND S_仕入伝票MF.企業食材CD = TMP_最終棚卸日.企業食材CD"
		xSql = xSql & " WHERE 精算仕入日>IsNull(TMP_最終棚卸日.最終棚卸日,'')"
		xSql = xSql & "   AND 精算仕入日<='" & apstrTanaoroshiDay & "'"
		xSql = xSql & "   AND 精算仕入日>'" & xZaikoKakuteiTo & "'"
		xSql = xSql & " GROUP BY TMP_仕入.企業CD,TMP_仕入.店舗CD,TMP_仕入.部門CD,S_仕入伝票MF.企業食材CD) TMP_仕入数"

		objConn.EXECUTE xSql
		if err<>0 then		'エラー
		    call asErrorHTML(99)
		    exit function
		end if

'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

		xSql = " INSERT INTO WG_棚卸入力_廃棄出庫 "
		xSql = xSql & " (SESSIONID,作成日時,企業食材CD,廃棄出庫数)"
		xSql = xSql & "SELECT '" & apstrSessionID & "','" & apstrSysDate & "'"
		xSql = xSql & ",TMP_廃棄出庫数.企業食材CD,IsNull(TMP_廃棄出庫数.廃棄出庫数,0)"
		xSql = xSql & " FROM"
		'棚卸以降廃棄数量
		xSql = xSql & " (SELECT TMP_廃棄.企業CD,TMP_廃棄.店舗CD,TMP_廃棄.部門CD,TMP_廃棄.企業食材CD,SUM(廃棄数量) 廃棄出庫数"
		xSql = xSql & "  FROM (SELECT * FROM G_食材廃棄F"
		xSql = xSql & "        WHERE 企業CD = " & aplngKigyoCd & " AND 店舗CD = " & aplngTenpoCd & " AND 部門CD = " & aplngBumonCd & ") TMP_廃棄"
		xSql = xSql & "        LEFT JOIN (SELECT 企業CD,店舗CD,部門CD,MAX(年月日) 最終棚卸日,企業食材CD FROM G_棚卸F"
		xSql = xSql & "                   WHERE 企業CD = " & aplngKigyoCd & " AND 店舗CD = " & aplngTenpoCd & " AND 部門CD = " & aplngBumonCd
		xSql = xSql & "                     AND 年月日>'" & xZaikoKakuteiTo & "'"
		xSql = xSql & "                     AND 年月日<'" & apstrTanaoroshiDay & "'"
		xSql = xSql & "                   GROUP BY 企業CD,店舗CD,部門CD,企業食材CD) TMP_最終棚卸日"
		xSql = xSql & "          ON TMP_廃棄.企業CD = TMP_最終棚卸日.企業CD"
		xSql = xSql & "         AND TMP_廃棄.店舗CD = TMP_最終棚卸日.店舗CD"
		xSql = xSql & "         AND TMP_廃棄.部門CD = TMP_最終棚卸日.部門CD "
		xSql = xSql & "         AND TMP_廃棄.企業食材CD = TMP_最終棚卸日.企業食材CD"
		xSql = xSql & "  WHERE 廃棄日>IsNull(TMP_最終棚卸日.最終棚卸日,'')"
		xSql = xSql & "    AND 廃棄日<='" & apstrTanaoroshiDay & "'"
		xSql = xSql & "    AND 廃棄日>'" & xZaikoKakuteiTo & "'"
		xSql = xSql & "  GROUP BY TMP_廃棄.企業CD,TMP_廃棄.店舗CD,TMP_廃棄.部門CD,TMP_廃棄.企業食材CD) TMP_廃棄出庫数"

		objConn.EXECUTE xSql
		if err<>0 then		'エラー
		    call asErrorHTML(99)
		    exit function
		end if

'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

		xSql = " INSERT INTO WG_棚卸入力_出庫 "
		xSql = xSql & " (SESSIONID,作成日時,企業食材CD,出庫数)"
		xSql = xSql & "SELECT '" & apstrSessionID & "','" & apstrSysDate & "'"
		xSql = xSql & ",TMP_出庫数.企業食材CD,IsNull(TMP_出庫数.出庫数,0)"
		xSql = xSql & " FROM"
		'棚卸以降出庫数量
		xSql = xSql & " (SELECT TMP_出庫.企業CD,TMP_出庫.店舗CD,TMP_出庫.部門CD,TMP_出庫.企業食材CD,SUM(出庫数量) 出庫数"
		xSql = xSql & "  FROM (SELECT * FROM G_出庫F"
		xSql = xSql & "        WHERE 企業CD = " & aplngKigyoCd & " AND 店舗CD = " & aplngTenpoCd & " AND 部門CD = " & aplngBumonCd & ") TMP_出庫"
		xSql = xSql & "        LEFT JOIN (SELECT 企業CD,店舗CD,部門CD,MAX(年月日) 最終棚卸日,企業食材CD FROM G_棚卸F"
		xSql = xSql & "                   WHERE 企業CD = " & aplngKigyoCd & " AND 店舗CD = " & aplngTenpoCd & " AND 部門CD = " & aplngBumonCd
		xSql = xSql & "                     AND 年月日>'" & xZaikoKakuteiTo & "'"
		xSql = xSql & "                     AND 年月日<'" & apstrTanaoroshiDay & "'"
		xSql = xSql & "                   GROUP BY 企業CD,店舗CD,部門CD,企業食材CD) TMP_最終棚卸日"
		xSql = xSql & "          ON TMP_出庫.企業CD = TMP_最終棚卸日.企業CD"
		xSql = xSql & "         AND TMP_出庫.店舗CD = TMP_最終棚卸日.店舗CD"
		xSql = xSql & "         AND TMP_出庫.部門CD = TMP_最終棚卸日.部門CD "
		xSql = xSql & "         AND TMP_出庫.企業食材CD = TMP_最終棚卸日.企業食材CD"
		xSql = xSql & "  WHERE 出庫日>IsNull(TMP_最終棚卸日.最終棚卸日,'')"
		xSql = xSql & "    AND 出庫日<='" & apstrTanaoroshiDay & "'"
		xSql = xSql & "    AND 出庫日>'" & xZaikoKakuteiTo & "'"
		xSql = xSql & "  GROUP BY TMP_出庫.企業CD,TMP_出庫.店舗CD,TMP_出庫.部門CD,TMP_出庫.企業食材CD) TMP_出庫数"

		objConn.EXECUTE xSql
		if err<>0 then		'エラー
		    call asErrorHTML(99)
		    exit function
		end if
	
'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

		xSql = " UPDATE WG_棚卸入力 SET"
		xSql = xSql & " 理論在庫数=理論在庫数+IsNull(振替入庫数,0)+IsNull(仕入入庫数,0)"
		xSql = xSql & "           -IsNull(振替出庫数,0)-IsNull(廃棄出庫数,0)-IsNull(出庫数,0)"
		xSql = xSql & " FROM WG_棚卸入力"
		xSql = xSql & " LEFT JOIN WG_棚卸入力_振替出庫"
		xSql = xSql & "   ON WG_棚卸入力.SESSIONID = WG_棚卸入力_振替出庫.SESSIONID"
		xSql = xSql & "  AND WG_棚卸入力.作成日時 = WG_棚卸入力_振替出庫.作成日時"
		xSql = xSql & "  AND WG_棚卸入力.企業食材CD = WG_棚卸入力_振替出庫.企業食材CD"
		xSql = xSql & " LEFT JOIN WG_棚卸入力_振替入庫"
		xSql = xSql & "   ON WG_棚卸入力.SESSIONID = WG_棚卸入力_振替入庫.SESSIONID"
		xSql = xSql & "  AND WG_棚卸入力.作成日時 = WG_棚卸入力_振替入庫.作成日時"
		xSql = xSql & "  AND WG_棚卸入力.企業食材CD = WG_棚卸入力_振替入庫.企業食材CD"
		xSql = xSql & " LEFT JOIN WG_棚卸入力_仕入入庫"
		xSql = xSql & "   ON WG_棚卸入力.SESSIONID = WG_棚卸入力_仕入入庫.SESSIONID"
		xSql = xSql & "  AND WG_棚卸入力.作成日時 = WG_棚卸入力_仕入入庫.作成日時"
		xSql = xSql & "  AND WG_棚卸入力.企業食材CD = WG_棚卸入力_仕入入庫.企業食材CD"
		xSql = xSql & " LEFT JOIN WG_棚卸入力_廃棄出庫"
		xSql = xSql & "   ON WG_棚卸入力.SESSIONID = WG_棚卸入力_廃棄出庫.SESSIONID"
		xSql = xSql & "  AND WG_棚卸入力.作成日時 = WG_棚卸入力_廃棄出庫.作成日時"
		xSql = xSql & "  AND WG_棚卸入力.企業食材CD = WG_棚卸入力_廃棄出庫.企業食材CD"
		xSql = xSql & " LEFT JOIN WG_棚卸入力_出庫"
		xSql = xSql & "   ON WG_棚卸入力.SESSIONID = WG_棚卸入力_出庫.SESSIONID"
		xSql = xSql & "  AND WG_棚卸入力.作成日時 = WG_棚卸入力_出庫.作成日時"
		xSql = xSql & "  AND WG_棚卸入力.企業食材CD = WG_棚卸入力_出庫.企業食材CD"

		xSql = xSql & " WHERE WG_棚卸入力.SESSIONID='" & apstrSessionID & "'"
		xSql = xSql & "   AND WG_棚卸入力.作成日時='" & apstrSysDate & "'"

		objConn.EXECUTE xSql
		if err<>0 then		'エラー
		    call asErrorHTML(99)
		    exit function
		end if
	
	end if
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	
    '分類順の場合は見出し用のレコードを作製
    IF apintKensakuJyouken = 1 then
        xSql = "SELECT 大分類CD,大分類名称,中分類CD,中分類名称,企業食材CD "
        xSql = xSql & "FROM WG_棚卸入力 "
        xSql = xSql & "WHERE SESSIONID = '" & apstrSessionID & "' "
        xSql = xSql & "AND 作成日時 = '" & apstrSysDate & "' "
        xSql = xSql & "ORDER BY 大分類CD,中分類CD "

		select case cfMkArraySearchData(xSql,xCnt,xTemp,false)
		case SQL_DATA_NONE,SQL_DATA_DEL
		'データ無し処理
			call asErrorHTML(3)
			exit function
		case SQL_NG
		'Dbエラー時処理
			call asErrorHTML(99)
			exit function
		end select

        intDaibunruiCd_Sv = -1         '大分類CD
        intTyuubunruiCd_Sv = -1        '中分類CD
        intRowCount = 0                '行数
        intPageCount = 1               '頁数

        '件数分繰り返す
        for xIdx=0 to ubound(xTemp,2)
			'レコードデータの読込
			intDaibunruiCd  = xTemp(0,xIdx)
			strDaibunruiNm  = xTemp(1,xIdx)
			intTyuubunruiCd = xTemp(2,xIdx)
			strTyuubunruiNm = xTemp(3,xIdx)
			strSyokuzaiCd   = xTemp(4,xIdx)
        
            '先頭行、または大分類CDが変わった場合は大分類の見出しを作成
            IF intRowCount = 0 OR cint(intDaibunruiCd) <> cint(intDaibunruiCd_Sv) then
                '見出し登録
                xSql = "INSERT INTO WG_棚卸入力 ( "
                xSql = xSql & "  SESSIONID,作成日時,ﾚｺｰﾄﾞ区分,処理区分,年月,大分類CD, "
                xSql = xSql & "  大分類名称,中分類CD,中分類名称,企業食材CD,PKEY) "
                xSql = xSql & "VALUES( "
                xSql = xSql & "'" & apstrSessionID & "','" & apstrSysDate & "', "
                xSql = xSql & "1,0,''," & intDaibunruiCd & ",'" & strDaibunruiNm & "', "
                xSql = xSql & intTyuubunruiCd & ",'" & strTyuubunruiNm & "', "
                xSql = xSql & "'" & strSyokuzaiCd & "'," & intPageCount & ") "

				'実行
				objConn.EXECUTE xSql
				'エラー
				if err<>0 then
				    call asErrorHTML(99)
				    exit function
				end if

                '分類CDを保存
                intDaibunruiCd_Sv = intDaibunruiCd
                intRowCount = intRowCount + 1
                intTyuubunruiCd_Sv = -1
            end if
            
            IF cint(intTyuubunruiCd) <> cint(intTyuubunruiCd_Sv) then
            '中分類CDが変わった場合は中分類の見出しを作成
                '見出し登録
                xSql = "INSERT INTO WG_棚卸入力 ( "
                xSql = xSql & "  SESSIONID,作成日時,ﾚｺｰﾄﾞ区分,処理区分,年月,大分類CD, "
                xSql = xSql & "  大分類名称,中分類CD,中分類名称,企業食材CD,PKEY) "
                xSql = xSql & "VALUES( "
                xSql = xSql & "'" & apstrSessionID & "','" & apstrSysDate & "', "
                xSql = xSql & "2,0,''," & intDaibunruiCd & ",'" & strDaibunruiNm & "', "
                xSql = xSql & intTyuubunruiCd & ",'" & strTyuubunruiNm & "', "
                xSql = xSql & "'" & strSyokuzaiCd & "'," & intPageCount & ") "

				'実行
				objConn.EXECUTE xSql
				'エラー
				if err<>0 then
				    call asErrorHTML(99)
				    exit function
				end if
				intRowCount = intRowCount + 1
                '分類CDを保存
                intTyuubunruiCd_Sv = intTyuubunruiCd
            ELSE
            END if

            '行数カウントアップ
            intRowCount = intRowCount + 1
            IF cint(intRowCount) >= cint(apintKensu) then
                intRowCount = 0
                intPageCount = intPageCount + 1
            END if
        next
    END if


'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

'    'ｵﾌﾞｼﾞｪｸﾄ解放
'    Set xobjCommand = Nothing

    '締が行われていないデータの存在チェック
    xSql = "SELECT MIN(年月) FROM WG_棚卸入力"
    xSql = xSql & " WHERE SESSIONID ='" & apstrSessionID & "'"
    xSql = xSql & " AND 作成日時 = '" & apstrSysDate & "'"
    xSql = xSql & " AND 年月 <> ''"
    select case cfGetSearchData(xSql,xGetudoF,false)
    case SQL_SUCCESS
'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
        Call csGetGetudo(apstrTanaoroshiDay,apintKessanbi,apintGetsudoFlg,xGetudoT)
        xGetudoT = Left(Format(DateAdd("m",-1,xGetudoT & "/01"),"yyyy/mm/dd"),7)
        if xGetudoF < xGetudoT then
            apstrErrMsgSub = Left(xGetudoF,4) & "年" & Right(xGetudoF,2) & "月度"
		    call asErrorHTML(2)
		    exit function
        end if
	case SQL_DATA_NONE
	case SQL_NG
		call asErrorHTML(99)
		exit function
    end select

    '分類順の場合、分類見出し数（大分類数+中分類数）を取得
    if apintKensakuJyouken = "1" then
        xSql = "SELECT COUNT(大分類CD)"
        xSql = xSql & " FROM WG_棚卸入力"
        xSql = xSql & " WHERE SESSIONID ='" & apstrSessionID & "'"
        xSql = xSql & " AND 作成日時 = '" & apstrSysDate & "'"
        xSql = xSql & " AND ﾚｺｰﾄﾞ区分 <> 9"
        select case cfGetSearchData(xSql,aplngMidashiCnt,false)
        case SQL_SUCCESS
'☆☆☆　Satus表示　☆☆☆☆
			call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
        case SQL_DATA_NONE
        'データ無し処理
            call asErrorHTML(1)
            exit function
        case SQL_NG
        '異常終了
            call asErrorHTML(99)
            exit function
        end select
    else
        aplngMidashiCnt = 0
    end if

    afCreateWkData = true

end function

function afSetHenZaiko(pPhase,pFromDay,pToDay,pSyokuzaiCD)
'************************************************************************
'*  関数名　　: function afSetHenZaiko(pPhase,pFromDay,pToDay,pSyokuzaiCD)
'*  版数　　　: 001
'*  機能概要　: 在庫変動データ取得
'*  引数　　　: pPhase:フェーズ(1 or 2:条件が異なる) pFromDay:対象開始日 pToDay:対象終了日 pSyokuzaiCD:食材CD
'*  戻り値　　: True:正常終了,False:異常終了
'*  備考　　　:
'*  更新履歴　: 2005/09/07 Ver 001 版数を001とする  by toho大森
'************************************************************************
	Dim xSql                'SQL文

    afSetHenZaiko = false

	'対象範囲内の在庫変動を取得
    xSql = "INSERT INTO WG_棚卸入力在庫変動 ( "
    xSql = xSql & "SESSIONID,作成日時,フェーズ,企業食材CD,変動数量,変動金額) "
	xSql = xSql & "SELECT '" & apstrSessionID & "','" & apstrSysDate & "'," & pPhase & ", "
	xSql = xSql & "  G_在庫F.企業食材CD AS 企業食材CD, "
	xSql = xSql & "  ISNULL(S_仕入伝票F.仕入入庫数,0) + ISNULL(G_振替F_振替先.振替数量,0) "
	xSql = xSql & "  - ISNULL(G_振替F_振替元.振替数量,0) - ISNULL(G_出庫F.出庫数量,0) "
	xSql = xSql & "  - ISNULL(G_食材廃棄F.廃棄数量,0) AS 変動数量, "
	xSql = xSql & "  ISNULL(S_仕入伝票F.仕入入庫金額,0) + ISNULL(G_振替F_振替先.振替金額,0) "
	xSql = xSql & "  - ISNULL(G_振替F_振替元.振替金額,0) - ISNULL(G_出庫F.出庫金額,0) "
	xSql = xSql & "  - ISNULL(G_食材廃棄F.廃棄金額,0) AS 変動金額 "
	xSql = xSql & "FROM ((((( "
	xSql = xSql & "  SELECT 企業食材CD FROM G_在庫F "
	xSql = xSql & "  WHERE 企業CD = " & aplngKigyoCd & " "
	xSql = xSql & "  AND 店舗CD = " & aplngTenpoCd & " "
	xSql = xSql & "  AND 部門CD = " & aplngBumonCd & " "
	if pSyokuzaiCD <> "" then
		xSql = xSql & "  AND 企業食材CD = '" & pSyokuzaiCD & "' "
	end if
	xSql = xSql & "  )AS G_在庫F "
	xSql = xSql & "  LEFT JOIN ( "
	xSql = xSql & "    SELECT S_仕入伝票MF.企業食材CD, "
	xSql = xSql & "      ISNULL(SUM(CASE WHEN S_仕入伝票HF.伝票区分 = 1 "
	xSql = xSql & "                      THEN -S_仕入伝票MF.仕入数量 "
	xSql = xSql & "                      ELSE S_仕入伝票MF.仕入数量 END),0) AS 仕入入庫数, "
	xSql = xSql & "      ISNULL(SUM(CASE WHEN S_仕入伝票HF.伝票区分 = 1 "
	xSql = xSql & "                      THEN -S_仕入伝票MF.店舗仕入金額 "
	xSql = xSql & "                      ELSE S_仕入伝票MF.店舗仕入金額 END),0) AS 仕入入庫金額 "
	xSql = xSql & "    FROM S_仕入伝票HF "
	xSql = xSql & "      INNER JOIN S_仕入伝票MF "
	xSql = xSql & "      ON (S_仕入伝票HF.企業CD = S_仕入伝票MF.企業CD "
	xSql = xSql & "      AND S_仕入伝票HF.企業伝票番号 = S_仕入伝票MF.企業伝票番号) "
	xSql = xSql & "    WHERE S_仕入伝票HF.企業CD = " & aplngKigyoCd & " "
	xSql = xSql & "    AND S_仕入伝票HF.店舗CD = " & aplngTenpoCd & " "
	xSql = xSql & "    AND S_仕入伝票HF.部門CD = " & aplngBumonCd & " "
	xSql = xSql & "    AND S_仕入伝票HF.精算仕入日 BETWEEN '" & pFromDay & "' AND '" & pToDay & "' "
	if pSyokuzaiCD <> "" then
		xSql = xSql & "    AND S_仕入伝票MF.企業食材CD = '" & pSyokuzaiCD & "' "
	end if
	xSql = xSql & "    GROUP BY S_仕入伝票MF.企業食材CD ) AS S_仕入伝票F "
	xSql = xSql & "  ON G_在庫F.企業食材CD = S_仕入伝票F.企業食材CD) "
	xSql = xSql & "  LEFT JOIN ( "
	xSql = xSql & "    SELECT 企業食材CD,SUM(振替数量) AS 振替数量,SUM(振替金額) AS 振替金額 "
	xSql = xSql & "    FROM G_振替F "
	xSql = xSql & "    WHERE 企業CD = " & aplngKigyoCd & " "
	xSql = xSql & "    AND 振替先店舗CD = " & aplngTenpoCd & " "
	xSql = xSql & "    AND 振替先部門CD = " & aplngBumonCd & " "
	xSql = xSql & "    AND 振替日 BETWEEN '" & pFromDay & "' AND '" & pToDay & "' "
	if pSyokuzaiCD <> "" then
		xSql = xSql & "    AND 企業食材CD = '" & pSyokuzaiCD & "' "
	end if
	xSql = xSql & "    GROUP BY 企業食材CD) AS G_振替F_振替先 "
	xSql = xSql & "  ON G_在庫F.企業食材CD = G_振替F_振替先.企業食材CD) "
	xSql = xSql & "  LEFT JOIN ( "
	xSql = xSql & "    SELECT 企業食材CD,SUM(振替数量) AS 振替数量,SUM(振替金額) AS 振替金額 "
	xSql = xSql & "    FROM G_振替F "
	xSql = xSql & "    WHERE 企業CD = " & aplngKigyoCd & " "
	xSql = xSql & "    AND 振替元店舗CD = " & aplngTenpoCd & " "
	xSql = xSql & "    AND 振替元部門CD = " & aplngBumonCd & " "
	xSql = xSql & "    AND 振替日 BETWEEN '" & pFromDay & "' AND '" & pToDay & "' "
	if pSyokuzaiCD <> "" then
		xSql = xSql & "    AND 企業食材CD = '" & pSyokuzaiCD & "' "
	end if
	xSql = xSql & "    GROUP BY 企業食材CD) AS G_振替F_振替元 "
	xSql = xSql & "  ON G_在庫F.企業食材CD = G_振替F_振替元.企業食材CD) "
	xSql = xSql & "  LEFT JOIN ( "
	xSql = xSql & "    SELECT 企業食材CD,SUM(出庫数量) AS 出庫数量,SUM(出庫金額) AS 出庫金額 "
	xSql = xSql & "    FROM G_出庫F "
	xSql = xSql & "    WHERE 企業CD = " & aplngKigyoCd & " "
	xSql = xSql & "    AND 店舗CD = " & aplngTenpoCd & " "
	xSql = xSql & "    AND 部門CD = " & aplngBumonCd & " "
	xSql = xSql & "    AND 出庫日 BETWEEN '" & pFromDay & "' AND '" & pToDay & "' "
	if pSyokuzaiCD <> "" then
		xSql = xSql & "    AND 企業食材CD = '" & pSyokuzaiCD & "' "
	end if
	xSql = xSql & "    GROUP BY 企業食材CD) AS G_出庫F "
	xSql = xSql & "  ON G_在庫F.企業食材CD = G_出庫F.企業食材CD) "
	xSql = xSql & "  LEFT JOIN ( "
	xSql = xSql & "    SELECT 企業食材CD,SUM(廃棄数量) AS 廃棄数量,SUM(廃棄金額) AS 廃棄金額 "
	xSql = xSql & "    FROM G_食材廃棄F "
	xSql = xSql & "    WHERE 企業CD = " & aplngKigyoCd & " "
	xSql = xSql & "    AND 店舗CD = " & aplngTenpoCd & " "
	xSql = xSql & "    AND 部門CD = " & aplngBumonCd & " "
	xSql = xSql & "    AND 廃棄日 BETWEEN '" & pFromDay & "' AND '" & pToDay & "' "
	if pSyokuzaiCD <> "" then
		xSql = xSql & "    AND 企業食材CD = '" & pSyokuzaiCD & "' "
	end if
	xSql = xSql & "    GROUP BY 企業食材CD) AS G_食材廃棄F "
	xSql = xSql & "  ON G_在庫F.企業食材CD = G_食材廃棄F.企業食材CD "

	'実行
	objConn.EXECUTE xSql
	'エラー
	if err<>0 then
	    exit function
	end if

    afSetHenZaiko = true

end function

function afGetData()
'************************************************************************
'*  関数名　　: function afGetData()
'*  版数　　　: 001
'*  機能概要　: データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了,False:異常終了
'*  備考　　　:
'*  更新履歴　: 2002/01/18 Ver 001 版数を001とする  by 田代
'************************************************************************
Dim xSql                'SQL文
Dim xResult          '戻り値

    afGetData = false

    xSql = "SELECT 企業食材CD,企業食材名称,理論在庫数,棚卸数"
    xSql = xSql & ",単位名称,棚卸単価,棚卸金額"
    xSql = xSql & ",大分類CD,大分類名称,中分類CD,中分類名称,ﾚｺｰﾄﾞ区分"
    xSql = xSql & " FROM WG_棚卸入力"
    xSql = xSql & " WHERE SESSIONID ='" & apstrSessionID & "'"
    xSql = xSql & " AND 作成日時 = '" & apstrSysDate & "'"
    xSql = xSql & " ORDER BY"
    if apintKensakuJyouken = "0" then
        xSql = xSql & " 優先順位,企業食材CD"
    else
        xSql = xSql & " 大分類CD,中分類CD,企業食材CD,PKEY,ﾚｺｰﾄﾞ区分"
    end if

    xResult = cfMkSearchTbl(xSql,apintKensakuHoukou,apintKensu,apintRcdNumber,aplngDataCnt,apstrDataTbl,false)
    select case xResult
    case SQL_SUCCESS
    case SQL_DATA_NONE
    'データ無し処理
        call asErrorHTML(1)
        exit function
    case SQL_NG
    '異常終了
        call asErrorHTML(99)
        exit function
    end select

    afGetData = true

end function

Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML()
'*  版数　　　: 001
'*  機能概要　: HTML編集
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/01/18 Ver 001 版数を001とする  by 田代
'************************************************************************
Dim xIdx        'ループカウンタ
Dim xMidashi
Dim xMeisai
Dim xNextTab

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_F()
	call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆

    apEditFlg = true

    'HTML文作成
%>
<body onload="frmMeisai.txtTanaoroshiSuu[0].focus();frmMeisai.txtTanaoroshiSuu[0].select();ajPrevOn();">
	<center>
    <form action="meisai.asp" method="post" name="frmMeisai" target="fraMeisai" onsubmit="return false">

	<div id="Layer_Top" style="position:absolute; width:100%; height:40px; z-index:2;top: 0px;left:0px;">
    <!--ボタン・件数部-->
    <table width="880px" border="0" cellspacing="0" cellpadding="1">
    <tr><td width="100%"  background=../../common/images/gg.gif>
    <table width="880px" border="0" cellspacing="0" cellpadding="1">
    <tr>
		<td width="12%" align="left">
		    <table width="100%" border="1" cellspacing="0" cellpadding="0" bordercolor="<% = GG_TABLE_BORDERCOLOR %>" bordercolordark="<% = GG_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GG_TABLE_BORDERCOLORLIGHT %>">
		    <tr height="23px">
				<td nowrap align="left" bgcolor="<% = GG_TABLE_TITLE %>" WIDTH="100%">
				<font color="white">
				　<%=apintYear%>年<%=apintMonth%>月<%=apintDay%>日(<%=format(apintYear & "/" & apintMonth & "/" & apintDay,"aaa")%>)
				</font></td></tr>
			</table></td>
		<td width="8%" align="right">　
<%
    'ページ判定処理
    if (apintRcdNumber+cint(apintKensu)-1)\apintKensu+1<>1 then
    '初回検索時,残りデータ無しの処理,最初のページのときの処理
%>
			<input type="button" value="前のデータ" name="btnBefore" style="HEIGHT: 23px; WIDTH: 65px" WIDTH="100%" onclick="afMeisaiChange(2);"></td>
<%
    end if
%>		</td>
		<td width="20%" align="center">
		    <table width="100%" border="1" cellspacing="0" cellpadding="0" bordercolor="<% = GG_TABLE_BORDERCOLOR %>" bordercolordark="<% = GG_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GG_TABLE_BORDERCOLORLIGHT %>">
		    <tr height="23px">
		    <td nowrap align="center" bgcolor="<% = GG_TABLE_TITLE %>">
		        <font color="white">件数：</font>
		        <font color="white"><strong><% = aplngDataCnt-aplngMidashiCnt %></strong></font>
				<font color="white">件（</font>
				<select name="selPage" style="WIDTH: 45px" onchange="MovePage(frmMeisai.selPage.value);">
				<%for xIdx=1 to (clng(aplngDataCnt)+clng(apintKensu)-1)\clng(apintKensu)
					if xIdx = clng(apintRcdNumber)/clng(apintKensu)+1 then
						%><option value="<%=xIdx%>" selected><%=xIdx%></option><%
					else
						%><option value="<%=xIdx%>"><%=xIdx%></option><%
					end if
				next%></select>
				<font color="white"> / <% = (clng(aplngDataCnt)+clng(apintKensu)-1)\clng(apintKensu) %>ページ）
				</font></td>
		    </table></td>
        <td width="8%" align="left">
<%
	if apintRcdNumber/apintKensu+1 < (Clng(aplngDataCnt)+apintKensu-1)\apintKensu then
%>
			<input type="button" value="次のデータ" name="btnAfter" style="HEIGHT: 23px; WIDTH: 65px" WIDTH="100%" onclick="afMeisaiChange(1);">
<%
	end if
%>		</td>
		<td width="27%" align="right">
		    <table width="100%" border="1" cellspacing="0" cellpadding="0" bordercolor="<% = GG_TABLE_BORDERCOLOR %>" bordercolordark="<% = GG_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GG_TABLE_BORDERCOLORLIGHT %>">
		    <tr height="23px">
				<td nowrap align="left" bgcolor="<% = GG_TABLE_TITLE %>">
				<font color="white">&nbsp;<%=apstrTenpoNm%></font></td></tr>
			</table></td>
	</tr></table>
    <!--見出し部-->
    <table width="880px" border="1" cellspacing="1" cellpadding="1" bordercolor="<% = GG_TABLE_BORDERCOLOR %>" bordercolordark="<% = GG_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GG_TABLE_BORDERCOLORLIGHT %>">
    <tr height="20px">
        <td align="center" bgcolor="<% = GG_TABLE_TITLE %>" nowrap>
            <font color="white">食材名</font></td>
<% if apintRironchiKbn = "1" then %>
        <td width="13%" align="center" bgcolor="<% = GG_TABLE_TITLE %>" nowrap>
            <font color="white">理論在庫数</font></td>
<% end if %>        
        <td width="13%" align="center" bgcolor="<% = GG_TABLE_TITLE %>" nowrap>
            <font color="white">棚卸数量</font></td>
        <td width="7%" align="center" bgcolor="<% = GG_TABLE_TITLE %>" nowrap>
            <font color="white">単位</font></td>
        <td width="13%" align="center" bgcolor="<% = GG_TABLE_TITLE %>" nowrap>
            <font color="white">単価</font></td>
        <td width="12%" align="center" bgcolor="<% = GG_TABLE_TITLE %>" nowrap>
            <font color="white">金額</font></td></tr></table>
    </td></tr></table>
    </div>
	<!-- 明細 -->
	<div id="Layer_Bottom" style="position:absolute; width:100%; height:100%; overflow-y: scroll;z-index:1; top: 0px; left:8px;">
    <table width="880px" border="1" cellspacing="1" cellpadding="1" bordercolor="<% = GG_TABLE_BORDERCOLOR %>" bordercolordark="<% = GG_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GG_TABLE_BORDERCOLORLIGHT %>">
    <tr height="45px"><td width="100%"></td></tr></table>
    <table width="880px" border="1" cellspacing="1" cellpadding="0" bordercolor="<% = GG_TABLE_BORDERCOLOR %>" bordercolordark="<% = GG_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GG_TABLE_BORDERCOLORLIGHT %>">
<%
	aplngMeisaiCnt = 0
	for xIdx = 0 to Ubound(apstrDataTbl,2)
	    select case apstrDataTbl(COLIDX_RECKBN,xIdx)
	    case "1"
	    '大分類ヘッダ
			xMidashi="大分類:" & apstrDataTbl(COLIDX_DAIBUNRUICD,xIdx) & " " & apstrDataTbl(COLIDX_DAIBUNRUINM,xIdx)
%>
    <tr height="20px">
        <!--大分類名-->
        <td align="left" bgcolor="<% = GG_TABLE_SUBFIELD %>" nowrap
          colspan="6"><font color=white><%=xMidashi%></font></td></tr>
<%
		case "2"
		'中分類ヘッダ
			if apstrDataTbl(COLIDX_TYUUBUNRUICD,xIdx) = "0" then 
				xMidashi="中分類:未設定"
			else 
                xMidashi="中分類:" & apstrDataTbl(COLIDX_TYUUBUNRUICD,xIdx) & " " & apstrDataTbl(COLIDX_TYUUBUNRUINM,xIdx)
			end if  
%>
    <tr height="20px">
        <!--中分類名-->
		<td align="left" bgcolor="<% = GG_TABLE_SUBFIELD %>" nowrap 
		 colspan="6"><font color=white><%=xMidashi%></font></td></tr>
<%
		case else
    '明細データ
			if IsNumeric(apstrDataTbl(COLIDX_RIRONZAIKO,xIdx)) then 
				xMeisai=FormatNumber(apstrDataTbl(COLIDX_RIRONZAIKO,xIdx),3)
			else 
				xMeisai="&nbsp;"
			end if
			if xIdx = Ubound(apstrDataTbl,2) then
				if (apintRcdNumber+cint(apintKensu)-1)\apintKensu+1<>1 then
					xNextTab="btnBefore.focus();"
				end if
				if apintRcdNumber/apintKensu+1 < (Clng(aplngDataCnt)+apintKensu-1)\apintKensu then
					xNextTab="btnAfter.focus();"
				end if
			else
				xNextTab="txtTanaoroshiSuu[" & aplngMeisaiCnt+1 & "].focus();"
			end if
%>
        <!--食材名-->
        <td align="left" bgcolor="<% = GG_TABLE_FIELD %>" nowrap>
            <%=apstrDataTbl(COLIDX_SYOKUZAINM,xIdx)%></td>
<%
			if apintRironchiKbn = "1" then %>
			<!--理論在庫数-->
			<td width="13%" align="right" bgcolor="<% = GG_TABLE_FIELD %>" nowrap><%=xMeisai%></td>
<%
			end if 
%>        
        <!--棚卸数量-->
        <td width="13%" align="right" bgcolor="<% = GG_TABLE_FIELD %>" nowrap>
            <input name="txtTanaoroshiSuu" style="text-align:right" style="WIDTH:100%" maxlength="15" <% if IsNumeric(apstrDataTbl(COLIDX_TANAOROSHISUU,xIdx)) then %> value="<%=FormatNumber(apstrDataTbl(COLIDX_TANAOROSHISUU,xIdx),3)%>" <% else %> value <% end if %> 
            onchange="parent.fraList.frmSearch.hidUpFlg.value=1;asCngTanaoroshiSuu(<%=aplngMeisaiCnt%>,false);
            hidUpFlg_Row[<%=aplngMeisaiCnt%>].value='1';hidUpFlg.value='1'"
            onkeyup="if(window.event.keyCode==13){<%=xNextTab%>}" onfocus="this.select();"></td>
        <!--単位-->
        <td width="7%" align="center" bgcolor="<% = GG_TABLE_FIELD %>" nowrap>
            <%=cfSetSpace(apstrDataTbl(COLIDX_TANNI,xIdx))%></td>
        <!--単価-->
        <td width="13%" align="right" bgcolor="<% = GG_TABLE_FIELD %>" nowrap>
            <%=FormatNumber(apstrDataTbl(COLIDX_TANAOROSHITANKA,xIdx),2)%></td>
        <input type="hidden" name="hidTanaoroshiTanka" value="<%=apstrDataTbl(COLIDX_TANAOROSHITANKA,xIdx)%>">
        <!--金額-->
        <td width="12%" align="right" bgcolor="<% = GG_TABLE_FIELD %>" nowrap>
            <span id="spnTanaoroshiKingaku">
                <%=FormatNumber(apstrDataTbl(COLIDX_TANAOROSHIKINGAKU,xIdx),0)%></span></td></tr>
        <input type="hidden" name="hidTanaoroshiKingaku" value="<%=FormatNumber(apstrDataTbl(COLIDX_TANAOROSHIKINGAKU,xIdx),0)%>">
        <!--食材CD-->
        <input type="hidden" name="hidSyokuzaiCd" value="<%=apstrDataTbl(COLIDX_SYOKUZAICD,xIdx)%>">
        <!--更新フラグ-->
        <input type="hidden" name="hidUpFlg_Row" value="0">
<%
        aplngMeisaiCnt = aplngMeisaiCnt + 1
    end select
next
%>
            <!--ダミー-->
            <!--棚卸数量-->
            <input type="hidden" name="txtTanaoroshiSuu">
            <!--単価-->
            <input type="hidden" name="hidTanaoroshiTanka">
            <!--金額-->
            <span id="spnTanaoroshiKingaku"></span>
            <input type="hidden" name="hidTanaoroshiKingaku">
            <!--食材CD-->
            <input type="hidden" name="hidSyokuzaiCd">
            <!--更新フラグ-->
            <input type="hidden" name="hidUpFlg_Row" value="0">
            <!--検索部-->
            <input type="hidden" name="radKensakuJyouken" value="<%=apintKensakuJyouken%>">             <!--検索条件-->
            <input type="hidden" name="radKensakuJyouken2" value="<%=apintKensakuJyouken2%>">           <!--検索条件2-->
            <input type="hidden" name="selYear" value="<%=apintYear%>">                                 <!--棚卸日(年)-->
            <input type="hidden" name="selMonth" value="<%=apintMonth%>">                               <!--棚卸日(月)-->
            <input type="hidden" name="selDay" value="<%=apintDay%>">                                   <!--棚卸日(日)-->
            <input type="hidden" name="selKigyo" value="<%=Request("selKigyo")%>">                      <!--企業(FCｻﾞｰ)コード-->
            <input type="hidden" name="selTenpo" value="<%=aplngTenpoCd%>">                             <!--店舗コード-->
            <input type="hidden" name="selBumon" value="<%=aplngBumonCd%>">                             <!--部門コード-->
            <input type="hidden" name="selBunrui" value="<%=aplngHBunruiCd%>">             <!--発注分類コード-->
            <input type="hidden" name="selDaiBunrui" value="<%=aplngDBunruiCd%>">                     <!--大分類コード-->
            <input type="hidden" name="selChuBunrui" value="<%=aplngCBunruiCd%>">                   <!--中分類コード-->
            <input type="hidden" name="selKensu" value="<%=apintKensu%>">                                 <!--棚卸日(年)-->
            <input type="hidden" name="hidKensakuHoukou">                                               <!--検索方向-->
            <input type="hidden" name="hidRcdNumber" value="<%= apintRcdNumber %>">                     <!--開始ﾚｺｰﾄﾞ位置-->
            <input type="hidden" name="hidUpFlg" value="0">                                             <!--更新フラグ-->
            <input type="hidden" name="hidSysDate" value="<%= apstrSysDate %>">                         <!--作成日付-->
            <input type="hidden" name="hidMidashiCnt" value="<%=aplngMidashiCnt%>">                     <!--見出し数-->
            <input type="hidden" name="hidMeisaiCnt" value="<%=aplngMeisaiCnt%>">                       <!--表示明細行数-->
            <input type="hidden" name="hidRironchiHyoujiKbn" value="<%=apintRironchiKbn%>">       <!--理論在庫表示区分--> 
            <input type="hidden" name="hidTenpoNm" value="<%=apstrTenpoNm%>">							<!--店舗名称--> 
        </table></div>
    </form>
    
</center>
</body>
</html>
<%
end sub

function afWkUpdate()
'************************************************************************
'*  関数名　　: function afWkUpdate()
'*  版数　　　: 001
'*  機能概要　: ワークファイル更新
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了,False:異常終了
'*  備考　　　:
'*  更新履歴　: 2002/01/18 Ver 001 版数を001とする  by 田代
'************************************************************************
    Dim xSql            'SQL
    Dim xIdx            'ループカウンタ
    Dim apintRecCont        '更新レコード件数

    On Error Resume Next

    afWkUpdate = false
    
    for xIdx = 1 to aplngMeisaiCnt
        '変更された行のみ更新
        if Request("hidUpFlg_Row")(xIdx) = "1" then
'☆☆☆　Satus表示　☆☆☆☆
			call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
            'SQL作成
            xSql = "UPDATE WG_棚卸入力 SET"
            xSql = xSql & " 処理区分=1"
            if Request("txtTanaoroshiSuu")(xIdx) = "" then
                xSql = xSql & ",棚卸数=NULL"
            else 
                xSql = xSql & ",棚卸数=" & CCur(Request("txtTanaoroshiSuu")(xIdx))
            end if
            xSql = xSql & ",棚卸金額=" & CCur(Request("hidTanaoroshiKingaku")(xIdx))
            xSql = xSql & " WHERE SESSIONID ='" & apstrSessionID & "'"
            xSql = xSql & " AND 作成日時 = '" & apstrSysDate & "'"
            xSql = xSql & " AND 企業食材CD = '" & Request("hidSyokuzaiCd")(xIdx) & "'"
            xSql = xSql & " AND ﾚｺｰﾄﾞ区分 = 9"
            '実行
    	    objConn.EXECUTE xSql,apintRecCont
    	    'エラー
    	    if err<>0 then
    	        call asErrorHTML(99)
    	        exit function
    	    end if
    	end if
	next    
	

    afWkUpdate = true
    
end function

function afUpdate()
'************************************************************************
'*  関数名　　: function afUpdate()
'*  版数　　　: 001
'*  機能概要　: 更新
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了,False:異常終了
'*  備考　　　:
'*  更新履歴　: 2002/01/18 Ver 001 版数を001とする  by 田代
'*  　　　　　: 2005/09/10 Ver 002 レスポンスアップ対応  by toho大森
'*  　　　　　: 2008/09/01 Rev 8.9.1 棚卸データが同食材で複数件ある場合(部門違い)、
'*  　　　　　:                      更新時キー重複エラーになるバグ修正 by M.Iiduka
'************************************************************************
Dim xobjCommand         'ｺﾏﾝﾄﾞ
Dim xSql                'SQL文

    afUpdate=false

'    'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
'    On Error Resume Next

'ストアド・関数を移植
'    'オブジェクト生成
'    Set xobjCommand = Server.CreateObject ("ADODB.Command")
'
'    'ワーク作成
'    With xobjCommand
'        'ｺﾈｸﾄ
'        Set .ActiveConnection = objConn
'        'TimeOut時間の設定
'        .CommandTimeout = SQL_TIMEOUT
'        'ｺﾏﾝﾄﾞﾀｲﾌﾟをｽﾄｱﾄﾞに設定
'        .CommandType = 4
'        'ｽﾄｱﾄﾞ名設定
'        .CommandText = "PG_棚卸入力更新"
'        'ﾊﾟﾗﾒｰﾀ設定
'        .Parameters.Append .CreateParameter("Return_Value",3,4)                             '結果戻り値
'        .Parameters.Append .CreateParameter("KigyouCd",3,1,,aplngKigyoCd)                   '企業CD
'        .Parameters.Append .CreateParameter("Tanaoroshibi",200,1,10,apstrTanaoroshiDay)      '棚卸日
'        .Parameters.Append .CreateParameter("TenpoCd",3,1,,aplngTenpoCd)                    '店舗CD
'        .Parameters.Append .CreateParameter("BumonCd",3,1,,aplngBumonCd)                    '部門CD
'        .Parameters.Append .CreateParameter("SessionID",200,1,20,apstrSessionID)            'ｾｯｼｮﾝID
'        .Parameters.Append .CreateParameter("SysDate",200,1,19,apstrSysDate)                '作成日時
'        .Parameters.Append .CreateParameter("UserID",200,1,8,Session("LogonID"))            'ﾕｰｻﾞID
'        .Parameters.Append .CreateParameter("Update",200,1,19,cfSetDatetime())              '更新日付
'
'        Err.number = 0
'
'        '実行
'        .Execute
'        If Err.number <> 0 OR .Parameters("Return_Value").value = -1 Then
'            call asErrorHTML(99)
'            exit function
'        End If
'    End With

Dim strUpdate					'更新日付

Dim strNengetsu					'年月
Dim strSyokuzaiCd               '企業食材CD
Dim mnyTanaoroshiSuu            '棚卸数
Dim mnyTanaoroshiSuu2           '棚卸数
Dim mnyTanaoroshiKingaku        '棚卸金額
Dim mnyTanaoroshiTanka          '棚卸単価
Dim mnyHonbuTanka               '本部最終仕入単価
Dim intKessanbi                 '決算日
Dim intGetsudoFlg               '月度ﾌﾗｸﾞ

Dim strDefalutNengetsu          '既定年月
Dim strSaishinTanaoroshibi      '最新棚卸日
Dim strTaisyouTsuki_Saishin     '処理対象月最新棚卸日
Dim strTanaoroshiNengetsu       '棚卸年月
Dim intTsukiKbn                 '月区分 (0:当月,1:翌月)
Dim intSaishinTsukiKbn			'最新棚卸日月区分 (0:当月,1:翌月)
Dim strGetsudoHanni_From        '月度範囲(From)
Dim strGetsudoHanni_To          '月度範囲(TO)
Dim strTougetsuKaishibi         '当月開始日
Dim strYokugetsudo				'翌月度
Dim strYokugetsuShimebi         '翌月締年月日
Dim strTanaoroshiYokujitsu      '棚卸翌日
Dim mnyTanaoroshigoHendouSuu	'変動数量
Dim mnyTanaoroshigoHendouKingaku	'変動金額

Dim mnyTanaoroshiSyukkoSuu_T	'当月棚卸出庫数
Dim mnyTanaoroshiSyukkoKin_T	'当月棚卸出庫金額
Dim mnyTanaoroshiSyukkoSuu_Y	'当月棚卸出庫数
Dim mnyTanaoroshiSyukkoKin_Y	'当月棚卸出庫金額

Dim strZaikoF_Koushinbi			'在庫F更新日
Dim intZaikoF_KoushinTsukiKbn	'在庫F月区分

Dim intWork						'ワーク
Dim strWork                     'ワーク

Dim xCnt
Dim xTemp()
Dim xTemp2()
Dim xTemp3()
Dim xTemp4()
Dim xTemp5()
Dim xIdx						'ループカウンタ
Dim strDateFrom					'対象範囲FROM
Dim strDateTo					'対象範囲TO
Dim strSaishinTanaoroshiGetu	'最新棚卸日月
Dim strZaikoF_KoushinGetsudo	'在庫F更新棚卸月

'********
'* 処理 *
'********

	strUpdate = cfSetDatetime()		'システム日付

'	'M_企業より決算日を取得
'	intKessanbi = 1
'	xSql = "SELECT intKessanbi = 決算日,intGetsudoFlg = 月度ﾌﾗｸﾞ FROM M_企業 "
'	xSql = xSql & "WHERE 企業CD = " & aplngKigyoCd

	'在庫締年月を取得
	xSql = "SELECT 締年月 FROM M_在庫ｺﾝﾄﾛｰﾙ WHERE 企業CD = " & aplngKigyoCd
    select case cfGetSearchData(xSql,strDefalutNengetsu,false)
    case SQL_DATA_NONE		'データ無し処理
        call asErrorHTML(1)
        exit function
    case SQL_NG				'異常終了
        call asErrorHTML(99)
        exit function
    end select

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

    IF ISNULL(strDefalutNengetsu) OR strDefalutNengetsu = "" then
        '在庫締年月が存在しない場合はシステム日付-1ヶ月度を使用する
        call csGetGetudo(DateAdd("m",-1,Format(now,"yyyy/mm/dd")),apintKessanbi,apintGetsudoFlg,strDefalutNengetsu)
    ELSE
        '在庫締年月が存在する場合は在庫締年月+1ヶ月を使用する
        strDefalutNengetsu = LEFT(DateAdd("m",1,strDefalutNengetsu & "/01"),7)
    end if

	'棚卸年月の設定
    call csGetGetudo(apstrTanaoroshiDay,apintKessanbi,apintGetsudoFlg,strTanaoroshiNengetsu)

	'ワークテーブルからデータを取得
    xSql = "SELECT WG_棚卸入力.企業食材CD,WG_棚卸入力.棚卸数,WG_棚卸入力.棚卸金額,WG_棚卸入力.棚卸単価,WG_棚卸入力.本部最終仕入単価 "
    xSql = xSql & " FROM WG_棚卸入力 "
    
    'xSql = xSql & " LEFT JOIN (SELECT * FROM G_棚卸F WHERE 企業CD = " & aplngKigyoCd & " AND 店舗CD = " & aplngTenpoCd & " AND 年月日 = '" & apstrTanaoroshiDay & "') G_棚卸F"
    xSql = xSql & " LEFT JOIN (SELECT * FROM G_棚卸F WHERE 企業CD = " & aplngKigyoCd & " AND 店舗CD = " & aplngTenpoCd 
    xSql = xSql & " AND 年月日 = '" & apstrTanaoroshiDay & "' AND 部門CD = " & aplngBumonCd & ") G_棚卸F"
    
    xSql = xSql & "   ON WG_棚卸入力.企業食材CD=G_棚卸F.企業食材CD"
    
    xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "' "
    xSql = xSql & "   AND 作成日時 = '" & apstrSysDate & "' "
    xSql = xSql & "   AND 処理区分 = 1 "
    xSql = xSql & "   AND ((G_棚卸F.棚卸数 Is Null And Not WG_棚卸入力.棚卸数 Is Null)"
    xSql = xSql & "        OR (Not G_棚卸F.棚卸数 Is Null And WG_棚卸入力.棚卸数 Is Null)"
    xSql = xSql & "        OR G_棚卸F.棚卸数<>WG_棚卸入力.棚卸数)"

	select case cfMkArraySearchData(xSql,xCnt,xTemp,false)
    case SQL_DATA_NONE		'データ無し処理
        call asErrorHTML(12)
        exit function
    case SQL_NG				'異常終了
        call asErrorHTML(99)
        exit function
    end select

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

	'トランザクション
	objConn.BeginTrans

    '件数分繰り返す
    for xIdx=0 to ubound(xTemp,2)
		strSyokuzaiCd		= xTemp(0,xIdx)
		mnyTanaoroshiSuu	= xTemp(1,xIdx)
		mnyTanaoroshiKingaku= xTemp(2,xIdx)
		mnyTanaoroshiTanka	= xTemp(3,xIdx)
		mnyHonbuTanka		= xTemp(4,xIdx)

		'棚卸ファイル存在チェック
		xSql = "SELECT COUNT(*) FROM G_棚卸F "
		xSql = xSql & "WHERE 企業CD = " & aplngKigyoCd & " "
		xSql = xSql & "AND 店舗CD = " & aplngTenpoCd & " "
		xSql = xSql & "AND 部門CD = " & aplngBumonCd & " "
		xSql = xSql & "AND 年月日 = '" & apstrTanaoroshiDay & "' "
		xSql = xSql & "AND 企業食材CD = '" & strSyokuzaiCd & "' "

		select case cfGetSearchData(xSql,intWork,false)
		case SQL_NG				'異常終了
		    call asErrorHTML(99)
			objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
		    exit function
		end select

		'棚卸ファイル更新
		IF intWork = 0 then		'存在しない
			'登録
			IF NOT ISNULL(mnyTanaoroshiSuu) and isnumeric(mnyTanaoroshiSuu) then
			    xSql = "INSERT INTO G_棚卸F( "
			    xSql = xSql & "企業CD,店舗CD,部門CD,年月日,企業食材CD, "
			    xSql = xSql & "棚卸数,棚卸金額,棚卸単価,ﾕｰｻﾞID,更新日付) "
			    xSql = xSql & "VALUES( "
			    xSql = xSql & "" & aplngKigyoCd & "," & aplngTenpoCd & "," & aplngBumonCd & ","
			    xSql = xSql & "'" & apstrTanaoroshiDay & "','" & strSyokuzaiCd & "'," 
			    xSql = xSql & "" & mnyTanaoroshiSuu & "," & mnyTanaoroshiKingaku & ","
			    xSql = xSql & "" & mnyTanaoroshiTanka & ",'" & Session("LogonID") & "','" & strUpdate & "') "

				'実行
				objConn.EXECUTE xSql
				'エラー
				if err<>0 then
				    call asErrorHTML(99)
					objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
					exit function
				end if
			end if
		ELSE					'存在する
			'更新
			IF NOT ISNULL(mnyTanaoroshiSuu) and isnumeric(mnyTanaoroshiSuu) then
			else
				mnyTanaoroshiSuu=0
			end if
			xSql = "UPDATE G_棚卸F "
			xSql = xSql & "SET 棚卸数  = " & mnyTanaoroshiSuu & ", "
			xSql = xSql & "    棚卸金額 = " & mnyTanaoroshiKingaku & ", "
			xSql = xSql & "    棚卸単価 = " & mnyTanaoroshiTanka & ", "
			xSql = xSql & "    ﾕｰｻﾞID  = '" & Session("LogonID") & "', "
			xSql = xSql & "    更新日付 = '" & strUpdate & "' "
			xSql = xSql & "WHERE 企業CD = " & aplngKigyoCd & " "
			xSql = xSql & "AND 店舗CD = " & aplngTenpoCd & " "
			xSql = xSql & "AND 部門CD = " & aplngBumonCd & " "
			xSql = xSql & "AND 年月日 = '" & apstrTanaoroshiDay & "' "
			xSql = xSql & "AND 企業食材CD = '" & strSyokuzaiCd & "' "

				'実行
				objConn.EXECUTE xSql
				'エラー
				if err<>0 then
				    call asErrorHTML(99)
					objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
					exit function
				end if
'			ELSE
'			    xSql = "DELETE FROM G_棚卸F "
'			    xSql = xSql & "WHERE 企業CD = " & aplngKigyoCd & " "
'			    xSql = xSql & "AND 店舗CD = " & aplngTenpoCd & " "
'			    xSql = xSql & "AND 部門CD = " & aplngBumonCd & " "
'			    xSql = xSql & "AND 年月日 = '" & apstrTanaoroshiDay & "' "
'			    xSql = xSql & "AND 企業食材CD = '" & strSyokuzaiCd & "' "

				'実行
'				objConn.EXECUTE xSql
				'エラー
'				if err<>0 then
'				    call asErrorHTML(99)
'					objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
'					exit function
'				end if
'			END if
		END if

		'最新棚卸日の取得
		strSaishinTanaoroshibi = ""

		xSql = "SELECT MAX(年月日) FROM G_棚卸F "
		xSql = xSql & "WHERE 企業CD = " & aplngKigyoCd & " "
		xSql = xSql & "AND 店舗CD = " & aplngTenpoCd & " "
		xSql = xSql & "AND 部門CD = " & aplngBumonCd & " "
		xSql = xSql & "AND 企業食材CD = '" & strSyokuzaiCd & "' "

		select case cfGetSearchData(xSql,strSaishinTanaoroshibi,false)
		case SQL_NG				'異常終了
		    call asErrorHTML(99)
			objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
		    exit function
		end select

		IF isnull(strSaishinTanaoroshibi) or strSaishinTanaoroshibi="" then
		    strSaishinTanaoroshibi = "1900/01/01"
		end if

		'処理対象月最新棚卸日の取得
		call csGetGetudoDate(strTanaoroshiNengetsu,apintKessanbi,apintGetsudoFlg,strGetsudoHanni_From,strGetsudoHanni_To)

		strTaisyouTsuki_Saishin = ""

		xSql = "SELECT MAX(年月日) FROM G_棚卸F "
		xSql = xSql & "WHERE 企業CD = " & aplngKigyoCd & " "
		xSql = xSql & "AND 店舗CD = " & aplngTenpoCd & " "
		xSql = xSql & "AND 部門CD = " & aplngBumonCd & " "
		xSql = xSql & "AND 企業食材CD = '" & strSyokuzaiCd & "' "
		xSql = xSql & "AND 年月日 BETWEEN '" & strGetsudoHanni_From & "' AND '" & strGetsudoHanni_To & "' "

		select case cfGetSearchData(xSql,strTaisyouTsuki_Saishin,false)
		case SQL_NG				'異常終了
		    call asErrorHTML(99)
			objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
		    exit function
		end select

		IF isnull(strTaisyouTsuki_Saishin) or strTaisyouTsuki_Saishin="" then
		    strTaisyouTsuki_Saishin = "1900/01/01"
		end if

		'在庫ファイル存在チェック
		intWork = ""
		strNengetsu = ""

		xSql = "SELECT 企業CD,年月 FROM G_在庫F "
		xSql = xSql & "WHERE 企業CD = " & aplngKigyoCd & " "
		xSql = xSql & "AND 店舗CD = " & aplngTenpoCd & " "
		xSql = xSql & "AND 部門CD = " & aplngBumonCd & " "
		xSql = xSql & "AND 企業食材CD = '" & strSyokuzaiCd & "' "

 		select case cfMkArraySearchData(xSql,xCnt,xTemp2,false)
		case SQL_NG				'異常終了
		    call asErrorHTML(99)
			objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
		    exit function
		case SQL_SUCCESS
			intWork     = xTemp2(0,0)
			strNengetsu = xTemp2(1,0)
		end select

		'在庫Fにデータがない場合、在庫ｺﾝﾄﾛｰﾙより求めた年月を使用
		IF ISNULL(strNengetsu) or strNengetsu="" then
		    strNengetsu = strDefalutNengetsu
		end if

		'月区分の設定
		IF strTanaoroshiNengetsu <= strNengetsu then
		    intTsukiKbn = 0		'当月
		ELSE
		    intTsukiKbn = 1		'翌月
		end if

		'最新棚卸月区分の設定
		call csGetGetudo(strSaishinTanaoroshibi,apintKessanbi,apintGetsudoFlg,strSaishinTanaoroshiGetu)
		IF strSaishinTanaoroshiGetu <= strNengetsu then
		    intSaishinTsukiKbn = 0    '当月
		ELSE
		    intSaishinTsukiKbn = 1    '翌月
		end if

		'在庫ファイル更新
		IF ISNULL(intWork) or intWork = "" then		'存在しない
		    '登録
		    IF NOT ISNULL(mnyTanaoroshiSuu) and isnumeric(mnyTanaoroshiSuu) then
		        xSql = "INSERT INTO G_在庫F(企業CD,店舗CD,部門CD,企業食材CD,年月, "
		        xSql = xSql & "  現在庫数,現在庫金額,現移動平均単価,当月棚卸出庫数, "
		        xSql = xSql & "  当月棚卸出庫金額,当月末棚卸数,当月末棚卸金額,当月末最終仕入単価, "
		        xSql = xSql & "  当月末本部最終仕入単価,翌月棚卸出庫数,翌月棚卸出庫金額, "
		        xSql = xSql & "  翌月末棚卸数,翌月末棚卸金額,翌月末最終仕入単価, "
		        xSql = xSql & "  翌月末本部最終仕入単価,ﾕｰｻﾞID,更新日付) "
		        xSql = xSql & "VALUES( "
		        xSql = xSql & "" & aplngKigyoCd & "," & aplngTenpoCd & "," & aplngBumonCd & ","
		        xSql = xSql & "'" & strSyokuzaiCd & "','" & strNengetsu & "'," & mnyTanaoroshiSuu & ","
		        xSql = xSql & "" & mnyTanaoroshiKingaku & "," & mnyTanaoroshiTanka & ","
		        if intTsukiKbn = 0 THEN
					xSql = xSql & "- " & mnyTanaoroshiSuu & ", "
					xSql = xSql & "- " & mnyTanaoroshiKingaku & ", "
					xSql = xSql & "  " & mnyTanaoroshiSuu & ", "
					xSql = xSql & "  " & mnyTanaoroshiKingaku & ", "
				else
					xSql = xSql & "0,0,0,0, "
				end if
				xSql = xSql & "" & mnyTanaoroshiTanka & "," & mnyHonbuTanka & ", "
		        if intTsukiKbn = 1 THEN
					xSql = xSql & "- " & mnyTanaoroshiSuu & ", "
					xSql = xSql & "- " & mnyTanaoroshiKingaku & ", "
					xSql = xSql & "  " & mnyTanaoroshiSuu & ", "
					xSql = xSql & "  " & mnyTanaoroshiKingaku & ", "
				else
					xSql = xSql & "0,0,0,0, "
				end if
		        xSql = xSql & "" & mnyTanaoroshiTanka & "," & mnyHonbuTanka & ",'" & Session("LogonID") & "','" & strUpdate & "')"

				'実行
				objConn.EXECUTE xSql
				'エラー
				if err<>0 then
				    call asErrorHTML(99)
					objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
					exit function
				end if
			END if

		ELSE		'存在する
		    '当月開始日を取得
			call csGetGetudoDate(strNengetsu,apintKessanbi,apintGetsudoFlg,strTougetsuKaishibi,strDateTo)

			'翌月締日を取得
			strYokugetsudo = DateAdd("m",1,strNengetsu & "/01")

			call csGetGetudoDate(strYokugetsudo,apintKessanbi,apintGetsudoFlg,strDateFrom,strYokugetsuShimebi)

			'処理対象月の最新棚卸日の場合は更新
			IF apstrTanaoroshiDay >= strTaisyouTsuki_Saishin then
			    '未入力の場合は前回棚卸
			    IF ISNULL(mnyTanaoroshiSuu) or mnyTanaoroshiSuu = "" then
			        strZaikoF_Koushinbi = ""
			        mnyTanaoroshiSuu = 0
			        mnyTanaoroshiKingaku = 0

			        xSql = "SELECT 年月日,棚卸数,棚卸金額 FROM G_棚卸F "
			        xSql = xSql & "WHERE 企業CD = " & aplngKigyoCd & " "
			        xSql = xSql & "AND 店舗CD = " & aplngTenpoCd & " "
			        xSql = xSql & "AND 部門CD = " & aplngBumonCd & " "
			        xSql = xSql & "AND 年月日 = ( "
			        xSql = xSql & "  SELECT MAX(年月日) FROM G_棚卸F "
			        xSql = xSql & "  WHERE 企業CD = " & aplngKigyoCd & " "
			        xSql = xSql & "  AND 店舗CD = " & aplngTenpoCd & " "
			        xSql = xSql & "  AND 部門CD = " & aplngBumonCd & " "
			        xSql = xSql & "  AND 年月日 >= '" & strTougetsuKaishibi & "' "
			        xSql = xSql & "  AND 年月日 < '" & apstrTanaoroshiDay & "' "
			        xSql = xSql & "  AND 企業食材CD = '" & strSyokuzaiCd & "') "
			        xSql = xSql & "AND 企業食材CD = '" & strSyokuzaiCd & "' "

					select case cfMkArraySearchData(xSql,xCnt,xTemp3,false)
					case SQL_NG
					'エラー
						call asErrorHTML(99)
						objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
						exit function
					case SQL_SUCCESS
						strZaikoF_Koushinbi = xTemp3(0,0)
						mnyTanaoroshiSuu = xTemp3(1,0)
						mnyTanaoroshiKingaku = xTemp3(2,0)
					end select
			    ELSE
			        strZaikoF_Koushinbi = apstrTanaoroshiDay
			    END if

				'在庫F更新棚卸日月区分の設定
				if strZaikoF_Koushinbi = "" then
					intZaikoF_KoushinTsukiKbn = 1    '翌月
				else
					call csGetGetudo(strZaikoF_Koushinbi,apintKessanbi,apintGetsudoFlg,strZaikoF_KoushinGetsudo)
					IF strZaikoF_KoushinGetsudo <= strNengetsu then
					    intZaikoF_KoushinTsukiKbn = 0    '当月
					ELSE
					    intZaikoF_KoushinTsukiKbn = 1    '翌月
					END if
				end if

				'棚卸翌日を取得
				IF ISNULL(strZaikoF_Koushinbi) or strZaikoF_Koushinbi = "" then
				    strTanaoroshiYokujitsu = strTougetsuKaishibi
				ELSE
				    strTanaoroshiYokujitsu = DateAdd("d",1,strZaikoF_Koushinbi)
				END if

				'対象範囲内の在庫変動を取得 ⇒ フェーズ3
				if afSetHenZaiko(3,strTanaoroshiYokujitsu,strYokugetsuShimebi,strSyokuzaiCd) = false then
					call asErrorHTML(99)
					objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
					exit function
				end if
				'棚卸後の変動数を計算
				xSql = "SELECT 変動数量,変動金額 FROM WG_棚卸入力在庫変動 "
			    xSql = xSql & "WHERE フェーズ = 3 "	'直前で抽出したデータのみ対象
			    xSql = xSql & "AND SESSIONID = '" & apstrSessionID & "' "
			    xSql = xSql & "AND 作成日時 = '" & apstrSysDate & "' "
			    xSql = xSql & "AND 企業食材CD = '" & strSyokuzaiCd & "' "

				select case cfMkArraySearchData(xSql,xCnt,xTemp4,false)
				case SQL_NG
				'エラー
					call asErrorHTML(99)
					objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
					exit function
				case SQL_SUCCESS
					mnyTanaoroshigoHendouSuu = xTemp4(0,0)
					mnyTanaoroshigoHendouKingaku = xTemp4(1,0)
				end select

				'対象範囲内の在庫変動を取得 ⇒ フェーズ4
				if afSetHenZaiko(4,strTougetsuKaishibi,strZaikoF_Koushinbi,strSyokuzaiCd) = false then
					call asErrorHTML(99)
					objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
					exit function
				end if

				'棚卸出庫数、金額の算出
				xSql = "SELECT "
				if intTsukiKbn = 0 then
					if strZaikoF_Koushinbi = "" or intTsukiKbn <> intZaikoF_KoushinTsukiKbn then
						xSql = xSql & "0, "
						xSql = xSql & "0, "
						xSql = xSql & "G_在庫F.前月末棚卸数 + 在庫変動Tbl.変動数量 - G_在庫F.翌月末棚卸数, "
						xSql = xSql & "G_在庫F.前月末棚卸金額 + 在庫変動Tbl.変動金額 - G_在庫F.翌月末棚卸金額 "
					else
						xSql = xSql & "G_在庫F.前月末棚卸数 + 在庫変動Tbl.変動数量 - " & mnyTanaoroshiSuu & ", "
						xSql = xSql & "G_在庫F.前月末棚卸金額 + 在庫変動Tbl.変動金額 - " & mnyTanaoroshiKingaku & ", "
						xSql = xSql & "G_在庫F.翌月棚卸出庫数 - (G_在庫F.前月末棚卸数 + 在庫変動Tbl.変動数量 "
						xSql = xSql & "  - " & mnyTanaoroshiSuu & " - G_在庫F.当月棚卸出庫数), "
						xSql = xSql & "G_在庫F.翌月棚卸出庫金額 - (G_在庫F.前月末棚卸金額 + 在庫変動Tbl.変動金額 "
						xSql = xSql & "  - " & mnyTanaoroshiKingaku & " - G_在庫F.当月棚卸出庫金額) "
					end if
				else
					xSql = xSql & "G_在庫F.当月棚卸出庫数, "
					xSql = xSql & "G_在庫F.当月棚卸出庫金額, "
					if strZaikoF_Koushinbi = "" then
						xSql = xSql & "0, "
						xSql = xSql & "0 "
					else
						xSql = xSql & "G_在庫F.前月末棚卸数 + 在庫変動Tbl.変動数量 - G_在庫F.当月棚卸出庫数 "
						xSql = xSql & "  - " & mnyTanaoroshiSuu & ", "
						xSql = xSql & "G_在庫F.前月末棚卸金額 + 在庫変動Tbl.変動金額 - G_在庫F.当月棚卸出庫金額 "
						xSql = xSql & "  - " & mnyTanaoroshiKingaku & " "
					end if
				end if
				xSql = xSql & "FROM G_在庫F "
				xSql = xSql & "LEFT JOIN ( "
				xSql = xSql & "  SELECT * FROM WG_棚卸入力在庫変動 "
			    xSql = xSql & "  WHERE フェーズ = 4 "	'直前で抽出したデータのみ対象
			    xSql = xSql & "  AND SESSIONID = '" & apstrSessionID & "' "
			    xSql = xSql & "  AND 作成日時 = '" & apstrSysDate & "' "
			    xSql = xSql & "  AND 企業食材CD = '" & strSyokuzaiCd & "' "
				xSql = xSql & ") AS 在庫変動Tbl "
				xSql = xSql & "ON G_在庫F.企業食材CD = 在庫変動Tbl.企業食材CD "
				xSql = xSql & "WHERE G_在庫F.企業CD = " & aplngKigyoCd & " "
				xSql = xSql & "AND G_在庫F.店舗CD = " & aplngTenpoCd & " "
				xSql = xSql & "AND G_在庫F.部門CD = " & aplngBumonCd & " "
				xSql = xSql & "AND G_在庫F.企業食材CD = '" & strSyokuzaiCd & "' "

				select case cfMkArraySearchData(xSql,xCnt,xTemp5,false)
				case SQL_NG
				'エラー
					call asErrorHTML(99)
					objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
					exit function
				case SQL_SUCCESS
					mnyTanaoroshiSyukkoSuu_T = xTemp5(0,0)
					mnyTanaoroshiSyukkoKin_T = xTemp5(1,0)
					mnyTanaoroshiSyukkoSuu_Y = xTemp5(2,0)
					mnyTanaoroshiSyukkoKin_Y = xTemp5(3,0)
				end select

		        xSql = xSql & "UPDATE G_在庫F SET "
				if apstrTanaoroshiDay >= strSaishinTanaoroshibi then
					if strZaikoF_Koushinbi = "" then
						xSql = xSql & "  現在庫数 = 前月末棚卸数 + " & mnyTanaoroshigoHendouSuu & ", "
						xSql = xSql & "  現在庫金額 = 前月末棚卸金額 + " & mnyTanaoroshigoHendouKingaku & ", "
					else
						xSql = xSql & "  現在庫数 = " & mnyTanaoroshiSuu & " + " & mnyTanaoroshigoHendouSuu & ", "
						xSql = xSql & "  現在庫金額 = " & mnyTanaoroshiKingaku & " + " & mnyTanaoroshigoHendouKingaku & ", "
					end if
				else
					xSql = xSql & "  現在庫数 = 現在庫数, "
					xSql = xSql & "  現在庫金額 = 現在庫金額, "
				end if
		        xSql = xSql & "  当月棚卸出庫数 = " & mnyTanaoroshiSyukkoSuu_T & ", "
		        xSql = xSql & "  当月棚卸出庫金額 = " & mnyTanaoroshiSyukkoKin_T & ", "
				if intTsukiKbn = 0 then
					xSql = xSql & "  当月末棚卸数 = " & mnyTanaoroshiSuu & ", "
					xSql = xSql & "  当月末棚卸金額 = " & mnyTanaoroshiKingaku & ", "
				else
					xSql = xSql & "  当月末棚卸数 = 当月末棚卸数, "
					xSql = xSql & "  当月末棚卸金額 = 当月末棚卸金額, "
				end if
				if intSaishinTsukiKbn = 1 OR intTsukiKbn = 1 then
					xSql = xSql & "  翌月棚卸出庫数 = " & mnyTanaoroshiSyukkoSuu_Y & ", "
					xSql = xSql & "  翌月棚卸出庫金額 = " & mnyTanaoroshiSyukkoKin_Y & ", "
				else
					xSql = xSql & "  翌月棚卸出庫数 = 翌月棚卸出庫数, "
					xSql = xSql & "  翌月棚卸出庫金額 = 翌月棚卸出庫金額, "
				end if
				if intTsukiKbn = 1 then
					if intZaikoF_KoushinTsukiKbn = 0 then
						xSql = xSql & "  翌月末棚卸数 = 0, "
						xSql = xSql & "  翌月末棚卸金額 = 0, "
					else
						xSql = xSql & "  翌月末棚卸数 = " & mnyTanaoroshiSuu & ", "
						xSql = xSql & "  翌月末棚卸金額 = " & mnyTanaoroshiKingaku & ", "
					end if
				else
					xSql = xSql & "  翌月末棚卸数 = 翌月末棚卸数, "
					xSql = xSql & "  翌月末棚卸金額 = 翌月末棚卸金額, "
				end if
		        xSql = xSql & "  ﾕｰｻﾞID = '" & Session("LogonID") & "', "
		        xSql = xSql & "  更新日付 = '" & strUpdate & "' "
		        xSql = xSql & "WHERE 企業CD = " & aplngKigyoCd & " "
		        xSql = xSql & "AND 店舗CD = " & aplngTenpoCd & " "
		        xSql = xSql & "AND 部門CD = " & aplngBumonCd & " "
		        xSql = xSql & "AND 企業食材CD = '" & strSyokuzaiCd & "' "

				'実行
				objConn.EXECUTE xSql
				'エラー
				if err<>0 then
				    call asErrorHTML(99)
					objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
					exit function
				end if

		    END if
		END if
	next

	objConn.CommitTrans				'ｺﾐｯﾄ

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

'    'ｵﾌﾞｼﾞｪｸﾄ解放
'    Set xobjCommand = Nothing

    afUpdate = true

end function

Sub asErrorHTML(pError)
'************************************************************************
'*  関数名　　: Sub asErrorHTML()
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: apintError
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/01/18 Ver 001 版数を001とする  by 田代
'************************************************************************
    Dim xMsg  'エラーメッセージ

    'エラー分別
    select case pError
    case 1
        xMsg = "検索データはありませんでした"
    case 2
        xMsg = apstrErrMsgSub & "の在庫締処理が行われていません"
    case 3
        xMsg = "店舗マスタに必要なデータが存在しませんでした"
    case 4
        xMsg = apstrErrMsgSub & "は在庫締済みです"
    case 5
        xMsg = apstrErrMsgSub 
	case 11
        xMsg = "更新が終了しました"
	case 12
        xMsg = "更新対象データはありませんでした"
    case 99
        xMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
    end select
    
    if pError<>99 then
		if PG_KANSHI="ON" then
			call cfSrchWriteEndLog(false,apstrNow)
		end if
	end if
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_F()
	call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆
	
    apEditFlg = false

    'HTML作成
%>
<body onload="ajPrevOff(1)">
<center>

    <table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
    <tr align="center">
        <td nowrap align="center"><font color="red"><strong><%=xMsg%></strong></font>
    </td></tr>
    </table>
    
</center>

</body>
</html>
<%
end sub
%>
<script language="JavaScript">
<!--

//ページめくり
function afMeisaiChange(apIdx)
{
    //エラーチェック
    if (afChkError() == false){return;}
    //ページめくり
	frmMeisai.selPage.disabled=true;
	ajPrevOff(2);
<%
    if (apintRcdNumber+cint(apintKensu)-1)\apintKensu+1<>1 then
%>
	frmMeisai.btnBefore.disabled=true;
<%
    end if
%>
<%
	if apintRcdNumber/apintKensu+1 < (Clng(aplngDataCnt)+apintKensu-1)\apintKensu then
%>
	frmMeisai.btnAfter.disabled=true;
<%
	end if
%>		
    frmMeisai.hidKensakuHoukou.value=apIdx;
    frmMeisai.submit();
}
//指定ページへ移動
function MovePage(xNum)
{
    //エラーチェック
    if (afChkError() == false){return;}
	frmMeisai.selPage.disabled=true;
	ajPrevOff(2);
	frmMeisai.hidKensakuHoukou.value=1;
	frmMeisai.hidUpFlg.value=1;
	frmMeisai.hidRcdNumber.value=<% = apintKensu%> * (xNum - 2);
	frmMeisai.submit();
}

<% if apEditFlg = true then %>

//更新
function afUpdate()
{
    //エラーチェック
    if (afChkError() == false){return;}
	//更新確認
	<% csAskEdit "document.frmMeisai.txtTanaoroshiSuu[0]" %>
    //更新
    frmMeisai.hidUpFlg.value = "2";
    frmMeisai.submit();
}

//エラーチェック
function afChkError()
{
    for (xIdx=0;xIdx<<%=aplngMeisaiCnt%>;xIdx++)
    {
        //棚卸数チェック
        if(asCngTanaoroshiSuu(xIdx,true)==false){return false;};
    }
}

//棚卸数チェック
function asCngTanaoroshiSuu(xIdx,aplngMsgFlg)
{
    var aplngTanaoroshiSuu;
	
    //ブランクを許可
    if (frmMeisai.txtTanaoroshiSuu[xIdx].value == ""){
        frmMeisai.hidTanaoroshiKingaku[xIdx].value = "0";
        spnTanaoroshiKingaku[xIdx].innerText = "0";
        return true;
    }
    
    //数値チェック
    if (afIsNumeric(frmMeisai.txtTanaoroshiSuu[xIdx],9,3,true,aplngMsgFlg)==false){
        frmMeisai.hidTanaoroshiKingaku[xIdx].value = "0";
        spnTanaoroshiKingaku[xIdx].innerText = "0";
        return false;
    }
    aplngTanaoroshiSuu = frmMeisai.txtTanaoroshiSuu[xIdx].value;
    
    //フォーマット
    cfFormatNumber(frmMeisai.txtTanaoroshiSuu[xIdx],10,3);
    
    //金額の計算
    frmMeisai.hidTanaoroshiKingaku[xIdx].value
        = eval(aplngTanaoroshiSuu) * eval(frmMeisai.hidTanaoroshiTanka[xIdx].value);
    frmMeisai.hidTanaoroshiKingaku[xIdx].value 
        = csRoundNumber(frmMeisai.hidTanaoroshiKingaku[xIdx].value,1,1);

    //金額の数値チェック
    if (frmMeisai.hidTanaoroshiKingaku[xIdx].value > 99999999){
        if (aplngMsgFlg == true){
            alert("規定以上の数値を入力しています");
		    frmMeisai.txtTanaoroshiSuu[xIdx].focus();
		}
		frmMeisai.hidTanaoroshiKingaku[xIdx].value = "0";
        spnTanaoroshiKingaku[xIdx].innerText = "0";
        return false;
    }    

    //フォーマット
    frmMeisai.hidTanaoroshiKingaku[xIdx].value =
        cfChgNumToStr(frmMeisai.hidTanaoroshiKingaku[xIdx].value);

    //金額の表示
    spnTanaoroshiKingaku[xIdx].innerText = frmMeisai.hidTanaoroshiKingaku[xIdx].value;
    
    return true;
}

//数値チェック
function afIsNumeric(obj,aplngSeisuuKeta,aplngSyousuuKeta,apblnMinusFlg,apblnMsgFlg,apblnBlank)
{
    var aplngValue;         //チェック値
    var aplngSeisu;         //整数部
    var aplngSyosu;         //小数部
    var apstrFugou;         //符号
    var aplngDotCnt=0;      //ドット数

    //全角→半角
    asToHankaku(obj);

    //オブジェクトより値を取得
    aplngValue = obj.value;

    //数値チェック
    if (aplngValue == "") {
        if (apblnBlank == true){
            return true;
        }else{
            aplngValue = "0";
        }    
    }else{
        //カンマをいったん削除
        aplngValue = obj.value;
        while(aplngValue.search(",") != -1){
            aplngValue = aplngValue.replace(",", "");
        }

        //半角全角スペースを削除
        while(aplngValue.search("[ 　]") != -1){
            aplngValue = aplngValue.replace(" ", "").replace("　", "");
        }

        //先頭に符号があるなら一時退避させる
        if (aplngValue.charAt(0) == "+" || aplngValue.charAt(0) == "-"){
            apstrFugou = aplngValue.charAt(0);
            aplngValue = aplngValue.slice(1,99);
        }

        //先頭が"0"なら取り除く
        while (aplngValue.charAt(0) == "0"){
            aplngValue = aplngValue.slice(1,99)
        }
        if (aplngValue == ""){
            aplngValue = "0";
        }

        //先頭が"."なら0を先頭に加える
        if (aplngValue.charAt(0) == "."){
            aplngValue = "0" + aplngValue;
        }

        //最後が"."なら"."を取り除く
        if (aplngValue.charAt(aplngValue.length) == "."){
            aplngValue = aplngValue.slice(1,eval(aplngValue.length) - 1);
        }

        for (i=0; i<aplngValue.length; i++){
            if ("0123456789.".indexOf(aplngValue.charAt(i),0) < 0){
                if(apblnMsgFlg == true){
                    alert("正しい数値を入力してください");
                    obj.focus();
                    obj.select();
                }
                return false;
            }
            if (aplngValue.charAt(i) == "."){
                aplngDotCnt = aplngDotCnt + 1;
            }
            if (aplngDotCnt == 2){
                if(apblnMsgFlg == true){
                    alert("正しい数値を入力してください");
                    obj.focus();
                    obj.select();
                }
                return false;
            }
        }

        //整数部桁数チェック
        aplngSeisu = Math.floor(aplngValue)
        if (("" + aplngSeisu).length > aplngSeisuuKeta){
            if(apblnMsgFlg == true){
                alert("規定以上の数値を入力しています");
                obj.focus();
                obj.select();
            }
            return false;
        }

        //小数部桁数チェック
        aplngSyosu = eval(aplngValue.length) - eval(("" + aplngSeisu).length) - 1;
        if (aplngSyosu > aplngSyousuuKeta){
            if(apblnMsgFlg == true){
                alert("規定以上の数値を入力しています");
                obj.focus();
                obj.select();
            }
            return false;
        }

        //符号の付加
        if (apstrFugou == "-"){
            aplngValue = apstrFugou + aplngValue;
            if (apblnMinusFlg == false){
                alert("マイナス値は入力できません");
                obj.focus();
                obj.select();
                return false;
            }
        }

    }

    //オブジェクトに値をセット
    obj.value = aplngValue;

    return true;

}

//全角から半角へ変換
function asToHankaku(obj)
{
    <% csToHankaku "obj" %>
}
<% end if %>
-->
</script>

