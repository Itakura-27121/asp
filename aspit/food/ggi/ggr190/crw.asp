<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名　　: default.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2004/10/14 Ver 001 版数を001とする  by toho大森
'*  　　　　	  : 2008/07/23 Rev 8.7.23 棚卸単位機能対応/FCジー版(ggr290⇒ggr191）by M.Iiduka
'*  　　　　	  : 2009/03/16 Rev 9.3.16 棚卸複数単位対応 by 鈴木
'*  　　　　	  : 2010/02/04 Rev 10.2.4 ラベル発行機能追加 by M.Iiduka
'*  　　　　	  : 2010/03/11 Rev 10.3.11 SVF化 by M.Iiduka
'*                : Rev 13.7.25 検索条件(経費科目食材)追加対応 by 森川
'*                : Rev 13.11.29 部門「未設定」削除、発注分類「未設定」削除＆表示方法変更 by 酒匂
'*                : Rev 14.8.26  検索条件(半製品),項目(取扱開始日_在庫)追加対応 by 末永
'*                : Rev 14.10.20 記入表（３列）追加対応 by 末永
'*                : Rev 15.12.4  発注分類単一選択への変更対応 by 土井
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
	Dim agstrPrcID                          'プログラムID
	
	Dim apstrSessionID						'SESSIONID
	Dim apstrSysDate						'ｼｽﾃﾑ日付
    Dim aglngFCKigyoCd                      'FC企業コード
    Dim aglngKigyoCd                        '企業コード

    Dim agintKensakuJyouken                 '検索条件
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
    Dim agintOutput                         '出力設定
    Dim agintBarcodeOutput					'ﾊﾞｰｺｰﾄﾞ出力
    Dim apintKeihi							'経費科目食材
    Dim apintHanseihin                      '半製品
    
	'企業単位変数
	Dim apselKigyoCd						'処理企業CD
	Dim apselKigyoNm						'処理企業名称
    Dim agstrKessanbi                       '決算日
    Dim agintGetsudoFlg                     '月度フラグ
    Dim agintTankaKeisanKbn                 '単価計算区分
    Dim agstrShimeNengetsu                  '在庫締年月
    Dim agintRZaikoKbn                      '理論在庫表示区分

	Dim apDataFlg							'データ有無ﾌﾗｸﾞ
    Dim apintTankaKbn                       '単価単位使用区分
    Dim apintHachuKbn                       '発注単位使用区分
    Dim apintTanaKbn                        '棚卸単位使用区分
    Dim apintChoriKbn                       '調理単位使用区分
   
        
	call asMain
	
	'DB切断
	call cfCloseDatabase()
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
'*  更新履歴　: 2004/10/14 Ver 001 版数を001とする  by toho大森
'************************************************************************
	Dim xKigyoData()	'処理対象企業
	Dim xIdx			'ｲﾝﾃﾞｯｸｽ

	'セッションチェック
	if not cfSessionChk then exit sub
	
	'DB接続
	if Not(cfConnectDatabase) then
		call asErrorHTML(99)
		exit sub
	end if

'☆☆☆　Satus表示　☆☆☆☆
	apcntStatus=20
	call csSetPGSTATUS_H()
'☆☆☆　Satus表示　☆☆☆☆
	
	'ｾｯｼｮﾝID、WK作成日時    
    apstrSessionID	= session.SessionID     'セッションID   
	apstrSysDate = cfSetDatetime()			'システム日付
	apDataFlg = false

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

	'データ抽出
	for xIdx=0 to Ubound(xKigyoData,2)
		apselKigyoCd   = xKigyoData(0,xIdx)					'企業CD
		apselKigyoNm   = xKigyoData(1,xIdx)					'企業略称
		agstrKessanbi = Right("00" & xKigyoData(2,xIdx),2)	'決算日
		agintGetsudoFlg = xKigyoData(3,xIdx)                '月度ﾌﾗｸﾞ
        agintTankaKeisanKbn = xKigyoData(4,xIdx)			'単価計算区分
        agstrShimeNengetsu = xKigyoData(5,xIdx)				'締年月
        agintRZaikoKbn = xKigyoData(6,xIdx)					'理論在庫表示区分
        
        apintTankaKbn = xKigyoData(7,xIdx)					'単価単位使用区分
        apintHachuKbn = xKigyoData(8,xIdx)					'発注単位使用区分
        apintTanaKbn = xKigyoData(9,xIdx)					'棚卸単位使用区分
        apintChoriKbn = xKigyoData(10,xIdx)					'調理単位使用区分
		'WKファイル作成
		if afMkWkData = false then Exit Sub

'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	next

	'合計用金額をUPDATE
	if afUpdateGyo = false then Exit Sub
		
    '存在チェック
'    if afChkExist = false then exit sub
	if Not(apDataFlg) then
		call asErrorHTML(1)
		exit sub
	end if
    
    '理論在庫表示区分取得
'	call afGetZaikoControl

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
'*  更新履歴　: 2004/10/14 Ver 001 版数を001とする  by toho大森
'************************************************************************
    Dim apstrWork           'ワーク
    Dim aplngIdx            'ループカウンタ

	'プログラムID
	agstrPrcID = Session("PROCID")
	
    '企業コード
    aglngKigyoCd = Session("wk_ComCD")

	aglngFCKigyoCd = Request("selkigyo")	'企業CD(FCｻﾞｰ)
	if aglngFCKigyoCd="" then
	'通常棚卸
		aglngFCKigyoCd = aglngKigyoCd
	end if

    '検索条件
    agintKensakuJyouken = Request("radKensakuJyouken")
    '店舗コード
    aglngTenpoCd = Request("selTenpo")
    '部門コード
    aglngBumonCd = Request("selBumon")
    
    '発注分類コード
    apstrWork = Request("selHattyuuBunrui")
    aglngHattyuuBunruiCd =  split(cstr(apstrWork),",",-1,1)

    aglngHattyuuBunruiCdCnt_T = 0       '発注分類コード(業態)件数
    aglngHattyuuBunruiCdCnt_G = 0       '発注分類コード(店舗)件数
    agblnHattyuuBunruiTourokunashiFlg = false   '「未設定」選択フラグ
    for aplngIdx = 0 to Ubound(aglngHattyuuBunruiCd)
        '「未設定」を選んでいるか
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
    
    '出力設定
    agintOutput = Request("selOutput")
    
    'ﾊﾞｰｺｰﾄﾞ出力
    select case agintoutput
		case 0,3
			agintBarcodeOutput = "0"
		case 1,2
			agintBarcodeOutput = Request("radBarcodeOutput")
		case else
			agintBarcodeOutput = "0"
    end select
    
    '経費科目食材
    apintKeihi = Request("hidChkKeihi")
    apintHanseihin = Request("hidChkHanseihin")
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
'*  　　　　  : 2010/02/09 Rev 10.2.4 FC/SVR対応 by M.Iiduka
'************************************************************************
Dim xSql		'SQL文
Dim xResult		'検索結果
Dim xTemp		'Temp
Dim xTenpoCd
Dim xKigyo
Dim xIdx

	afGetKigyo = false	'初期化
	
	xSql = " SELECT M_企業.企業CD,M_企業.企業略称,決算日,月度ﾌﾗｸﾞ,単価計算区分,締年月,理論在庫表示区分"
	xSql = xSql & ",単価単位使用区分,発注単位使用区分,棚卸単位使用区分,調理単位使用区分"
	xSql = xSql & " FROM M_企業"
	xSql = xSql & " INNER JOIN M_在庫ｺﾝﾄﾛｰﾙ" 
	xSql = xSql & " ON M_企業.企業CD=M_在庫ｺﾝﾄﾛｰﾙ.企業CD" 
	
	'対象の全企業CD+店舗CDを8桁+4桁ﾌｫｰﾏｯﾄして格納
	select case agstrPrcID
	case "GGR190"           '通常時
		xSql = xSql & " WHERE M_企業.企業CD =" & aglngKigyoCd
		 
	Case "GGR191","GGR192","GGR193"	'FCジー・ザー・SVR
		If InStr(Request("selTenpo") , "NOSELECT") <> 0 Then
			'店舗選択なしの場合
			xTenpoCd = split(request("hidAllKigyoTenpoCd"),",")
		Else
			'店舗選択ありの場合
			xTenpoCd=split(request("selTenpo"), ",")
		End If
		
		If (CStr(Request("selKigyo")) = "0") or (CStr(agstrPrcID)="GGR193") Then
			For xIdx = 0 To Ubound(xTenpoCd)
				'企業選択無しの場合
				If xIdx = 0 then
					xKigyo = left(xTenpoCd(xIdx),8)
				Else
					xKigyo = xKigyo  & "," & left(xTenpoCd(xIdx),8)
				End If
			Next
		Else
			'企業選択有の場合
			xKigyo = Request("selKigyo")
		End If
		
		xSql = xSql & " WHERE M_企業.企業CD IN (" & xKigyo & ") "
		
	end select
	
	xSql = xSql & " GROUP BY M_企業.企業CD,M_企業.企業略称,決算日,月度ﾌﾗｸﾞ,単価計算区分,締年月,理論在庫表示区分 " 
	xSql = xSql &         " ,単価単位使用区分,発注単位使用区分,棚卸単位使用区分,調理単位使用区分 " 
	xSql = xSql & " ORDER BY 1" 
	
	xResult = cfMkArraySearchData(xSql,xTemp,xpArray,false)		
	select case xResult
	case SQL_SUCCESS
		afGetKigyo = true	'戻値セット
	case else
	'データ無し、エラー処理
		call asErrorHTML(1)
		call csOutputLogTxt(err.number, "afGetKigyo(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",agstrPrcID)
	end select

end function

function afChkExist()
'************************************************************************
'*  関数名　　: function afChkExist() 
'*  版数　　　: 001
'*  機能概要　: SQL文の作成
'*  引数　　　: apintFlg:0=存在チェック,1=データ取得
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/10/14 Ver 001 版数を001とする  by toho大森
'************************************************************************
    Dim apstrSQL        'SQL
    Dim apstrResutl     '戻り値            

    afChkExist = false  

	'SQL文作成
	apstrSQL = afCrtSQL(0)

    select case cfGetSearchData(apstrSQL,apstrResutl,false)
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
		call csOutputLogTxt(err.number, "afChkExist(crw.asp):" & err.Description & "【SQL】" & apstrSQL, "Error",agstrPrcID)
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
'*  　　　　  : 2008/09/12 Rev 8.7.23 棚卸単位機能対応/FCジー版(ggr290⇒ggr191）by M.Iiduka
'*  　　　    : 2009/03/16 Rev 9.3.16 棚卸複数単位対応 by 鈴木
'*  　　　　  : 2010/02/04 Rev 10.2.4 ラベル発行機能追加 by M.Iiduka
'*  　　　　  : 2010/03/11 Rev 10.3.11 SVF化 by M.Iiduka
'*            : Rev 13.7.25 検索条件(経費科目食材)追加対応 by 森川
'*            : Rev 13.11.29 部門「未設定」削除、発注分類「未設定」削除＆表示方法変更 by 酒匂 
'*            : Rev 14.8.26 検索条件(半製品),項目(取扱開始日_在庫)追加対応 by 末永
'*            : Rev 15.12.7  発注分類単一選択への変更対応 by 土井
'************************************************************************
	Dim xSql		'SQL文
	Dim xTenpoMSQL
	Dim xTemp
	Dim xTempData()
	Dim xIdx
	Dim xIdx2
	Dim xFlg

    Dim apstrTanka          '単価区分
    Dim apblnWork           'ワーク
    Dim apstrGetsudo        '月度
    Dim xDummyCount         '空白行数
    Dim xRowCount           'データ行数
    Dim xCount              '一時カウンター
	Dim xKey                '改頁項目
	Dim xDBunrui            '大分類CD
	Dim xTBunrui            '中分類CD
	Dim xDTBunrui           '大中分類CD
	Dim xUnionSql 
	Dim xBreakGyo           '１ページ出力行数
	Dim xPageGyo            'ページの現在行数
	Dim xBreakRetsu         '１ページ出力列数
	Dim xTopFlg             '食材先頭ﾌﾗｸﾞ
	Dim xTenpoCd
	Dim xTenpo
	Dim xLastGyo
	
	Dim xstrJoinSql
	Dim xstrItemKigyoCD_L
	Dim xstrItemKigyoNM_L
	Dim xstrItemKigyoDisp_R
	Dim xstrItemTenpoNM
	Dim xlngJskTenpoCnt
	Dim xarrJskTenpoTbl()

	on error resume next
	
	afMkWkData = false		'初期化
	
	'出力行数の設定
	if CStr(agintOutput) = "0" Or CStr(agintOutput) = "3" then
		xBreakGyo = 20
	else
		xBreakGyo = 12
	end if

	'----------------------------------------------
	'　帳票表示設定を取得
	'----------------------------------------------
	If Not cfGetRptDispConf(Session("wk_ComCD"), Session("wk_BrcCD"), Session("wk_ComType"), "WK_TBL", "企業CD", "店舗CD" _
						, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoDisp_R _
						, xstrItemTenpoNM, False) Then
		'エラー
		call asErrorHTML(99)
		call csOutputLogTxt(err.number, "afMkWkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",agstrPrcID)
		exit function
	End If

	'------------------------------------------------------------------------
	'対象の全企業CD+店舗CDを8桁+4桁ﾌｫｰﾏｯﾄして格納
	select case agstrPrcID
	case "GGR190"           '通常時
		'店舗の絞込み
		xTenpoMSQL = xTenpoMSQL & "(" & Request("selTenpo") & ")"

	Case "GGR191","GGR192","GGR193"       	'FCジー・ザー・SVR
		If InStr(Request("selTenpo") , "NOSELECT") <> 0 Then
			'店舗選択なしの場合
			xTenpoCd = split(request("hidAllKigyoTenpoCd"),",")
			
			xFlg = 0
			For xIdx = 0 To Ubound(xTenpoCd)
				If CCur(Left(xTenpoCd(xIdx),8)) = CCur(apselKigyoCd) then
					'企業選択無しの場合
					If xFlg = 0 then
						xTenpo = right(xTenpoCd(xIdx),4)
						xFlg = 1
					Else
						xTenpo = xTenpo  & "," & right(xTenpoCd(xIdx),4)
					End If
				End If
			Next
			
		Else
			'店舗選択ありの場合
			xTenpo = right(request("selTenpo"),4)
		End If
		
		'店舗の絞込み
		xTenpoMSQL = "(SELECT M_店舗.店舗CD FROM M_店舗 "
		xTenpoMSQL = xTenpoMSQL & " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
		xTenpoMSQL = xTenpoMSQL & " LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD"
		xTenpoMSQL = xTenpoMSQL & " WHERE M_店舗.企業CD=" & apselKigyoCd & " AND M_店舗.店舗区分=0"
		xTenpoMSQL = xTenpoMSQL & " AND M_店舗.店舗CD IN (" & xTenpo & ")"
		xTenpoMSQL = xTenpoMSQL & " AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
		xTenpoMSQL = xTenpoMSQL & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
		xTenpoMSQL = xTenpoMSQL & " ELSE '9999/99/99' END)>='" & Request("hidDateF") & "'"
		xTenpoMSQL = xTenpoMSQL & " )"
		
	end select	
	'------------------------------------------------------------------------
	
	'********************* update-sta 2009/03/16 Rev 9.3.16 棚卸複数単位対応 by 鈴木
	'SQL作成
	xSql = ""
	xSql = xSql & "INSERT INTO SVG_棚卸記入表 ("
	xSql = xSql & "       SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , 企業CD"
	xSql = xSql & "     , 企業CDL"
	xSql = xSql & "     , 企業名称L"
	xSql = xSql & "     , 店舗CD"
	xSql = xSql & "     , 店舗名称"
	xSql = xSql & "     , 企業名称R"
	xSql = xSql & "     , 部門CD"
	xSql = xSql & "     , 部門名称"
	xSql = xSql & "     , 登録区分"
	xSql = xSql & "     , 出力設定"
	xSql = xSql & "     , 発注分類CD"
	xSql = xSql & "     , 発注分類名称"
	xSql = xSql & "     , 大分類CD"
	xSql = xSql & "     , 大分類名称"
	xSql = xSql & "     , 中分類CD"
	xSql = xSql & "     , 中分類名称"
	xSql = xSql & "     , 企業食材CD"
	xSql = xSql & "     , 企業食材名称"
	xSql = xSql & "     , 規格"
	xSql = xSql & "     , 入数"
	xSql = xSql & "     , 現在庫数"
	xSql = xSql & "     , 単位CD"
	xSql = xSql & "     , 単位名称"
	xSql = xSql & "     , 変換倍率"
	xSql = xSql & "     , 優先順位"
	xSql = xSql & "     , バーコード出力区分) "
	
	'             ===================↓SELECT句↓===================
	xSql = xSql & "SELECT DISTINCT '" & apstrSessionID & "'"
	xSql = xSql & "     , '" & apstrSysDate & "'"
	xSql = xSql & "     , WK_TBL.企業CD"
	xSql = xSql & "     , " & xstrItemKigyoCD_L   & " AS 企業CDL"
	xSql = xSql & "     , " & xstrItemKigyoNM_L   & " AS 企業名称L"
	xSql = xSql & "     , WK_TBL.店舗CD"
	xSql = xSql & "     , " & xstrItemTenpoNM     & " AS 店舗名称"
	xSql = xSql & "     , " & xstrItemKigyoDisp_R & " AS 企業名称R"
	xSql = xSql & "     , M_部門.部門CD"
	xSql = xSql & "     , M_部門.部門名称"
	xSql = xSql & "     , ISNULL(VM_店舗ｵｰﾀﾞﾌﾞｯｸ.登録区分, 0) AS 登録区分"
	xSql = xSql & "     ," & agintOutput
	xSql = xSql & "     , ISNULL(VM_店舗ｵｰﾀﾞﾌﾞｯｸ.発注分類CD, 0) AS 発注分類CD"
	xSql = xSql & "     , ISNULL(VM_店舗ｵｰﾀﾞﾌﾞｯｸ.発注分類名称,'未設定　理論在庫有') AS 発注分類名称"
    xSql = xSql & "     , VM_企業店舗食材.大分類CD"
    xSql = xSql & "     , ISNULL(M_大分類.大分類名称,'未設定') AS 大分類名称"
    xSql = xSql & "     , VM_企業店舗食材.中分類CD"
    xSql = xSql & "     , ISNULL(M_中分類.中分類名称,'未設定') AS 中分類名称"
	xSql = xSql & "     , VM_企業店舗食材.企業食材CD"
	xSql = xSql & "     , VM_企業店舗食材.企業食材名称"
	xSql = xSql & "     , CASE WHEN VM_企業店舗食材.新仕入先開始日 > '" & Format(now,"yyyy/mm/dd") & "'"
    xSql = xSql & "            THEN VM_企業店舗食材.規格"
    xSql = xSql & "            ELSE VM_企業店舗食材.新規格"
    xSql = xSql & "        END "
    xSql = xSql & "     , VM_企業店舗食材.発注入数"
    xSql = xSql & " , CASE WHEN WK_TBL.理論在庫表示区分 = 1"
    xSql = xSql & "        THEN CASE WHEN WK_TBL.単価単位使用区分 = 2"
    '								 単価単位使用区分が"2"の場合、在庫数にM_棚卸単位の変換倍率を掛ける
    xSql = xSql & "                  THEN G_在庫F.現在庫数 * ISNULL(M_棚卸単位変換.変換倍率,1)"
    xSql = xSql & "                  ELSE G_在庫F.現在庫数"
    xSql = xSql & "               END "
    xSql = xSql & "        ELSE NULL"
    xSql = xSql & "    END "
    xSql = xSql & "     , WK_TBL.単位CD"
	xSql = xSql & "     , WK_TBL.単位名称"
	xSql = xSql & "     , WK_TBL.変換倍率"
	xSql = xSql & "     , ISNULL(VM_店舗ｵｰﾀﾞﾌﾞｯｸ.優先順位, 9999) AS 優先順位"
	xSql = xSql & "     ," & agintBarcodeOutput
	
	'             ===================↓From句↓===================
	xSql = xSql & "  FROM VM_企業店舗食材"
	'                     ************ 【結合】WK_TBL ************
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       (SELECT DISTINCT "
	xSql = xSql & "               WK_SUB.企業CD"
	xSql = xSql & "             , WK_SUB.店舗CD"
	xSql = xSql & "             , WK_SUB.企業食材CD"
	xSql = xSql & "             , M_単位.単位CD"
	xSql = xSql & "             , M_単位.単位名称"
	xSql = xSql & "             , WK_SUB.変換倍率"
	xSql = xSql & "             , WK_SUB.理論在庫表示区分"
	xSql = xSql & "             , WK_SUB.単価単位使用区分"
	xSql = xSql & "          FROM "
	'                      ①単価単位-A
	xSql = xSql & "               ("
	if cint(apintTankaKbn)=1 then
	xSql = xSql & "                 SELECT VM_企業店舗食材.企業CD"
	xSql = xSql & "                     , VM_企業店舗食材.店舗CD"
	xSql = xSql & "                     , VM_企業店舗食材.企業食材CD"
	xSql = xSql & "                     , CASE WHEN (VM_企業店舗食材.半製品区分 = 1) OR (VM_企業店舗食材.配送部門CD <> 0)"
	xSql = xSql & "                            THEN VM_企業店舗食材.本部在庫単位"
	xSql = xSql & "					           ELSE CASE WHEN VM_企業店舗食材.新仕入先開始日 > '" & Format(now,"yyyy/mm/dd") & "'"
	xSql = xSql & "                                      THEN VM_企業店舗食材.単価単位"
	xSql = xSql & "                                      ELSE VM_企業店舗食材.新単価単位 END"
	xSql = xSql & "                        END AS 単位CD"
	xSql = xSql & "                     , 1    AS 変換倍率"
	xSql = xSql & "                     , M_在庫ｺﾝﾄﾛｰﾙ.理論在庫表示区分"
	xSql = xSql & "                     , M_在庫ｺﾝﾄﾛｰﾙ.単価単位使用区分"
	xSql = xSql & "                  FROM VM_企業店舗食材"
	xSql = xSql & "                 INNER JOIN"
	xSql = xSql & "                       M_在庫ｺﾝﾄﾛｰﾙ"
	xSql = xSql & "                            ON VM_企業店舗食材.企業CD = M_在庫ｺﾝﾄﾛｰﾙ.企業CD"
	xSql = xSql & "                 WHERE M_在庫ｺﾝﾄﾛｰﾙ.単価単位使用区分 = 1"
	'VM_企業店舗食材の絞込追加
	xSql = xSql &                   " AND VM_企業店舗食材.企業CD = " & apselKigyoCd
    xSql = xSql & " AND VM_企業店舗食材.店舗CD IN " & xTenpoMSQL    
    
		xUnionSql=" UNION"
    end if
	'                              ①単価単位-B(単価単位使用区分が"2"の場合、棚卸単位が存在すればそちらを採用する)
	
	if cint(apintTankaKbn)=2 then
	xSql = xSql & xUnionSql
	xSql = xSql & "                SELECT VM_企業店舗食材.企業CD"
	xSql = xSql & "                     , VM_企業店舗食材.店舗CD"
	xSql = xSql & "                     , VM_企業店舗食材.企業食材CD"
	xSql = xSql & "                     , CASE WHEN M_棚卸単位変換.変換後単価単位 IS NULL"
	xSql = xSql & "                            THEN CASE WHEN (VM_企業店舗食材.半製品区分 = 1) OR (VM_企業店舗食材.配送部門CD <> 0)"
	xSql = xSql & "                                      THEN VM_企業店舗食材.本部在庫単位"
	xSql = xSql & "                                      ELSE CASE WHEN VM_企業店舗食材.新仕入先開始日 > '" & Format(now,"yyyy/mm/dd") & "'"
	xSql = xSql & "                                                THEN VM_企業店舗食材.単価単位"
	xSql = xSql & "                                                ELSE VM_企業店舗食材.新単価単位 END END"
	xSql = xSql & "                            ELSE M_棚卸単位変換.変換後単価単位"
	xSql = xSql & "                        END AS 単位CD"
	xSql = xSql & "                     , CASE WHEN M_棚卸単位変換.変換後単価単位 IS NULL"
	xSql = xSql & "                            THEN 1"
	xSql = xSql & "                            ELSE M_棚卸単位変換.変換倍率"
	xSql = xSql & "                        END AS 変換倍率"
	xSql = xSql & "                     , M_在庫ｺﾝﾄﾛｰﾙ.理論在庫表示区分"
	xSql = xSql & "                     , M_在庫ｺﾝﾄﾛｰﾙ.単価単位使用区分"
	xSql = xSql & "                  FROM VM_企業店舗食材"
	xSql = xSql & "                 INNER JOIN"
	xSql = xSql & "                       M_在庫ｺﾝﾄﾛｰﾙ"
	xSql = xSql & "                    ON VM_企業店舗食材.企業CD = M_在庫ｺﾝﾄﾛｰﾙ.企業CD"
	xSql = xSql & "                  LEFT JOIN"
	xSql = xSql & "                       M_棚卸単位変換"
	xSql = xSql & "                    ON VM_企業店舗食材.企業CD     = M_棚卸単位変換.企業CD"
	xSql = xSql & "                   AND VM_企業店舗食材.企業食材CD = M_棚卸単位変換.企業食材CD"
	xSql = xSql & "                   AND M_棚卸単位変換.仕入先CD = CASE WHEN VM_企業店舗食材.新仕入先開始日 > '" & Format(now,"yyyy/mm/dd") & "'"
	xSql = xSql & "                                                      THEN VM_企業店舗食材.仕入先CD"
	xSql = xSql & "                                                      ELSE VM_企業店舗食材.新仕入先CD END"
	xSql = xSql & "                   AND M_棚卸単位変換.単価単位 = CASE WHEN (VM_企業店舗食材.半製品区分 = 1) OR (VM_企業店舗食材.配送部門CD <> 0)"
	xSql = xSql & "                                                      THEN VM_企業店舗食材.本部在庫単位"
	xSql = xSql & "                                                      ELSE CASE WHEN VM_企業店舗食材.新仕入先開始日 > '" & Format(now,"yyyy/mm/dd") & "'"
	xSql = xSql & "                                                                THEN VM_企業店舗食材.単価単位"
	xSql = xSql & "                                                                ELSE VM_企業店舗食材.新単価単位 END END"
	xSql = xSql & "                   AND VM_企業店舗食材.業者食材CD = M_棚卸単位変換.業者食材CD"
	xSql = xSql & "                   AND VM_企業店舗食材.配送部門CD = M_棚卸単位変換.配送部門CD"
	xSql = xSql & "                 WHERE M_在庫ｺﾝﾄﾛｰﾙ.単価単位使用区分 = 2"
	'VM_企業店舗食材の絞込追加
	xSql = xSql &                   " AND VM_企業店舗食材.企業CD = " & apselKigyoCd
	xSql = xSql & " AND VM_企業店舗食材.店舗CD IN " & xTenpoMSQL
    
		xUnionSql=" UNION"
    end if
	'                              ②発注単位
	
	if cint(apintHachuKbn)=1 then
	xSql = xSql & xUnionSql
	xSql = xSql & "                SELECT VM_企業店舗食材.企業CD"
	xSql = xSql & "                     , VM_企業店舗食材.店舗CD"
	xSql = xSql & "                     , VM_企業店舗食材.企業食材CD"
	xSql = xSql & "                     , CASE WHEN (VM_企業店舗食材.半製品区分 = 1) OR (VM_企業店舗食材.配送部門CD <> 0)"
	xSql = xSql & "                            THEN VM_企業店舗食材.本部発注単位"
	xSql = xSql & "                            ELSE CASE WHEN VM_企業店舗食材.新仕入先開始日 > '" & Format(now,"yyyy/mm/dd") & "'"
	xSql = xSql & "                                      THEN VM_企業店舗食材.発注単位"
	xSql = xSql & "                                      ELSE VM_企業店舗食材.新発注単位 END"
	xSql = xSql & "                        END AS 単位CD"
	xSql = xSql & "                     , CASE WHEN (VM_企業店舗食材.半製品区分 = 1) OR (VM_企業店舗食材.配送部門CD <> 0)"
	xSql = xSql & "                            THEN (1 / ISNULL(CASE VM_企業店舗食材.本部入数 WHEN 0 THEN 1 ELSE VM_企業店舗食材.本部入数 END, 1))"
	xSql = xSql & "                            ELSE CASE WHEN VM_企業店舗食材.新仕入先開始日 > '" & Format(now,"yyyy/mm/dd") & "'"
	xSql = xSql & "                                      THEN (1 / ISNULL(CASE VM_企業店舗食材.発注入数 WHEN 0 THEN 1 ELSE VM_企業店舗食材.発注入数 END, 1))"
	xSql = xSql & "                                      ELSE (1 / ISNULL(CASE VM_企業店舗食材.新発注入数 WHEN 0 THEN 1 ELSE VM_企業店舗食材.新発注入数 END, 1)) END"
	xSql = xSql & "                        END AS 変換倍率"
	xSql = xSql & "                     , M_在庫ｺﾝﾄﾛｰﾙ.理論在庫表示区分"
	xSql = xSql & "                     , M_在庫ｺﾝﾄﾛｰﾙ.単価単位使用区分"
	xSql = xSql & "                  FROM VM_企業店舗食材"
	xSql = xSql & "                 INNER JOIN"
	xSql = xSql & "                       M_在庫ｺﾝﾄﾛｰﾙ"
	xSql = xSql & "                    ON VM_企業店舗食材.企業CD = M_在庫ｺﾝﾄﾛｰﾙ.企業CD"
	xSql = xSql & "                 WHERE M_在庫ｺﾝﾄﾛｰﾙ.発注単位使用区分 = 1"
	'VM_企業店舗食材の絞込追加
	xSql = xSql &                   " AND VM_企業店舗食材.企業CD = " & apselKigyoCd
	xSql = xSql & " AND VM_企業店舗食材.店舗CD IN " & xTenpoMSQL
	
		xUnionSql=" UNION"
    end if
    
	'                              ③棚卸単位
	if cint(apintTanaKbn)=1 then
	xSql = xSql & xUnionSql
	xSql = xSql & "                SELECT VM_企業店舗食材.企業CD"
	xSql = xSql & "                     , VM_企業店舗食材.店舗CD"
	xSql = xSql & "                     , VM_企業店舗食材.企業食材CD"
	xSql = xSql & "                     , M_棚卸単位変換.変換後単価単位 AS 単位CD"
	xSql = xSql & "                     , M_棚卸単位変換.変換倍率       AS 変換倍率"
	xSql = xSql & "                     , M_在庫ｺﾝﾄﾛｰﾙ.理論在庫表示区分"
	xSql = xSql & "                     , M_在庫ｺﾝﾄﾛｰﾙ.単価単位使用区分"
	xSql = xSql & "                  FROM VM_企業店舗食材"
	xSql = xSql & "                 INNER JOIN"
	xSql = xSql & "                       M_在庫ｺﾝﾄﾛｰﾙ"
	xSql = xSql & "                    ON VM_企業店舗食材.企業CD = M_在庫ｺﾝﾄﾛｰﾙ.企業CD"
	xSql = xSql & "                  LEFT JOIN"
	xSql = xSql & "                       M_棚卸単位変換"
	xSql = xSql & "                    ON VM_企業店舗食材.企業CD     = M_棚卸単位変換.企業CD"
	xSql = xSql & "                   AND VM_企業店舗食材.企業食材CD = M_棚卸単位変換.企業食材CD"
	xSql = xSql & "                   AND M_棚卸単位変換.仕入先CD = CASE WHEN VM_企業店舗食材.新仕入先開始日 > '" & Format(now,"yyyy/mm/dd") & "'"
	xSql = xSql & "                                                      THEN VM_企業店舗食材.仕入先CD"
	xSql = xSql & "                                                      ELSE VM_企業店舗食材.新仕入先CD END"
	xSql = xSql & "                   AND M_棚卸単位変換.単価単位 = CASE WHEN (VM_企業店舗食材.半製品区分 = 1) OR (VM_企業店舗食材.配送部門CD <> 0)"
	xSql = xSql & "                                                      THEN VM_企業店舗食材.本部在庫単位"
	xSql = xSql & "                                                      ELSE CASE WHEN VM_企業店舗食材.新仕入先開始日 > '" & Format(now,"yyyy/mm/dd") & "'"
	xSql = xSql & "                                                                THEN VM_企業店舗食材.単価単位"
	xSql = xSql & "                                                                ELSE VM_企業店舗食材.新単価単位 END END"
	xSql = xSql & "                   AND VM_企業店舗食材.業者食材CD = M_棚卸単位変換.業者食材CD"
	xSql = xSql & "                   AND VM_企業店舗食材.配送部門CD = M_棚卸単位変換.配送部門CD"
	xSql = xSql & "                 WHERE M_在庫ｺﾝﾄﾛｰﾙ.棚卸単位使用区分 = 1"
	'VM_企業店舗食材の絞込追加
	xSql = xSql &                   " AND VM_企業店舗食材.企業CD = " & apselKigyoCd
	xSql = xSql & " AND VM_企業店舗食材.店舗CD IN " & xTenpoMSQL
	
		xUnionSql=" UNION"
    end if
	if cint(apintChoriKbn)=1 then
	'                              ④調理単位
	xSql = xSql & xUnionSql
	xSql = xSql & "                SELECT VM_企業店舗食材.企業CD"
	xSql = xSql & "                     , VM_企業店舗食材.店舗CD"
	xSql = xSql & "                     , VM_企業店舗食材.企業食材CD"
	xSql = xSql & "                     , VM_企業店舗食材.調理単位CD AS 単位CD"
	xSql = xSql & "                     , VM_企業店舗食材.調理倍率   AS 変換倍率"
	xSql = xSql & "                     , M_在庫ｺﾝﾄﾛｰﾙ.理論在庫表示区分"
	xSql = xSql & "                     , M_在庫ｺﾝﾄﾛｰﾙ.単価単位使用区分"
	xSql = xSql & "                  FROM VM_企業店舗食材"
	xSql = xSql & "                 INNER JOIN"
	xSql = xSql & "                       M_在庫ｺﾝﾄﾛｰﾙ"
	xSql = xSql & "                    ON VM_企業店舗食材.企業CD = M_在庫ｺﾝﾄﾛｰﾙ.企業CD"
	xSql = xSql & "                 WHERE M_在庫ｺﾝﾄﾛｰﾙ.調理単位使用区分 = 1"
	'VM_企業店舗食材の絞込追加
	xSql = xSql &                   " AND VM_企業店舗食材.企業CD = " & apselKigyoCd
	xSql = xSql & " AND VM_企業店舗食材.店舗CD IN " & xTenpoMSQL
    end if
	xSql = xSql & "               ) WK_SUB"
	xSql = xSql & "          LEFT JOIN"
    xSql = xSql & "               M_単位"
    xSql = xSql & "            ON WK_SUB.単位CD = M_単位.単位CD"
    xSql = xSql & "         WHERE M_単位.単位名称 IS NOT NULL"
    xSql = xSql & "       ) WK_TBL"
	xSql = xSql & "    ON VM_企業店舗食材.企業CD = WK_TBL.企業CD"
	xSql = xSql & "   AND VM_企業店舗食材.店舗CD = WK_TBL.店舗CD"
	xSql = xSql & "   AND VM_企業店舗食材.企業食材CD = WK_TBL.企業食材CD"
	xSql = xSql & xstrJoinSql
	
	'                     ************ 【結合】M_部門 ************
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (SELECT 店舗CD"
	xSql = xSql & "             , 部門CD"
	xSql = xSql & "             , 部門名称"
	xSql = xSql & "          FROM M_部門"
	xSql = xSql & "         WHERE 企業CD = " & apselKigyoCd
	xSql = xSql & "         UNION "
	xSql = xSql & "        SELECT 店舗CD"
	xSql = xSql & "             , 0 AS 部門CD"
	xSql = xSql & "             , '未設定' AS 部門名称"
	xSql = xSql & "          FROM M_店舗"
	xSql = xSql & "         WHERE 企業CD = " & apselKigyoCd
	xSql = xSql & "       ) M_部門"
	xSql = xSql & "    ON VM_企業店舗食材.店舗CD = M_部門.店舗CD"
	'                     ************ 【結合】G_在庫F ************
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (SELECT *"
	xSql = xSql & "          FROM G_在庫F"
	xSql = xSql & "         WHERE 企業CD = " & apselKigyoCd
	xSql = xSql & "       ) G_在庫F "
	xSql = xSql & "    ON VM_企業店舗食材.企業CD = G_在庫F.企業CD "
    xSql = xSql & "   AND VM_企業店舗食材.店舗CD = G_在庫F.店舗CD "
    xSql = xSql & "   AND M_部門.部門CD = G_在庫F.部門CD "
    xSql = xSql & "   AND VM_企業店舗食材.企業食材CD = G_在庫F.企業食材CD"
    '                     ************ 【結合】その他 ************
    xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "       VM_店舗ｵｰﾀﾞﾌﾞｯｸ"
    xSql = xSql & "    ON VM_企業店舗食材.企業CD = VM_店舗ｵｰﾀﾞﾌﾞｯｸ.企業CD"
    xSql = xSql & "   AND VM_企業店舗食材.店舗CD = VM_店舗ｵｰﾀﾞﾌﾞｯｸ.店舗CD"
    xSql = xSql & "   AND VM_企業店舗食材.企業食材CD = VM_店舗ｵｰﾀﾞﾌﾞｯｸ.食材CD"
    If aglngHattyuuBunruiCd(0) = "NOSELECT" Then
        '発注分類「選択なし」の場合、「未設定」食材表示無し
        xSql = xSql & " AND (VM_店舗ｵｰﾀﾞﾌﾞｯｸ.発注分類CD IS NOT NULL)"
    Else
        xSql = xSql & " AND ("
        '店舗
        If aglngHattyuuBunruiCdCnt_T <> 0 Then
            xSql = xSql & "(    VM_店舗ｵｰﾀﾞﾌﾞｯｸ.発注分類CD IN (" & join(aglngHattyuuBunruiCd_T,",") & ")"
            xSql = xSql & " AND VM_店舗ｵｰﾀﾞﾌﾞｯｸ.登録区分 = 0)"
        End If
        '業態
        If aglngHattyuuBunruiCdCnt_G <> 0 Then
			xSql = xSql & "(    VM_店舗ｵｰﾀﾞﾌﾞｯｸ.発注分類CD IN (" & join(aglngHattyuuBunruiCd_G,",") & ")"
            xSql = xSql & " AND VM_店舗ｵｰﾀﾞﾌﾞｯｸ.登録区分 = 1)"
        End If
        xSql = xSql & " ) "
    End If    
    xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "       M_店舗"
    xSql = xSql & "    ON VM_企業店舗食材.企業CD = M_店舗.企業CD"
    xSql = xSql & "   AND VM_企業店舗食材.店舗CD = M_店舗.店舗CD"
    xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "       M_大分類"
    xSql = xSql & "    ON VM_企業店舗食材.企業CD = M_大分類.企業CD"
    xSql = xSql & "   AND VM_企業店舗食材.大分類CD = M_大分類.大分類CD"
    xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "       M_中分類"
    xSql = xSql & "    ON VM_企業店舗食材.企業CD = M_中分類.企業CD"
    xSql = xSql & "   AND VM_企業店舗食材.大分類CD = M_中分類.大分類CD"
    xSql = xSql & "   AND VM_企業店舗食材.中分類CD = M_中分類.中分類CD"
    xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "       M_棚卸単位変換"
	xSql = xSql & "    ON VM_企業店舗食材.企業CD     = M_棚卸単位変換.企業CD"
	xSql = xSql & "   AND VM_企業店舗食材.企業食材CD = M_棚卸単位変換.企業食材CD"
	xSql = xSql & "   AND M_棚卸単位変換.仕入先CD = CASE WHEN VM_企業店舗食材.新仕入先開始日 > '" & Format(now,"yyyy/mm/dd") & "'"
	xSql = xSql & "                                      THEN VM_企業店舗食材.仕入先CD"
	xSql = xSql & "                                      ELSE VM_企業店舗食材.新仕入先CD END"
	xSql = xSql & "   AND M_棚卸単位変換.単価単位 = CASE WHEN (VM_企業店舗食材.半製品区分 = 1) OR (VM_企業店舗食材.配送部門CD <> 0)"
	xSql = xSql & "                                      THEN VM_企業店舗食材.本部在庫単位"
	xSql = xSql & "                                      ELSE CASE WHEN VM_企業店舗食材.新仕入先開始日 > '" & Format(now,"yyyy/mm/dd") & "'"
	xSql = xSql & "                                                THEN VM_企業店舗食材.単価単位"
	xSql = xSql & "                                                ELSE VM_企業店舗食材.新単価単位 END END"
	xSql = xSql & "   AND VM_企業店舗食材.業者食材CD = M_棚卸単位変換.業者食材CD"
	xSql = xSql & "   AND VM_企業店舗食材.配送部門CD = M_棚卸単位変換.配送部門CD"
    xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "       M_店舗別食材終了日設定"
    xSql = xSql & "    ON VM_企業店舗食材.企業CD = M_店舗別食材終了日設定.企業CD"
    xSql = xSql & "   AND VM_企業店舗食材.店舗CD = M_店舗別食材終了日設定.店舗CD"
    xSql = xSql & "   AND VM_企業店舗食材.企業食材CD = M_店舗別食材終了日設定.企業食材CD"	
'経費科目食材が表示されていて「含まない」が選択されているとき
	if apintKeihi = 0 then
		xSql = xSql & " LEFT JOIN		M_科目変換設定 M_科目変換設定_優先順1 "
		xSql = xSql & " ON		VM_企業店舗食材.企業CD = M_科目変換設定_優先順1.企業CD "
		xSql = xSql & " AND		VM_企業店舗食材.店舗CD = M_科目変換設定_優先順1.店舗CD "
		if aglngBumonCd <> "NOSELECT" Then
			xSql = xSql & " AND		M_科目変換設定_優先順1.部門CD =" & aglngBumonCd
		else
			xSql = xSql & " AND		M_科目変換設定_優先順1.店舗CD = M_部門.店舗CD "
			xSql = xSql & " AND		M_科目変換設定_優先順1.部門CD = M_部門.部門CD "
		end if
		xSql = xSql & " AND		VM_企業店舗食材.大分類CD = M_科目変換設定_優先順1.大分類CD "
		xSql = xSql & " AND		VM_企業店舗食材.中分類CD = M_科目変換設定_優先順1.中分類CD "
		xSql = xSql & " LEFT JOIN		M_科目変換設定 M_科目変換設定_優先順2 "
		xSql = xSql & " ON		VM_企業店舗食材.企業CD = M_科目変換設定_優先順2.企業CD "
		xSql = xSql & " AND		VM_企業店舗食材.店舗CD = M_科目変換設定_優先順2.店舗CD "
		if aglngBumonCd <> "NOSELECT" Then
			xSql = xSql & " AND		M_科目変換設定_優先順2.部門CD =" & aglngBumonCd
		else
			xSql = xSql & " AND		M_科目変換設定_優先順2.店舗CD = M_部門.店舗CD "
			xSql = xSql & " AND		M_科目変換設定_優先順2.部門CD = M_部門.部門CD "
		end if
		xSql = xSql & " AND		VM_企業店舗食材.大分類CD = M_科目変換設定_優先順2.大分類CD "
		xSql = xSql & " AND		M_科目変換設定_優先順2.中分類CD = 0 "
		xSql = xSql & " LEFT JOIN		M_科目変換設定 M_科目変換設定_優先順3 "
		xSql = xSql & " ON		VM_企業店舗食材.企業CD = M_科目変換設定_優先順3.企業CD "
		xSql = xSql & " AND		M_科目変換設定_優先順3.店舗CD = 0 "
		if aglngBumonCd <> "NOSELECT" Then
			xSql = xSql & " AND		M_科目変換設定_優先順3.部門CD =" & aglngBumonCd
		else
			xSql = xSql & " AND		M_科目変換設定_優先順3.部門CD = M_部門.部門CD "
		end if
		xSql = xSql & " AND		VM_企業店舗食材.大分類CD = M_科目変換設定_優先順3.大分類CD "
		xSql = xSql & " AND		VM_企業店舗食材.中分類CD = M_科目変換設定_優先順3.中分類CD "
		xSql = xSql & " LEFT JOIN		M_科目変換設定 M_科目変換設定_優先順4 "
		xSql = xSql & " ON		VM_企業店舗食材.企業CD = M_科目変換設定_優先順4.企業CD "
		xSql = xSql & " AND		M_科目変換設定_優先順4.店舗CD = 0 "
		if aglngBumonCd <> "NOSELECT" Then
			xSql = xSql & " AND		M_科目変換設定_優先順4.部門CD =" & aglngBumonCd
		else
			xSql = xSql & " AND		M_科目変換設定_優先順4.部門CD = M_部門.部門CD "
		end if
		xSql = xSql & " AND		VM_企業店舗食材.大分類CD = M_科目変換設定_優先順4.大分類CD "
		xSql = xSql & " AND		M_科目変換設定_優先順4.中分類CD = 0 "
		xSql = xSql & " LEFT JOIN		M_科目 "
		xSql = xSql & " ON		VM_企業店舗食材.企業CD = M_科目.企業CD "
		xSql = xSql & " AND		IsNull(M_科目変換設定_優先順1.変換後科目CD "
		xSql = xSql & " 		, IsNull(M_科目変換設定_優先順2.変換後科目CD "
		xSql = xSql & " 		, IsNull(M_科目変換設定_優先順3.変換後科目CD "
		xSql = xSql & " 		, IsNull(M_科目変換設定_優先順4.変換後科目CD "
		xSql = xSql & " 		, M_大分類.科目CD)))) =	M_科目.科目CD "
	end if
	'             ===================↓Where句↓===================
	'○企業CD
	xSql = xSql & " WHERE VM_企業店舗食材.企業CD = " & apselKigyoCd
    '○店舗CD -- 通常の店舗未選択は絞込みしない
	xSql = xSql & " AND VM_企業店舗食材.店舗CD IN " & xTenpoMSQL
	'○項目『取扱終了日_在庫』対応
	xSql = xSql & " AND '" & Left(apstrSysDate, 10) & "' <= "
	xSql = xSql & " ISNULL(M_店舗別食材終了日設定.取扱終了日_在庫,'9999/99/99') "
    '○部門コード
    If aglngBumonCd <> "NOSELECT" Then
        xSql = xSql & " AND M_部門.部門CD=" & aglngBumonCd
    End If
    '○発注分類コード
'    If aglngHattyuuBunruiCd(0) <> "NOSELECT" Then
'        xSql = xSql & " AND ("
'        apblnWork = False
'        '店舗
'        If aglngHattyuuBunruiCdCnt_T <> 0 Then
'            xSql = xSql & "(    VM_店舗ｵｰﾀﾞﾌﾞｯｸ.発注分類CD IN (" & join(aglngHattyuuBunruiCd_T,",") & ")"
'            xSql = xSql & " AND VM_店舗ｵｰﾀﾞﾌﾞｯｸ.登録区分 = 0)"
'            apblnWork = True
'        End If
'        '業態
'        If aglngHattyuuBunruiCdCnt_G <> 0 Then
'			If apblnWork Then
'				xSql = xSql & " OR "
'			End If
'			xSql = xSql & "(    VM_店舗ｵｰﾀﾞﾌﾞｯｸ.発注分類CD IN (" & join(aglngHattyuuBunruiCd_G,",") & ")"
'            xSql = xSql & " AND VM_店舗ｵｰﾀﾞﾌﾞｯｸ.登録区分 = 1)"
'            apblnWork = True
'        End If
'        '登録なし
'        If agblnHattyuuBunruiTourokunashiFlg = True Then
'			If apblnWork Then
'				xSql = xSql & " OR "
'			End If
'			xSql = xSql & "(VM_店舗ｵｰﾀﾞﾌﾞｯｸ.発注分類CD IS NULL)"
'        End If
'        xSql = xSql & ")"
'    End If
    If aglngHattyuuBunruiCd(0) = "NOSELECT" Then
        '発注分類「選択なし」の場合、「未設定」食材表示無し
        xSql = xSql & " AND (VM_店舗ｵｰﾀﾞﾌﾞｯｸ.発注分類CD IS NOT NULL)"
    Else
        xSql = xSql & " AND ("
        apblnWork = False
        '店舗
        If aglngHattyuuBunruiCdCnt_T <> 0 Then
            xSql = xSql & "(    VM_店舗ｵｰﾀﾞﾌﾞｯｸ.発注分類CD IN (" & join(aglngHattyuuBunruiCd_T,",") & ")"
            xSql = xSql & " AND VM_店舗ｵｰﾀﾞﾌﾞｯｸ.登録区分 = 0)"
            apblnWork = True
        End If
        '業態
        If aglngHattyuuBunruiCdCnt_G <> 0 Then
			If apblnWork Then
				xSql = xSql & " OR "
			End If
			xSql = xSql & "(    VM_店舗ｵｰﾀﾞﾌﾞｯｸ.発注分類CD IN (" & join(aglngHattyuuBunruiCd_G,",") & ")"
            xSql = xSql & " AND VM_店舗ｵｰﾀﾞﾌﾞｯｸ.登録区分 = 1)"
            apblnWork = True
        End If
        '発注分類「選択なし」以外の場合、「未設定」は必ず表示 ※現在庫があるもののみ
		If apblnWork Then
			xSql = xSql & " OR "
		End If
		xSql = xSql & "(VM_店舗ｵｰﾀﾞﾌﾞｯｸ.発注分類CD IS NULL AND G_在庫F.現在庫数>0)"
        xSql = xSql & ")"
    End If    
    '○大分類コード
    If aglngDaiBunruiCd <> "NOSELECT" Then
        xSql = xSql & " AND VM_企業店舗食材.大分類CD=" & aglngDaiBunruiCd
    End If
    '○中分類コード
    If aglngTyuuBunruiCd <> "NOSELECT" Then
        xSql = xSql & " AND VM_企業店舗食材.中分類CD=" & aglngTyuuBunruiCd
    End If
    
    xSql = xSql & " AND	(VM_企業店舗食材.ロス管理対象区分 <> 0 "
	xSql = xSql & " OR VM_企業店舗食材.半製品区分 = 0 "
	xSql = xSql & " OR VM_企業店舗食材.配送部門CD <> 0 "
	xSql = xSql & " OR VM_企業店舗食材.配送区分 <> 0) "
	
	'経費科目食材が表示されていて「含まない」が選択されているとき
	if apintKeihi = 0 then
		xSql = xSql & " AND	M_科目.経費区分 <> 1 "
	End if

    xSql = xSql & " AND (VM_企業店舗食材.半製品区分 = 0 "
    xSql = xSql & " OR (VM_企業店舗食材.半製品区分 = 1 "
    xSql = xSql & " AND VM_企業店舗食材.ロス管理対象区分 <> 0 "
    '半製品"含まない"の場合
    If apintHanseihin <> 1 Then
        xSql = xSql & " AND VM_企業店舗食材.配送部門CD <> 0 "    
    End If
    xSql = xSql & ")) "
	'SQL実行
	xTemp=0
	objconn.execute xSql,xTemp
	'エラー時ログ出力
	if err<>0 then 
		call asErrorHTML(99)
		call csOutputLogTxt(err.number, "afMkWkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",agstrPrcID)
		exit function
	end if
	
	if xTemp>0 then
		apDataFlg=true
	end if
	
	'■■■■ WK空白レコードInsert処理(罫線のみデータを出すため) ■■■■■■■■■■■■■■■■■■
	'SQL文作成
	xSql = ""
	xSql = xSql & "SELECT 企業CD"
	xSql = xSql & "     , 店舗CD"
	xSql = xSql & "     , isnull(企業CDL,0)"
	xSql = xSql & "     , 部門CD"
	xSql = xSql & "     , 登録区分"
	xSql = xSql & "     , 発注分類CD"
	'企業CD,店舗CD,部門CD,発注分類CD,登録区分のうちいずれかがブレイク時に改頁
	xSql = xSql & "     , CONVERT(VARCHAR, " & cfZeroFmt(apselKigyoCd, 8) & ")"
	xSql = xSql & "        + RIGHT('0000'+ CONVERT(VARCHAR, 店舗CD), 4)"
	xSql = xSql & "        + RIGHT('0000'+ CONVERT(VARCHAR, 部門CD), 4)"
	xSql = xSql & "        + RIGHT('0000'+ CONVERT(VARCHAR, ISNULL(発注分類CD, 0)), 4)"
	xSql = xSql & "        + RIGHT('0'   + CONVERT(VARCHAR, ISNULL(登録区分, 0)), 1) "
	If agintKensakuJyouken = "1" Then
		xSql = xSql & "     , 大分類CD"
		xSql = xSql & "     , 中分類CD"
		xSql = xSql & "     , CONVERT(VARCHAR, 大分類CD) + CONVERT(VARCHAR, 中分類CD)"
	Else
		xSql = xSql & "     , 0"
		xSql = xSql & "     , 0"
		xSql = xSql & "     , 0"
	End If
	xSql = xSql & "     ,企業名称L,店舗名称,企業名称R,部門名称,発注分類名称"
	xSql = xSql & "     ,単位CD, 単位名称, 変換倍率,企業食材CD,企業食材名称"
	xSql = xSql & "  FROM SVG_棚卸記入表"
	xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
	xSql = xSql & "   AND 作成日時 = '" & apstrSysDate & "'"
	xSql = xSql & "   AND 企業CD = '" & apselKigyoCd & "'"
	xSql = xSql & " ORDER BY"
	xSql = xSql & "      CONVERT(VARCHAR, " & cfZeroFmt(apselKigyoCd, 8) & ")"
	xSql = xSql & "        + RIGHT('0000'+ CONVERT(VARCHAR, 店舗CD), 4)"
	xSql = xSql & "        + RIGHT('0000'+ CONVERT(VARCHAR, 部門CD), 4)"
	xSql = xSql & "        + RIGHT('0000'+ CONVERT(VARCHAR, ISNULL(発注分類CD, 0)), 4)"
	xSql = xSql & "        + RIGHT('0'   + CONVERT(VARCHAR, ISNULL(登録区分, 0)), 1) "
	If agintKensakuJyouken = "1" Then
		' 検索条件に分類順が選択されている場合
		xSql = xSql & "     , 大分類CD"
		xSql = xSql & "     , 中分類CD"
	Else
		' 検索条件にコード順が選択されている場合
		xSql = xSql & "     , 優先順位 "
	End If
	xSql = xSql & "		, 企業食材CD "
	xSql = xSql & "     , 変換倍率"
	xSql = xSql & "     , 単位CD"
	xSql = xSql & "     , 単位名称"

	select case cfMkArraySearchData(xSql,xTemp,xTempData,false)
	case SQL_DATA_NONE
	    afMkWkData = true
	    exit function
	case SQL_NG
	'エラー
		call asErrorHTML(99)
		call csOutputLogTxt(err.number, "afMkWkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",agstrPrcID)
		exit function
	end select
	
	xDummyCount = 0
	xKey = xTempData(6,0)
	xDBunrui = xTempData(7,0)
	xTBunrui = xTempData(8,0)
	xDTBunrui = xTempData(9,0)
	xTopFlg = 1
	If agintKensakuJyouken = "1" Then
		'先頭に出力される行数(大/中分類見出し)分
		xRowCount = 2
		xPageGyo = 2
	Else
		xRowCount = 0
		xPageGyo = 0
	End if
	'１ページに出力される列数
	If agintOutput = "3" Then
	    xBreakRetsu = 2
	Else
	    xBreakRetsu = 3
	End If
	for xIdx=0 to Ubound(xTempData,2)
	
		'【空白行作成タイミング】改頁項目/サブブロック/ページが変わったとき
		if xKey <> xTempData(6,xIdx) or CStr(xDTBunrui) <> CStr(xTempData(9,xIdx)) or _
			xRowCount = xBreakGyo or CCur(xBreakGyo * xBreakRetsu) = CCur(xPageGyo) then
			
			'改頁項目が変わったとき
			if xKey <> xTempData(6,xIdx) then
				'空白行出力!!!!!
				xDummyCount = CCur(xBreakGyo * xBreakRetsu) - CCur(xPageGyo)
				'行数クリアするが、先頭に出力される行数(大/中分類見出し)分
				If agintKensakuJyouken = "1" Then
					xRowCount = 2
					xPageGyo = 2
				Else
					xRowCount = 0
					xPageGyo = 0
				End if
				xTopFlg = 1
			else
				'ページが変わったとき
				if CCur(xBreakGyo * xBreakRetsu) = CCur(xPageGyo) then
					'行数クリアするが、先頭に出力される行数(大/中分類見出し)分
					If agintKensakuJyouken = "1" Then
						xRowCount = 2
						xPageGyo = 2
					Else
						xRowCount = 0
						xPageGyo = 0
					End if
					xTopFlg = 1
				else
					'大中分類が変わったとき
					if CStr(xDTBunrui) <> CStr(xTempData(9,xIdx)) then
						'中分類のみ変わったとき
						if CStr(xDBunrui) = CStr(xTempData(7,xIdx)) and CStr(xTBunrui) <> CStr(xTempData(8,xIdx)) then
							xRowCount = xRowCount + 1
							xPageGyo = xPageGyo + 1
							if CCur(xRowCount) = CCur(xBreakGyo) then
								'空白行出力!!!!!
								xDummyCount = 1
								'行数クリアするが、先頭に出力される行数(中分類見出し)分
								xRowCount = 1
								xPageGyo = xPageGyo + 1
								
								'ページが変わるとき
								if CCur(xBreakGyo * xBreakRetsu) =< CCur(xPageGyo) then
									'先頭に出力される行数(大分類見出し)分をさらに追加
									xRowCount = xRowCount + 1
									xPageGyo = xPageGyo + 1
								end if			
													
								xTopFlg = 1
							end if
						end if
						'大分類が変わったとき
						if CStr(xDBunrui) <> CStr(xTempData(7,xIdx)) then
							xRowCount = xRowCount + 2
							xPageGyo = xPageGyo + 2
							if CCur(xRowCount) = CCur(xBreakGyo) then
								'空白行出力!!!!!
								xDummyCount = 2
								'行数クリアするが、先頭に出力される行数(大/中分類見出し)分
								xRowCount = 2
								xPageGyo = xPageGyo + 2
								xTopFlg = 1
							end if
							if CCur(xRowCount -1) = CCur(xBreakGyo) then
								'空白行出力!!!!!
								xDummyCount = 1
								'行数クリアするが、先頭に出力される行数(大/中分類見出し)分
								xRowCount = 2
								xPageGyo = xPageGyo + 1
								xTopFlg = 1
							end if
						end if
								
					end if
			
					'サブブロックが変わったとき（大中分類は変化無し）
					if CCur(xPageGyo) = CCur(xBreakGyo) or _
						CCur(xPageGyo) = CCur(xBreakGyo * xBreakRetsu - 1) or _
						 CCur(xPageGyo) = CCur(xBreakGyo * xBreakRetsu) then
						xRowCount = 0
						xTopFlg = 1
					end if	
				
				end if
			end if

			'空白行出力処理
			for xIdx2=0 to xDummyCount - 1
				'SQL
				xSql = "INSERT INTO SVG_棚卸記入表 (SESSIONID,作成日時,企業CD, "
				xSql = xSql & "企業CDL,店舗CD,部門CD,登録区分,発注分類CD,企業食材CD, "
				xSql = xSql & "大分類CD,中分類CD,現在庫数,食材先頭ﾌﾗｸﾞ "
				xSql = xSql & ", 企業名称L,店舗名称,企業名称R,部門名称,発注分類名称"
				xSql = xSql & ", 単位CD, 単位名称, 変換倍率,企業食材名称,規格,バーコード出力区分"
				xSql = xSql & ") VALUES ("
				xSql = xSql & "'" & apstrSessionID & "','" & apstrSysDate & "', " & xTempData(0,xIdx - 1) & ","
				xSql = xSql & xTempData(2,xIdx - 1) & ", " & xTempData(1,xIdx - 1) & ", "
				xSql = xSql & xTempData(3,xIdx - 1) & ", " & xTempData(4,xIdx - 1) & ", " & xTempData(5,xIdx - 1) & ", "
				xSql = xSql & "RIGHT('ZZZZZZZZZZZZZZZ'+CONVERT(VARCHAR," & (xIdx2) & ")" & ",15),"	
				xSql = xSql & xTempData(7,xIdx - 1) & ", " & xTempData(8,xIdx - 1) & ", "
				xSql = xSql & "NULL,1"
				xSql = xSql & ",'" & xTempData(10,xIdx - 1) & "'"
				xSql = xSql & ",'" & xTempData(11,xIdx - 1) & "'"
				xSql = xSql & ",'" & xTempData(12,xIdx - 1) & "'"
				xSql = xSql & ",'" & xTempData(13,xIdx - 1) & "'"
				xSql = xSql & ",'" & xTempData(14,xIdx - 1) & "'"
				xSql = xSql & "," & xTempData(15,xIdx - 1)
				xSql = xSql & ",''," & xTempData(17,xIdx - 1) & ",'',''," & agintBarcodeOutput
				xSql = xSql & ")"
		
				objconn.execute xSql
	
				if err<>0 then 
					call asErrorHTML(99)
					call csOutputLogTxt(err.number, "afMkWkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",agstrPrcID)
					exit function
				end if
			next
			
		end if

		'先頭行はUPDATE
		if xTopFlg = 1 then
			'食材行番号の更新
			xSql = ""
			xSql = xSql & "UPDATE SVG_棚卸記入表"
			xSql = xSql & "   SET 食材先頭ﾌﾗｸﾞ = 1"
			xSql = xSql & "  FROM SVG_棚卸記入表"
			xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
			xSql = xSql & "   AND 作成日時  = '" & apstrSysDate & "'"
			xSql = xSql & "   AND 企業CD  = " & xTempData(0,xIdx)
			xSql = xSql & "   AND 店舗CD  = " & xTempData(1,xIdx)
			xSql = xSql & "   AND 部門CD  = " & xTempData(3,xIdx)
			xSql = xSql & "   AND 登録区分  = " & xTempData(4,xIdx)
			xSql = xSql & "   AND 発注分類CD  = " & xTempData(5,xIdx)
			xSql = xSql & "   AND 企業食材CD  = '" & xTempData(18,xIdx) & "'"
			xSql = xSql & "   AND 単位CD  = " & xTempData(15,xIdx)
			xSql = xSql & "   AND 変換倍率  = " & xTempData(17,xIdx)
			
			'SQL実行
			objconn.execute xSql
			If err <> 0 Then 
				Call asErrorHTML(99)
				Call csOutputLogTxt(err.number, "afUpdateGyo(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", agstrPrcID)	
				Exit Function
			End If
			
			xTopFlg = 0
		end if
			
		xKey = xTempData(6,xIdx)
		xDBunrui = xTempData(7,xIdx)
		xTBunrui = xTempData(8,xIdx)
		xDTBunrui = xTempData(9,xIdx)
		xDummyCount = 0
		
		'データ行数
		xRowCount = xRowCount + 1
		if CCur(xRowCount) > CCur(xBreakGyo) then
			xRowCount = CCur(xRowCount) - CCur(xBreakGyo)
		end if
		xPageGyo = xPageGyo + 1
		if CCur(xPageGyo) > CCur(xBreakGyo * xBreakRetsu) then
			xPageGyo = CCur(xPageGyo) - CCur(xBreakGyo * xBreakRetsu)
		end if
	next
	
	'空白行出力!!!!!
	xDummyCount = CCur(xBreakGyo * xBreakRetsu) - CCur(xPageGyo)
	if xDummyCount < 0 then
		xDummyCount = CCur(xDummyCount) + CCur(xBreakGyo * xBreakRetsu)
	end if
	for xIdx2=0 to xDummyCount - 1
		'SQL
		xSql = "INSERT INTO SVG_棚卸記入表 (SESSIONID,作成日時,企業CD, "
		xSql = xSql & "企業CDL,店舗CD,部門CD,登録区分,発注分類CD,企業食材CD, "
		xSql = xSql & "大分類CD,中分類CD,現在庫数,食材先頭ﾌﾗｸﾞ "
		xSql = xSql & ", 企業名称L,店舗名称,企業名称R,部門名称,発注分類名称"
		xSql = xSql & ", 単位CD, 単位名称, 変換倍率,企業食材名称,規格,バーコード出力区分"
		xSql = xSql & ") VALUES ("
		xSql = xSql & "'" & apstrSessionID & "','" & apstrSysDate & "', " & xTempData(0,xIdx - 1) & ","
		xSql = xSql & xTempData(2,xIdx - 1) & ", " & xTempData(1,xIdx - 1) & ", "
		xSql = xSql & xTempData(3,xIdx - 1) & ", " & xTempData(4,xIdx - 1) & ", " & xTempData(5,xIdx - 1) & ", "
		xSql = xSql & "RIGHT('ZZZZZZZZZZZZZZZ'+CONVERT(VARCHAR," & (xIdx2) & ")" & ",15),"	
		xSql = xSql & xTempData(7,xIdx - 1) & ", " & xTempData(8,xIdx - 1) & ", "
		xSql = xSql & "NULL,1"
		xSql = xSql & ",'" & xTempData(10,xIdx - 1) & "'"
		xSql = xSql & ",'" & xTempData(11,xIdx - 1) & "'"
		xSql = xSql & ",'" & xTempData(12,xIdx - 1) & "'"
		xSql = xSql & ",'" & xTempData(13,xIdx - 1) & "'"
		xSql = xSql & ",'" & xTempData(14,xIdx - 1) & "'"
		xSql = xSql & "," & xTempData(15,xIdx - 1)
		xSql = xSql & ",''," & xTempData(17,xIdx - 1) & ",'',''," & agintBarcodeOutput
		xSql = xSql & ")"
		
		objconn.execute xSql
	
		if err<>0 then 
			call asErrorHTML(99)
			call csOutputLogTxt(err.number, "afMkWkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",agstrPrcID)
			exit function
		end if
	next
	'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■
	
	afMkWkData = true		'戻り値ｾｯﾄ

end function

Function afUpdateGyo()
'************************************************************************
'*  関数名　　: Function afUpdateGyo() 
'*  版数　　　: 001
'*  機能概要　: 行番号をUPDATE
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/03/13 Rev 10.3.11 新規作成 by M.Iiduka
'************************************************************************
	Dim xSql
	
On Error Resume Next
	
	afUpdateGyo = False
	
	'食材行番号の更新
	xSql = ""
	xSql = xSql & "UPDATE SVG_棚卸記入表"
	xSql = xSql & "   SET 食材行番号 = WK_TBL.食材行番号"
	xSql = xSql & "  FROM SVG_棚卸記入表"
	xSql = xSql & "  INNER JOIN"
	xSql = xSql & "       (SELECT 企業CD"
	xSql = xSql & "             , 店舗CD"
	xSql = xSql & "             , 部門CD"
	xSql = xSql & "             , 登録区分"
	xSql = xSql & "             , 発注分類CD"
	xSql = xSql & "             , 企業食材CD"
	xSql = xSql & "             , 単位CD"
	xSql = xSql & "             , 変換倍率"
	xSql = xSql & "             , ROW_NUMBER() OVER(PARTITION BY 企業CD,店舗CD,部門CD,登録区分,発注分類CD,企業食材CD ORDER BY 変換倍率,単位CD) AS 食材行番号"
	xSql = xSql & " 	     FROM SVG_棚卸記入表"
	xSql = xSql & " 	    WHERE SESSIONID = '" & apstrSessionID & "'"
	xSql = xSql & " 	      AND 作成日時  = '" & apstrSysDate & "'"
	xSql = xSql & "       ) WK_TBL"
	xSql = xSql & "    ON SVG_棚卸記入表.企業CD     = WK_TBL.企業CD"
	xSql = xSql & "   AND SVG_棚卸記入表.店舗CD     = WK_TBL.店舗CD"
	xSql = xSql & "   AND SVG_棚卸記入表.部門CD     = WK_TBL.部門CD"
	xSql = xSql & "   AND SVG_棚卸記入表.登録区分   = WK_TBL.登録区分"
	xSql = xSql & "   AND SVG_棚卸記入表.発注分類CD = WK_TBL.発注分類CD"
	xSql = xSql & "   AND SVG_棚卸記入表.企業食材CD = WK_TBL.企業食材CD"
	xSql = xSql & "   AND SVG_棚卸記入表.変換倍率   = WK_TBL.変換倍率"
	xSql = xSql & "   AND SVG_棚卸記入表.単位CD     = WK_TBL.単位CD"
	xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
	xSql = xSql & "   AND 作成日時  = '" & apstrSysDate & "'"
	'SQL実行
	objconn.execute xSql
	If err <> 0 Then 
		Call asErrorHTML(99)
		Call csOutputLogTxt(err.number, "afUpdateGyo(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", agstrPrcID)	
		Exit Function
	End If
	
	'正常終了
	afUpdateGyo = True
	
End Function

Sub asCrtReport()
'************************************************************************
'*  関数名　　: Sub asCrtReport() 
'*  版数　　　: 001
'*  機能概要　: レポートの作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/10/14 Ver 001 版数を001とする  by toho大森
'*  　　　    : 2009/03/16 Rev 9.3.16 棚卸複数単位対応 by 鈴木
'*  　　　　  : 2010/02/04 Rev 10.2.4 ラベル発行機能追加 by M.Iiduka
'*  　　　　	  : 2010/03/11 Rev 10.3.11 SVF化 by M.Iiduka
'************************************************************************
    Dim apstrSQL    'SQL 
	Dim xobjSvf		'帳票エンジン

	'SQL文作成
	apstrSQL = "SELECT *,0 AS 改ページキー "
	if aglngFCKigyoCd = aglngKigyoCd then
		apstrSQL = apstrSQL & ", RIGHT('0000'+ CONVERT(VARCHAR, 企業CD),8)"
		apstrSQL = apstrSQL & "    + RIGHT('0000'+ CONVERT(VARCHAR, 店舗CD), 4)"
		apstrSQL = apstrSQL & "    + RIGHT('0000'+ CONVERT(VARCHAR, 部門CD), 4)"
		apstrSQL = apstrSQL & "    + RIGHT('0000'+ CONVERT(VARCHAR, ISNULL(発注分類CD, 0)), 4)"
		apstrSQL = apstrSQL & "    + RIGHT('0'   + CONVERT(VARCHAR, ISNULL(登録区分, 0)), 1) 改頁項目 "
		apstrSQL = apstrSQL & "," & agintKensakuJyouken & " 表示ﾌﾗｸﾞ "
		apstrSQL = apstrSQL & ", CONVERT(VARCHAR, 大分類CD) + CONVERT(VARCHAR, 中分類CD) 大中分類CD "
	else
		apstrSQL = apstrSQL & ", RIGHT('0000'+ CONVERT(VARCHAR, 企業CD),8)"
		apstrSQL = apstrSQL & "    + RIGHT('0000'+ CONVERT(VARCHAR, 店舗CD), 4)"
		apstrSQL = apstrSQL & "    + RIGHT('0000'+ CONVERT(VARCHAR, 部門CD), 4)"
		apstrSQL = apstrSQL & "    + RIGHT('0000'+ CONVERT(VARCHAR, ISNULL(発注分類CD, 0)), 4)"
		apstrSQL = apstrSQL & "    + RIGHT('0'   + CONVERT(VARCHAR, ISNULL(登録区分, 0)), 1) 改頁項目 "
		apstrSQL = apstrSQL & "," & agintKensakuJyouken & " 表示ﾌﾗｸﾞ "
		apstrSQL = apstrSQL & ", CONVERT(VARCHAR, 大分類CD) + CONVERT(VARCHAR, 中分類CD) 大中分類CD "
	end if

	apstrSQL = apstrSQL & ",CASE WHEN 出力設定=1 THEN 企業食材CD ELSE '' END AS CODE128食材CD "
	apstrSQL = apstrSQL & ",CASE WHEN 出力設定=2 AND Len(企業食材CD) = 8 AND IsNumeric(企業食材CD) = 1 "
	apstrSQL = apstrSQL & " THEN Left(企業食材CD, 7) ELSE '' END AS JAN8食材CD"
	apstrSQL = apstrSQL & ",CASE WHEN 出力設定=2 AND Len(企業食材CD) = 13 AND IsNumeric(企業食材CD) = 1 "
	apstrSQL = apstrSQL & " THEN Left(企業食材CD, 12) ELSE '' END AS JAN13食材CD"
	apstrSQL = apstrSQL & ",CASE WHEN バーコード出力区分=1 THEN '' ELSE Right('0000' + Convert(Varchar,店舗CD), 4) END AS BarCode_店舗CD "
	
	apstrSQL = apstrSQL & ",CASE WHEN バーコード出力区分=0 THEN ''"
	apstrSQL = apstrSQL & " ELSE case when 発注分類CD > 0 then Right('0000' + Convert(Varchar,発注分類CD), 4)"
	apstrSQL = apstrSQL &	   " else '' end END AS BarCode_発注分類CD "
	
	apstrSQL = apstrSQL & ", '" & agstrPrcID & "'AS プログラムID "
	apstrSQL = apstrSQL & "FROM SVG_棚卸記入表 "
	apstrSQL = apstrSQL & "WHERE SESSIONID='" & apstrSessionID & "' "
	apstrSQL = apstrSQL & "AND 作成日時='" & apstrSysDate & "' "
	'apstrSQL = apstrSQL & "ORDER BY 改頁項目, " '企業CD,店舗CD,部門CD,発注分類CD,登録区分
	apstrSQL = apstrSQL & "ORDER BY 企業CD,店舗CD,部門CD,"
	apstrSQL = apstrSQL & "CASE WHEN 発注分類CD = 0 THEN 1 ELSE 0 END,"
	apstrSQL = apstrSQL & "発注分類CD,登録区分,"
	If agintKensakuJyouken = "1" Then
		' 検索条件に分類が選択順されている場合
		apstrSQL = apstrSQL & " 大分類CD, 中分類CD "
	Else
		' 検索条件にコード順が選択されている場合
		apstrSQL = apstrSQL & " 優先順位 "
	End If
	apstrSQL = apstrSQL & ", 企業食材CD "
	apstrSQL = apstrSQL & ",変換倍率, 単位CD, 単位名称"

	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	if CStr(agintKensakuJyouken) = "1" then
		if CStr(agintOutput) = "0" then
			xobjSvf.pLayoutFileName = "ggr190.xml" '分類順・記入表
		elseif CStr(agintOutput) = "3" then
			xobjSvf.pLayoutFileName = "ggr190_5.xml" '分類順・記入表（記入欄３列）
		else
			xobjSvf.pLayoutFileName = "ggr190_3.xml" '分類順・バーコード
		end if
	else
		if CStr(agintOutput) = "0" then
			xobjSvf.pLayoutFileName = "ggr190_2.xml" 'コード順・記入表
		elseif CStr(agintOutput) = "3" then
			xobjSvf.pLayoutFileName = "ggr190_6.xml" 'コード順・記入表（記入欄３列）			
		else
			xobjSvf.pLayoutFileName = "ggr190_4.xml" 'コード順・バーコード
		end if
	end if	
	
	'データ抽出SQL
	xobjSvf.pSql = apstrSQL
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	
	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	iWhichRpt = CInt(Request.QueryString("cboReport"))
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing

	call csSetPGSTATUS_F()
	call csClsPGSTATUS()

	'操作監視履歴(検索終了)
	If (bRunSuccess And PG_KANSHI="ON") Then
		Call cfSrchWriteEndLog(True, apstrSysDate)
	End If

	'帳票表示HTMLの生成
	If bRunSuccess Then
		Call SendActiveXHTML_PDF(False, "parent.fraCommand.afPreview();")
	Else
		Call SendRunReportError()
	End If
	Call CloseAndCleanup()

end sub

function afCrtSQL(apintFlg)
'************************************************************************
'*  関数名　　: function afCrtSQL() 
'*  版数　　　: 001
'*  機能概要　: SQL文の作成
'*  引数　　　: apintFlg:0=存在チェック,1=データ取得
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/10/14 Ver 001 版数を001とする  by toho大森
'************************************************************************
    Dim apstrSQL            'SQL文
    Dim aplngIdx            'ループカウンタ
    Dim apblnWork           'ワーク
    
    if apintFlg = 0 then
    '存在チェック
        apstrSQL = "SELECT COUNT(VM_企業店舗食材.企業CD)"
        apstrSQL = apstrSQL & " FROM "
        apstrSQL = apstrSQL & " (VM_企業店舗食材"
        apstrSQL = apstrSQL & " LEFT JOIN ("
        apstrSQL = apstrSQL & " SELECT 店舗CD,部門CD,部門名称 FROM M_部門 WHERE 企業CD=" & aglngKigyoCd
        apstrSQL = apstrSQL & " UNION SELECT 店舗CD,0 AS 部門CD,'未設定' AS 部門名称 FROM M_店舗 WHERE 企業CD=" & aglngKigyoCd
        apstrSQL = apstrSQL & " ) AS M_部門"
        apstrSQL = apstrSQL & " ON VM_企業店舗食材.店舗CD=M_部門.店舗CD)"
        '発注分類コードが条件に指定されているか
        if aglngHattyuuBunruiCd(0) <> "NOSELECT" then
            apstrSQL = apstrSQL & " LEFT JOIN VM_店舗ｵｰﾀﾞﾌﾞｯｸ"
            apstrSQL = apstrSQL & " ON (VM_企業店舗食材.企業CD=VM_店舗ｵｰﾀﾞﾌﾞｯｸ.企業CD"
            apstrSQL = apstrSQL & " AND VM_企業店舗食材.店舗CD=VM_店舗ｵｰﾀﾞﾌﾞｯｸ.店舗CD"
            apstrSQL = apstrSQL & " AND VM_企業店舗食材.企業食材CD=VM_店舗ｵｰﾀﾞﾌﾞｯｸ.食材CD)"
        end if
        apstrSQL = apstrSQL & " WHERE VM_企業店舗食材.企業CD=" & aglngKigyoCd
        apstrSQL = apstrSQL & " AND VM_企業店舗食材.店舗CD=" & aglngTenpoCd
        '部門コード
        if aglngBumonCd <> "NOSELECT" then
            apstrSQL = apstrSQL & " AND M_部門.部門CD=" & aglngBumonCd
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
        apstrSQL = "SELECT VM_企業店舗食材.店舗CD,M_店舗.店舗名称"
        apstrSQL = apstrSQL & ",M_部門.部門CD,M_部門.部門名称"
        apstrSQL = apstrSQL & ",VM_店舗ｵｰﾀﾞﾌﾞｯｸ.登録区分"
        apstrSQL = apstrSQL & ",VM_店舗ｵｰﾀﾞﾌﾞｯｸ.発注分類CD"
        apstrSQL = apstrSQL & ",ISNULL(VM_店舗ｵｰﾀﾞﾌﾞｯｸ.発注分類名称,'未設定　理論在庫有') as 発注分類名称"
        apstrSQL = apstrSQL & ",VM_企業店舗食材.大分類CD"
        apstrSQL = apstrSQL & ",ISNULL(M_大分類.大分類名称,'未設定') as 大分類名称"
        apstrSQL = apstrSQL & ",VM_企業店舗食材.中分類CD"
        apstrSQL = apstrSQL & ",ISNULL(M_中分類.中分類名称,'未設定') as 中分類名称"
        apstrSQL = apstrSQL & ",VM_企業店舗食材.企業食材CD,VM_企業店舗食材.企業食材名称"
        apstrSQL = apstrSQL & ",規格 = CASE"
        apstrSQL = apstrSQL & " WHEN VM_企業店舗食材.新仕入先開始日 > '" & Format(now,"yyyy/mm/dd") & "' THEN VM_企業店舗食材.規格"
        apstrSQL = apstrSQL & " ELSE VM_企業店舗食材.新規格"
        apstrSQL = apstrSQL & " END"
        apstrSQL = apstrSQL & ",G_在庫F.現在庫数,M_単位.単位名称"
        apstrSQL = apstrSQL & " FROM ((((((VM_企業店舗食材"
        apstrSQL = apstrSQL & " LEFT JOIN ("
        apstrSQL = apstrSQL & " SELECT 店舗CD,部門CD,部門名称 FROM M_部門 WHERE 企業CD=" & aglngKigyoCd
        apstrSQL = apstrSQL & " UNION SELECT 店舗CD,0 AS 部門CD,'未設定' AS 部門名称 FROM M_店舗 WHERE 企業CD=" & aglngKigyoCd
        apstrSQL = apstrSQL & " ) AS M_部門"
        apstrSQL = apstrSQL & " ON VM_企業店舗食材.店舗CD=M_部門.店舗CD)"
        apstrSQL = apstrSQL & " LEFT JOIN"
        apstrSQL = apstrSQL & " (SELECT * FROM G_在庫F WHERE 企業CD=" & aglngKigyoCd
        apstrSQL = apstrSQL & " AND 店舗CD=" & aglngTenpoCd
        if aglngBumonCd <> "NOSELECT" then
            apstrSQL = apstrSQL & " AND 部門CD=" & aglngBumonCd
        end if
        apstrSQL = apstrSQL & " ) AS G_在庫F"
        apstrSQL = apstrSQL & " ON (VM_企業店舗食材.企業CD=G_在庫F.企業CD"
        apstrSQL = apstrSQL & " AND VM_企業店舗食材.店舗CD=G_在庫F.店舗CD"
        apstrSQL = apstrSQL & " AND M_部門.部門CD=G_在庫F.部門CD"
        apstrSQL = apstrSQL & " AND VM_企業店舗食材.企業食材CD=G_在庫F.企業食材CD))"
        apstrSQL = apstrSQL & " LEFT JOIN VM_店舗ｵｰﾀﾞﾌﾞｯｸ"
        apstrSQL = apstrSQL & " ON (VM_企業店舗食材.企業CD=VM_店舗ｵｰﾀﾞﾌﾞｯｸ.企業CD"
        apstrSQL = apstrSQL & " AND VM_企業店舗食材.店舗CD=VM_店舗ｵｰﾀﾞﾌﾞｯｸ.店舗CD"
        apstrSQL = apstrSQL & " AND VM_企業店舗食材.企業食材CD=VM_店舗ｵｰﾀﾞﾌﾞｯｸ.食材CD))"
        apstrSQL = apstrSQL & " LEFT JOIN M_店舗"
        apstrSQL = apstrSQL & " ON (VM_企業店舗食材.企業CD=M_店舗.企業CD"
        apstrSQL = apstrSQL & " AND VM_企業店舗食材.店舗CD=M_店舗.店舗CD))"
        apstrSQL = apstrSQL & " LEFT JOIN M_中分類"
        apstrSQL = apstrSQL & " ON (VM_企業店舗食材.企業CD=M_中分類.企業CD"
        apstrSQL = apstrSQL & " AND VM_企業店舗食材.大分類CD=M_中分類.大分類CD"
        apstrSQL = apstrSQL & " AND VM_企業店舗食材.中分類CD=M_中分類.中分類CD))"
        apstrSQL = apstrSQL & " LEFT JOIN M_大分類"
        apstrSQL = apstrSQL & " ON (VM_企業店舗食材.企業CD=M_大分類.企業CD"
        apstrSQL = apstrSQL & " AND VM_企業店舗食材.大分類CD=M_大分類.大分類CD))"
        apstrSQL = apstrSQL & " LEFT JOIN M_単位"
        apstrSQL = apstrSQL & " ON CASE"
	    apstrSQL = apstrSQL & " WHEN VM_企業店舗食材.新仕入先開始日 > '" & Format(now,"yyyy/mm/dd") & "' THEN VM_企業店舗食材.単価単位"
	    apstrSQL = apstrSQL & " ELSE VM_企業店舗食材.新単価単位"
	    apstrSQL = apstrSQL & " END = M_単位.単位CD"
        apstrSQL = apstrSQL & " WHERE VM_企業店舗食材.企業CD=" & aglngKigyoCd
        apstrSQL = apstrSQL & " AND VM_企業店舗食材.店舗CD=" & aglngTenpoCd
        '部門コード
        if aglngBumonCd <> "NOSELECT" then
            apstrSQL = apstrSQL & " AND M_部門.部門CD=" & aglngBumonCd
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
        apstrSQL = apstrSQL & " ORDER BY M_部門.部門CD,ISNULL(VM_店舗ｵｰﾀﾞﾌﾞｯｸ.登録区分,-1)"
        apstrSQL = apstrSQL & ",ISNULL(VM_店舗ｵｰﾀﾞﾌﾞｯｸ.発注分類CD,9999)"
        if agintKensakuJyouken = "1" then
            apstrSQL = apstrSQL & ",VM_企業店舗食材.大分類CD, VM_企業店舗食材.中分類CD"
        else
            apstrSQL = apstrSQL & ",ISNULL(VM_店舗ｵｰﾀﾞﾌﾞｯｸ.優先順位,9999)"
        end if
        apstrSQL = apstrSQL & ",VM_企業店舗食材.企業食材CD"
    end if

    afCrtSQL = apstrSQL
    
end function

function afGetZaikoControl()
'************************************************************************
'*  関数名　　: function afGetZaikoControl() 
'*  版数　　　: 001
'*  機能概要　: 理論在庫表示区分の取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2004/10/14 Ver 001 版数を001とする  by toho大森
'************************************************************************
    Dim apstrSQL				'SQL文

    afGetZaikoControl = false
    
    apstrSQL = "SELECT 理論在庫表示区分 FROM M_在庫ｺﾝﾄﾛｰﾙ WHERE 企業CD=" & aglngKigyoCd
    
    select case cfGetSearchData(apstrSQL,agintRZaikoKbn,false)
    case SQL_SUCCESS
	case SQL_DATA_NONE
		call asErrorHTML(1)
		exit function
	case SQL_NG
		call asErrorHTML(99)
		call csOutputLogTxt(err.number, "afGetZaikoControl(crw.asp):" & err.Description & "【SQL】" & apstrSQL, "Error",agstrPrcID)
		exit function
    end select
    
    afGetZaikoControl = true
    
end function        

Sub asErrorHTML(apintError)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: apintError
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/10/14 Ver 001 版数を001とする  by toho大森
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
